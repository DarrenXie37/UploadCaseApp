import os
import datetime
import time
import logging
from werkzeug.utils import secure_filename
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.worksheet.protection import SheetProtection
from flask import Flask, g, request, jsonify, render_template
import pyodbc
import shutil
import json
import socket
import uuid
import threading
import sys
import configparser
from contextlib import contextmanager

app = Flask(__name__)
UPLOAD_STATUSES = frozenset({
    '受理', '破獲', '申訴受理', '申訴破獲', '職權通報',
    '失蹤報案', '失蹤撤尋', 'YouBike', '寵物', '非道路事故',
    '失車(遺失、發還)', '其他案類'
})
PROTECTION_ORDER_CASE_TYPES = {
    '暫時': '保護令聲請(暫時)',
    '通常': '保護令聲請(通常)',
    '緊急': '保護令聲請(緊急)',
    '跟騷': '保護令聲請(跟騷)',
}
WINDOWS_INVALID_FILENAME_REPLACEMENTS = str.maketrans({
    '<': '＜',
    '>': '＞',
    ':': '：',
    '"': '＂',
    '/': '／',
    '\\': '＼',
    '|': '｜',
    '?': '？',
    '*': '＊',
})
MAX_CASE_NAME_LENGTH = 240
UPLOAD_LOCK = threading.Lock()


class SerialNumberExhaustedError(Exception):
    pass


def sanitize_case_name(value):
    if any(ord(char) < 32 or 127 <= ord(char) <= 159 for char in value):
        return None

    safe_name = value.translate(WINDOWS_INVALID_FILENAME_REPLACEMENTS)
    while safe_name.endswith((' ', '.')):
        replacement = '　' if safe_name.endswith(' ') else '．'
        safe_name = safe_name[:-1] + replacement

    if not safe_name or len(safe_name.encode('utf-16-le')) // 2 > MAX_CASE_NAME_LENGTH:
        return None
    return safe_name


def is_within_upload_root(path):
    root = os.path.normcase(os.path.realpath(UPLOAD_ROOT))
    target = os.path.normcase(os.path.realpath(path))
    try:
        return os.path.commonpath([root, target]) == root
    except ValueError:
        return False

def get_local_ip():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(('8.8.8.8', 80))
        ip = s.getsockname()[0]
    except Exception:
        ip = '127.0.0.1'
    finally:
        s.close()
    return ip


def get_external_settings_path():
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
        return os.path.join(base_dir, '_internal', 'data', 'settings.ini')

    base_dir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_dir, 'data', 'settings.ini')


def load_runtime_settings():
    settings_path = get_external_settings_path()

    if not os.path.exists(settings_path):
        raise FileNotFoundError(f'找不到設定檔：{settings_path}')

    parser = configparser.ConfigParser(interpolation=None)
    try:
        try:
            with open(settings_path, 'r', encoding='utf-8') as settings_file:
                parser.read_file(settings_file)
        except configparser.MissingSectionHeaderError:
            with open(settings_path, 'r', encoding='utf-8') as settings_file:
                content = settings_file.read()
            parser.read_string('[settings]\n' + content)
    except (configparser.Error, UnicodeDecodeError) as error:
        raise ValueError(f'設定檔格式錯誤：{settings_path}；原因：{error}') from error

    section = parser['settings'] if parser.has_section('settings') else parser.defaults()
    required_keys = ('IP', 'port', 'upload_root')
    missing_keys = [key for key in required_keys if not section.get(key, '').strip()]
    if missing_keys:
        raise ValueError(f'設定檔缺少或未填寫：{", ".join(missing_keys)}')

    host_ip = section['IP'].strip()
    upload_root = section['upload_root'].strip()
    if host_ip.lower() == 'auto':
        host_ip = get_local_ip()
    try:
        port = int(section['port'].strip())
    except ValueError as error:
        raise ValueError('設定檔 port 必須為整數') from error
    if not 1 <= port <= 65535:
        raise ValueError('設定檔 port 必須介於 1 到 65535')

    return os.path.abspath(os.path.expandvars(upload_root)), host_ip, port, settings_path

# 設定 log 檔案
log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '卷宗管理.log')
logging.basicConfig(
    filename=log_path,
    level=logging.INFO,
    format='%(asctime)s %(levelname)s: %(message)s'
)
UPLOAD_AUDIT_LOG_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    '上傳稽核.jsonl'
)
UPLOAD_AUDIT_LOG_MAX_BYTES = 10 * 1024 * 1024
UPLOAD_AUDIT_LOG_BACKUP_COUNT = 10
UPLOAD_ROOT, HOST_IP, PORT, RUNTIME_SETTINGS_PATH = load_runtime_settings()
logging.info("已載入執行設定檔：%s", RUNTIME_SETTINGS_PATH)
logging.info("上傳根目錄：%s；監聽 IP：%s；連接埠：%s", UPLOAD_ROOT, HOST_IP, PORT)

# 等待 Z: 掛載完成，並寫入 log
while not os.path.exists(UPLOAD_ROOT):
    logging.warning("上傳根目錄尚未掛載或不存在：%s，5 秒後重試。", UPLOAD_ROOT)
    time.sleep(5)
logging.info("上傳根目錄已就緒，程式繼續執行。")

# 檢查是否有年度清冊資料庫，否則自data資料夾複製範本資料庫，並更改檔名
def ensure_year_db(year_folder, roc_year):  
    db_name = f"{roc_year}年案件資料庫.accdb"
    db_path = os.path.join(UPLOAD_ROOT, year_folder, db_name)
    template_db = os.path.join(os.path.dirname(__file__), 'templates', '範本資料庫.accdb')
    if not os.path.exists(os.path.join(UPLOAD_ROOT, year_folder)):
        os.makedirs(os.path.join(UPLOAD_ROOT, year_folder))
    if not os.path.exists(db_path):
        shutil.copyfile(template_db, db_path)
    return db_path

# 將案件資料寫入 Access 資料庫
def insert_case_to_db(db_path, row):    
    ACCESS_CONN_STR = (
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={db_path};"
    )
    conn = pyodbc.connect(ACCESS_CONN_STR)
    try:
        cursor = conn.cursor()
        cursor.execute("""
            INSERT INTO [案件清冊] (
                所存序號, [受理/破獲日期], 案類, 案件狀態, 案名, 婦幼案件, 聲請保護令, 失車案件, [被害(報案)人], [嫌疑(相對)人], [關係(被協尋)人],
                主辦人, 協辦人, 地點, 上傳時間, 檔案名稱, 備註
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, row)
        conn.commit()
    finally:
        conn.close()

def get_next_serial_num(db_path, roc_year, month):
    """取得指定月份的下一個三位流水號。"""
    ACCESS_CONN_STR = (
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={db_path};"
    )
    conn = pyodbc.connect(ACCESS_CONN_STR)
    try:
        cursor = conn.cursor()
        first_serial = int(roc_year) * 100000 + int(month) * 1000 + 1
        last_serial = first_serial + 998
        cursor.execute(
            "SELECT 所存序號 FROM [案件清冊] WHERE 所存序號 BETWEEN ? AND ?",
            (first_serial, last_serial)
        )
        sequences = [int(row[0]) % 1000 for row in cursor.fetchall()]
    finally:
        conn.close()
    next_sequence = max(sequences, default=0) + 1
    if next_sequence > 999:
        raise SerialNumberExhaustedError(
            f"民國{roc_year}年{month}月所存序號已達999筆上限"
        )
    return f"{roc_year}{int(month):02d}{next_sequence:03d}"


def get_case_file_link(db_path, serial_num):
    ACCESS_CONN_STR = (
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={db_path};"
    )
    conn = pyodbc.connect(ACCESS_CONN_STR)
    try:
        cursor = conn.cursor()
        cursor.execute(
            "SELECT [檔案名稱] FROM [案件清冊] WHERE 所存序號 = ?",
            (serial_num,)
        )
        result = cursor.fetchone()
    finally:
        conn.close()
    return (result is not None, result[0] if result is not None else None)


def get_upload_staging_root():
    return os.path.join(UPLOAD_ROOT, '.staging')


def hide_windows_directory(path):
    if os.name != 'nt':
        return

    import ctypes
    from ctypes import wintypes

    kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
    get_file_attributes = kernel32.GetFileAttributesW
    get_file_attributes.argtypes = [wintypes.LPCWSTR]
    get_file_attributes.restype = wintypes.DWORD
    set_file_attributes = kernel32.SetFileAttributesW
    set_file_attributes.argtypes = [wintypes.LPCWSTR, wintypes.DWORD]
    set_file_attributes.restype = wintypes.BOOL

    attributes = get_file_attributes(path)
    if attributes == 0xFFFFFFFF:
        raise ctypes.WinError(ctypes.get_last_error())
    if attributes & 0x2:
        return
    if not set_file_attributes(path, attributes | 0x2):
        raise ctypes.WinError(ctypes.get_last_error())


@contextmanager
def upload_lock():
    staging_root = get_upload_staging_root()
    os.makedirs(staging_root, exist_ok=True)
    hide_windows_directory(staging_root)
    lock_path = os.path.join(staging_root, '.upload.lock')
    with UPLOAD_LOCK:
        with open(lock_path, 'a+b') as lock_file:
            if os.name == 'nt':
                import msvcrt
                import errno

                lock_file.seek(0, os.SEEK_END)
                if lock_file.tell() == 0:
                    lock_file.write(b'\0')
                    lock_file.flush()
                lock_file.seek(0)
                while True:
                    try:
                        msvcrt.locking(lock_file.fileno(), msvcrt.LK_NBLCK, 1)
                        break
                    except OSError as error:
                        if error.errno not in (errno.EACCES, errno.EDEADLK):
                            raise
                        time.sleep(0.1)
                try:
                    yield
                finally:
                    lock_file.seek(0)
                    msvcrt.locking(lock_file.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                import fcntl

                fcntl.flock(lock_file.fileno(), fcntl.LOCK_EX)
                try:
                    yield
                finally:
                    fcntl.flock(lock_file.fileno(), fcntl.LOCK_UN)


def write_upload_audit_event(event):
    log_entry = json.dumps(event, ensure_ascii=False, separators=(',', ':')) + '\n'
    with upload_lock():
        if (os.path.exists(UPLOAD_AUDIT_LOG_PATH)
                and os.path.getsize(UPLOAD_AUDIT_LOG_PATH) >= UPLOAD_AUDIT_LOG_MAX_BYTES):
            oldest_backup = f"{UPLOAD_AUDIT_LOG_PATH}.{UPLOAD_AUDIT_LOG_BACKUP_COUNT}"
            if os.path.exists(oldest_backup):
                os.remove(oldest_backup)
            for backup_index in range(UPLOAD_AUDIT_LOG_BACKUP_COUNT - 1, 0, -1):
                source_path = f"{UPLOAD_AUDIT_LOG_PATH}.{backup_index}"
                if os.path.exists(source_path):
                    os.replace(source_path, f"{UPLOAD_AUDIT_LOG_PATH}.{backup_index + 1}")
            os.replace(UPLOAD_AUDIT_LOG_PATH, f"{UPLOAD_AUDIT_LOG_PATH}.1")

        with open(UPLOAD_AUDIT_LOG_PATH, 'a', encoding='utf-8') as audit_file:
            audit_file.write(log_entry)
            audit_file.flush()
            os.fsync(audit_file.fileno())


def write_upload_manifest(job_dir, manifest):
    manifest_path = os.path.join(job_dir, 'manifest.json')
    temporary_path = manifest_path + '.tmp'
    with open(temporary_path, 'w', encoding='utf-8') as manifest_file:
        json.dump(manifest, manifest_file, ensure_ascii=False)
        manifest_file.flush()
        os.fsync(manifest_file.fileno())
    os.replace(temporary_path, manifest_path)


def remove_upload_job(job_dir):
    shutil.rmtree(job_dir)


def reconcile_upload_job(job_dir):
    manifest_path = os.path.join(job_dir, 'manifest.json')
    with open(manifest_path, encoding='utf-8') as manifest_file:
        manifest = json.load(manifest_file)

    state = manifest.get('state')
    if state in ('staging', 'staged'):
        remove_upload_job(job_dir)
        return False
    if state not in ('db_pending', 'db_committed', 'published'):
        raise ValueError(f"未知的上傳暫存狀態：{state}")

    serial_num = manifest['serial_num']
    db_path = manifest['db_path']
    if not is_within_upload_root(db_path):
        raise ValueError('暫存工作資料庫路徑超出上傳目錄')
    row_exists, stored_file_link = get_case_file_link(db_path, serial_num)
    if not row_exists or stored_file_link != manifest['file_link']:
        remove_upload_job(job_dir)
        return False

    staged_files = manifest['staged_files']
    destination_paths = manifest['destination_paths']
    if len(staged_files) != len(destination_paths):
        raise ValueError('暫存檔案與目的路徑數量不一致')

    for staged_name, relative_destination in zip(staged_files, destination_paths):
        if os.path.basename(staged_name) != staged_name:
            raise ValueError('暫存檔案名稱無效')
        staged_path = os.path.join(job_dir, staged_name)
        destination_path = os.path.abspath(
            os.path.join(UPLOAD_ROOT, relative_destination)
        )
        if not is_within_upload_root(destination_path):
            raise ValueError('暫存工作目的路徑超出上傳目錄')

        if os.path.exists(staged_path):
            if os.path.exists(destination_path):
                raise FileExistsError(destination_path)
            os.makedirs(os.path.dirname(destination_path), exist_ok=True)
            os.rename(staged_path, destination_path)
        elif not os.path.isfile(destination_path):
            raise FileNotFoundError(staged_path)

    manifest['state'] = 'published'
    write_upload_manifest(job_dir, manifest)
    remove_upload_job(job_dir)
    return True


def recover_pending_uploads():
    staging_root = get_upload_staging_root()
    if not os.path.isdir(staging_root):
        return

    with upload_lock():
        with os.scandir(staging_root) as entries:
            for entry in entries:
                if not entry.is_dir(follow_symlinks=False):
                    continue
                job_dir = entry.path
                manifest_path = os.path.join(job_dir, 'manifest.json')
                if not os.path.exists(manifest_path):
                    remove_upload_job(job_dir)
                    continue
                try:
                    reconcile_upload_job(job_dir)
                except (OSError, ValueError, KeyError, TypeError, pyodbc.Error):
                    logging.exception("無法復原上傳暫存工作：%s", job_dir)


def store_upload_with_recovery(year_folder, roc_year, dest_folder,
                               safe_folder_file_base, files, row):
    with upload_lock():
        db_path = ensure_year_db(year_folder, roc_year)
        staging_root = get_upload_staging_root()
        job_dir = os.path.join(staging_root, uuid.uuid4().hex)
        os.mkdir(job_dir)
        manifest = {
            'state': 'staging',
            'db_path': db_path,
            'serial_num': None,
            'file_link': None,
            'staged_files': [],
            'destination_paths': [],
        }

        try:
            write_upload_manifest(job_dir, manifest)
            for index, uploaded_file in enumerate(files, start=1):
                staged_name = f'{index:04d}.pdf'
                staged_path = os.path.join(job_dir, staged_name)
                with open(staged_path, 'xb') as staged_file:
                    uploaded_file.stream.seek(0)
                    shutil.copyfileobj(uploaded_file.stream, staged_file)
                manifest['staged_files'].append(staged_name)

            destination_paths = []
            reserved_paths = set()
            for index in range(len(files)):
                count = 1
                while True:
                    suffix = '' if count == 1 else f" ({count})"
                    file_name = f"{safe_folder_file_base}{suffix}.pdf"
                    destination_path = os.path.join(dest_folder, file_name)
                    if not is_within_upload_root(destination_path):
                        raise ValueError('上傳檔案路徑無效')
                    if (destination_path not in reserved_paths
                            and not os.path.exists(destination_path)):
                        reserved_paths.add(destination_path)
                        destination_paths.append(destination_path)
                        break
                    count += 1

            manifest['destination_paths'] = [
                os.path.relpath(path, UPLOAD_ROOT) for path in destination_paths
            ]
            file_name_only = os.path.basename(destination_paths[0])
            file_rel_path = os.path.relpath(destination_paths[0], os.path.dirname(db_path))
            file_link = f"{file_name_only} #{file_rel_path}#"
            manifest['file_link'] = file_link
            manifest['state'] = 'staged'
            row[15] = file_link
            write_upload_manifest(job_dir, manifest)

            for _ in range(10):
                serial_num = get_next_serial_num(
                    db_path, roc_year, row[1][5:7]
                )
                manifest['serial_num'] = serial_num
                manifest['state'] = 'db_pending'
                row[0] = serial_num
                write_upload_manifest(job_dir, manifest)
                try:
                    insert_case_to_db(db_path, row)
                except pyodbc.Error:
                    row_exists, stored_file_link = get_case_file_link(db_path, serial_num)
                    if row_exists and stored_file_link == file_link:
                        break
                    if row_exists:
                        continue
                    raise
                else:
                    break
            else:
                raise RuntimeError('無法取得未使用的案件流水號')

            manifest['state'] = 'db_committed'
            write_upload_manifest(job_dir, manifest)
            for staged_name, relative_destination in zip(
                    manifest['staged_files'], manifest['destination_paths']):
                staged_path = os.path.join(job_dir, staged_name)
                destination_path = os.path.join(UPLOAD_ROOT, relative_destination)
                os.makedirs(os.path.dirname(destination_path), exist_ok=True)
                os.rename(staged_path, destination_path)
            manifest['state'] = 'published'
            write_upload_manifest(job_dir, manifest)
            remove_upload_job(job_dir)
            return len(files)
        except Exception:
            if manifest['state'] in ('staging', 'staged'):
                remove_upload_job(job_dir)
            elif manifest['state'] in ('db_pending', 'db_committed', 'published'):
                try:
                    if reconcile_upload_job(job_dir):
                        return len(files)
                except (OSError, ValueError, KeyError, TypeError, pyodbc.Error):
                    logging.exception("上傳工作保留於暫存區，等待下次復原：%s", job_dir)
            raise


@app.after_request
def log_upload_audit(response):
    if request.endpoint != 'upload' or request.method != 'POST':
        return response

    details = getattr(g, 'upload_audit', {})
    response_data = response.get_json(silent=True)
    if response.status_code >= 500:
        outcome = 'error'
    elif isinstance(response_data, dict) and response_data.get('success') is True:
        outcome = 'success'
    else:
        outcome = 'rejected'

    event = {
        'timestamp': datetime.datetime.now().astimezone().isoformat(timespec='seconds'),
        'request_id': details.get('request_id'),
        'source_ip': request.remote_addr,
        'action': 'case_upload',
        'outcome': outcome,
        'http_status': response.status_code,
        'case_status': (details.get('case_status') or '')[:64],
        'roc_date': (details.get('roc_date') or '')[:16],
        'file_count': details.get('file_count', 0),
        'serial_num': details.get('serial_num'),
    }
    try:
        write_upload_audit_event(event)
    except OSError:
        logging.exception("無法寫入上傳稽核紀錄")
    return response


@app.route('/')
def index():
    data_dir = os.path.join(os.path.dirname(__file__), 'data')
    with open(os.path.join(data_dir, 'case_types.json'), encoding='utf-8') as f:
        case_types = json.load(f)
    with open(os.path.join(data_dir, 'messages.json'), encoding='utf-8') as f:
        messages = json.load(f)
    with open(os.path.join(data_dir, 'name.json'), encoding='utf-8') as f:
        names = json.load(f)
    return render_template(
        'upload.html',
        case_types=case_types,
        messages=messages,
        names=names
    )

@app.route('/upload', methods=['POST'])
def upload():
    g.upload_audit = {
        'request_id': uuid.uuid4().hex,
        'case_status': None,
        'roc_date': None,
        'file_count': 0,
        'serial_num': None,
    }
    data = request.form
    status = data.get('status', '')
    g.upload_audit['case_status'] = status
    if status not in UPLOAD_STATUSES:
        return jsonify({'success': False, 'message': '案件狀態無效，請重新選擇'})

    date = data.get('date', '')
    g.upload_audit['roc_date'] = date
    if len(date) != 7 or not date.isascii() or not date.isdigit():
        return jsonify({'success': False, 'message': '日期格式錯誤，請重新選擇日期'})
    try:
        datetime.date(
            1911 + int(date[:3]),
            int(date[3:5]),
            int(date[5:7])
        )
    except ValueError:
        return jsonify({'success': False, 'message': '日期無效，請重新選擇日期'})
    if date < '1160101':
        return jsonify({
            'success': False,
            'message': '本新版系統自民國116年1月1日起啟用，僅接受該日起之案件日期，有上傳先前年度案件請聯絡管理人。'
        })

    files = [
        uploaded_file
        for uploaded_file in request.files.getlist('file')
        if uploaded_file.filename
    ]
    g.upload_audit['file_count'] = len(files)
    if not files:
        return jsonify({'success': False, 'message': '請至少選擇一個 PDF 檔案'})
    for uploaded_file in files:
        if os.path.splitext(uploaded_file.filename)[1].lower() != '.pdf':
            return jsonify({'success': False, 'message': '僅允許上傳 PDF 檔案'})
        uploaded_file.stream.seek(0)
        pdf_header = uploaded_file.stream.read(1024)
        uploaded_file.stream.seek(0)
        if b'%PDF-' not in pdf_header:
            return jsonify({'success': False, 'message': '檔案內容不是有效的 PDF'})

    case_types = request.form.getlist('case_type')
    is_protection_order = data.get('protection_order') == 'True'
    is_protection_order_notice = data.get('protection_order_notice') == 'True'
    is_protection_order_recorded = (
        is_protection_order or is_protection_order_notice
    )
    protection_order_type = data.get('protection_order_type', '')
    protection_order_required = is_protection_order or is_protection_order_notice
    expected_protection_order_case_type = PROTECTION_ORDER_CASE_TYPES.get(
        protection_order_type
    )
    if is_protection_order and status not in ('受理', '破獲'):
        return jsonify({'success': False, 'message': '此案件狀態不可勾選聲請保護令'})
    if is_protection_order_notice and status != '職權通報':
        return jsonify({'success': False, 'message': '職權通報聲請保護令狀態無效'})
    if protection_order_required:
        if expected_protection_order_case_type is None:
            return jsonify({'success': False, 'message': '請選擇所聲請保護令種類'})
        if expected_protection_order_case_type not in case_types:
            return jsonify({
                'success': False,
                'message': f'案類必須包含「{expected_protection_order_case_type}」'
            })
    elif protection_order_type:
        return jsonify({'success': False, 'message': '目前案件不適用保護令種類'})

    victim = data['victim']
    suspect = data.get('suspect', '')
    case_type = '、'.join(case_types)
    location = data['location']
    if data.get('fixed_location') == 'True':
        location = '臺北市大安區和平東路一段143號'
    main_officer = data['main_officer']
    co_officer = data.get('co_officer', '')
    relation_person = data.get('relation_person', '')
    is_women_child = data.get('is_women_child', 'False') == 'True'
    is_car = data.get('is_car', 'False') == 'True'
    note = data.get('note', '')

    # 新增：婦幼案件自動判斷
    if status in ['申訴受理', '申訴破獲', '職權通報']:
        is_women_child = True
    if status in ['失車(遺失、發還)']:
        is_car = True

    # 檢查必要欄位回傳HTML：被害(報案)人、嫌疑(相對)人、關係(被協尋)人
    if status == '受理' and not victim:
        return jsonify({'success': False, 'message': '被害(報案)人欄位不得為空'})
    if status == '破獲' and not suspect:
        return jsonify({'success': False, 'message': '嫌疑(相對)人欄位不得為空'})
    if status == '破獲' and not location.strip():
        return jsonify({'success': False, 'message': '破獲案件必須填寫發生/破獲地點'})
    if status == '失蹤報案' and (not victim or not relation_person):
        return jsonify({'success': False, 'message': '失蹤人口必須填寫被害(報案)人及關係(被協尋)人'})
    if status == '失蹤撤尋' and not relation_person:
        return jsonify({'success': False, 'message': '失蹤人口必須填寫關係(被協尋)人'})
    if status == '其他(二聯單)' and not victim:
        return jsonify({'success': False, 'message': '其他(二聯單)必須填寫被害(報案)人'})
    if status in ['YouBike', '寵物', '非道路事故', '失車(遺失、發還)', '其他案類'] and not victim:
        return jsonify({'success': False, 'message': '其他案類必須填寫被害(報案)人'})

    # 定義、處理參數
    roc_year = date[:3]
    month = date[3:5]
    year_folder = f"{roc_year}年度"
    month_folder = f"{month}月份"

    # folder_status(主案類) 與 sub_folder(子案類)
    if status in ['YouBike', '寵物', '非道路事故', '失車(遺失、發還)', '其他案類']:
        folder_status = '其他案類'
        if status == 'YouBike':
            sub_folder = 'YouBike'
        elif status == '寵物':
            sub_folder = '寵物'
        elif status == '非道路事故':
            sub_folder = '非道路事故'
        elif status == '失車(遺失、發還)':
            sub_folder = '失車(遺失、發還)'
        else:
            sub_folder = '其他'
    elif status in ['失蹤報案', '失蹤撤尋']:
        folder_status = '失蹤人口'
        sub_folder = '報案' if status == '失蹤報案' else '失蹤撤尋'
    elif status in ['申訴受理', '申訴破獲', '職權通報']:
        folder_status = '婦幼案類'
        if status == '職權通報':
            sub_folder = (
                '職權通報(有聲請保護令)'
                if is_protection_order_notice
                else '職權通報(無聲請保護令)'
            )
        else:
            sub_folder = status
    elif status in ['受理', '破獲']:
        folder_status = '刑案、社維'
        sub_folder = status
    else:
        folder_status = status
        sub_folder = ''

    # 產生案件與案件資料夾名稱
    if status == '失蹤報案':
        folder_file_base = f"{date} {victim}所報{relation_person}失蹤案"
    elif status == '失蹤撤尋':
        folder_file_base = f"{date} {relation_person}尋獲案"
    elif status == 'YouBike':
        folder_file_base = f"{date} {victim}所報YouBike遺失案"
    elif status == '寵物':
        folder_file_base = f"{date} {victim}所報寵物拾獲、遺失案"
    elif status == '非道路事故':
        folder_file_base = f"{date} {victim}所報非道路事故案"
    elif status == '其他案類':
        folder_file_base = f"{date} {victim}所報其他類案"
    elif status == '受理':
        folder_file_base = f"{date} {victim}所報{case_type}"
    elif status == '破獲':
        relation_word = '所涉' if int(roc_year) >= 116 else '所犯'
        folder_file_base = f"{date} {suspect}{relation_word}{case_type}"
    elif status == '申訴受理':
        folder_file_base = f"{date} {victim}所報{case_type}"
    elif status == '申訴破獲':
        relation_word = '所涉' if int(roc_year) >= 116 else '所犯'
        folder_file_base = f"{date} {suspect}{relation_word}{case_type}"
    elif status == '職權通報':
        # 如果 case_type 最後一個字是「案」，就去掉
        case_type_str = case_type[:-1] if case_type.endswith('案') else case_type
        folder_file_base = f"{date} {victim}受{case_type_str}案"
    elif status == '失車(遺失、發還)':
        folder_file_base = f"{date} {victim}所報{case_type}"

    safe_folder_file_base = sanitize_case_name(folder_file_base)
    if safe_folder_file_base is None:
        return jsonify({
            'success': False,
            'message': '姓名或案類含控制字元或過長，請修改後再試'
        })

    file_folder_name = safe_folder_file_base

    # 統一建立子資料夾
    if sub_folder:
        dest_folder = os.path.join(UPLOAD_ROOT, year_folder, month_folder, folder_status, sub_folder, file_folder_name)
    else:
        dest_folder = os.path.join(UPLOAD_ROOT, year_folder, month_folder, folder_status, file_folder_name)
    if not is_within_upload_root(dest_folder):
        return jsonify({'success': False, 'message': '案件資料夾路徑無效'})

    # 主案類判斷
    if folder_status in ['婦幼案類', '失蹤人口', '其他案類']:
        parent_case_type = folder_status
    else:
        parent_case_type = '刑案、社維'

    # 受理/破獲日期轉西元
    date_str = f"{1911 + int(date[:3])}-{date[3:5]}-{date[5:7]}"

    year_row = [
        None,  # 自動產生
        date_str,
        parent_case_type,
        status,
        case_type,
        is_women_child,
        is_protection_order_recorded,
        is_car,
        victim,
        suspect,
        relation_person,
        main_officer,
        co_officer,
        location,
        datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        None,
        note
    ]

    try:
        uploaded_count = store_upload_with_recovery(
            year_folder,
            roc_year,
            dest_folder,
            safe_folder_file_base,
            files,
            year_row
        )
        g.upload_audit['serial_num'] = year_row[0]
    except SerialNumberExhaustedError as error:
        logging.error("案件上傳序號已達上限：%s", error)
        return jsonify({
            'success': False,
            'message': '本月份所存序號已達999筆上限，請聯絡管理員'
        }), 409
    except Exception:
        logging.exception("案件上傳處理失敗")
        return jsonify({
            'success': False,
            'message': '上傳處理失敗；系統會處理未完成的暫存工作，請聯絡管理員'
        }), 500

    return jsonify({
        'success': True,
        'message': f'共 {uploaded_count} 個 PDF 上傳成功!! 所存序號:{year_row[0]}'
    })

if __name__ == '__main__':
    try:
        recover_pending_uploads()
        app.run(debug=False, host=HOST_IP, port=PORT)
    except Exception as e:
        logging.error(f"發生未預期錯誤: {e}", exc_info=True)