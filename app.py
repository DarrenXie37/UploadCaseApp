import os
import msvcrt  # 用來檢查檔案是否被鎖定
import datetime
import time
import logging
from werkzeug.utils import secure_filename
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.worksheet.protection import SheetProtection
from flask import Flask, request, jsonify, render_template
import stat
import pyodbc
import shutil

# 設定密碼
PROTECT_PASSWORD = '3352'

# 設定 log 檔案
log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '卷宗管理.log')
logging.basicConfig(
    filename=log_path,
    level=logging.INFO,
    format='%(asctime)s %(levelname)s: %(message)s'
)

app = Flask(__name__)
UPLOAD_ROOT = r"C:\Users\fsp62\Desktop\test"

# 等待 Z: 掛載完成，並寫入 log
while not os.path.exists(UPLOAD_ROOT):
    logging.warning("外接硬碟 Z: 尚未掛載，5 秒後重試。")
    time.sleep(5)
logging.info("外接硬碟 Z: 已掛載，程式繼續執行。")

@app.route('/')
def index():
    return render_template('upload.html')

def ensure_year_db(year_folder, roc_year):
    """檢查並建立新年度資料庫（僅複製範本，不更名表名）"""
    db_name = f"{roc_year}年案件資料庫.accdb"
    db_path = os.path.join(UPLOAD_ROOT, year_folder, db_name)
    template_db = os.path.join(UPLOAD_ROOT, '範本資料庫.accdb')
    if not os.path.exists(os.path.join(UPLOAD_ROOT, year_folder)):
        os.makedirs(os.path.join(UPLOAD_ROOT, year_folder))
    if not os.path.exists(db_path):
        shutil.copyfile(template_db, db_path)
    return db_path

def insert_case_to_db(db_path, row):
    """寫入資料到指定年度資料庫（固定表名：案件清冊）"""
    ACCESS_CONN_STR = (
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={db_path};"
    )
    conn = pyodbc.connect(ACCESS_CONN_STR)
    cursor = conn.cursor()
    cursor.execute("""
        INSERT INTO [案件清冊] (
            所存序號, [受理/破獲日期], 案類, 案件狀態, 案名, 婦幼案件, [被害(報案)人], [嫌疑(相對)人], [關係(被協尋)人],
            主辦人, 協辦人, 地點, 上傳時間, 檔案名稱
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, row)
    conn.commit()
    conn.close()

def get_next_serial_num(db_path, roc_year):
    """取得新流水號（固定表名：案件清冊）"""
    ACCESS_CONN_STR = (
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={db_path};"
    )
    conn = pyodbc.connect(ACCESS_CONN_STR)
    cursor = conn.cursor()
    cursor.execute("SELECT MAX(所存序號) FROM [案件清冊] WHERE 所存序號 LIKE ?", (f"{roc_year}%",))
    result = cursor.fetchone()
    conn.close()
    if result and result[0]:
        sn_str = str(result[0])
        max_sn = int(sn_str[3:]) if len(sn_str) > 3 else 0
        next_sn = max_sn + 1
    else:
        next_sn = 1
    return f"{roc_year}{next_sn:04d}"

@app.route('/upload', methods=['POST'])
def upload():
    data = request.form
    file = request.files['file']

    date = data['date']
    victim = data['victim']
    suspect = data.get('suspect', '')
    case_type = data['case_type']
    location = data['location']
    main_officer = data['main_officer']
    co_officer = data.get('co_officer', '')
    status = data['status']
    relation_person = data.get('relation_person', '')
    is_women_child = data.get('is_women_child', 'False') == 'True'

    # 新增：婦幼案件自動判斷
    if status in ['申訴受理', '申訴破獲', '職權通報']:
        is_women_child = True

    # 檢查必要欄位回傳HTML：被害(報案)人、嫌疑(相對)人、關係(被協尋)人
    if status == '受理' and not victim:
        return jsonify({'success': False, 'message': '被害(報案)人欄位不得為空'})
    if status == '破獲' and not suspect:
        return jsonify({'success': False, 'message': '嫌疑(相對)人欄位不得為空'})
    if status == '失蹤人口' and (not victim or not relation_person):
        return jsonify({'success': False, 'message': '失蹤人口必須填寫被害(報案)人及關係(被協尋)人'})
    if status == '其他(二聯單)' and not victim:
        return jsonify({'success': False, 'message': '其他(二聯單)必須填寫被害(報案)人'})
    if status in ['YouBike', '寵物', '非道路事故', '其他-失車', '其他案類'] and not victim:
        return jsonify({'success': False, 'message': '其他案類必須填寫被害(報案)人'})

    # 定義、處理參數
    roc_year = date[:3]
    month = date[3:5]
    year_folder = f"{roc_year}年度"
    month_folder = f"{month}月份"

    # folder_status(主案類) 與 sub_folder(子案類)
    if status in ['YouBike', '寵物', '非道路事故', '其他-失車', '其他案類']:
        folder_status = '其他案類'
        if status == 'YouBike':
            sub_folder = 'YouBike'
        elif status == '寵物':
            sub_folder = '寵物'
        elif status == '非道路事故':
            sub_folder = '非道路事故'
        elif status == '其他-失車':
            sub_folder = '其他-失車'
        else:
            sub_folder = '其他'
    elif status in ['失蹤-報案', '失蹤-撤尋']:
        folder_status = '失蹤人口'
        sub_folder = '報案' if status == '失蹤-報案' else '撤尋'
    elif status in ['申訴受理', '申訴破獲', '職權通報']:
        folder_status = '婦幼案類'
        sub_folder = status
    elif status in ['受理', '破獲']:
        folder_status = '刑案、社維'
        sub_folder = status
    else:
        folder_status = status
        sub_folder = ''

    # 產生案件與案件資料夾名稱
    ext = os.path.splitext(file.filename)[1]
    if status == '失蹤-報案':
        folder_file_base = f"{date} {victim}所報{relation_person}失蹤案"
        new_file_name = f"{folder_file_base}{ext}"
    elif status == '失蹤-撤尋':
        folder_file_base = f"{date} {relation_person}尋獲案"
        new_file_name = f"{folder_file_base}{ext}"
    elif status == 'YouBike':
        folder_file_base = f"{date} {victim}所報YouBike遺失案"
        new_file_name = f"{folder_file_base}{ext}"
    elif status == '寵物':
        folder_file_base = f"{date} {victim}所報寵物拾獲、遺失案"
        new_file_name = f"{folder_file_base}{ext}"
    elif status == '非道路事故':
        folder_file_base = f"{date} {victim}所報非道路事故案"
        new_file_name = f"{folder_file_base}{ext}"
    elif status == '其他案類':
        folder_file_base = f"{date} {victim}所報其他類案"
        new_file_name = f"{folder_file_base}{ext}"
    elif status == '受理':
        folder_file_base = f"{date} {victim}所報{case_type}"
        new_file_name = f"{folder_file_base}{ext}"
    elif status == '破獲':
        folder_file_base = f"{date} {suspect}所犯{case_type}"
        new_file_name = f"{folder_file_base}{ext}"
    elif status == '申訴受理':
        folder_file_base = f"{date} {victim}所報{case_type}"
        new_file_name = f"{folder_file_base}{ext}"
    elif status == '申訴破獲':
        folder_file_base = f"{date} {suspect}所犯{case_type}"
        new_file_name = f"{folder_file_base}{ext}"
    elif status == '職權通報':
        # 如果 case_type 最後一個字是「案」，就去掉
        case_type_str = case_type[:-1] if case_type.endswith('案') else case_type
        folder_file_base = f"{date} {victim}受{case_type_str}案"
        new_file_name = f"{folder_file_base}{ext}"
    elif status == '其他-失車':
        folder_file_base = f"{date} {victim}所報{case_type}"
        new_file_name = f"{folder_file_base}{ext}"

    file_folder_name = folder_file_base

    # 統一建立子資料夾
    if sub_folder:
        dest_folder = os.path.join(UPLOAD_ROOT, year_folder, month_folder, folder_status, sub_folder, file_folder_name)
    else:
        dest_folder = os.path.join(UPLOAD_ROOT, year_folder, month_folder, folder_status, file_folder_name)
    os.makedirs(dest_folder, exist_ok=True)

    dest_path = os.path.join(dest_folder, new_file_name)

    count = 1
    while os.path.exists(dest_path):
        new_file_name = f"{folder_file_base} ({count}){ext}"
        dest_path = os.path.join(dest_folder, new_file_name)
        count += 1

    file.save(dest_path)

    # 主案類判斷
    if folder_status in ['婦幼案類', '失蹤人口', '其他案類']:
        parent_case_type = folder_status
    else:
        parent_case_type = '刑案、社維'

    # --- 新增：寫入 Access 資料庫 ---
    # 固定表名
    table_name = "案件清冊"

    # 檢查並建立年度資料庫
    db_path = ensure_year_db(year_folder, roc_year)

    # 取得新流水號
    serial_num = get_next_serial_num(db_path, roc_year)

    # 受理/破獲日期轉西元
    date_str = f"{1911 + int(date[:3])}-{date[3:5]}-{date[5:7]}"

    # 生成檔案超連結字串（Access 可自動辨識為超連結）
    file_name_only = os.path.basename(dest_path)
    file_rel_path = os.path.relpath(dest_path, os.path.dirname(db_path))
    file_link = f"{file_name_only} #{file_rel_path}#"

    year_row = [
        serial_num,  # 自動產生
        date_str,
        parent_case_type,
        status,
        case_type,
        is_women_child,
        victim,
        suspect,
        relation_person,
        main_officer,
        co_officer,
        location,
        datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        file_link
    ]

    insert_case_to_db(db_path, year_row)

    return jsonify({'success': True, 'message': '上傳成功'})

if __name__ == '__main__':
    try:
        app.run(debug=True, host='127.0.0.1', port=5000)
    except Exception as e:
        logging.error(f"發生未預期錯誤: {e}", exc_info=True)
