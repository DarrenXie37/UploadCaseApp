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
UPLOAD_ROOT = r"Z:"

# 等待 Z: 掛載完成，並寫入 log
while not os.path.exists(UPLOAD_ROOT):
    logging.warning("外接硬碟 Z: 尚未掛載，5 秒後重試。")
    time.sleep(5)
logging.info("外接硬碟 Z: 已掛載，程式繼續執行。")

# 檢查檔案是否被鎖定
def is_file_locked(filepath):
    """檢查檔案是否已被鎖定（例如被 Excel 開啟中）"""
    if not os.path.exists(filepath):
        return False
    try:
        # 嘗試打開檔案進行讀寫，如果成功，表示檔案沒有被鎖定
        with open(filepath, 'r+b') as file:
            msvcrt.locking(file.fileno(), msvcrt.LK_NBLCK, 1)
            msvcrt.locking(file.fileno(), msvcrt.LK_UNLCK, 1)
        return False
    except OSError:
        # 如果出現 OSError，表示檔案被鎖定
        return True

def set_readonly(filepath, readonly=True):
    if os.path.exists(filepath):
        attr = os.stat(filepath).st_mode
        if readonly:
            os.chmod(filepath, attr & ~stat.S_IWRITE)
        else:
            os.chmod(filepath, attr | stat.S_IWRITE)

@app.route('/')
def index():
    return render_template('upload.html')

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
    is_women_child = data.get('is_women_child', '')  # 若有勾選為 'V，否則為空字串

    # 檢查必要欄位：被害(報案)人、嫌疑(相對)人、關係(被協尋)人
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

    # 定義清冊的檔案路徑
    roc_year = date[:3]
    month = date[3:5]
    year_folder = f"{roc_year}年度"
    month_folder = f"{month}月份"

    # 讓所有「其他案類」都放在同一個資料夾，並依子案類再分資料夾
    if status in ['YouBike', '寵物', '非道路事故', '其他-失車', '其他案類']:
        folder_status = '其他案類'
        # 依據 status 再細分子資料夾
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
    elif status == '失蹤-報案':
        folder_status = '失蹤人口'
        sub_folder = '報案'
    elif status == '失蹤-撤尋':
        folder_status = '失蹤人口'
        sub_folder = '撤尋'
    elif status in ['申訴受理', '申訴破獲', '職權通報']:
        folder_status = '婦幼案類'
        sub_folder = status  # 直接用子案類名稱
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
    if status in ['受理', '破獲']:
        dest_folder = os.path.join(UPLOAD_ROOT, year_folder, month_folder, '刑案、社維', folder_status, file_folder_name)
    else:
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

    # 清冊路徑
    if status in ['受理', '破獲']:
        excel_name = f"{roc_year}{month}{status}清冊.xlsx"
        excel_path = os.path.join(
            UPLOAD_ROOT, year_folder, month_folder, '刑案、社維', status, excel_name
        )
    elif folder_status == '失蹤人口':
        excel_name = f"{roc_year}{month}失蹤人口清冊.xlsx"
        excel_path = os.path.join(UPLOAD_ROOT, year_folder, month_folder, folder_status, excel_name)
    elif folder_status == '其他案類' and sub_folder:
        excel_name = f"{roc_year}{month}{sub_folder}清冊.xlsx"
        excel_path = os.path.join(UPLOAD_ROOT, year_folder, month_folder, folder_status, sub_folder, excel_name)
    elif folder_status == '婦幼案類' and sub_folder in ['申訴受理', '申訴破獲', '職權通報']:
        excel_name = f"{roc_year}{month}{sub_folder}清冊.xlsx"
        excel_path = os.path.join(UPLOAD_ROOT, year_folder, month_folder, folder_status, sub_folder, excel_name)
    else:
        excel_name = f"{roc_year}{month}{status}清冊.xlsx"
        excel_path = os.path.join(UPLOAD_ROOT, year_folder, month_folder, folder_status, excel_name)

    # 檢查月清冊檔案是否被鎖定
    if is_file_locked(excel_path):
        return jsonify({'success': False, 'message': '⚠️ 月清冊檔案目前被開啟中，請先關閉後再重試'})

    # 年度總清冊路徑
    year_excel_path = os.path.join(UPLOAD_ROOT, year_folder, f"{roc_year}年度總清冊.xlsx")

    # 檢查年度總清冊檔案是否被鎖定
    if is_file_locked(year_excel_path):
        return jsonify({'success': False, 'message': '⚠️ 年度總清冊檔案目前被開啟中，請先關閉後再重試'})

    headers = ["受理/破獲日期", "案件狀態", "案類", "婦幼案件", "被害(報案)人", "嫌疑(相對)人", "關係(被協尋)人", "主辦人", "協辦人", "地點", "上傳時間", "檔案名稱"]

    # 處理 Excel 檔案
    if os.path.exists(excel_path):
        wb = load_workbook(excel_path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.append(headers)
        for col in range(1, len(headers) + 1):
            ws.cell(row=1, column=col).font = Font(bold=True)

    row = [
        date, status, case_type, is_women_child, victim, suspect, relation_person,
        main_officer, co_officer, location,
        datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        new_file_name
    ]

    ws.append(row)
    link_path = os.path.relpath(dest_path, os.path.dirname(excel_path))
    ws.cell(row=ws.max_row, column=12).hyperlink = link_path
    ws.cell(row=ws.max_row, column=12).style = "Hyperlink"

    # 保護月清冊
    ws.protection.sheet = True
    ws.protection.password = PROTECT_PASSWORD
    ws.protection.enable()

    # 寫入月清冊
    set_readonly(excel_path, False)
    wb.save(excel_path)
    set_readonly(excel_path, True)

    # 年度總清冊
    year_headers = [
        "案件流水號",  # 新增欄位
        "受理/破獲日期", "案類", "案件狀態", "案類", "婦幼案件", "被害(報案)人", "嫌疑(相對)人",
        "關係(被協尋)人", "主辦人", "協辦人", "地點", "上傳時間", "檔案名稱"
    ]
    year_excel_path = os.path.join(UPLOAD_ROOT, year_folder, f"{roc_year}年度總清冊.xlsx")

    if folder_status in ['婦幼案類', '失蹤人口', '其他案類']:
        parent_case_type = folder_status
    else:
        parent_case_type = '刑案、社維'

    # 讀取或建立年度總清冊
    if os.path.exists(year_excel_path):
        ywb = load_workbook(year_excel_path)
        yws = ywb.active
        # 取得目前最大流水號
        max_sn = 0
        for row in yws.iter_rows(min_row=2, min_col=1, max_col=1, values_only=True):
            cell = row[0]
            if cell and str(cell).isdigit() and str(cell).startswith(roc_year):
                sn = int(str(cell)[3:])  # 取後四碼
                if sn > max_sn:
                    max_sn = sn
        next_sn = max_sn + 1
    else:
        ywb = Workbook()
        yws = ywb.active
        yws.append(year_headers)
        for col in range(1, len(year_headers) + 1):
            yws.cell(row=1, column=col).font = Font(bold=True)
        next_sn = 1

    流水號 = f"{roc_year}{next_sn:04d}"

    year_row = [
        流水號,  # 新增流水號
        date, parent_case_type, status, case_type, is_women_child, victim, suspect, relation_person,
        main_officer, co_officer, location,
        datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        new_file_name
    ]

    yws.append(year_row)
    year_link_path = os.path.relpath(dest_path, os.path.dirname(year_excel_path))
    yws.cell(row=yws.max_row, column=14).hyperlink = year_link_path
    yws.cell(row=yws.max_row, column=14).style = "Hyperlink"

    # 保護年度總清冊
    yws.protection.sheet = True
    yws.protection.password = PROTECT_PASSWORD
    yws.protection.enable()

    # 寫入年度總清冊
    set_readonly(year_excel_path, False)
    ywb.save(year_excel_path)
    set_readonly(year_excel_path, True)

    return jsonify({'success': True, 'message': '上傳成功'})

if __name__ == '__main__':
    try:
        app.run(debug=False, host='127.0.0.1', port=5000)
    except Exception as e:
        logging.error(f"發生未預期錯誤: {e}", exc_info=True)
