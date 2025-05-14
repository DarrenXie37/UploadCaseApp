import os
import msvcrt  # 用來檢查檔案是否被鎖定
import datetime
from werkzeug.utils import secure_filename
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from flask import Flask, request, jsonify, render_template

app = Flask(__name__)
UPLOAD_ROOT = r"C:\Users\fsp62\Desktop\test"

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

@app.route('/')
def index():
    return render_template('upload.html')

@app.route('/upload', methods=['POST'])
def upload():
    data = request.form
    file = request.files['file']

    date = data['date']
    victim = data['victim']
    suspect = data['suspect']
    case_type = data['case_type']
    location = data['location']
    main_officer = data['main_officer']
    co_officer = data.get('co_officer', '')
    status = data['status']
    relation_person = data.get('relation_person', '')
    is_women_child = data.get('is_women_child', '')  # 若有勾選為 'V'，否則為空字串

    if status == '受理' and not victim:
        return jsonify({'success': False, 'message': '被害(報案)人欄位不得為空'})
    if status == '破獲' and not suspect:
        return jsonify({'success': False, 'message': '嫌疑(相對)人欄位不得為空'})
    if status == '失蹤人口' and (not victim or not relation_person):
        return jsonify({'success': False, 'message': '失蹤人口必須填寫被害(報案)人及關係(被協尋)人'})
    if status == '其他(二聯單)' and not victim:
        return jsonify({'success': False, 'message': '其他(二聯單)必須填寫被害(報案)人'})

    # 定義清冊的檔案路徑
    roc_year = date[:3]
    month = date[3:5]
    year_folder = f"{roc_year}年度"
    month_folder = f"{month}月份"
    name_part = victim if status == '受理' else suspect
    file_folder_name = f"{date} {name_part} {case_type}"

    # 讓所有「其他案類」都放在同一個資料夾
    if status in ['YouBike', '寵物', '非道路事故', '其他案類']:
        folder_status = '其他案類'
    elif status.startswith('失蹤'):
        folder_status = '失蹤人口'
    else:
        folder_status = status

    dest_folder = os.path.join(UPLOAD_ROOT, year_folder, month_folder, folder_status, file_folder_name)
    os.makedirs(dest_folder, exist_ok=True)

    excel_name = f"{roc_year}{month}{status}清冊.xlsx"
    excel_path = os.path.join(UPLOAD_ROOT, year_folder, month_folder, status, excel_name)

    # 檢查清冊檔案是否被鎖定
    if is_file_locked(excel_path):
        return jsonify({'success': False, 'message': '⚠️ 清冊檔案目前被開啟中，請先關閉後再重試'})

    # 儲存檔案並更新清冊
    filename = secure_filename(file.filename)
    ext = os.path.splitext(filename)[1]

    if status == '失蹤-報案':
        # 失蹤人口：「日期 被害(報案)人所報關係(被協尋)人失蹤案」
        new_file_name = f"{date} {victim}所報{relation_person}失蹤案{ext}"
    elif status == '失蹤-撤尋':
        # 撤尋：「日期 關係(被協尋)尋獲案」
        new_file_name = f"{date} {relation_person}尋獲案{ext}"
    elif status == 'YouBike':
        # Youbike遺失：「日期 被害(報案)人所報YouBike遺失案」
        new_file_name = f"{date} {victim}所報YouBike遺失案{ext}"
    elif status == '寵物':
        # 寵物：「日期 被害(報案)人所報寵物拾獲/遺失案」
        new_file_name = f"{date} {victim}所報寵物拾獲/遺失案{ext}"
    elif status == '非道路事故':
        # 非道路事故：「日期 被害(報案)人所報非道路事故案」
        new_file_name = f"{date} {victim}非道路事故案{ext}"
    elif status == '其他案類':
        # 失蹤人口命名：「日期 被害(報案)人所報其他類案」
        new_file_name = f"{date} {victim}所報其他類案{ext}"
    else:
        # 其他案件維持原本命名
        name_part = victim if status == '受理' else suspect
        new_file_name = f"{date} {name_part} {case_type}{ext}"

    dest_path = os.path.join(dest_folder, new_file_name)

    count = 1
    while os.path.exists(dest_path):
        if status == '失蹤人口':
            new_file_name = f"{date} {victim}所報{relation_person}失蹤案({count}){ext}"
        else:
            new_file_name = f"{date} {name_part} {case_type} ({count}){ext}"
        dest_path = os.path.join(dest_folder, new_file_name)
        count += 1

        new_file_name = f"{date} {name_part} {case_type}{ext}"
        dest_path = os.path.join(dest_folder, new_file_name)

        count = 1
        while os.path.exists(dest_path):
            new_file_name = f"{date} {name_part} {case_type} ({count}){ext}"
            dest_path = os.path.join(dest_folder, new_file_name)
            count += 1

    file.save(dest_path)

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

    wb.save(excel_path)

    return jsonify({'success': True, 'message': '上傳成功'})

if __name__ == '__main__':
    app.run(debug=True, host='127.0.0.1')