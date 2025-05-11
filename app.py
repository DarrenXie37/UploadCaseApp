import os
import msvcrt  # 用來檢查檔案是否被鎖定
import datetime
from werkzeug.utils import secure_filename
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from flask import Flask, request, jsonify, render_template

app = Flask(__name__)
UPLOAD_ROOT = r"Z:"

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

    if status == '受理' and not victim:
        return jsonify({'success': False, 'message': '被害(報案)人欄位不得為空'})
    if status == '破獲' and not suspect:
        return jsonify({'success': False, 'message': '嫌疑(相對)人欄位不得為空'})

    # 定義清冊的檔案路徑
    roc_year = date[:3]
    month = date[3:5]
    year_folder = f"{roc_year}年度"
    month_folder = f"{month}月份"
    name_part = victim if status == '受理' else suspect
    file_folder_name = f"{date} {name_part} {case_type}"
    dest_folder = os.path.join(UPLOAD_ROOT, year_folder, month_folder, status, file_folder_name)
    os.makedirs(dest_folder, exist_ok=True)

    excel_name = f"{roc_year}{month}{status}清冊.xlsx"
    excel_path = os.path.join(UPLOAD_ROOT, year_folder, month_folder, status, excel_name)

    # 檢查清冊檔案是否被鎖定
    if is_file_locked(excel_path):
        return jsonify({'success': False, 'message': '⚠️ 清冊檔案目前被開啟中，請先關閉後再重試'})

    # 儲存檔案並更新清冊
    filename = secure_filename(file.filename)
    ext = os.path.splitext(filename)[1]
    new_file_name = f"{date} {name_part} {case_type}{ext}"
    dest_path = os.path.join(dest_folder, new_file_name)

    count = 1
    while os.path.exists(dest_path):
        new_file_name = f"{date} {name_part} {case_type} ({count}){ext}"
        dest_path = os.path.join(dest_folder, new_file_name)
        count += 1

    file.save(dest_path)

    headers = ["受理/破獲日期", "案件狀態", "案類", "被害(報案)人", "嫌疑(相對)人", "主辦人", "協辦人", "地點", "上傳時間", "檔案名稱"]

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
        date, status, case_type, victim, suspect,
        main_officer, co_officer, location,
        datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        new_file_name
    ]
    ws.append(row)
    link_path = os.path.relpath(dest_path, os.path.dirname(excel_path))
    ws.cell(row=ws.max_row, column=10).hyperlink = link_path
    ws.cell(row=ws.max_row, column=10).style = "Hyperlink"

    wb.save(excel_path)

    return jsonify({'success': True, 'message': '上傳成功'})

if __name__ == '__main__':
    app.run(debug=True, host='10.33.6.93')