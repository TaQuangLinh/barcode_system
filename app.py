import os
import re
import requests
import pandas as pd
from io import BytesIO
from tempfile import NamedTemporaryFile
from functools import wraps
from flask import Flask, render_template, request, jsonify, session, redirect, url_for, send_file
from openpyxl import Workbook
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.styles import Alignment, Font, PatternFill
from dotenv import load_dotenv

from database import db

# Tải biến môi trường
load_dotenv()

app = Flask(__name__)
app.secret_key = os.getenv("SECRET_KEY", "chia_khoa_du_phong_123")


# ==========================================
# CÁC TRẠM KIỂM SOÁT (DECORATORS)
# ==========================================
def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'username' not in session: return redirect(url_for('login_ui'))
        return f(*args, **kwargs)

    return decorated_function


def manager_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'username' not in session: return redirect(url_for('login_ui'))
        if session.get('role') not in ['manager', 'admin']:
            return redirect(url_for('scanner_ui'))
        return f(*args, **kwargs)

    return decorated_function


def admin_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'username' not in session: return redirect(url_for('login_ui'))
        if session.get('role') != 'admin':
            return jsonify({"status": "error", "message": "Quyền lực của bạn không đủ!"})
        return f(*args, **kwargs)

    return decorated_function


# ==========================================
# GIAO DIỆN (UI ROUTES)
# ==========================================
@app.route('/login', methods=['GET', 'POST'])
def login_ui():
    error = None
    if request.method == 'POST':
        username = request.form.get('username').strip()
        password = request.form.get('password').strip()
        success, user = db.verify_login(username, password)
        if success:
            session['username'] = user['username']
            session['role'] = user['role']
            session.permanent = False
            if user['role'] in ['manager', 'admin']:
                return redirect(url_for('manager_ui'))
            else:
                return redirect(url_for('scanner_ui'))
        else:
            error = "Sai tên đăng nhập hoặc mật khẩu!"
    return render_template('login.html', error=error)


@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login_ui'))


@app.route('/')
@login_required
def scanner_ui():
    # Truyền thêm biến role để web biết có nên hiện nút Trang Quản Lý không
    role = session.get('role', 'staff')
    return render_template('scanner.html', username=session['username'], role=role)

@app.route('/manager')
@manager_required
def manager_ui():
    return render_template('manager.html', username=session['username'], role=session['role'])


# ==========================================
# HÀM BỔ TRỢ: XỬ LÝ MÃ VẠCH TỪ MÁY QUÉT
# ==========================================
def clean_barcode(raw_tracking):
    tracking = str(raw_tracking).strip()

    if len(tracking) > 2:
        first_char = tracking[0].upper()
        last_char = tracking[-1].upper()

        # BẢNG ĐIỀU KHIỂN: Danh sách các ký tự vỏ bọc
        # NẾU SAU NÀY CÓ THÊM CHUẨN MỚI (như B, C, E, *), BẠN CHỈ CẦN GÕ THÊM VÀO DÒNG DƯỚI ĐÂY:
        garbage_chars = ['A', 'B', 'C', 'D', '*']

        # Nếu ký tự đầu giống hệt ký tự cuối VÀ nó nằm trong danh sách rác ở trên
        if first_char == last_char and first_char in garbage_chars:
            return tracking[1:-1]  # Cắt phăng 1 ký tự đầu và 1 ký tự cuối

    return tracking  # Nếu không phải vỏ bọc thì trả về nguyên bản

# ==========================================
# API QUÉT MÃ (SCANNER)
# ==========================================

@app.route('/api/check_barcode', methods=['POST'])
@login_required
def check_barcode():
    if not db.get_active_shift():
        return jsonify({"status": "no_shift", "message": "Quản lý chưa mở ca làm việc. Không thể quét hàng!"})

    data = request.get_json()

    # GỌI MÁY GỌT VỎ Ở ĐÂY (Thay thế cho đoạn code dài dòng cũ)
    tracking = clean_barcode(data.get('tracking', ''))

    # 1. KIỂM TRA TRÙNG LẶP TRACKING
    count = db.count_packages(tracking)
    if count > 1:
        return jsonify({
            "status": "multiple_found",
            "message": f"CẢNH BÁO LỚN: Mã {tracking} có {count} người mua chung!\n\nNhân viên KHÔNG ĐƯỢC XỬ LÝ món này. Hãy để riêng kiện hàng sang một bên để Admin phân loại thủ công!"
        })


    # 4. TÌM KIẾM TRONG DATABASE (Phần còn lại giữ nguyên như cũ của bạn)
    hang_hoa = db.get_package(tracking)

    if hang_hoa:
        link = str(hang_hoa.get('LINK/URL', ''))
        img_url = ""
        match = re.search(r'm\d{10,12}', link)
        if match:
            item_id = match.group(0)
            img_url = f"https://static.mercdn.net/item/detail/orig/photos/{item_id}_1.jpg"

        trang_thai = hang_hoa.get('Trang_thai', 'Chưa quét')
        if trang_thai == "Chưa quét":
            return jsonify({
                "status": "success",
                "customer_name": hang_hoa.get('TÊN KH', 'Khách lạ'),
                "image_url": img_url,
                "product_link": link
            })
        else:
            scan_log = db.scanned_logs.find_one({"TRACKING": tracking}, sort=[("Thoi_gian", -1)])
            scan_time_str = "Không rõ"
            if scan_log and "Thoi_gian" in scan_log:
                scan_time_str = scan_log["Thoi_gian"].strftime("%d/%m/%Y")

            return jsonify({
                "status": "duplicate",
                "scanned_by": hang_hoa.get('Nguoi_quet', 'Ai đó'),
                "customer_name": hang_hoa.get('TÊN KH', 'Khách lạ'),
                "product_link": link,
                "scanned_at": scan_time_str
            })

    return jsonify({"status": "not_found"})


@app.route('/api/confirm_barcode', methods=['POST'])
@login_required
def confirm_barcode():
    if not db.get_active_shift():
        return jsonify({"status": "error", "message": "Ca làm việc đã bị đóng. Không thể xác nhận!"})

    data = request.get_json()

    # GỌI MÁY GỌT VỎ Ở ĐÂY
    tracking = clean_barcode(data.get('tracking', ''))

    user = session['username']
    db.update_package_status(tracking, user)
    return jsonify({"status": "updated"})

# ==========================================
# API QUẢN LÝ CA VÀ EXCEL
# ==========================================
@app.route('/api/upload_excel', methods=['POST'])
@manager_required
def upload_excel():
    if 'file' not in request.files: return jsonify({"status": "error", "message": "Không tìm thấy file!"})
    file = request.files['file']
    filename = file.filename
    if filename == '': return jsonify({"status": "error", "message": "Chưa chọn file nào!"})

    try:
        # Lệnh sheet_name=None giúp Pandas đọc TẤT CẢ các sheet có trong file
        dfs = pd.read_excel(file, sheet_name=None, dtype=str)
        all_records = []

        # Kiểm tra xem tên file có chứa chữ LQT_YAHOO không (không phân biệt hoa thường)
        is_yahoo = "LQT_YAHOO" in filename.upper()

        for sheet_name, df in dfs.items():
            df.columns = df.columns.str.strip()
            df = df.fillna("")
            records = df.to_dict('records')

            # XÁC ĐỊNH TÊN BẢNG THEO YÊU CẦU:
            # Nếu là file LQT_YAHOO -> Lấy tên Sheet (ACC1, ACC2...). Nếu không -> Lấy tên File.
            ten_bang = sheet_name if is_yahoo else filename

            # Gắn lén "Tên bảng" vào từng dòng dữ liệu trước khi gửi cho Database
            for r in records:
                r['Ten_bang'] = ten_bang

            all_records.extend(records)

        added_count = db.import_packages(all_records)
        return jsonify(
            {"status": "success", "message": f"Đã thêm thành công {added_count} mã hàng từ {len(dfs)} sheet!"})

    except Exception as e:
        return jsonify({"status": "error", "message": f"Lỗi đọc file: {str(e)}"})

@app.route('/api/shift/status', methods=['GET'])
@login_required
def shift_status():
    active = db.get_active_shift()
    return jsonify({"active": bool(active)})


@app.route('/api/shift/start', methods=['POST'])
@manager_required
def start_shift():
    success, msg = db.start_shift()
    return jsonify({"status": "success" if success else "error", "message": msg})


@app.route('/api/shift/end', methods=['POST'])
@manager_required
def end_shift():
    success, msg, report, shift_id = db.end_shift()
    if success:
        return jsonify({"status": "success", "message": msg, "report": report, "shift_id": shift_id})
    return jsonify({"status": "error", "message": msg})


@app.route('/api/download_report/<shift_id>')
@manager_required
def download_report(shift_id):
    report = db.generate_shift_report(shift_id)
    wb = Workbook()
    temp_files = []

    # 1. Tải ảnh vào RAM
    for item in report['details']:
        item['temp_img_path'] = None
        link = str(item.get('LINK', ''))
        match = re.search(r'm\d{10,12}', link)
        if match:
            item_id = match.group(0)
            img_url = f"https://static.mercdn.net/item/detail/orig/photos/{item_id}_1.jpg"
            try:
                res = requests.get(img_url, timeout=3)
                if res.status_code == 200:
                    tmp = NamedTemporaryFile(delete=False, suffix=".jpg")
                    tmp.write(res.content)
                    tmp.close()
                    temp_files.append(tmp.name)
                    item['temp_img_path'] = tmp.name
            except Exception as e:
                print(f"Không lấy được ảnh mã {item_id}: {e}")

    # ==========================================
    # 2. SHEET 1: TỔNG HỢP CHI TIẾT
    # ==========================================
    ws1 = wb.active
    ws1.title = "Chi_Tiet_Tong_Hop"
    # Sắp xếp lại: Tracking -> Tên Bảng -> Đơn Giá
    headers1 = ["Nhân Viên", "Khách Hàng", "Mã Tracking", "Tên Bảng", "Đơn Giá", "Link Sản Phẩm", "Ảnh Sản Phẩm"]
    ws1.append(headers1)

    for col in range(1, 8):
        ws1.cell(row=1, column=col).font = Font(bold=True)
        ws1.cell(row=1, column=col).alignment = Alignment(horizontal='center')

    # Căn chỉnh lại độ rộng cột
    ws1.column_dimensions['A'].width = 15
    ws1.column_dimensions['B'].width = 20
    ws1.column_dimensions['C'].width = 18
    ws1.column_dimensions['D'].width = 20  # Cột Tên Bảng
    ws1.column_dimensions['E'].width = 15  # Cột Đơn Giá
    ws1.column_dimensions['F'].width = 40  # Cột Link
    ws1.column_dimensions['G'].width = 18  # Cột Ảnh

    row_num1 = 2
    for item in report['details']:
        ten_bang = item.get('Ten_bang', 'Không rõ')

        ws1.cell(row=row_num1, column=1, value=item['Nguoi_quet']).alignment = Alignment(vertical='center')
        ws1.cell(row=row_num1, column=2, value=item['TEN_KH']).alignment = Alignment(vertical='center')
        ws1.cell(row=row_num1, column=3, value=item['TRACKING']).alignment = Alignment(vertical='center')
        ws1.cell(row=row_num1, column=4, value=ten_bang).alignment = Alignment(vertical='center')  # Đổ Tên bảng (Cột D)
        ws1.cell(row=row_num1, column=5, value=item['GIA_TIEN']).alignment = Alignment(
            vertical='center')  # Đổ Đơn Giá (Cột E)
        ws1.cell(row=row_num1, column=6, value=item['LINK']).alignment = Alignment(vertical='center')
        ws1.row_dimensions[row_num1].height = 80

        if item['temp_img_path']:
            img1 = OpenpyxlImage(item['temp_img_path'])
            img1.width = 100
            img1.height = 100
            ws1.add_image(img1, f"G{row_num1}")
        row_num1 += 1

    ws1.cell(row=row_num1, column=2, value="TỔNG CỘNG:").font = Font(bold=True)
    ws1.cell(row=row_num1, column=3, value=f"{report['total_items']} kiện").font = Font(bold=True)
    ws1.cell(row=row_num1, column=5, value=f"¥{report['total_money']:,}".replace(',', '.')).font = Font(
        bold=True)  # Tổng tiền chuyển sang cột 5

    # ==========================================
    # 3. SHEET 2: GOM NHÓM THEO KHÁCH
    # ==========================================
    ws2 = wb.create_sheet(title="Gom_Theo_Khach")
    # Sắp xếp lại: Tracking -> Tên Bảng -> Đơn Giá
    headers2 = ["Tên Khách Hàng", "Mã Tracking", "Tên Bảng", "Đơn Giá", "Nhân Viên Quét", "Link Sản Phẩm",
                "Ảnh Sản Phẩm"]
    ws2.append(headers2)

    for col in range(1, 8):
        ws2.cell(row=1, column=col).font = Font(bold=True)
        ws2.cell(row=1, column=col).alignment = Alignment(horizontal='center')

    # Căn chỉnh lại độ rộng cột
    ws2.column_dimensions['A'].width = 30
    ws2.column_dimensions['B'].width = 18
    ws2.column_dimensions['C'].width = 20  # Cột Tên Bảng
    ws2.column_dimensions['D'].width = 15  # Cột Đơn Giá
    ws2.column_dimensions['E'].width = 15  # Cột NV Quét
    ws2.column_dimensions['F'].width = 30  # Cột Link
    ws2.column_dimensions['G'].width = 18  # Cột Ảnh

    # Nhóm dữ liệu
    grouped_data = {}
    for item in report['details']:
        kh = item.get('TEN_KH', 'Khách lạ')
        if kh not in grouped_data:
            grouped_data[kh] = {'items': [], 'total_money': 0, 'count': 0}
        grouped_data[kh]['items'].append(item)
        grouped_data[kh]['total_money'] += item.get('RAW_GIA', 0)
        grouped_data[kh]['count'] += 1

    row_num2 = 2
    fill_bg = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    for kh, data in grouped_data.items():
        header_text = f"KHÁCH: {kh} (Tổng: {data['count']} kiện | ¥{data['total_money']:,})".replace(',', '.')
        ws2.cell(row=row_num2, column=1, value=header_text).font = Font(bold=True, color="FF0000")
        for col in range(1, 8): ws2.cell(row=row_num2, column=col).fill = fill_bg
        row_num2 += 1

        for item in data['items']:
            ten_bang = item.get('Ten_bang', 'Không rõ')

            ws2.cell(row=row_num2, column=1, value="").alignment = Alignment(vertical='center')
            ws2.cell(row=row_num2, column=2, value=item['TRACKING']).alignment = Alignment(vertical='center')
            ws2.cell(row=row_num2, column=3, value=ten_bang).alignment = Alignment(
                vertical='center')  # Đổ Tên Bảng (Cột C)
            ws2.cell(row=row_num2, column=4, value=item['GIA_TIEN']).alignment = Alignment(
                vertical='center')  # Đổ Đơn Giá (Cột D)
            ws2.cell(row=row_num2, column=5, value=item['Nguoi_quet']).alignment = Alignment(vertical='center')
            ws2.cell(row=row_num2, column=6, value=item['LINK']).alignment = Alignment(vertical='center')
            ws2.row_dimensions[row_num2].height = 80

            if item['temp_img_path']:
                img2 = OpenpyxlImage(item['temp_img_path'])
                img2.width = 100
                img2.height = 100
                ws2.add_image(img2, f"G{row_num2}")
            row_num2 += 1

    # ==========================================
    # SHEET 3: BẢNG NĂNG SUẤT NHÂN VIÊN
    # ==========================================
    ws3 = wb.create_sheet(title="Nang_Suat_Nhan_Vien")
    headers3 = ["Nhân Viên Quét", "Số Kiện Đã Quét"]
    ws3.append(headers3)

    for col in range(1, 3):
        ws3.cell(row=1, column=col).font = Font(bold=True)
        ws3.cell(row=1, column=col).alignment = Alignment(horizontal='center')

    ws3.column_dimensions['A'].width = 25
    ws3.column_dimensions['B'].width = 20

    productivity = {}
    for item in report['details']:
        nv = item.get('Nguoi_quet', 'Không rõ')
        productivity[nv] = productivity.get(nv, 0) + 1

    row_num3 = 2
    for nv, count in productivity.items():
        ws3.cell(row=row_num3, column=1, value=nv).alignment = Alignment(vertical='center')
        ws3.cell(row=row_num3, column=2, value=count).alignment = Alignment(vertical='center')
        row_num3 += 1

    ws3.cell(row=row_num3, column=1, value="TỔNG CỘNG TẤT CẢ:").font = Font(bold=True, color="FF0000")
    ws3.cell(row=row_num3, column=2, value=f"{report['total_items']} kiện").font = Font(bold=True, color="FF0000")

    # ==========================================
    # XUẤT FILE VÀ DỌN RÁC
    # ==========================================
    output = BytesIO()
    wb.save(output)
    output.seek(0)

    for tmp_file in temp_files:
        try:
            os.remove(tmp_file)
        except:
            pass

    return send_file(output, download_name=f"Bao_Cao_Ca_{shift_id}.xlsx", as_attachment=True)
# ==========================================
# API QUẢN LÝ NHÂN SỰ & BẢO MẬT
# ==========================================
@app.route('/api/users', methods=['GET'])
@manager_required
def get_users():
    return jsonify(db.get_all_users())


@app.route('/api/users/add', methods=['POST'])
@manager_required
def add_user():
    data = request.get_json()
    if session.get('role') == 'manager' and data['role'] == 'admin':
        return jsonify({"status": "error", "message": "Quản lý không có quyền tạo tài khoản Admin!"})
    success, msg = db.create_user(data['username'], data['password'], data['role'])
    return jsonify({"status": "success" if success else "error", "message": msg})


@app.route('/api/users/update_role', methods=['POST'])
@manager_required
def update_role():
    data = request.get_json()
    if data['username'] == 'admin':
        return jsonify({"status": "error", "message": "Không thể đổi quyền của admin gốc!"})
    if session.get('role') == 'manager' and data['role'] == 'admin':
        return jsonify({"status": "error", "message": "Bạn không có quyền thăng cấp lên Admin!"})
    db.update_user_role(data['username'], data['role'])
    return jsonify({"status": "success", "message": "Đã cập nhật quyền!"})


@app.route('/api/users/delete', methods=['POST'])
@manager_required
def delete_user_api():
    data = request.get_json()
    success, msg = db.delete_user(data['username'])
    return jsonify({"status": "success" if success else "error", "message": msg})


@app.route('/api/users/change_password', methods=['POST'])
@login_required
def change_password_api():
    data = request.get_json()
    username = session['username']
    old_pass = data.get('old_password')
    new_pass = data.get('new_password')
    success, msg = db.change_password(username, old_pass, new_pass)
    return jsonify({"status": "success" if success else "error", "message": msg})


# ==========================================
# API DỮ LIỆU GỐC (CHỈ ADMIN)
# ==========================================

@app.route('/api/packages/download_raw', methods=['GET'])
@manager_required  # Cho phép cả Manager và Admin được tải
def download_raw_data():
    data = db.get_all_packages_raw()
    if not data:
        return "Kho dữ liệu đang trống, không có gì để tải!", 404

    # Biến dữ liệu thành file Excel
    df = pd.DataFrame(data)
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Du_Lieu_Kho_Goc')

    output.seek(0)
    return send_file(output, download_name="Du_Lieu_Kho_Tong.xlsx", as_attachment=True)

@app.route('/api/packages/raw', methods=['GET'])
@admin_required
def get_raw_packages():
    return jsonify(db.get_all_packages_raw())


@app.route('/api/packages/update', methods=['POST'])
@admin_required
def update_raw_package():
    data = request.get_json()
    tracking = data.get('tracking')
    updated_fields = data.get('updated_data')
    db.update_package_raw(tracking, updated_fields)
    return jsonify({"status": "success", "message": "Cập nhật dữ liệu gốc thành công!"})


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)