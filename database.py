
from pymongo import MongoClient
from config import MONGO_URI, DB_NAME
from datetime import datetime
from bson.objectid import ObjectId
import re
from werkzeug.security import generate_password_hash, check_password_hash


class Database:
    def __init__(self):
        self.client = MongoClient(MONGO_URI)
        self.db = self.client[DB_NAME]

        self.packages = self.db['Packages']
        self.shifts = self.db['Shifts']
        self.scanned_logs = self.db['Scanned_Logs']
        self.users = self.db['Users']  # THÊM BẢNG USERS

        # Tự động tạo tài khoản gốc nếu DB chưa có ai
        if self.users.count_documents({}) == 0:
            self.create_user("admin", "123456", "admin")
        else:
            # Tự động thăng cấp tài khoản 'admin' cũ của bạn lên chức 'admin' (trước đây là manager)
            self.users.update_one({"username": "admin"}, {"$set": {"role": "admin"}})

    # --- CÁC HÀM QUẢN LÝ TÀI KHOẢN ---
    def create_user(self, username, password, role="staff"):
        if self.users.find_one({"username": username}):
            return False, "Tên đăng nhập đã tồn tại!"

        hashed_pw = generate_password_hash(password)
        self.users.insert_one({
            "username": username,
            "password": hashed_pw,
            "role": role  # 'staff' hoặc 'manager'
        })
        return True, "Tạo tài khoản thành công!"

    def verify_login(self, username, password):
        user = self.users.find_one({"username": username})
        if not user:
            return False, None

        # Kiểm tra mật khẩu mã hóa
        if check_password_hash(user['password'], password):
            return True, user
        return False, None

    def update_user_role(self, username, new_role):
        self.users.update_one({"username": username}, {"$set": {"role": new_role}})

    def get_all_users(self):
        # Lấy danh sách tài khoản nhưng KHÔNG lấy mật khẩu (bảo mật)
        users = list(self.users.find({}, {"password": 0}))
        # Ép kiểu ID để đưa lên web không bị lỗi
        for u in users:
            u['_id'] = str(u['_id'])
        return users

    def delete_user(self, username):
        if username == 'admin':
            return False, "Không thể xóa tài khoản Quản lý gốc (admin)!"
        self.users.delete_one({"username": username})
        return True, "Đã xóa tài khoản thành công!"

    def change_password(self, username, old_password, new_password):
        user = self.users.find_one({"username": username})
        if not user:
            return False, "Không tìm thấy tài khoản!"

        # Kiểm tra mật khẩu cũ có đúng không
        if not check_password_hash(user['password'], old_password):
            return False, "Mật khẩu hiện tại không chính xác!"

        # Mã hóa mật khẩu mới và lưu vào DB
        hashed_pw = generate_password_hash(new_password)
        self.users.update_one({"username": username}, {"$set": {"password": hashed_pw}})
        return True, "Đổi mật khẩu thành công!"

    def get_package(self, tracking_code):
        return self.packages.find_one({"TRACKING": tracking_code})

    def get_active_shift(self):
        return self.shifts.find_one({"status": "active"})

    def start_shift(self):
        if self.get_active_shift():
            return False, "Đang có một ca làm việc chưa kết thúc!"

        shift_doc = {
            "start_time": datetime.now(),
            "end_time": None,
            "status": "active"
        }
        self.shifts.insert_one(shift_doc)
        return True, "Đã bắt đầu ca làm việc mới!"

    def end_shift(self):
        active_shift = self.get_active_shift()
        if not active_shift:
            return False, "Không có ca làm việc nào đang diễn ra!", None, None  # Thêm 1 chữ None

        shift_id = active_shift["_id"]
        self.shifts.update_one({"_id": shift_id}, {"$set": {"end_time": datetime.now(), "status": "closed"}})

        shift_id_str = str(shift_id)
        report = self.generate_shift_report(shift_id_str)
        # Trả về thêm cái shift_id_str để chèn vào link tải Excel
        return True, "Đã chốt ca thành công!", report, shift_id_str

    def generate_shift_report(self, shift_id_str):
        logs = list(self.scanned_logs.find({"shift_id": shift_id_str}))

        details = []
        total_items = 0
        total_money = 0

        print("\n--- BẮT ĐẦU TẠO BÁO CÁO CA LÀM VIỆC ---")
        for log in logs:
            pkg = self.packages.find_one({"TRACKING": log["TRACKING"]})
            if pkg:
                price_str = str(pkg.get("ĐƠN GIÁ", "0")).strip()
                if price_str.endswith('.0'): price_str = price_str[:-2]
                numbers = re.sub(r'[^\d]', '', price_str)
                price_val = int(numbers) if numbers else 0

                total_money += price_val
                total_items += 1

                # Bắt trực tiếp Link từ Database
                link_lay_duoc = str(pkg.get("LINK/URL", ""))
                print(f" Đang xử lý mã {pkg.get('TRACKING')}: Link tìm thấy -> {link_lay_duoc}")

                details.append({
                    "Nguoi_quet": log.get("Nguoi_quet", "Không rõ"),
                    "TRACKING": pkg.get("TRACKING", "Lỗi mã"),
                    "TEN_KH": pkg.get("TÊN KH", "Khách lạ"),
                    "LINK": link_lay_duoc,
                    "GIA_TIEN": pkg.get("ĐƠN GIÁ", "0"),
                    "RAW_GIA": price_val,
                    "Ten_bang": pkg.get("Ten_bang", "Không rõ"),
                })
        print("--- KẾT THÚC BÁO CÁO ---\n")

        return {
            "total_items": total_items,
            "total_money": total_money,
            "details": details
        }

    def update_package_status(self, tracking_code, user):
        self.packages.update_one(
            {"TRACKING": tracking_code},
            {"$set": {"Trang_thai": "Đã về", "Nguoi_quet": user}}
        )

        active_shift = self.get_active_shift()
        shift_id_str = str(active_shift["_id"]) if active_shift else "ngoai_ca"

        self.scanned_logs.insert_one({
            "TRACKING": tracking_code,
            "Nguoi_quet": user,
            "Thoi_gian": datetime.now(),
            "shift_id": shift_id_str
        })

    def import_packages(self, records):
        from datetime import datetime  # Nhớ đảm bảo có thư viện datetime ở đầu file
        success_count = 0

        for row in records:
            # 1. Lấy dữ liệu và loại bỏ khoảng trắng thừa
            tracking = str(row.get('TRACKING', '')).strip()
            ten_kh = str(row.get('TÊN KH', '')).strip()
            # Hỗ trợ cả 2 trường hợp viết tên cột Link (có hoặc không có dấu cách)
            link = str(row.get('LINK /URL', row.get('LINK/URL', ''))).strip()
            gia = str(row.get('ĐƠN GIÁ', '')).strip()
            hang_ve = str(row.get('hang_ve', '')).strip().lower()
            ten_bang = str(row.get('Ten_bang', '')).strip()

            # 2. KIỂM TRA ĐIỀU KIỆN 1: Bắt buộc có đủ 4 trường quan trọng
            if not tracking or not ten_kh or not link or not gia:
                continue  # Thiếu thì bỏ qua luôn

            # 3. KIỂM TRA ĐIỀU KIỆN 2: Đơn giá phải là số (Lọc bỏ các chữ "gộp...", "thanh toán...")
            # Loại bỏ các dấu phẩy, chấm, chữ 'đ', ký hiệu tiền tệ để xem lõi có phải là số không
            gia_clean = gia.replace('.', '').replace(',', '').replace('₫', '').replace('đ', '').replace(' ', '')
            if not gia_clean.isdigit():
                continue  # Nếu chứa chữ cái, lập tức bỏ qua dòng này

            # 4. XỬ LÝ CỘT HÀNG VỀ ('y' hoặc 'n')
            if hang_ve == 'y':
                trang_thai = "Đã về"
                nguoi_quet = "hệ thống"  # Cập nhật theo đúng yêu cầu của bạn
                thoi_gian_quet = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            else:
                trang_thai = "Chưa quét"
                nguoi_quet = ""
                thoi_gian_quet = ""

            # 5. XỬ LÝ TRÙNG LẶP TRACKING
            # Tìm xem mã Tracking này đã tồn tại trong DB chưa
            existing_pkgs = list(self.packages.find({'TRACKING': tracking}))

            is_exact_duplicate = False
            for pkg in existing_pkgs:
                # Nếu Tracking trùng mà Tên KH, Link, Giá đều y hệt nhau -> Trùng lặp hoàn toàn
                if pkg.get('TÊN KH') == ten_kh and pkg.get('LINK/URL') == link and str(
                        pkg.get('ĐƠN GIÁ')).strip() == gia:
                    is_exact_duplicate = True
                    break

            if is_exact_duplicate:
                continue  # Bỏ qua đơn giống y hệt, không lưu nữa

            # 6. ĐỦ ĐIỀU KIỆN -> LƯU VÀO DATABASE
            # Dùng insert_one thay vì update_one để cho phép tạo 2 bản ghi có cùng Tracking nhưng khác KH/Giá
            new_pkg = {
                "TRACKING": tracking,
                "TÊN KH": ten_kh,
                "ĐƠN GIÁ": gia,
                "LINK/URL": link,
                "Trang_thai": trang_thai,
                "Nguoi_quet": nguoi_quet,
                "Thoi_gian_quet": thoi_gian_quet,
                "Ten_bang": ten_bang
            }
            self.packages.insert_one(new_pkg)
            success_count += 1

        return success_count

    def get_all_packages_raw(self):
        # Lấy toàn bộ hàng hóa, sắp xếp theo _id tăng dần (Cũ ở trên, Mới nối xuống dưới)
        return list(self.packages.find({}, {"_id": 0}).sort("_id", 1))

    def update_package_raw(self, tracking_code, updated_data):
        self.packages.update_one({"TRACKING": tracking_code}, {"$set": updated_data})
        return True

    def count_packages(self, tracking):
        # Đếm xem có bao nhiêu kiện hàng mang mã Tracking này
        return self.packages.count_documents({"TRACKING": tracking})

db = Database()