# Quan_Ly_Xuong_Go_Full_System.py
# Phiên bản cuối: hệ thống OCR -> Excel -> Tính toán cho xưởng gỗ của anh Hiếu
# Lưu file bằng encoding UTF-8, đặt ở: C:\QUAN LY XUONG GO\Quan_Ly_Xuong_Go_Full_System.py

import os
import re
import sys
import argparse
import warnings
import pandas as pd
from PIL import Image
import pytesseract

# ---- Tắt cảnh báo không quan trọng của pandas ----
warnings.simplefilter(action="ignore", category=FutureWarning)

# =========================
# CẤU HÌNH CHUNG (SỬA NẾU CẦN)
# =========================
CONFIG = {
    "EXCEL_FILE": "Quan_Ly_Xuong_Go.xlsx",
    "TESSERACT_CMD": r"C:\Program Files\Tesseract-OCR\tesseract.exe",  # sửa đường dẫn nếu khác
    "THRESHOLD_WARN": 50000  # ngưỡng cảnh báo chênh lệch (VNĐ)
}

# Nếu cài Tesseract ở vị trí cấu hình, bật pytesseract
if os.path.exists(CONFIG["TESSERACT_CMD"]):
    pytesseract.pytesseract.tesseract_cmd = CONFIG["TESSERACT_CMD"]

# =========================
# HÀM TIỆN ÍCH NHỎ
# =========================
def clean_key(s: str) -> str:
    """Chuẩn hóa chuỗi để so khớp: loại bỏ ký tự đặc biệt, từ 'kinh', 'ly', 'cường lực'."""
    s = "" if s is None else str(s)
    s = s.lower()
    s = re.sub(r"[^a-z0-9]", "", s)
    s = s.replace("kinh", "").replace("cuongluc", "").replace("cuonglực", "")
    return s

def parse_number_k(line: str) -> float:
    """Chuyển '546k' -> 546000, hoặc lấy số nguyên trong dòng."""
    if not line:
        return 0.0
    m = re.search(r"(\d+(?:\.\d+)?)\s*[kK]", line)
    if m:
        try:
            return float(m.group(1)) * 1000.0
        except:
            return 0.0
    # try plain number groups (>=3 digits)
    m2 = re.search(r"(\d{3,})", line.replace(",", ""))
    if m2:
        try:
            return float(m2.group(1))
        except:
            return 0.0
    return 0.0

# =========================
# VLOOKUP THÔNG MINH
# =========================
def vlookup(value, df_lookup, key_col, val_col):
    """So khớp mềm giữa value và các key trong df_lookup."""
    val_clean = clean_key(value)
    if val_clean == "":
        return 0.0
    for _, row in df_lookup.iterrows():
        key_raw = row.get(key_col, "")
        key_clean = clean_key(key_raw)
        if not key_clean:
            continue
        if val_clean in key_clean or key_clean in val_clean:
            try:
                return float(row[val_col])
            except:
                return 0.0
    return 0.0

# =========================
# TẠO TEMPLATE EXCEL NỀN
# =========================
def create_excel_template():
    sheets = {}
    sheets["DU_LIEU_KINH"] = pd.DataFrame(columns=[
        "Ngày", "Loại kính", "Kiểu mài", "Chiều rộng (mm)", "Chiều dài (mm)",
        "Số lượng (tấm)", "Rập", "Bo góc", "Diện tích (m²)",
        "Thành tiền kính (VNĐ)", "Thành tiền mài (VNĐ)", "Thành tiền bo (VNĐ)", "Tổng cộng (VNĐ)",
        "Tiền bộ kính (VNĐ)", "Nhóm tiền đối tác (VNĐ)", "Thành tiền chênh lệch (VNĐ)"
    ])

    sheets["PriceList"] = pd.DataFrame({
        "Loại kính": ["4 LY", "5 LY", "8 LY", "10 LY", "Thủy 4 LY", "Kính 8 ly cường lực"],
        "Đơn giá (VNĐ)": [145000, 175000, 270000, 330000, 200000, 320000]
    })

    sheets["Kieu_mai"] = pd.DataFrame({
        "Kiểu mài": ["Mài cạnh đứng", "Mài vát", "Mài theo rập", "Mài cạnh + vát", "Không"],
        "Đơn giá (VNĐ/m)": [10000, 10000, 15000, 30000, 0]
    })

    sheets["Kieu_bo"] = pd.DataFrame({
        "Kiểu bo": ["Bo nhỏ", "Bo lớn", "Không"],
        "Đơn giá (VNĐ/m)": [5000, 10000, 0]
    })

    sheets["Do_Nghe"] = pd.DataFrame(columns=["Tên đồ nghề", "Loại", "Ghi chú"])
    sheets["Don_Hang"] = pd.DataFrame(columns=["Ngày", "Mã đơn", "Khách hàng", "Sản phẩm", "Số lượng", "Ghi chú"])
    sheets["San_Pham"] = pd.DataFrame(columns=["Tên sản phẩm", "Nhóm", "Cần lắp đặt", "Ghi chú"])
    sheets["Luu_Y_Don_Hang"] = pd.DataFrame(columns=["Mã đơn", "Khách hàng", "Lưu ý", "Danh mục đồ nghề cần mang"])

    with pd.ExcelWriter(CONFIG["EXCEL_FILE"], engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, index=False, sheet_name=name)
    print(f"✅ Đã tạo file Excel nền: {CONFIG['EXCEL_FILE']}")

# =========================
# OCR: ẢNH -> DANH SÁCH DÒNG
# =========================
def ocr_image_to_text(image_path: str):
    if not os.path.exists(image_path):
        print("❌ File ảnh không tồn tại:", image_path)
        return []
    try:
        img = Image.open(image_path)
    except Exception as e:
        print("❌ Lỗi mở ảnh:", e)
        return []
    try:
        text = pytesseract.image_to_string(img, lang='vie')
    except Exception:
        text = pytesseract.image_to_string(img)
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    print("🧾 Văn bản OCR nhận dạng được:")
    for l in lines:
        print("   ", l)
    return lines

# =========================
# XỬ LÝ ẢNH -> GHI EXCEL (PHÂN TÁCH "BỘ KÍNH")
# =========================
def process_glass_image_to_excel(image_path: str):
    print(f"📂 Đang xử lý hình ảnh: {image_path}")
    lines = ocr_image_to_text(image_path)
    if not lines:
        print("⚠️ Không có nội dung OCR để xử lý.")
        return

    # Parse thành các "bộ kính"
    data_rows = []
    current = None
    for raw in lines:
        line = raw.strip()
        low = line.lower()

        # nếu bắt đầu bằng "kính" hoặc chứa chữ "kính", tạo bộ mới
        if "kính" in low:
            if current and current.get("Chi tiết"):
                data_rows.append(current)
            current = {"Loại kính": line, "Chi tiết": [], "Tien doi tac": 0.0}
            continue

        # dòng tiền (Tiền : 546k)
        if re.search(r"ti[eê]n", low) or re.search(r"tien\s*[:\-]", low):
            if current:
                amount = parse_number_k(line)
                current["Tien doi tac"] = amount
                data_rows.append(current)
                current = None
            continue

        # kích thước: 75x145=1T or 75x145
        compact = line.replace(" ", "")
        if re.search(r"\d+(\.\d+)?[xX]\d+(\.\d+)?", compact):
            if not current:
                current = {"Loại kính": "Kính (không xác định)", "Chi tiết": [], "Tien doi tac": 0.0}
            current["Chi tiết"].append(compact)
            continue

        # nếu không match, nhưng có pattern số + 'k' và current tồn tại -> coi là tiền
        if re.search(r"\d+(?:\.\d+)?\s*[kK]", line) and current:
            current["Tien doi tac"] = parse_number_k(line)
            data_rows.append(current)
            current = None
            continue

    if current and current.get("Chi tiết"):
        data_rows.append(current)

    if not data_rows:
        print("⚠️ Không tìm thấy bộ kính hợp lệ trong ảnh.")
        return

    # đọc file excel hiện có
    if not os.path.exists(CONFIG["EXCEL_FILE"]):
        print("❌ File Excel nền không tồn tại. Hãy chạy --init trước.")
        return
    df = pd.read_excel(CONFIG["EXCEL_FILE"], sheet_name="DU_LIEU_KINH")

    # chuẩn bị bảng giá
    price_list = pd.read_excel(CONFIG["EXCEL_FILE"], sheet_name="PriceList")
    kieu_mai_df = pd.read_excel(CONFIG["EXCEL_FILE"], sheet_name="Kieu_mai")
    kieu_bo_df = pd.read_excel(CONFIG["EXCEL_FILE"], sheet_name="Kieu_bo")

    # thêm từng bộ
    for glass in data_rows:
        loai = glass.get("Loại kính", "").strip()
        tien_doi_tac = float(glass.get("Tien doi tac", 0.0) or 0.0)
        first_idx = len(df)

        # detect thickness để mặc định Kiểu mài cho 8-10 ly
        thickness = None
        m = re.search(r"(\d+)(?:\.\d+)?\s*ly", loai.lower())
        if m:
            try:
                thickness = int(float(m.group(1)))
            except:
                thickness = None
        else:
            m2 = re.search(r"(\d+)", loai)
            if m2:
                try:
                    thickness = int(float(m2.group(1)))
                except:
                    thickness = None

        default_kieu_mai = "Không"
        if thickness is not None and 8 <= thickness <= 10:
            default_kieu_mai = "Mài cạnh đứng"
        elif "cđ" in loai.lower() or "mài cạnh đứng" in loai.lower():
            default_kieu_mai = "Mài cạnh đứng"

        for detail in glass.get("Chi tiết", []):
            # detail e.g. "75x145=1T" or "60x60=1T"
            parts = detail.split("=")
            size_part = parts[0]
            qty = 1
            if len(parts) > 1:
                mqty = re.search(r"(\d+)", parts[1])
                if mqty:
                    try:
                        qty = int(mqty.group(1))
                    except:
                        qty = 1

            msize = re.search(r"(\d+(?:\.\d+)?)[xX](\d+(?:\.\d+)?)", size_part)
            if not msize:
                continue
            w, h = float(msize.group(1)), float(msize.group(2))
            width_mm = min(w, h) * 10.0
            height_mm = max(w, h) * 10.0
            area_m2 = round((width_mm / 1000.0) * (height_mm / 1000.0) * qty, 3)

            rap_flag = "Có" if "rập" in loai.lower() else "Không"
            bo_flag = "Bo nhỏ" if "bo" in loai.lower() else "Không"

            new_row = {
                "Ngày": pd.Timestamp.today().strftime("%d/%m/%Y"),
                "Loại kính": loai,
                "Kiểu mài": default_kieu_mai,
                "Chiều rộng (mm)": width_mm,
                "Chiều dài (mm)": height_mm,
                "Số lượng (tấm)": qty,
                "Rập": rap_flag,
                "Bo góc": bo_flag,
                "Diện tích (m²)": area_m2,
                "Thành tiền kính (VNĐ)": 0,
                "Thành tiền mài (VNĐ)": 0,
                "Thành tiền bo (VNĐ)": 0,
                "Tổng cộng (VNĐ)": 0,
                "Tiền bộ kính (VNĐ)": "",
                "Nhóm tiền đối tác (VNĐ)": "",
                "Thành tiền chênh lệch (VNĐ)": ""
            }
            df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)

        # gán tiền bộ kính (tạm) và tiền đối tác tại dòng đầu
        if first_idx < len(df):
            df.at[first_idx, "Tiền bộ kính (VNĐ)"] = ""  # sẽ tính khi chạy --calc
            df.at[first_idx, "Nhóm tiền đối tác (VNĐ)"] = tien_doi_tac if tien_doi_tac > 0 else ""
            df.at[first_idx, "Thành tiền chênh lệch (VNĐ)"] = ""

    # ghi lại sheet
    with pd.ExcelWriter(CONFIG["EXCEL_FILE"], engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        df.to_excel(writer, index=False, sheet_name="DU_LIEU_KINH")
    print(f"✅ Đã ghi dữ liệu kính vào Excel: {CONFIG['EXCEL_FILE']}")

# =========================
# CẬP NHẬT KIỂU MÀI CHO DỮ LIỆU CŨ (8-10 ly -> Mài cạnh đứng)
# =========================
def update_existing_kieu_mai(excel_path):
    if not os.path.exists(excel_path):
        print("❌ File Excel không tồn tại.")
        return
    df = pd.read_excel(excel_path, sheet_name="DU_LIEU_KINH")
    changed = 0
    for i, row in df.iterrows():
        loai = str(row.get("Loại kính", "")).lower()
        cur = str(row.get("Kiểu mài", "")).strip()
        if cur == "" or cur.lower() in ["không", "none"]:
            thickness = None
            m = re.search(r"(\d+)(?:\.\d+)?\s*ly", loai)
            if m:
                try:
                    thickness = int(float(m.group(1)))
                except:
                    thickness = None
            else:
                m2 = re.search(r"(\d+)", loai)
                if m2:
                    try:
                        thickness = int(float(m2.group(1)))
                    except:
                        thickness = None
            if thickness is not None and 8 <= thickness <= 10:
                df.at[i, "Kiểu mài"] = "Mài cạnh đứng"
                changed += 1
    if changed > 0:
        with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df.to_excel(writer, index=False, sheet_name="DU_LIEU_KINH")
    print(f"✅ Đã cập nhật {changed} dòng Kiểu mài trong {excel_path}")

# =========================
# TÍNH TOÁN DỮ LIỆU KÍNH (KÍNH + MÀI + BO + TỔNG + CHÊNH LỆCH)
# =========================
def calculate_glass_data(excel_path):
    print("📊 Đang tính toán lại dữ liệu kính...")
    if not os.path.exists(excel_path):
        print("❌ File Excel không tồn tại.")
        return

    df = pd.read_excel(excel_path, sheet_name="DU_LIEU_KINH")
    price_list = pd.read_excel(excel_path, sheet_name="PriceList")
    kieu_mai_df = pd.read_excel(excel_path, sheet_name="Kieu_mai")
    kieu_bo_df = pd.read_excel(excel_path, sheet_name="Kieu_bo")

    # đảm bảo cột tồn tại
    cols_need = ["Diện tích (m²)", "Chiều rộng (mm)", "Chiều dài (mm)",
                 "Thành tiền kính (VNĐ)", "Thành tiền mài (VNĐ)", "Thành tiền bo (VNĐ)",
                 "Tổng cộng (VNĐ)", "Tiền bộ kính (VNĐ)", "Nhóm tiền đối tác (VNĐ)", "Thành tiền chênh lệch (VNĐ)"]
    for c in cols_need:
        if c not in df.columns:
            df[c] = ""

    # tính từng dòng
    for i, row in df.iterrows():
        loai = str(row.get("Loại kính", "")).strip()
        kieu_mai_text = str(row.get("Kiểu mài", "")).strip()
        kieu_bo_text = str(row.get("Bo góc", "")).strip()
        rap_text = str(row.get("Rập", "")).strip().lower()

        try:
            area = float(row.get("Diện tích (m²)", 0) or 0)
        except:
            area = 0.0

        don_gia_kinh = vlookup(loai, price_list, "Loại kính", "Đơn giá (VNĐ)")
        thanh_tien_kinh = area * don_gia_kinh

        # chu vi (m)
        try:
            w_mm = float(row.get("Chiều rộng (mm)", 0) or 0)
            h_mm = float(row.get("Chiều dài (mm)", 0) or 0)
            if w_mm > 0 and h_mm > 0:
                perimeter_m = (w_mm / 1000.0 + h_mm / 1000.0) * 2.0
            else:
                perimeter_m = 4.0 * (area ** 0.5) if area > 0 else 0.0
        except:
            perimeter_m = 4.0 * (area ** 0.5) if area > 0 else 0.0

        # xử lý rập: cộng thêm 40mm cho chiều dài
        if "có" in rap_text:
            try:
                h_mm = float(row.get("Chiều dài (mm)", 0) or 0) + 40.0
                if float(row.get("Chiều rộng (mm)", 0) or 0) > 0:
                    perimeter_m = (float(row.get("Chiều rộng (mm)", 0) or 0) / 1000.0 + h_mm / 1000.0) * 2.0
            except:
                pass
            mg = vlookup("Mài theo rập", kieu_mai_df, "Kiểu mài", "Đơn giá (VNĐ/m)")
            if mg > 0:
                don_gia_mai = mg
            else:
                don_gia_mai = vlookup(kieu_mai_text, kieu_mai_df, "Kiểu mài", "Đơn giá (VNĐ/m)")
        else:
            don_gia_mai = vlookup(kieu_mai_text, kieu_mai_df, "Kiểu mài", "Đơn giá (VNĐ/m)")

        don_gia_bo = vlookup(kieu_bo_text, kieu_bo_df, "Kiểu bo", "Đơn giá (VNĐ/m)")

        thanh_tien_mai = perimeter_m * (don_gia_mai or 0.0)
        thanh_tien_bo = perimeter_m * (don_gia_bo or 0.0)

        tong = thanh_tien_kinh + thanh_tien_mai + thanh_tien_bo

        df.at[i, "Thành tiền kính (VNĐ)"] = round(thanh_tien_kinh)
        df.at[i, "Thành tiền mài (VNĐ)"] = round(thanh_tien_mai)
        df.at[i, "Thành tiền bo (VNĐ)"] = round(thanh_tien_bo)
        df.at[i, "Tổng cộng (VNĐ)"] = round(tong)

    # tính Tiền bộ kính & Chênh lệch: nhóm theo khối liên tiếp cùng 'Loại kính'
    if len(df) > 0:
        i = 0
        while i < len(df):
            loai = df.at[i, "Loại kính"]
            j = i
            sum_group = 0.0
            while j < len(df) and str(df.at[j, "Loại kính"]) == str(loai):
                try:
                    sum_group += float(df.at[j, "Tổng cộng (VNĐ)"] or 0.0)
                except:
                    pass
                j += 1
            # gán tiền bộ kính & chênh lệch ở dòng i (dòng đầu nhóm)
            df.at[i, "Tiền bộ kính (VNĐ)"] = round(sum_group) if sum_group != 0 else ""
            try:
                doi_tac = float(df.at[i, "Nhóm tiền đối tác (VNĐ)"]) if df.at[i, "Nhóm tiền đối tác (VNĐ)"] not in [None, "", "nan"] else 0.0
            except:
                doi_tac = 0.0
            if doi_tac != 0.0:
                df.at[i, "Thành tiền chênh lệch (VNĐ)"] = round(sum_group - doi_tac)
                if abs(sum_group - doi_tac) > CONFIG["THRESHOLD_WARN"]:
                    print(f"⚠️ Cảnh báo: Dòng {i+2} chênh lệch {round(sum_group - doi_tac):,}₫ (> {CONFIG['THRESHOLD_WARN']:,}₫)")
            i = j

    # ghi lại
    with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        df.to_excel(writer, index=False, sheet_name="DU_LIEU_KINH")
    print(f"✅ Đã tính toán và cập nhật dữ liệu vào Excel: {excel_path}")

# =========================
# QUẢN LÝ ĐƠN HÀNG & ĐỒ NGHỀ
# =========================
def update_don_hang_and_do_nghe(excel_path):
    if not os.path.exists(excel_path):
        print("❌ File Excel không tồn tại.")
        return
    xls = pd.ExcelFile(excel_path)
    don_hang = pd.read_excel(xls, sheet_name="Don_Hang")
    san_pham = pd.read_excel(xls, sheet_name="San_Pham")
    do_nghe = pd.read_excel(xls, sheet_name="Do_Nghe")
    try:
        luu_y = pd.read_excel(xls, sheet_name="Luu_Y_Don_Hang")
    except:
        luu_y = pd.DataFrame(columns=["Mã đơn", "Khách hàng", "Lưu ý", "Danh mục đồ nghề cần mang"])

    new_luu_y = []
    for i, row in don_hang.iterrows():
        ma_don = row.get("Mã đơn", "")
        khach = row.get("Khách hàng", "")
        sp_name = str(row.get("Sản phẩm", "")).strip()
        if sp_name == "" or sp_name.lower() == "nan":
            continue
        match = san_pham[san_pham["Tên sản phẩm"].str.lower() == sp_name.lower()] if not san_pham.empty else pd.DataFrame()
        if not match.empty and str(match["Cần lắp đặt"].values[0]).lower() in ["có", "yes", "1", "true"]:
            if do_nghe.empty:
                danh_muc = "Chưa có danh mục đồ nghề (hãy điền vào sheet Do_Nghe)"
            else:
                danh_muc = ", ".join(do_nghe["Tên đồ nghề"].tolist())
            new_luu_y.append({
                "Mã đơn": ma_don,
                "Khách hàng": khach,
                "Lưu ý": f"Sản phẩm '{sp_name}' cần lắp đặt – mang theo đồ nghề.",
                "Danh mục đồ nghề cần mang": danh_muc
            })
    if new_luu_y:
        luu_y = pd.concat([luu_y, pd.DataFrame(new_luu_y)], ignore_index=True)
        with pd.ExcelWriter(excel_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            luu_y.to_excel(writer, index=False, sheet_name="Luu_Y_Don_Hang")
        print(f"✅ Đã thêm {len(new_luu_y)} lưu ý vào sheet Luu_Y_Don_Hang")
    else:
        print("Không có đơn hàng nào cần lắp đặt hoặc chưa có sản phẩm tương ứng.")

# =========================
# CLI: các lệnh chạy chính
# =========================
def main(argv):
    parser = argparse.ArgumentParser(description="Hệ thống Quản Lý Xưởng Gỗ – Son & Anh Hiếu")
    parser.add_argument("--init", action="store_true", help="Tạo file Excel nền Quan_Ly_Xuong_Go.xlsx")
    parser.add_argument("--ocr", type=str, help="Nhận dạng ảnh và hiển thị nội dung (OCR)")
    parser.add_argument("--ocr-excel", type=str, help="Nhận dạng ảnh và ghi trực tiếp vào Excel")
    parser.add_argument("--calc", action="store_true", help="Tính toán lại dữ liệu kính trong Excel")
    parser.add_argument("--update-mai", action="store_true", help="Cập nhật Kiểu mài cho dữ liệu cũ (8-10 ly -> Mài cạnh đứng)")
    parser.add_argument("--check-don", action="store_true", help="Kiểm tra đơn hàng và thêm lưu ý đồ nghề")
    args = parser.parse_args(argv)

    if args.init:
        create_excel_template()
        return

    if args.ocr:
        ocr_image_to_text(args.ocr)
        return

    if args.ocr_excel:
        process_glass_image_to_excel(args.ocr_excel)
        return

    if args.calc:
        calculate_glass_data(CONFIG["EXCEL_FILE"])
        return

    if args.update_mai:
        update_existing_kieu_mai(CONFIG["EXCEL_FILE"])
        return

    if args.check_don:
        update_don_hang_and_do_nghe(CONFIG["EXCEL_FILE"])
        return

    parser.print_help()

if __name__ == "__main__":
    main(sys.argv[1:])
