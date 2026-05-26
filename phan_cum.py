import os
import re
import unicodedata
import sys

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.styles import numbers

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

INPUT_FILE = "bang_diem.xlsx"
INPUT_URL = "https://docs.google.com/spreadsheets/d/1qB8axkdqORuWs7j5tDO8vmsP-ofOhxnLw1CDdy9C5sc/export?format=csv&gid=0"
OUTPUT_FILES_BY_GROUP = {
    "Học được các môn chuyên ngành": "Cum_1_Hoc_duoc_cac_mon_chuyen_nganh.xlsx",
    "Học được các môn tự nhiên": "Cum_2_Hoc_duoc_cac_mon_tu_nhien.xlsx",
    "Học đều các môn": "Cum_3_Hoc_deu_cac_mon.xlsx",
    "Học yếu": "Cum_4_Hoc_yeu.xlsx",
}
HEADER_ROW = 2

CHUYEN_NGANH_SUBJECTS = [
    "Kỹ thuật lập trình nâng cao",
    "Trí tuệ nhân tạo và học máy",
    "Xử lý ảnh",
    "Thực tập chuyên ngành Công nghệ phần mềm",
    "Công nghệ phần mềm",
    "Quản lý dự án công nghệ thông tin",
    "An toàn và bảo mật thông tin",
    "Phát triển ứng dụng trên nền web",
    "Lập trình Python",
    "Quản trị mạng",
    "Hệ quản trị cơ sở dữ liệu",
    "Đồ án phân tích thiết kế hệ thống",
    "Phân tích và thiết kế hệ thống",
    "Đồ án mạng máy tính",
    "Thiết bị truyền thông và mạng máy tính",
    "Hệ điều hành",
    "Cấu trúc dữ liệu và giải thuật",
    "Lập trình hướng đối tượng",
    "Mạng máy tính",
    "Cơ sở dữ liệu",
    "Chuyển đổi số",
    "Đồ án hệ thống nhúng",
    "Kiến trúc máy tính",
    "Tin học trong kỹ thuật",
    "Hệ thống nhúng",
    "Vi xử lý - Vi điều khiển",
    "Nhập môn về KT máy tính",
]

TU_NHIEN_SUBJECTS = [
    "Xác suất thống kê",
    "Thiết kế logic số",
    "Xử lý tín hiệu số",
    "Toán rời rạc",
    "Giải tích 2",
    "Toán 2(Giải tích 1)",
    "Đại số tuyến tính",
    "Vật lý 1",
]

PHYSICAL_ED_SUBJECTS = [
    "Bóng chuyền 1",
    "Bóng rổ 1",
    "Giáo dục thể chất bắt buộc",
]

# =========================================================
# GHI CHÚ CHUNG
# - Các hàm bên dưới được viết bằng Python và xử lý dữ liệu điểm của sinh viên.
# - Mô tả hàm sử dụng tiếng Việt, cố gắng ngắn gọn và dễ hiểu.
# =========================================================


# =========================================================
# Hàm: chuan_hoa_chuoi
# Mục đích: chuẩn hoá tên (bỏ dấu, viết thường, loại khoảng trắng thừa)
# =========================================================
def chuan_hoa_chuoi(value: object) -> str:
    """Mục đích: chuẩn hoá chuỗi (bỏ dấu, viết thường, xoá khoảng trắng thừa)."""
    text = "" if pd.isna(value) else str(value)
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.replace("đ", "d").replace("Đ", "D")
    text = text.lower().strip()
    text = re.sub(r"\s+", " ", text)
    text = text.replace("–", "-").replace("—", "-")
    return text


# =========================================================
# Hàm: tao_bang_chuan_hoa
# Mục đích: tạo dict ánh xạ tên chuẩn -> tên gốc
# =========================================================
def tao_bang_chuan_hoa(cac_cot: list[str]) -> dict[str, str]:
    """Mục đích: tạo dict ánh xạ từ tên chuẩn hoá -> tên cột gốc."""
    return {chuan_hoa_chuoi(col): col for col in cac_cot}


# =========================================================
# Hàm: lay_cac_mon_hop_le
# Mục đích: so khớp danh sách môn do người dùng cung cấp với cột thực tế
# =========================================================
def lay_cac_mon_hop_le(danh_sach_mon: list[str], cac_cot_hien_co: list[str]) -> list[str]:
    """Mục đích: trả danh sách tên cột thực tế khớp với danh sách môn tham chiếu."""
    bang_chuan_hoa = tao_bang_chuan_hoa(cac_cot_hien_co)
    cac_mon_da_chon = []
    for mon in danh_sach_mon:
        khoa = chuan_hoa_chuoi(mon)
        if khoa in bang_chuan_hoa:
            cac_mon_da_chon.append(bang_chuan_hoa[khoa])
    return cac_mon_da_chon


# =========================================================
# Hàm: chuyen_sang_so
# Mục đích: chuyển giá trị chuỗi có dấu phẩy thành số float, trả pd.NA nếu lỗi
# =========================================================
def chuyen_sang_so(value: object) -> object:
    """Mục đích: chuyển chuỗi điểm sang float (hỗ trợ dấu phẩy); trả pd.NA nếu không chuyển được."""
    if pd.isna(value):
        return pd.NA
    text = str(value).strip()
    if text == "" or text.lower() == "nan":
        return pd.NA
    text = text.replace(" ", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return pd.NA


# =========================================================
# Hàm: phan_loai_sinh_vien
# Mục đích: phân loại sinh viên theo ngưỡng đã quy định
# =========================================================
def phan_loai_sinh_vien(tb_chuyen_nganh: float, tb_tu_nhien: float, tb_tat_ca: float) -> str:
    """Mục đích: phân loại sinh viên theo ngưỡng TB (chuyên ngành, tự nhiên, đều, yếu)."""
    # Ưu tiên chuyên ngành, sau đó tự nhiên, sau đó nhóm học đều dựa trên TB tất cả môn
    if pd.notna(tb_chuyen_nganh) and tb_chuyen_nganh >= 3.2:
        return "Học được các môn chuyên ngành"
    if pd.notna(tb_tu_nhien) and tb_tu_nhien >= 3.2:
        return "Học được các môn tự nhiên"
    if pd.notna(tb_tat_ca) and tb_tat_ca >= 2.5:
        return "Học đều các môn"
    if pd.notna(tb_tat_ca) and tb_tat_ca < 2.5:
        return "Học yếu"
    return "Không phân loại"


# =========================================================
# Hàm: tai_du_lieu_goc
# Mục đích: đọc dữ liệu từ Google Sheets (CSV) hoặc file Excel cục bộ
# =========================================================
def tai_du_lieu_goc() -> pd.DataFrame:
    """Mục đích: đọc dữ liệu đầu vào (ưu tiên Google Sheets CSV, fallback Excel cục bộ)."""
    try:
        return pd.read_csv(INPUT_URL, header=HEADER_ROW)
    except Exception:
        if os.path.exists(INPUT_FILE):
            return pd.read_excel(INPUT_FILE, header=HEADER_ROW)
        raise


# Removed unused `luu_bang_excel` to keep code concise; use `luu_file_xlsx_nhieu_sheet` for outputs.


# =========================================================
# Hàm: luu_file_xlsx_nhieu_sheet
# Mục đích: ghi 2 sheet ('Tong_hop', 'Chi_tiet') vào 1 file Excel với định dạng
# =========================================================
def luu_file_xlsx_nhieu_sheet(
    bang_tong_hop: pd.DataFrame,
    bang_chi_tiet: pd.DataFrame,
    duong_dan_tap_tin: str,
    ten_nhom: str,
) -> None:
    """Mục đích: lưu hai sheet ('Tong_hop' và 'Chi_tiet') vào file Excel với định dạng cơ bản."""
    # Nếu file đích đã tồn tại, cố gắng xoá để tránh lỗi khi ghi.
    if os.path.exists(duong_dan_tap_tin):
        try:
            os.remove(duong_dan_tap_tin)
        except PermissionError:
            # Nếu file đang mở, không thể xoá — đổi tên file đầu ra để tiếp tục chạy.
            from datetime import datetime

            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            base, ext = os.path.splitext(duong_dan_tap_tin)
            alt_name = f"{base}_{ts}{ext}"
            print(
                f"Không thể ghi file '{duong_dan_tap_tin}' (đang mở). Sẽ ghi vào '{alt_name}' thay thế."
            )
            duong_dan_tap_tin = alt_name

    with pd.ExcelWriter(duong_dan_tap_tin, engine="openpyxl") as writer:
        bang_tong_hop.round(2).to_excel(writer, index=True, sheet_name="Tong_hop")
        bang_chi_tiet.round(2).to_excel(writer, index=True, sheet_name="Chi_tiet")

        for ten_sheet in ["Tong_hop", "Chi_tiet"]:
            worksheet = writer.sheets[ten_sheet]

            header_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
            header_font = Font(color="FFFFFF", bold=True)

            for cell in worksheet[1]:
                cell.fill = header_fill
                cell.font = header_font

            worksheet.freeze_panes = "B2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for column_cells in worksheet.columns:
                max_length = 0
                column_letter = get_column_letter(column_cells[0].column)
                for cell in column_cells:
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = numbers.FORMAT_NUMBER_00
                    cell_value = "" if cell.value is None else str(cell.value)
                    if len(cell_value) > max_length:
                        max_length = len(cell_value)
                worksheet.column_dimensions[column_letter].width = min(max_length + 2, 40)


# =========================================================
# Hàm chính: main
# Mục đích: điều phối toàn bộ luồng xử lý và xuất kết quả
# =========================================================
def main() -> None:
    """Mục đích: điều phối toàn bộ quá trình đọc dữ liệu, tính toán, phân loại và lưu kết quả."""
    try:
        du_lieu_goc = tai_du_lieu_goc()
    except Exception as exc:
        print(f"Lỗi khi đọc dữ liệu từ Google Sheets hoặc file Excel: {exc}")
        return

    if du_lieu_goc.shape[1] <= 3:
        print("Lỗi: Bảng điểm không có đủ cột dữ liệu sinh viên.")
        return

    cot_ten_mon = du_lieu_goc.columns[2]
    bang_diem_sinh_vien = du_lieu_goc.iloc[:, 3:].copy()
    ten_mon_hoc = du_lieu_goc[cot_ten_mon].astype(str).tolist()

    # Chuyển: cột là tên môn, hàng là sinh viên
    bang_sinh_vien = bang_diem_sinh_vien.transpose()
    bang_sinh_vien.columns = ten_mon_hoc
    bang_sinh_vien.index.name = "Ma_Sinh_Vien"
    bang_sinh_vien = bang_sinh_vien.map(chuyen_sang_so)

    cac_mon_chuyen_nganh = lay_cac_mon_hop_le(CHUYEN_NGANH_SUBJECTS, bang_sinh_vien.columns.tolist())
    cac_mon_tu_nhien = lay_cac_mon_hop_le(TU_NHIEN_SUBJECTS, bang_sinh_vien.columns.tolist())
    cac_mon_the_chat = lay_cac_mon_hop_le(PHYSICAL_ED_SUBJECTS, bang_sinh_vien.columns.tolist())

    # Tính trung bình tất cả các môn nhưng loại trừ môn thể chất
    cac_mon_tat_ca = [c for c in bang_sinh_vien.columns.tolist() if c not in cac_mon_the_chat]

    if not cac_mon_chuyen_nganh:
        print("Cảnh báo: Không khớp được môn nào trong nhóm chuyên ngành.")
    if not cac_mon_tu_nhien:
        print("Cảnh báo: Không khớp được môn nào trong nhóm tự nhiên.")

    bang_sinh_vien["TB_Chuyen_Nganh"] = bang_sinh_vien[cac_mon_chuyen_nganh].mean(axis=1) if cac_mon_chuyen_nganh else pd.NA
    bang_sinh_vien["TB_Tu_Nhien"] = bang_sinh_vien[cac_mon_tu_nhien].mean(axis=1) if cac_mon_tu_nhien else pd.NA
    bang_sinh_vien["TB_Tat_Ca"] = bang_sinh_vien[cac_mon_tat_ca].mean(axis=1) if cac_mon_tat_ca else pd.NA

    tb_chuyen_nganh_toan_lop = bang_sinh_vien["TB_Chuyen_Nganh"].mean(skipna=True)
    tb_tu_nhien_toan_lop = bang_sinh_vien["TB_Tu_Nhien"].mean(skipna=True)

    bang_sinh_vien["Phan_Loai"] = bang_sinh_vien.apply(
        lambda row: phan_loai_sinh_vien(
            row["TB_Chuyen_Nganh"],
            row["TB_Tu_Nhien"],
            row["TB_Tat_Ca"],
        ),
        axis=1,
    )

    cot_ket_qua = ["TB_Chuyen_Nganh", "TB_Tu_Nhien", "TB_Tat_Ca", "Phan_Loai"]
    ket_qua = bang_sinh_vien[cot_ket_qua].copy()

    for group_name, file_name in OUTPUT_FILES_BY_GROUP.items():
        chi_tiet_nhom = bang_sinh_vien[bang_sinh_vien["Phan_Loai"] == group_name].copy()
        tong_hop_nhom = chi_tiet_nhom[cot_ket_qua].copy()
        luu_file_xlsx_nhieu_sheet(tong_hop_nhom, chi_tiet_nhom, file_name, group_name)

    print("Đã phân loại xong theo thế mạnh môn học.")
    for group_name, file_name in OUTPUT_FILES_BY_GROUP.items():
        print(f"Đã tạo file cho nhóm '{group_name}': {file_name}")
    tb_tat_ca_toan_lop = bang_sinh_vien["TB_Tat_Ca"].mean(skipna=True)
    print(f"TB nhóm chuyên ngành của cả lớp: {tb_chuyen_nganh_toan_lop:.2f}")
    print(f"TB nhóm tự nhiên của cả lớp: {tb_tu_nhien_toan_lop:.2f}")
    print(f"TB tất cả môn (loại trừ thể chất) của cả lớp: {tb_tat_ca_toan_lop:.2f}")
    print("Xem trước 5 dòng đầu:")
    # Hiển thị làm tròn 2 chữ số thập phân cho các cột số
    try:
        display_df = ket_qua.head(5).copy()
        for col in ["TB_Chuyen_Nganh", "TB_Tu_Nhien", "TB_Tat_Ca"]:
            if col in display_df.columns:
                display_df[col] = display_df[col].apply(lambda v: f"{v:.2f}" if pd.notna(v) else "")
        print(display_df.to_string())
    except Exception:
        try:
            print(ket_qua.round(2).head(5))
        except Exception:
            print(ket_qua.head(5))


if __name__ == "__main__":
    main()
