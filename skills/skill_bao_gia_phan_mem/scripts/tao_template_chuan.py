# -*- coding: utf-8 -*-
import json
import shutil
from pathlib import Path

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo


ROOT = Path(__file__).resolve().parents[1]
PROJECT_ROOT = ROOT.parent.parent
DATA_PATH = ROOT / "references" / "dinh_muc_bao_gia.json"
TEMPLATE_DIR = ROOT / "templates"
TEMPLATE_NAME = "Mau_Chuan_Bao_Gia_Phan_Mem.xlsx"
SKILL_TEMPLATE = TEMPLATE_DIR / TEMPLATE_NAME
ROOT_TEMPLATE = PROJECT_ROOT / TEMPLATE_NAME
LOGO = ROOT / "assets" / "logo.png"

NAVY = "0F172A"
BLUE = "1D4ED8"
TEAL = "0F766E"
LIGHT_BLUE = "E0F2FE"
GREEN = "DCFCE7"
YELLOW = "FEF3C7"
AMBER = "F59E0B"
WHITE = "FFFFFF"
BORDER_COLOR = "CBD5E1"
TEXT = "111827"
MUTED = "475569"
CURRENCY_FMT = '#,##0 "đ"'

thin = Side(style="thin", color=BORDER_COLOR)
border = Border(left=thin, right=thin, top=thin, bottom=thin)


def load_data():
    return json.loads(DATA_PATH.read_text(encoding="utf-8"))


def add_logo(ws, anchor="A1", width=150):
    if not LOGO.exists():
        return
    img = XLImage(str(LOGO))
    ratio = img.height / img.width
    img.width = width
    img.height = int(width * ratio)
    ws.add_image(img, anchor)


def title(ws, text, rng):
    ws.merge_cells(rng)
    cell = ws[rng.split(":")[0]]
    cell.value = text
    cell.font = Font(name="Calibri", size=18, bold=True, color=WHITE)
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[cell.row].height = 38


def section(ws, cell_ref, text):
    cell = ws[cell_ref]
    cell.value = text
    cell.font = Font(bold=True, size=12, color=NAVY)
    cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    cell.border = border


def header(ws, row, start_col, end_col):
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row, col)
        cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=TEAL)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border


def body(ws, min_row, max_row, min_col, max_col):
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            cell = ws.cell(row, col)
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if row % 2 == 0 and cell.fill.fill_type is None:
                cell.fill = PatternFill("solid", fgColor="FAFBFC")


def add_table(ws, name, ref):
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(table)


def widths(ws, mapping):
    for col, width in mapping.items():
        ws.column_dimensions[col].width = width


def setup_sheet(ws):
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for row_idx in range(1, 80):
        ws.row_dimensions[row_idx].height = 24


def write_config(wb, data):
    ws = wb.active
    ws.title = "00_Cau_Hinh"
    setup_sheet(ws)
    add_logo(ws, "A1", 150)
    title(ws, "CẤU HÌNH CHUNG CHO BÁO GIÁ", "C1:I1")
    section(ws, "A4", "Thông tin đơn vị")
    rows = [
        ("Tên đơn vị", data["don_vi_bao_gia"]["ten"]),
        ("Địa chỉ", data["don_vi_bao_gia"].get("dia_chi", "")),
        ("Người Báo Giá", data["don_vi_bao_gia"].get("nguoi_lap", "")),
        ("Mức giá mặc định", "tiêu chuẩn"),
        ("VAT", 0.1),
        ("Chiết khấu mặc định", 0),
        ("Hiệu lực báo giá", "15 ngày"),
    ]
    for idx, (key, value) in enumerate(rows, start=5):
        ws.cell(idx, 1).value = key
        ws.cell(idx, 2).value = value
        ws.cell(idx, 1).font = Font(bold=True, color=NAVY)
        ws.cell(idx, 2).fill = PatternFill("solid", fgColor=YELLOW)
        ws.cell(idx, 1).border = border
        ws.cell(idx, 2).border = border
    ws["B9"].number_format = "0%"
    ws["B10"].number_format = CURRENCY_FMT
    dv = DataValidation(type="list", formula1='"cơ bản,tiêu chuẩn,nâng cao"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(ws["B8"])

    section(ws, "D4", "Tiến độ thanh toán")
    ws.append([])
    pay_headers = ["Đợt", "Tỷ lệ", "Nội dung"]
    for c, value in enumerate(pay_headers, start=4):
        ws.cell(5, c).value = value
    header(ws, 5, 4, 6)
    for r, payment in enumerate(data["thanh_toan"], start=6):
        ws.cell(r, 4).value = payment["dot"]
        ws.cell(r, 5).value = payment["ty_le"]
        ws.cell(r, 6).value = payment["noi_dung"]
        ws.cell(r, 5).number_format = "0%"
    body(ws, 6, 8, 4, 6)
    add_table(ws, "BangTienDoThanhToan", "D5:F8")

    section(ws, "A14", "Điều khoản/Ghi chú")
    ws.cell(15, 1).value = "STT"
    ws.cell(15, 2).value = "Nội dung"
    header(ws, 15, 1, 2)
    for r, note in enumerate(data["dieu_khoan"], start=16):
        ws.cell(r, 1).value = r - 15
        ws.cell(r, 2).value = note
    body(ws, 16, 15 + len(data["dieu_khoan"]), 1, 2)
    add_table(ws, "BangDieuKhoan", f"A15:B{15 + len(data['dieu_khoan'])}")
    widths(ws, {"A": 24, "B": 70, "C": 4, "D": 18, "E": 12, "F": 70, "G": 10, "H": 10, "I": 10})


def write_rates(wb, data):
    ws = wb.create_sheet("01_Dinh_Muc_Chuan")
    setup_sheet(ws)
    add_logo(ws, "A1", 150)
    title(ws, "BẢNG ĐỊNH MỨC CHUẨN - NGƯỜI DÙNG CÓ THỂ CHỈNH SỬA", "C1:J1")
    headers = [
        "Mã hạng mục", "Nhóm", "Hạng mục", "Đơn vị tính",
        "Giá cơ bản", "Giá tiêu chuẩn", "Giá nâng cao", "Mô tả phạm vi", "Gợi ý sử dụng"
    ]
    for c, value in enumerate(headers, start=1):
        ws.cell(4, c).value = value
    header(ws, 4, 1, 9)
    for r, item in enumerate(data["dinh_muc"], start=5):
        values = [
            item["ma"], item["nhom"], item["hang_muc"], item["don_vi_tinh"],
            item["gia_co_ban"], item["gia_tieu_chuan"], item["gia_nang_cao"],
            item["mo_ta"], item["goi_y"],
        ]
        for c, value in enumerate(values, start=1):
            ws.cell(r, c).value = value
        for c in (5, 6, 7):
            ws.cell(r, c).number_format = CURRENCY_FMT
    end = 4 + len(data["dinh_muc"])
    body(ws, 5, end, 1, 9)
    add_table(ws, "BangDinhMucChuan", f"A4:I{end}")
    widths(ws, {"A": 14, "B": 18, "C": 38, "D": 14, "E": 15, "F": 16, "G": 16, "H": 58, "I": 58})
    ws.freeze_panes = "A5"


def write_scenarios(wb, data):
    ws = wb.create_sheet("02_Nhu_Cau_Mau")
    setup_sheet(ws)
    add_logo(ws, "A1", 150)
    title(ws, "NHU CẦU MẪU ĐỂ AI CHỌN HẠNG MỤC", "C1:H1")
    headers = ["Mã nhu cầu", "Nhu cầu", "Mức giá", "Mã hạng mục gợi ý", "Ghi chú cho AI"]
    for c, value in enumerate(headers, start=1):
        ws.cell(4, c).value = value
    header(ws, 4, 1, 5)
    for r, item in enumerate(data["nhu_cau_mau"], start=5):
        ws.cell(r, 1).value = item["ma"]
        ws.cell(r, 2).value = item["nhu_cau"]
        ws.cell(r, 3).value = item["muc_gia"]
        ws.cell(r, 4).value = ", ".join(item["hang_muc"])
        ws.cell(r, 5).value = item["ghi_chu"]
    end = 4 + len(data["nhu_cau_mau"])
    body(ws, 5, end, 1, 5)
    add_table(ws, "BangNhuCauMau", f"A4:E{end}")
    widths(ws, {"A": 14, "B": 60, "C": 16, "D": 56, "E": 65})
    ws.freeze_panes = "A5"


def write_quote_template(wb, data):
    ws = wb.create_sheet("03_Bao_Gia_Mau")
    setup_sheet(ws)
    add_logo(ws, "A1", 128)
    title(ws, "BÁO GIÁ DỊCH VỤ VIẾT PHẦN MỀM", "C1:J1")
    ws.merge_cells("C2:J2")
    ws["C2"] = "Mẫu Excel chuyên nghiệp: rõ phạm vi, rõ chi phí, dễ gửi khách hàng"
    ws["C2"].font = Font(name="Calibri", size=10, italic=True, color=MUTED)
    ws["C2"].alignment = Alignment(horizontal="center", vertical="center")

    info = [
        ("Khách hàng", "Khách hàng demo", "Mã báo giá", "BG-MAU-001", "Đơn vị báo giá", data["don_vi_bao_gia"]["ten"]),
        ("Nhu cầu", "Phần mềm quản lý bán hàng nội bộ cho đội sale nhỏ", "Ngày lập", "14/05/2026", "Người Báo Giá", data["don_vi_bao_gia"].get("nguoi_lap", "")),
        ("Mức giá áp dụng", "Tiêu chuẩn", "Hiệu lực", "15 ngày", "Thông tin", data["don_vi_bao_gia"].get("dia_chi", "")),
    ]
    for r, row in enumerate(info, start=3):
        ws.cell(r, 1).value = row[0]
        ws.cell(r, 2).value = row[1]
        ws.cell(r, 5).value = row[2]
        ws.cell(r, 6).value = row[3]
        ws.cell(r, 7).value = row[4]
        ws.cell(r, 8).value = row[5]
        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=10)
        for c in (1, 5, 7):
            ws.cell(r, c).font = Font(name="Calibri", size=10, bold=True, color=NAVY)
            ws.cell(r, c).alignment = Alignment(vertical="center", wrap_text=True)
        for c in (2, 6, 8):
            ws.cell(r, c).fill = PatternFill("solid", fgColor=YELLOW)
            ws.cell(r, c).border = border
            ws.cell(r, c).font = Font(name="Calibri", size=10, color=TEXT)
            ws.cell(r, c).alignment = Alignment(vertical="center", wrap_text=True)
        for c in range(8, 11):
            ws.cell(r, c).border = border

    headers = ["STT", "Mã", "Nhóm", "Hạng mục", "Mô tả phạm vi", "ĐVT", "Số lượng", "Đơn giá", "Thành tiền", "Ghi chú"]
    for c, value in enumerate(headers, start=1):
        ws.cell(7, c).value = value
    header(ws, 7, 1, 10)
    ws.row_dimensions[7].height = 32
    by_code = {item["ma"]: item for item in data["dinh_muc"]}
    sample_codes = data["nhu_cau_mau"][0]["hang_muc"]
    for idx, code in enumerate(sample_codes, start=8):
        item = by_code[code]
        qty = 2 if code == "DM21" else 1
        values = [
            idx - 7, item["ma"], item["nhom"], item["hang_muc"], item["mo_ta"],
            item["don_vi_tinh"], qty, item["gia_tieu_chuan"], f"=G{idx}*H{idx}", item["goi_y"]
        ]
        for c, value in enumerate(values, start=1):
            ws.cell(idx, c).value = value
            ws.cell(idx, c).font = Font(name="Calibri", size=10, color=TEXT)
            ws.cell(idx, c).alignment = Alignment(vertical="top", wrap_text=True)
        for c in (1, 6, 7):
            ws.cell(idx, c).alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        for c in (8, 9):
            ws.cell(idx, c).alignment = Alignment(horizontal="right", vertical="top", wrap_text=True)
        ws.cell(idx, 8).number_format = CURRENCY_FMT
        ws.cell(idx, 9).number_format = CURRENCY_FMT
        ws.row_dimensions[idx].height = 44
    end = 7 + len(sample_codes)
    body(ws, 8, end, 1, 10)
    add_table(ws, "BangBaoGiaMau", f"A7:J{end}")

    summary_row = end + 2
    summary = [
        ("Tạm tính", f"=SUM(I8:I{end})"),
        ("Chiết khấu", 0),
        ("VAT 10%", f"=(I{summary_row}-I{summary_row + 1})*10%"),
        ("Tổng thanh toán", f"=I{summary_row}-I{summary_row + 1}+I{summary_row + 2}"),
    ]
    for r, (label, value) in enumerate(summary, start=summary_row):
        ws.cell(r, 8).value = label
        ws.cell(r, 9).value = value
        ws.cell(r, 8).font = Font(name="Calibri", size=10, bold=True, color="065F46" if label == "Tổng thanh toán" else TEXT)
        ws.cell(r, 9).font = Font(name="Calibri", size=11, bold=True, color="065F46" if label == "Tổng thanh toán" else TEXT)
        ws.cell(r, 8).fill = PatternFill("solid", fgColor=GREEN if label == "Tổng thanh toán" else YELLOW)
        ws.cell(r, 9).fill = PatternFill("solid", fgColor=GREEN if label == "Tổng thanh toán" else YELLOW)
        ws.cell(r, 8).border = border
        ws.cell(r, 9).border = border
        ws.cell(r, 8).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(r, 9).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(r, 9).number_format = CURRENCY_FMT

    section(ws, f"A{summary_row}", "Tiến độ thanh toán")
    ws.merge_cells(start_row=summary_row, start_column=1, end_row=summary_row, end_column=3)
    ws.cell(summary_row, 1).fill = PatternFill("solid", fgColor=NAVY)
    ws.cell(summary_row, 1).font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    ws.cell(summary_row, 1).alignment = Alignment(horizontal="left", vertical="center")
    for c in range(2, 4):
        ws.cell(summary_row, c).fill = PatternFill("solid", fgColor=NAVY)
        ws.cell(summary_row, c).border = border
    for c, value in enumerate(["Đợt", "Tỷ lệ", "Nội dung"], start=1):
        ws.cell(summary_row + 1, c).value = value
    header(ws, summary_row + 1, 1, 3)
    for offset, payment in enumerate(data["thanh_toan"], start=1):
        r = summary_row + offset + 1
        ws.cell(r, 1).value = payment["dot"]
        ws.cell(r, 2).value = payment["ty_le"]
        ws.cell(r, 3).value = payment["noi_dung"]
        ws.cell(r, 2).number_format = "0%"
        for c in (1, 2, 3):
            ws.cell(r, c).border = border
            ws.cell(r, c).alignment = Alignment(horizontal="center" if c < 3 else "left", vertical="top", wrap_text=True)
            ws.cell(r, c).fill = PatternFill("solid", fgColor="F8FAFC" if offset % 2 else WHITE)

    note_row = summary_row + max(6, len(data["thanh_toan"]) + 3)
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=10)
    ws.cell(note_row, 1).value = "Ghi chú phạm vi và điều khoản"
    ws.cell(note_row, 1).font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    ws.cell(note_row, 1).fill = PatternFill("solid", fgColor=NAVY)
    ws.cell(note_row, 1).alignment = Alignment(vertical="center")
    for c in range(1, 11):
        ws.cell(note_row, c).border = border
    ws.merge_cells(start_row=note_row + 1, start_column=1, end_row=note_row + 3, end_column=10)
    ws.cell(note_row + 1, 1).value = " ".join(data["dieu_khoan"])
    ws.cell(note_row + 1, 1).fill = PatternFill("solid", fgColor="F8FAFC")
    ws.cell(note_row + 1, 1).font = Font(name="Calibri", size=10, color=MUTED)
    ws.cell(note_row + 1, 1).alignment = Alignment(vertical="top", wrap_text=True)
    ws.cell(note_row + 1, 1).border = border
    ws.row_dimensions[note_row + 1].height = 64
    widths(ws, {"A": 8, "B": 13, "C": 18, "D": 32, "E": 54, "F": 11, "G": 11, "H": 16, "I": 18, "J": 36})
    ws.freeze_panes = "A8"


def write_prompts(wb):
    ws = wb.create_sheet("04_Prompt_AI")
    setup_sheet(ws)
    add_logo(ws, "A1", 150)
    title(ws, "PROMPT MẪU DÙNG VỚI FILE CHUẨN", "C1:H1")
    headers = ["Tên prompt", "Nội dung"]
    for c, value in enumerate(headers, start=1):
        ws.cell(4, c).value = value
    header(ws, 4, 1, 2)
    prompts = [
        ("Lập báo giá từ file chuẩn", "Dựa vào file Mau_Chuan_Bao_Gia_Phan_Mem.xlsx, hãy lập báo giá cho nhu cầu: [điền nhu cầu]. Dùng sheet 01_Dinh_Muc_Chuan để lấy giá, ưu tiên mức giá tiêu chuẩn, không hỏi lại, tự giả định nếu thiếu thông tin."),
        ("Xuất JSON cho AI", "Hãy đọc sheet 01_Dinh_Muc_Chuan, 02_Nhu_Cau_Mau và 00_Cau_Hinh rồi xuất thành JSON để AI/script dễ đọc."),
        ("Xuất báo giá", "Tạo báo giá theo đúng layout sheet 03_Bao_Gia_Mau, chỉ xuất ra file Excel, giữ cùng màu sắc, bố cục và cách trình bày."),
    ]
    for r, row in enumerate(prompts, start=5):
        ws.cell(r, 1).value = row[0]
        ws.cell(r, 2).value = row[1]
    body(ws, 5, 7, 1, 2)
    add_table(ws, "BangPromptMau", "A4:B7")
    widths(ws, {"A": 26, "B": 120})


def build_template():
    data = load_data()
    wb = Workbook()
    write_config(wb, data)
    write_rates(wb, data)
    write_scenarios(wb, data)
    write_quote_template(wb, data)
    write_prompts(wb)
    for idx, ws in enumerate(wb.worksheets):
        ws.sheet_properties.tabColor = ["17365D", "1F4E78", "70AD47", "FFC000", "7030A0"][idx]
    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(SKILL_TEMPLATE)
    shutil.copy2(SKILL_TEMPLATE, ROOT_TEMPLATE)
    return SKILL_TEMPLATE, ROOT_TEMPLATE


if __name__ == "__main__":
    skill_path, root_path = build_template()
    print(skill_path.resolve())
    print(root_path.resolve())
