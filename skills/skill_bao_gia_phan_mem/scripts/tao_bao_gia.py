# -*- coding: utf-8 -*-
import argparse
import json
import re
import unicodedata
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

from xuat_json_tu_template import export_json


ROOT = Path(__file__).resolve().parents[1]
PROJECT_ROOT = ROOT.parent.parent
DEFAULT_TEMPLATE = PROJECT_ROOT / "Mau_Chuan_Bao_Gia_Phan_Mem.xlsx"
FALLBACK_TEMPLATE = ROOT / "templates" / "Mau_Chuan_Bao_Gia_Phan_Mem.xlsx"
DATA_PATH = ROOT / "references" / "dinh_muc_bao_gia.json"
LOGO = ROOT / "assets" / "logo.png"

NAVY = "0F172A"
BLUE = "1D4ED8"
TEAL = "0F766E"
GREEN = "DCFCE7"
YELLOW = "FEF3C7"
BORDER = "CBD5E1"
TEXT = "111827"
MUTED = "475569"
CURRENCY_FMT = '#,##0 "đ"'

thin = Side(style="thin", color=BORDER)
medium_teal = Side(style="medium", color=TEAL)
border = Border(left=thin, right=thin, top=thin, bottom=thin)


def strip_accents(value):
    text = unicodedata.normalize("NFD", value or "")
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    return text.replace("đ", "d").replace("Đ", "D").lower()


def slugify(value):
    text = strip_accents(value)
    text = re.sub(r"[^a-z0-9]+", "_", text).strip("_")
    return text[:55] or "bao_gia"


def money(value):
    return f"{int(round(value)):,.0f} đ".replace(",", ".")


def template_path(path=None):
    if path:
        return Path(path)
    if DEFAULT_TEMPLATE.exists():
        return DEFAULT_TEMPLATE
    return FALLBACK_TEMPLATE


def load_data(path):
    export_json(path, DATA_PATH)
    return json.loads(DATA_PATH.read_text(encoding="utf-8"))


def normalize_level(value):
    raw = strip_accents(value or "tiêu chuẩn")
    if "nang" in raw:
        return "nang_cao", "Nâng cao"
    if "co ban" in raw:
        return "co_ban", "Cơ bản"
    return "tieu_chuan", "Tiêu chuẩn"


def pick_scenario(data, ma_nhu_cau, nhu_cau, muc_gia):
    samples = data["nhu_cau_mau"]
    if ma_nhu_cau:
        for sample in samples:
            if str(sample["ma"]).lower() == ma_nhu_cau.lower():
                picked = dict(sample)
                if muc_gia:
                    picked["muc_gia"] = muc_gia
                return picked
        raise SystemExit(f"Không tìm thấy mã nhu cầu: {ma_nhu_cau}")

    if not nhu_cau:
        return dict(samples[0])

    text = strip_accents(nhu_cau)
    rules = [
        (["chatbot", "tai lieu", "hoi dap", "ai"], "NC05"),
        (["ban hang", "sale", "crm", "bao gia"], "NC01"),
        (["website", "trang web", "gioi thieu"], "NC02"),
        (["kho", "ton kho", "nhap kho", "xuat kho"], "NC03"),
        (["google sheet", "excel", "bao cao", "email", "zalo"], "NC04"),
    ]
    for keywords, code in rules:
        if any(keyword in text for keyword in keywords):
            for sample in samples:
                if sample["ma"] == code:
                    picked = dict(sample)
                    picked["nhu_cau"] = nhu_cau
                    if muc_gia:
                        picked["muc_gia"] = muc_gia
                    return picked

    picked = dict(samples[0])
    picked["nhu_cau"] = nhu_cau
    picked["ghi_chu"] = "Tự giả định theo mô hình phần mềm nội bộ quy mô nhỏ đến vừa."
    if muc_gia:
        picked["muc_gia"] = muc_gia
    return picked


def build_rows(data, scenario, level_key):
    by_code = {item["ma"]: item for item in data["dinh_muc"]}
    rows = []
    for idx, code in enumerate(scenario["hang_muc"], start=1):
        item = by_code[code]
        qty = 2 if code == "DM21" and "sale" in strip_accents(scenario["nhu_cau"]) else 1
        unit = item[f"gia_{level_key}"]
        rows.append({
            "stt": idx,
            "ma": item["ma"],
            "nhom": item["nhom"],
            "hang_muc": item["hang_muc"],
            "mo_ta": item["mo_ta"],
            "dvt": item["don_vi_tinh"],
            "so_luong": qty,
            "don_gia": unit,
            "thanh_tien": qty * unit,
            "ghi_chu": item["goi_y"],
        })
    return rows


def copy_row_style(ws, src_row, dst_row, max_col=10):
    for col in range(1, max_col + 1):
        src = ws.cell(src_row, col)
        dst = ws.cell(dst_row, col)
        if src.has_style:
            dst._style = copy(src._style)
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format
        dst.protection = copy(src.protection)
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height


def snapshot_cell_style(cell):
    return {
        "style": copy(cell._style),
        "font": copy(cell.font),
        "fill": copy(cell.fill),
        "border": copy(cell.border),
        "alignment": copy(cell.alignment),
        "number_format": cell.number_format,
        "protection": copy(cell.protection),
    }


def apply_cell_snapshot(cell, style):
    cell._style = copy(style["style"])
    cell.font = copy(style["font"])
    cell.fill = copy(style["fill"])
    cell.border = copy(style["border"])
    cell.alignment = copy(style["alignment"])
    cell.number_format = style["number_format"]
    cell.protection = copy(style["protection"])


def snapshot_row_style(ws, row, max_col=10):
    return {
        "height": ws.row_dimensions[row].height,
        "cells": [snapshot_cell_style(ws.cell(row, col)) for col in range(1, max_col + 1)],
    }


def apply_row_snapshot(ws, row, snapshot):
    ws.row_dimensions[row].height = snapshot["height"]
    for col, style in enumerate(snapshot["cells"], start=1):
        apply_cell_snapshot(ws.cell(row, col), style)


def find_table_end(ws, table_name, default_end=16):
    table = ws.tables.get(table_name)
    if not table:
        return default_end
    return int(re.findall(r"\d+", table.ref.split(":")[1])[0])


def apply_cell_style(cell, fill=None, bold=False, color=TEXT, align="left", number_format=None):
    cell.font = Font(name="Calibri", size=10, bold=bold, color=color)
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="top", wrap_text=True)
    if number_format:
        cell.number_format = number_format


def write_summary(ws, start_row, quote_start, end_row, vat_rate):
    labels = [
        ("Tạm tính", f"=SUM(I{quote_start}:I{end_row})", YELLOW),
        ("Chiết khấu", 0, YELLOW),
        (f"VAT {int(vat_rate * 100)}%", f"=(I{start_row}-I{start_row + 1})*{vat_rate}", YELLOW),
        ("Tổng thanh toán", f"=I{start_row}-I{start_row + 1}+I{start_row + 2}", GREEN),
    ]
    for offset, (label, value, fill) in enumerate(labels):
        row = start_row + offset
        ws.cell(row, 8).value = label
        ws.cell(row, 9).value = value
        ws.cell(row, 9).number_format = CURRENCY_FMT


def write_payment_and_notes(ws, start_row, data, scenario):
    ws.cell(start_row, 1).value = "Tiến độ thanh toán"

    headers = ["Đợt", "Tỷ lệ", "Nội dung"]
    for col, value in enumerate(headers, start=1):
        ws.cell(start_row + 1, col).value = value
    for offset, payment in enumerate(data["thanh_toan"], start=2):
        row = start_row + offset
        ws.cell(row, 1).value = payment["dot"]
        ws.cell(row, 2).value = payment["ty_le"]
        ws.cell(row, 3).value = payment["noi_dung"]
        ws.cell(row, 2).number_format = "0%"

    note_row = start_row + max(6, len(data["thanh_toan"]) + 3)
    ws.cell(note_row, 1).value = "Ghi chú phạm vi và điều khoản"

    ws.cell(note_row + 1, 1).value = " ".join(data["dieu_khoan"]) + " " + scenario.get("ghi_chu", "")


def unmerge_dynamic_ranges(ws, min_row=8):
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_row >= min_row:
            ws.unmerge_cells(str(merged_range))


def reset_dynamic_quote_section(ws, start_row, note_row):
    ws.merged_cells.ranges = {
        merged_range for merged_range in ws.merged_cells.ranges
        if merged_range.min_row < 8
    }
    for row in range(start_row, note_row + 4):
        for col in range(1, 11):
            ws.cell(row, col).value = None


def merge_dynamic_quote_section(ws, summary_row, note_row):
    ws.merge_cells(start_row=summary_row, start_column=1, end_row=summary_row, end_column=3)
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=10)
    ws.merge_cells(start_row=note_row + 1, start_column=1, end_row=note_row + 3, end_column=10)


def export_excel(out_path, tpl_path, data, scenario, rows, level_label, vat_rate, quote_code, customer_name):
    wb = load_workbook(tpl_path)
    ws = wb["03_Bao_Gia_Mau"]
    ws.title = "Bao_Gia"
    old_end = find_table_end(ws, "BangBaoGiaMau")
    quote_start = 8
    old_summary_row = old_end + 2
    old_note_row = old_summary_row + max(6, len(data["thanh_toan"]) + 3)
    dynamic_style_rows = [
        snapshot_row_style(ws, row, 10)
        for row in range(old_summary_row, old_note_row + 4)
    ]
    unmerge_dynamic_ranges(ws, quote_start)
    for sheet_name in list(wb.sheetnames):
        if sheet_name != "Bao_Gia":
            del wb[sheet_name]

    for name in list(ws.tables):
        del ws.tables[name]

    template_style_row = quote_start
    template_styles = []
    for col in range(1, 11):
        src = ws.cell(template_style_row, col)
        template_styles.append({
            "style": copy(src._style),
            "font": copy(src.font),
            "fill": copy(src.fill),
            "border": copy(src.border),
            "alignment": copy(src.alignment),
            "number_format": src.number_format,
        })

    ws.delete_rows(quote_start, old_end - quote_start + 1)
    ws.insert_rows(quote_start, len(rows))

    ws["B3"] = customer_name
    ws["B4"] = scenario["nhu_cau"]
    ws["B5"] = level_label
    ws["C1"] = "BÁO GIÁ DỊCH VỤ VIẾT PHẦN MỀM"
    ws["F3"] = quote_code
    ws["F4"] = datetime.now().strftime("%d/%m/%Y")
    ws["F5"] = "15 ngày"
    if ws.max_column >= 10:
        ws["H3"] = data["don_vi_bao_gia"]["ten"]
        ws["H4"] = data["don_vi_bao_gia"].get("nguoi_lap", "")
        ws["H5"] = data["don_vi_bao_gia"].get("dia_chi", "")

    for r, item in enumerate(rows, start=quote_start):
        values = [
            item["stt"], item["ma"], item["nhom"], item["hang_muc"], item["mo_ta"],
            item["dvt"], item["so_luong"], item["don_gia"], f"=G{r}*H{r}", item["ghi_chu"],
        ]
        for c, value in enumerate(values, start=1):
            cell = ws.cell(r, c)
            style = template_styles[c - 1]
            cell._style = copy(style["style"])
            cell.font = copy(style["font"])
            cell.fill = copy(style["fill"])
            cell.border = copy(style["border"])
            cell.alignment = copy(style["alignment"])
            cell.number_format = style["number_format"]
            cell.value = value
        ws.cell(r, 8).number_format = CURRENCY_FMT
        ws.cell(r, 9).number_format = CURRENCY_FMT

    end_row = quote_start + len(rows) - 1
    table = Table(displayName="BangBaoGia", ref=f"A7:J{end_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True, showColumnStripes=False)
    ws.add_table(table)

    summary_row = end_row + 2
    note_row = summary_row + max(6, len(data["thanh_toan"]) + 3)
    reset_dynamic_quote_section(ws, summary_row, note_row)
    for offset, row_style in enumerate(dynamic_style_rows):
        apply_row_snapshot(ws, summary_row + offset, row_style)
    merge_dynamic_quote_section(ws, summary_row, note_row)
    write_summary(ws, summary_row, quote_start, end_row, vat_rate)
    write_payment_and_notes(ws, summary_row, data, scenario)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def main():
    parser = argparse.ArgumentParser(description="Tạo báo giá Excel từ file mẫu chuẩn.")
    parser.add_argument("--template", default=None, help="File Mau_Chuan_Bao_Gia_Phan_Mem.xlsx đã chỉnh sửa.")
    parser.add_argument("--nhu-cau", help="Nhu cầu cần lập báo giá.")
    parser.add_argument("--ma-nhu-cau", help="Mã nhu cầu mẫu, ví dụ NC01.")
    parser.add_argument("--muc-gia", default=None, help="cơ bản, tiêu chuẩn hoặc nâng cao.")
    parser.add_argument("--out-dir", default=str(PROJECT_ROOT / "outputs" / "bao_gia"), help="Thư mục xuất file.")
    parser.add_argument("--ma-bao-gia", default=None, help="Mã báo giá tùy chọn.")
    parser.add_argument("--khach-hang", default="Khách hàng demo", help="Tên khách hàng hiển thị trên báo giá.")
    parser.add_argument("--vat", type=float, default=0.10, help="Tỷ lệ VAT, mặc định 0.10.")
    args = parser.parse_args()

    tpl = template_path(args.template)
    data = load_data(tpl)
    scenario = pick_scenario(data, args.ma_nhu_cau, args.nhu_cau, args.muc_gia)
    level_key, level_label = normalize_level(args.muc_gia or scenario.get("muc_gia"))
    rows = build_rows(data, scenario, level_key)

    quote_code = args.ma_bao_gia or f"BG-DEMO-{datetime.now().strftime('%Y%m%d-%H%M')}"
    base = f"{quote_code}_{slugify(scenario['nhu_cau'])}"
    out_dir = Path(args.out_dir)
    xlsx_path = out_dir / f"{base}.xlsx"

    export_excel(xlsx_path, tpl, data, scenario, rows, level_label, args.vat, quote_code, args.khach_hang)
    print(f"Template: {tpl.resolve()}")
    print(f"Excel: {xlsx_path.resolve()}")


if __name__ == "__main__":
    main()
