# -*- coding: utf-8 -*-
import argparse
import json
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
PROJECT_ROOT = ROOT.parent.parent
DEFAULT_TEMPLATE = PROJECT_ROOT / "Mau_Chuan_Bao_Gia_Phan_Mem.xlsx"
DEFAULT_JSON = ROOT / "references" / "dinh_muc_bao_gia.json"


def value(ws, cell, default=""):
    v = ws[cell].value
    return default if v is None else v


def read_rows(ws, start_row, max_col):
    row = start_row
    while True:
        first = ws.cell(row, 1).value
        if first in (None, ""):
            break
        yield [ws.cell(row, col).value for col in range(1, max_col + 1)]
        row += 1


def export_json(template_path, out_path):
    wb = load_workbook(template_path, data_only=True)
    config = wb["00_Cau_Hinh"]
    rates = wb["01_Dinh_Muc_Chuan"]
    scenarios = wb["02_Nhu_Cau_Mau"]

    data = {
        "don_vi_bao_gia": {
            "ten": value(config, "B5"),
            "dia_chi": value(config, "B6"),
            "nguoi_lap": value(config, "B7"),
        },
        "dinh_muc": [],
        "nhu_cau_mau": [],
        "thanh_toan": [],
        "dieu_khoan": [],
    }

    for row in read_rows(rates, 5, 9):
        data["dinh_muc"].append({
            "ma": row[0],
            "nhom": row[1],
            "hang_muc": row[2],
            "don_vi_tinh": row[3],
            "gia_co_ban": int(row[4] or 0),
            "gia_tieu_chuan": int(row[5] or 0),
            "gia_nang_cao": int(row[6] or 0),
            "mo_ta": row[7] or "",
            "goi_y": row[8] or "",
        })

    for row in read_rows(scenarios, 5, 5):
        codes = [code.strip() for code in str(row[3] or "").split(",") if code.strip()]
        data["nhu_cau_mau"].append({
            "ma": row[0],
            "nhu_cau": row[1],
            "muc_gia": row[2] or "tiêu chuẩn",
            "hang_muc": codes,
            "ghi_chu": row[4] or "",
        })

    for row in range(6, 30):
        dot = config.cell(row, 4).value
        if not dot:
            break
        data["thanh_toan"].append({
            "dot": dot,
            "ty_le": float(config.cell(row, 5).value or 0),
            "noi_dung": config.cell(row, 6).value or "",
        })

    for row in range(16, 80):
        note = config.cell(row, 2).value
        if not note:
            break
        data["dieu_khoan"].append(note)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return out_path


def main():
    parser = argparse.ArgumentParser(description="Xuất JSON từ file mẫu chuẩn báo giá.")
    parser.add_argument("--template", default=str(DEFAULT_TEMPLATE), help="File Mau_Chuan_Bao_Gia_Phan_Mem.xlsx")
    parser.add_argument("--out", default=str(DEFAULT_JSON), help="File JSON đầu ra")
    args = parser.parse_args()
    path = export_json(Path(args.template), Path(args.out))
    print(path.resolve())


if __name__ == "__main__":
    main()
