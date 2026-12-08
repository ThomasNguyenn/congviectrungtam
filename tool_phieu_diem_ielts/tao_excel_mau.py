#!/usr/bin/env python3
"""Tạo file Excel mẫu danh_sach_mau.xlsx để kiểm thử và nhập liệu hàng loạt."""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


def create_sample_excel(output_path: Path) -> None:
    """Tạo file Excel mẫu với định dạng rõ ràng và 4 dòng dữ liệu thử nghiệm."""
    wb = Workbook()
    ws = wb.active
    ws.title = "DanhSachDiem"

    headers = ["STT", "Họ và tên", "Listening", "Reading", "Writing", "Speaking", "Overall"]
    ws.append(headers)

    sample_rows = [
        [1, "Đặng Dương Phương Thảo", 3.0, 4.5, 4.0, 5.0, 4.0],
        [2, "Nguyễn Trần Minh Khôi", 6.5, 7.0, 6.0, 6.5, None],
        [3, "Trần Nguyễn Hoàng Phương Anh Thư", 5.5, 6.0, 5.0, 6.5, None],
        [4, "Lê Quốc Bảo", 4.5, 5.0, None, 4.5, None],
    ]
    for row in sample_rows:
        ws.append(row)

    header_fill = PatternFill(start_color="0A2958", end_color="0A2958", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11)
    thin_side = Side(style="thin", color="CCCCCC")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border

    for row_idx in range(2, len(sample_rows) + 2):
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            cell.border = cell_border
            if col_idx == 2:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if col_idx >= 3 and cell.value is not None:
                    cell.number_format = "0.0"

    column_widths = {"A": 8, "B": 38, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13}
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width

    ws.row_dimensions[1].height = 28
    for row_idx in range(2, len(sample_rows) + 2):
        ws.row_dimensions[row_idx].height = 22

    wb.save(output_path)
    print(f"Đã tạo file Excel mẫu: {output_path}")


if __name__ == "__main__":
    create_sample_excel(Path(__file__).resolve().parent / "danh_sach_mau.xlsx")
