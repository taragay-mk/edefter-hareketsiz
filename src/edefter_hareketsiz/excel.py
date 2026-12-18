"""Bakiyeli hareketsizler (Pivot + Detay) ve sıfır bakiyeli atıl cariler Excel üreticisi."""

from __future__ import annotations

from collections import Counter
from collections.abc import Sequence
from pathlib import Path
from typing import Any

import xlsxwriter

SIFIR_DEFAULT_COLUMNS = (
    "Hesap Kodu",
    "Hesap Adı",
    "Hesap Grubu",
    "Son İşlem Tarihi",
    "Hareketsiz Gün",
    "Geçmiş İşlem Hacmi",
    "Öneri",
)

BAKIYELI_DEFAULT_COLUMNS = (
    "Hesap Kodu",
    "Hesap Adı",
    "Son İşlem Tarihi",
    "Hareketsiz Gün",
    "Borç Toplamı",
    "Alacak Toplamı",
    "Kapanış Bakiyesi",
    "Bakiye Karakteri",
    "Kalite Kontrol / Risk Notu",
)


def export_zero_balance_excel(file_path: Path, rows: Sequence[dict[str, Any]]) -> None:
    """Sıfır bakiyeli atıl cariler raporunu auto-fit genişliklerle yazar."""
    sheet_name = "Sıfır Bakiyeli Hesaplar"
    columns = tuple(rows[0].keys()) if rows else SIFIR_DEFAULT_COLUMNS

    with xlsxwriter.Workbook(str(file_path)) as workbook:
        worksheet = workbook.add_worksheet(sheet_name)

        money_fmt = workbook.add_format({"num_format": "#,##0.00"})
        center_fmt = workbook.add_format({"align": "center"})
        header_fmt = workbook.add_format(
            {"bold": True, "bg_color": "#1F4E5B", "font_color": "white", "border": 1}
        )

        for col_num, value in enumerate(columns):
            worksheet.write(0, col_num, value, header_fmt)

        for row_idx, row in enumerate(rows, start=1):
            for col_idx, col in enumerate(columns):
                worksheet.write(row_idx, col_idx, row.get(col))

        for i, col in enumerate(columns):
            data_max = max((len(str(row.get(col, ""))) for row in rows), default=0)
            max_len = max(data_max, len(str(col))) + 4
            if col in ("Borç Toplamı", "Alacak Toplamı", "Kapanış Bakiyesi", "Geçmiş İşlem Hacmi"):
                worksheet.set_column(i, i, max_len, money_fmt)
            elif col in ("Son İşlem Tarihi", "Hareketsiz Gün", "Bakiye Karakteri"):
                worksheet.set_column(i, i, max_len, center_fmt)
            else:
                worksheet.set_column(i, i, max_len)


def export_bakiyeli_report_with_pivot(file_path: Path, rows: Sequence[dict[str, Any]]) -> None:
    """Bakiyeli hareketsiz hesaplar için Pivot Görünüm + Detay Liste Excel dosyası üretir."""
    columns = tuple(rows[0].keys()) if rows else BAKIYELI_DEFAULT_COLUMNS
    target_risk = (
        "12 aydır tahsil edilmeyen alacak. TTK/VUK 322-323 şüpheli alacak / zamanaşımı kontrolü."
    )
    pivot_rows = [r for r in rows if r["Kalite Kontrol / Risk Notu"] == target_risk]

    if not pivot_rows and rows:
        target_risk = Counter(str(r["Kalite Kontrol / Risk Notu"]) for r in rows).most_common(1)[0][
            0
        ]
        pivot_rows = [r for r in rows if str(r["Kalite Kontrol / Risk Notu"]) == target_risk]

    pivot_view = sorted(pivot_rows, key=lambda r: float(r["Kapanış Bakiyesi"]), reverse=True)

    with xlsxwriter.Workbook(str(file_path)) as workbook:
        f_filter_lbl = workbook.add_format({"font_name": "Calibri", "font_size": 11})
        f_filter_val = workbook.add_format({"border": 1, "font_name": "Calibri", "font_size": 11})
        f_header = workbook.add_format(
            {
                "bold": True,
                "font_name": "Calibri",
                "font_size": 11,
                "border": 1,
                "top": 2,
                "bottom": 2,
            }
        )
        f_header_num = workbook.add_format(
            {
                "bold": True,
                "font_name": "Calibri",
                "font_size": 11,
                "align": "right",
                "border": 1,
                "top": 2,
                "bottom": 2,
            }
        )
        f_cell_text = workbook.add_format({"border": 1, "font_name": "Calibri", "font_size": 11})
        f_cell_money = workbook.add_format(
            {"border": 1, "font_name": "Calibri", "font_size": 11, "num_format": "#,##0.00"}
        )
        f_total_lbl = workbook.add_format(
            {
                "bold": True,
                "font_name": "Calibri",
                "font_size": 11,
                "top": 2,
                "bottom": 2,
                "border": 1,
            }
        )
        f_total_val = workbook.add_format(
            {
                "bold": True,
                "font_name": "Calibri",
                "font_size": 11,
                "align": "right",
                "num_format": "#,##0.00",
                "top": 2,
                "bottom": 2,
                "border": 1,
            }
        )

        # 1. Sekme: Pivot Görünüm
        ws_pivot = workbook.add_worksheet("Pivot Görünüm")
        ws_pivot.write(0, 0, "Kalite Kontrol / Risk Notu", f_filter_lbl)
        ws_pivot.write(0, 1, target_risk, f_filter_val)

        headers = ["Hesap Kodu", "Hesap Adı", "Bakiye Karakteri", "Sum - Kapanış Bakiyesi"]
        for c_idx, h in enumerate(headers):
            ws_pivot.write(2, c_idx, h, f_header_num if c_idx == 3 else f_header)

        current_row = 3
        for r in pivot_view:
            ws_pivot.write(current_row, 0, str(r["Hesap Kodu"]), f_cell_text)
            ws_pivot.write(current_row, 1, str(r["Hesap Adı"]), f_cell_text)
            ws_pivot.write(current_row, 2, str(r["Bakiye Karakteri"]), f_cell_text)
            ws_pivot.write_number(current_row, 3, float(r["Kapanış Bakiyesi"]), f_cell_money)
            current_row += 1

        ws_pivot.write(current_row, 0, "Total Result", f_total_lbl)
        ws_pivot.write_blank(current_row, 1, None, f_total_lbl)
        ws_pivot.write_blank(current_row, 2, None, f_total_lbl)
        ws_pivot.write_formula(current_row, 3, f"=SUM(D4:D{current_row})", f_total_val)

        for c_idx, w in enumerate((16, 60, 18, 25)):
            ws_pivot.set_column(c_idx, c_idx, w)

        # 2. Sekme: Detaylı Bakiyeli Hesaplar
        ws_data = workbook.add_worksheet("Bakiyeli Hareketsizler")

        f_data_hdr = workbook.add_format(
            {"bold": True, "bg_color": "#1F497D", "font_color": "white", "border": 1}
        )
        for col_num, value in enumerate(columns):
            ws_data.write(0, col_num, value, f_data_hdr)

        for row_idx, row in enumerate(rows, start=1):
            for col_idx, col in enumerate(columns):
                ws_data.write(row_idx, col_idx, row.get(col))

        money_fmt = workbook.add_format({"num_format": "#,##0.00"})
        center_fmt = workbook.add_format({"align": "center"})

        for i, col in enumerate(columns):
            data_max = max((len(str(row.get(col, ""))) for row in rows), default=0)
            max_len = max(data_max, len(str(col))) + 4
            if col in ("Borç Toplamı", "Alacak Toplamı", "Kapanış Bakiyesi"):
                ws_data.set_column(i, i, max_len, money_fmt)
            elif col in ("Son İşlem Tarihi", "Hareketsiz Gün", "Bakiye Karakteri"):
                ws_data.set_column(i, i, max_len, center_fmt)
            else:
                ws_data.set_column(i, i, max_len)

        ws_pivot.activate()
