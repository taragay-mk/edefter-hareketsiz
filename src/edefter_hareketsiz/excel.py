"""Bakiyeli hareketsizler (Pivot + Detay) ve sıfır bakiyeli atıl cariler Excel üreticisi."""

from __future__ import annotations

from pathlib import Path

import pandas as pd


def export_zero_balance_excel(file_path: Path, df: pd.DataFrame) -> None:
    """Sıfır bakiyeli atıl cariler raporunu auto-fit genişliklerle yazar."""
    sheet_name = "Sıfır Bakiyeli Hesaplar"
    with pd.ExcelWriter(file_path, engine="xlsxwriter") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        workbook = writer.book
        worksheet = writer.sheets[sheet_name]

        money_fmt = workbook.add_format({"num_format": "#,##0.00"})
        center_fmt = workbook.add_format({"align": "center"})
        header_fmt = workbook.add_format(
            {"bold": True, "bg_color": "#1F4E5B", "font_color": "white", "border": 1}
        )

        for col_num, value in enumerate(df.columns.values):
            worksheet.write(0, col_num, value, header_fmt)

        for i, col in enumerate(df.columns):
            max_len = max(df[col].astype(str).map(len).max(), len(str(col))) + 4
            if col in ("Borç Toplamı", "Alacak Toplamı", "Kapanış Bakiyesi", "Geçmiş İşlem Hacmi"):
                worksheet.set_column(i, i, max_len, money_fmt)
            elif col in ("Son İşlem Tarihi", "Hareketsiz Gün", "Bakiye Karakteri"):
                worksheet.set_column(i, i, max_len, center_fmt)
            else:
                worksheet.set_column(i, i, max_len)


def export_bakiyeli_report_with_pivot(file_path: Path, df: pd.DataFrame) -> None:
    """Bakiyeli hareketsiz hesaplar için Pivot Görünüm + Detay Liste Excel dosyası üretir."""
    target_risk = (
        "12 aydır tahsil edilmeyen alacak. TTK/VUK 322-323 şüpheli alacak / zamanaşımı kontrolü."
    )
    df_pivot_data = df[df["Kalite Kontrol / Risk Notu"] == target_risk].copy()

    if df_pivot_data.empty:
        target_risk = str(df["Kalite Kontrol / Risk Notu"].value_counts().index[0])
        df_pivot_data = df[df["Kalite Kontrol / Risk Notu"] == target_risk].copy()

    pivot_cols = ["Hesap Kodu", "Hesap Adı", "Bakiye Karakteri", "Kapanış Bakiyesi"]
    df_pivot_view = df_pivot_data[pivot_cols].sort_values(by="Kapanış Bakiyesi", ascending=False)

    with pd.ExcelWriter(file_path, engine="xlsxwriter") as writer:
        workbook = writer.book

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
        for _, r in df_pivot_view.iterrows():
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
        df.to_excel(writer, sheet_name="Bakiyeli Hareketsizler", index=False)
        ws_data = writer.sheets["Bakiyeli Hareketsizler"]

        f_data_hdr = workbook.add_format(
            {"bold": True, "bg_color": "#1F497D", "font_color": "white", "border": 1}
        )
        for col_num, value in enumerate(df.columns.values):
            ws_data.write(0, col_num, value, f_data_hdr)

        money_fmt = workbook.add_format({"num_format": "#,##0.00"})
        center_fmt = workbook.add_format({"align": "center"})

        for i, col in enumerate(df.columns):
            max_len = max(df[col].astype(str).map(len).max(), len(str(col))) + 4
            if col in ("Borç Toplamı", "Alacak Toplamı", "Kapanış Bakiyesi"):
                ws_data.set_column(i, i, max_len, money_fmt)
            elif col in ("Son İşlem Tarihi", "Hareketsiz Gün", "Bakiye Karakteri"):
                ws_data.set_column(i, i, max_len, center_fmt)
            else:
                ws_data.set_column(i, i, max_len)

        ws_pivot.activate()
