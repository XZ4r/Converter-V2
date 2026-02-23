#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Konvertera Steg 3 – Uträkning (visuell sammanställning)

Input: Steg2-output (nytt format), lägger till en flik "Fakturering"
Output: sparar en kopia med suffix _uträknat.xlsx

Körning:
  python "Konvertera Steg 3 - Uträkning (v2).py" -i <fil>_steg2.xlsx
"""
import os
import argparse

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

# Priser (uppdatera vid behov)
rates = {
    "Normaltid": 471.00,
    "Overtime I": 649.00,
    "Overtime Public Holidays": 748.00,
    "Emergency Order": 150.00
}

def parse_args():
    p=argparse.ArgumentParser(description="Steg 3: Skapa faktureringsflik.")
    p.add_argument("-i","--input", help="Steg2-output .xlsx (om utelämnad öppnas filväljare)")
    p.add_argument("-o","--output", help="Outputfil (default: <input>_uträknat.xlsx)")
    return p.parse_args()

def choose_file_gui(title: str):
    try:
        import tkinter as tk
        from tkinter import filedialog
        root=tk.Tk(); root.withdraw()
        path=filedialog.askopenfilename(title=title, filetypes=[("Excel files","*.xlsx *.xls")])
        root.update(); root.destroy()
        return path if path else None
    except Exception:
        return None

def get_category(desc: str):
    desc = "" if pd.isna(desc) else str(desc)
    if "Normaltid" in desc:
        return "Normaltid"
    if "Övertid I" in desc:
        return "Overtime I"
    if "storhelg" in desc.lower():
        return "Overtime Public Holidays"
    if "Emergency" in desc:
        return "Emergency Order"
    return None

def main():
    args=parse_args()
    input_path=args.input or choose_file_gui("Välj Steg 2-fil (_steg2.xlsx)")
    if not input_path:
        raise SystemExit("Ingen fil vald. Avslutar.")
    input_path=os.path.abspath(os.path.expanduser(input_path))

    wb = load_workbook(input_path)
    ws = wb.active

    data = ws.values
    columns = next(data)
    df = pd.DataFrame(data, columns=columns)

    # Anpassning: nya Steg2 har Quantity/Cost istället för Quantity
    qty_col = "Quantity/Cost" if "Quantity/Cost" in df.columns else "Quantity"
    ext_col = "External number"
    desc_col = "Service description"

    if qty_col not in df.columns or ext_col not in df.columns or desc_col not in df.columns:
        raise SystemExit(f"Saknar förväntade kolumner. Hittade: {list(df.columns)}")

    # Ta bort ev tidigare Fakturering-flik
    if "Fakturering" in wb.sheetnames:
        del wb["Fakturering"]
    calc_ws = wb.create_sheet(title="Fakturering")

    df["Kategori"] = df[desc_col].apply(get_category)
    df["Pris"] = df["Kategori"].apply(lambda x: rates.get(x, 0))
    df["Summa"] = df[qty_col] * df["Pris"]
    df["Namn"] = df[ext_col].apply(lambda x: " ".join(str(x).split(" - ")[1:]) if pd.notna(x) else "")

    # --- Summering per kategori ---
    summary = (df.dropna(subset=["Kategori"])
                 .groupby("Kategori")[qty_col].sum()
                 .reindex(["Normaltid","Overtime I","Overtime Public Holidays","Emergency Order"])
                 .fillna(0))

    headers = ["Kategori", "Totala timmar", "Pris per timme", "Summa"]
    for col_idx, header in enumerate(headers, start=1):
        cell = calc_ws.cell(row=1, column=col_idx, value=header)
        cell.font = Font(bold=True)

    row_idx = 2
    total_amount = 0
    for category, hours in summary.items():
        rate = rates.get(category, 0)
        amount = float(hours) * rate
        total_amount += amount
        calc_ws.cell(row=row_idx, column=1, value=category)
        calc_ws.cell(row=row_idx, column=2, value=float(hours))
        calc_ws.cell(row=row_idx, column=3, value=rate)
        calc_ws.cell(row=row_idx, column=4, value=amount)
        calc_ws.cell(row=row_idx, column=3).number_format = '#,##0.00 "kr"'
        calc_ws.cell(row=row_idx, column=4).number_format = '#,##0.00 "kr"'
        row_idx += 1

    # Totalsumma för summering
    calc_ws.cell(row=row_idx, column=3, value="Totalt:")
    calc_ws.cell(row=row_idx, column=4, value=total_amount)
    calc_ws.cell(row=row_idx, column=4).number_format = '#,##0.00 "kr"'
    for c in (3,4):
        calc_ws.cell(row=row_idx, column=c).font = Font(bold=True)
        calc_ws.cell(row=row_idx, column=c).fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    row_idx += 2

    # --- Detaljerad gruppering per person ---
    detail_headers = ["Namn", "Kategori", "Totala timmar", "Pris per timme", "Summa"]
    for col_idx, header in enumerate(detail_headers, start=1):
        cell = calc_ws.cell(row=row_idx, column=col_idx, value=header)
        cell.font = Font(bold=True)
    row_idx += 1

    grouped = (df.dropna(subset=["Kategori"])
                 .groupby(["Namn","Kategori"])
                 .agg(Timmar=(qty_col,"sum"),
                      Pris=("Pris","first"),
                      Summa=("Summa","sum"))
                 .reset_index()
                 .sort_values(by=["Namn","Kategori"]))

    current_name = None
    subtotal = 0.0

    for _, r in grouped.iterrows():
        name = r["Namn"]
        if current_name and name != current_name:
            # Subtotal för föregående person
            calc_ws.cell(row=row_idx, column=4, value="Subtotal:")
            calc_ws.cell(row=row_idx, column=5, value=subtotal)
            calc_ws.cell(row=row_idx, column=5).number_format = '#,##0.00 "kr"'
            for c in (4,5):
                calc_ws.cell(row=row_idx, column=c).font = Font(bold=True)
                calc_ws.cell(row=row_idx, column=c).fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
            row_idx += 2
            subtotal = 0.0

        current_name = name
        subtotal += float(r["Summa"])

        calc_ws.cell(row=row_idx, column=1, value=name)
        calc_ws.cell(row=row_idx, column=2, value=r["Kategori"])
        calc_ws.cell(row=row_idx, column=3, value=float(r["Timmar"]))
        calc_ws.cell(row=row_idx, column=4, value=float(r["Pris"]))
        calc_ws.cell(row=row_idx, column=5, value=float(r["Summa"]))
        calc_ws.cell(row=row_idx, column=4).number_format = '#,##0.00 "kr"'
        calc_ws.cell(row=row_idx, column=5).number_format = '#,##0.00 "kr"'
        row_idx += 1

    # Subtotal sista personen
    calc_ws.cell(row=row_idx, column=4, value="Subtotal:")
    calc_ws.cell(row=row_idx, column=5, value=subtotal)
    calc_ws.cell(row=row_idx, column=5).number_format = '#,##0.00 "kr"'
    for c in (4,5):
        calc_ws.cell(row=row_idx, column=c).font = Font(bold=True)
        calc_ws.cell(row=row_idx, column=c).fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
    row_idx += 2

    # Totalt alla
    calc_ws.cell(row=row_idx, column=4, value="Totalt:")
    calc_ws.cell(row=row_idx, column=5, value=float(grouped["Summa"].sum()))
    calc_ws.cell(row=row_idx, column=5).number_format = '#,##0.00 "kr"'
    for c in (4,5):
        calc_ws.cell(row=row_idx, column=c).font = Font(bold=True)
        calc_ws.cell(row=row_idx, column=c).fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # Justera kolumnbredd
    for col in range(1, 6):
        calc_ws.column_dimensions[chr(64+col)].width = 20

    # Output
    base, ext = os.path.splitext(input_path)
    output_path = os.path.abspath(os.path.expanduser(args.output)) if args.output else f"{base}_uträknat{ext}"
    wb.save(output_path)
    print(f"✅ Ny fil skapad: {output_path}")

if __name__ == "__main__":
    main()
