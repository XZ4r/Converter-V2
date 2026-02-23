#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Konvertera Steg 2 – Borealis SAP4 (NYT FORMAT)

Input: Steg1-output (<...>_konverterad.xlsx), blad "Konverterad"
Output: <input>_steg2.xlsx i format som matchar Borealis "Worksheet Borealis Tidsrapportering"

Nyheter vs gamla Steg2:
- Kolumnnamn och extra kolumner: "Reference Doc", "Quantity/Cost", "Uom/Curr", "Vendor", "Service line" m.m.

Körning:
  python "Konvertera Steg 2 - Borealis SAP4 (v2).py" -i Test_konverterad.xlsx

Tips:
- Ändra konstanter nedan om Borealis byter PO/Vendor/Account assignment etc.
"""
import os
import argparse
from datetime import datetime, date, time, timedelta
from typing import Optional, List, Dict, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font


# ---------------- Konstanter / konfiguration ----------------
DEFAULT_SHEET_IN = "Konverterad"

# Dessa kommer ni ev. vilja ändra ibland:
PURCH_ORDER = "4560014356"            # Reference Doc (PO)
# OBS: I Borealis-mallen är "Ref Item / Cost type" ett 5-siffrigt värde med inledande nollor
# (t.ex. 00010, 00020 ...). Vi sätter detta per rad baserat på Service line.
ACCOUNT_ASSIGNMENT = "X"
ACCOUNT = ""                          # Ex: "613060" (om Borealis vill ha den) - lämnas tomt enligt nya exemplet

VENDOR = "70009278"
VENDOR_NAME = "ADDICI SECURITY AB"

# Service codes (matchar Borealis-mallen: korta koder utan inledande nollor)
SERVICE_NORMAL = "3000000"
SERVICE_OT1 = "3000002"
SERVICE_OTPH = "3000004"
SERVICE_EMERGENCY = "3001682"

DESC_NORMAL = "Normaltid inklusive restid + milersättn."
DESC_OT1 = "Övertid I"
DESC_OTPH = "Övertid storhelg"
DESC_EMERGENCY = "Emergency Order"

# Mallen för headers/format (lägg i mappen Rör ej)
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TEMPLATE = os.path.join(SCRIPT_DIR, "Rör ej", "Worksheet Borealis Tidsrapportering.xlsx")

# ---------------- Svenska helgdagar (dynamiskt per år) ----------------
def easter_sunday(year: int) -> date:
    """Anonymous Gregorian algorithm (Meeus/Jones/Butcher)."""
    a = year % 19
    b = year // 100
    c = year % 100
    d = b // 4
    e = b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19*a + b - d - g + 15) % 30
    i = c // 4
    k = c % 4
    l = (32 + 2*e + 2*i - h - k) % 7
    m = (a + 11*h + 22*l) // 451
    month = (h + l - 7*m + 114) // 31
    day = ((h + l - 7*m + 114) % 31) + 1
    return date(year, month, day)

def midsummer_day(year:int) -> date:
    # Lördag mellan 20–26 juni
    for d in range(20,27):
        dt = date(year,6,d)
        if dt.weekday()==5:
            return dt
    return date(year,6,20)

def all_saints_day(year:int) -> date:
    # Lördag mellan 31 okt – 6 nov
    for d in range(31, 32):
        dt = date(year,10,d)
        if dt.weekday()==5:
            return dt
    for d in range(1,7):
        dt = date(year,11,d)
        if dt.weekday()==5:
            return dt
    return date(year,11,1)

def swedish_public_holidays(year:int) -> set:
    es = easter_sunday(year)
    return {
        date(year,1,1),  # Nyårsdagen
        date(year,1,6),  # Trettondedag jul
        es - timedelta(days=2),   # Långfredag
        es,                        # Påskdagen
        es + timedelta(days=1),   # Annandag påsk
        date(year,5,1),           # Första maj
        es + timedelta(days=39),  # Kristi himmelsfärdsdag
        date(year,6,6),           # Nationaldagen
        midsummer_day(year),      # Midsommardagen
        all_saints_day(year),     # Alla helgons dag
        date(year,12,25),         # Juldagen
        date(year,12,26),         # Annandag jul
    }

def holiday_set_for_range(start_dt: pd.Timestamp, end_dt: pd.Timestamp) -> set:
    years = range(start_dt.year, end_dt.year+1)
    s=set()
    for y in years:
        s |= swedish_public_holidays(y)
    return s

# ---------------- Klassificera timmar ----------------
def categorize_hours(start: pd.Timestamp, end: pd.Timestamp, holidays: set) -> Tuple[float,float,float]:
    """
    Normaltid = vardagar 06-18 (ej helgdag)
    Overtime I = kväll/natt + helg (ej helgdag)
    Overtime Public Holidays = helgdag (hela dygnet)
    """
    norm_time = ot1_time = otph_time = 0.0
    current = start
    while current < end:
        next_point = min(current + pd.Timedelta(hours=1), end)
        duration = (next_point - current).total_seconds() / 3600.0

        cur_date = current.date()
        is_public_holiday = cur_date in holidays
        is_weekend = current.weekday() >= 5
        is_day = time(6) <= current.time() < time(18)

        if is_public_holiday:
            otph_time += duration
        elif is_weekend or not is_day:
            ot1_time += duration
        else:
            norm_time += duration

        current = next_point

    return round(norm_time, 2), round(ot1_time, 2), round(otph_time, 2)

# ---------------- IO ----------------
def choose_file_gui(title: str) -> Optional[str]:
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        path = filedialog.askopenfilename(title=title, filetypes=[("Excel files","*.xlsx *.xls")])
        root.update(); root.destroy()
        return path if path else None
    except Exception:
        return None

def parse_args():
    p=argparse.ArgumentParser(description="Steg 2: Skapa Borealis SAP4-import (nytt format).")
    p.add_argument("-i","--input", help="Steg1-output .xlsx (om utelämnad öppnas filväljare)")
    p.add_argument("-o","--output", help="Outputfil (default: <input>_steg2.xlsx)")
    p.add_argument("--sheet-in", default=DEFAULT_SHEET_IN, help=f"Blad i input (default: {DEFAULT_SHEET_IN})")
    p.add_argument("--template", default=DEFAULT_TEMPLATE, help="Excel-mall (headers) för nya formatet")
    return p.parse_args()

# ---------------- Transform ----------------
NEW_COLUMNS = [
    "Reference Doc","Ref Item / Cost type","Delivery Date","Item short text",
    "Outline 1","Outline 2","Outline 3","Outline 4",
    "Service","Service description","Quantity/Cost","Uom/Curr",
    "Service Info","External number","Account assignment","Account",
    "Order","Cost center","WBS","Network","Operation",
    "Vendor","Vendor name","Service line","Packaging Type","Product Category","Reference Document"
]

def build_rows(raw_df: pd.DataFrame) -> List[Dict]:
    # säkerställ datatyper
    raw_df = raw_df.copy()
    raw_df["Startdatum/-tid"] = pd.to_datetime(raw_df["Startdatum/-tid"], errors="coerce")
    raw_df["Slutdatum/-tid"] = pd.to_datetime(raw_df["Slutdatum/-tid"], errors="coerce")
    # Emergency kan komma som NaN/1.0 från Excel. Gör robust tolkning.
    def _is_emergency(x) -> int:
        if pd.isna(x):
            return 0
        # Stöd: 1, 1.0, "1", "1.0", True
        if isinstance(x, bool):
            return 1 if x else 0
        try:
            return 1 if int(float(str(x).strip().replace(",", "."))) == 1 else 0
        except Exception:
            return 1 if str(x).strip() == "1" else 0

    raw_df["Emergency"] = raw_df.get("Emergency", pd.Series([pd.NA] * len(raw_df))).apply(_is_emergency)

    start_min = raw_df["Startdatum/-tid"].min()
    end_max = raw_df["Slutdatum/-tid"].max()
    holidays = holiday_set_for_range(start_min, end_max)

    out=[]
    service_line_counter = 10

    for _, row in raw_df.iterrows():
        start = row["Startdatum/-tid"]
        end = row["Slutdatum/-tid"]
        if pd.isna(start) or pd.isna(end) or end <= start:
            continue

        norm, ot1, otph = categorize_hours(start, end, holidays)

        # Delivery Date i nya mallen verkar vara dd.mm.yyyy (titta på exemplet)
        delivery_date = start.strftime("%d.%m.%Y")

        external_number = f"{start.strftime('%Y-%m-%d')} - {row['Förnamn']} {row['Efternamn']}"
        item_short = f"Safety guard - {row['Vakttyp']}"
        service_info = row.get("Kommentar", "")

        order_num = "" if pd.isna(row.get("Ordernummer")) else str(row.get("Ordernummer"))
        # gammal logik: 8 siffror = Order, annars Cost center
        order_value = order_num if len(order_num) == 8 and order_num.isdigit() else ""
        cost_center_value = "" if order_value else order_num

        def add_line(service_code, desc, qty, item_short_override=None):
            nonlocal service_line_counter
            if qty <= 0:
                return
            # Ref Item / Cost type ska matcha Borealis-mallen: 00010, 00020, ...
            ref_item = f"{service_line_counter:05d}"
            out.append({
                "Reference Doc": PURCH_ORDER,
                "Ref Item / Cost type": ref_item,
                "Delivery Date": delivery_date,
                "Item short text": item_short_override or item_short,
                "Outline 1": "",
                "Outline 2": "",
                "Outline 3": "",
                "Outline 4": "",
                "Service": service_code,
                "Service description": desc,
                "Quantity/Cost": round(float(qty), 3),
                "Uom/Curr": "H",
                "Service Info": service_info,
                "External number": external_number,
                "Account assignment": ACCOUNT_ASSIGNMENT,
                "Account": ACCOUNT,
                "Order": order_value,
                "Cost center": cost_center_value,
                "WBS": "",
                "Network": "",
                "Operation": "",
                "Vendor": VENDOR,
                "Vendor name": VENDOR_NAME,
                "Service line": f"{service_line_counter:010d}",
                "Packaging Type": "",
                "Product Category": "",
                "Reference Document": "",
            })
            service_line_counter += 10

        if row["Emergency"] == 1:
            total_hours = norm + ot1 + otph
            add_line(SERVICE_EMERGENCY, DESC_EMERGENCY, total_hours, item_short_override=f"Emergency - {row['Vakttyp']}")
        else:
            add_line(SERVICE_NORMAL, DESC_NORMAL, norm)
            add_line(SERVICE_OT1, DESC_OT1, ot1)
            add_line(SERVICE_OTPH, DESC_OTPH, otph)

    return out

def _copy_cell_style(src, dst):
    """Kopiera format 1:1 (font, fill, border, alignment, number_format osv)."""
    from copy import copy
    dst._style = copy(src._style)
    dst.number_format = src.number_format
    dst.font = copy(src.font)
    dst.fill = copy(src.fill)
    dst.border = copy(src.border)
    dst.alignment = copy(src.alignment)
    dst.protection = copy(src.protection)
    dst.comment = None


def write_with_template(rows: List[Dict], template_path: str, output_path: str) -> None:
    # Ladda mall (för rätt headers + exakt format). Om den saknas, skapa ny wb med headers (Arial).
    if os.path.exists(template_path):
        wb = load_workbook(template_path)
        ws = wb.active

        # Säkerställ att vi har minst 2 rader i mallen (rad 1 = rubriker, rad 2 = exempelrad med rätt format)
        if ws.max_row < 2:
            ws.append([None] * len(NEW_COLUMNS))

        style_row_idx = 2  # rad som vi kopierar format ifrån

        # Ta bort alla rader under style-raden (så vi får en ren output)
        if ws.max_row > style_row_idx:
            ws.delete_rows(style_row_idx + 1, ws.max_row - style_row_idx)

        # Rensa värden på style-raden (behåll format)
        for c in range(1, len(NEW_COLUMNS) + 1):
            ws.cell(style_row_idx, c).value = None

    else:
        from openpyxl import Workbook
        from openpyxl.styles import Font
        wb = Workbook()
        ws = wb.active
        ws.append(NEW_COLUMNS)
        ws.append([None] * len(NEW_COLUMNS))  # style-rad
        style_row_idx = 2
        # Arial som default om ingen mall finns
        for c in range(1, len(NEW_COLUMNS) + 1):
            ws.cell(1, c).font = Font(name="Arial", size=11, bold=True)
            ws.cell(style_row_idx, c).font = Font(name="Arial", size=11)

    # Skriv data: första raden skriver vi direkt på style-raden (som redan har korrekt format i mallen)
    for r_idx, row in enumerate(rows, start=0):
        target_row = style_row_idx + r_idx

        if target_row > style_row_idx:
            ws.insert_rows(target_row)
            # kopiera format från style-raden (rad 2) till den nya raden
            for c in range(1, len(NEW_COLUMNS) + 1):
                _copy_cell_style(ws.cell(style_row_idx, c), ws.cell(target_row, c))

        for c_idx, key in enumerate(NEW_COLUMNS, start=1):
            ws.cell(target_row, c_idx, value=row.get(key, ""))

    wb.save(output_path)
def main():
    args = parse_args()
    input_path = args.input or choose_file_gui("Välj Steg 1-fil (_konverterad.xlsx)")
    if not input_path:
        raise SystemExit("Ingen fil vald. Avslutar.")
    input_path = os.path.abspath(os.path.expanduser(input_path))

    raw_df = pd.read_excel(input_path, sheet_name=args.sheet_in, engine="openpyxl")

    rows = build_rows(raw_df)

    if not rows:
        raise SystemExit("Inga rader skapades (kontrollera datum/tid-kolumner).")

    base, ext = os.path.splitext(input_path)
    output_path = os.path.abspath(os.path.expanduser(args.output)) if args.output else f"{base}_steg2.xlsx"

    write_with_template(rows, args.template, output_path)
    print(f"✅ Skapade SAP4-fil: {output_path} (rader: {len(rows)})")

if __name__ == "__main__":
    main()