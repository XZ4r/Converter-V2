#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Konvertera Steg 1 – Addici rådata

Input: er egen Excel ("Test.xlsx"-typen) med blad "Submissions" (default)
Output: <input>_konverterad.xlsx med extra kolumner:
- Inconvincient hours (OB-timmar)  (18–06 vardagar + hela helgen)
- Emergency (tom/NA)  -> fyll 1 manuellt om det är sen beställning / emergency

Körning:
  python "Konvertera Steg 1 - Addici Rådata (v2).py" -i Test.xlsx
"""
import os
import sys
import argparse
from typing import List, Optional, Tuple
from datetime import datetime, time, timedelta

import pandas as pd


EXPECTED_COLS = [
    "Submission Date","Ordernummer","Förnamn","Efternamn",
    "Startdatum/-tid","Slutdatum/-tid","Vakttyp","Timmar",
    "Kalkylerad tid (dygn)","Kommentar"
]

TARGET_COLS = EXPECTED_COLS + ["Inconvincient hours","Emergency"]

SUMMARY_DIM_ALIASES = {
    "order": "Ordernummer",
    "fornamn": "Förnamn",
    "efternamn": "Efternamn",
    "vakttyp": "Vakttyp",
    "date": "Datum",
}

def choose_file_gui() -> Optional[str]:
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        path = filedialog.askopenfilename(
            title="Välj Addici Excel (Submissions)",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        root.update(); root.destroy()
        return path if path else None
    except Exception:
        return None

def choose_file_console() -> Optional[str]:
    files = [f for f in os.listdir(os.getcwd()) if f.lower().endswith((".xlsx", ".xls"))]
    if not files:
        print("Hittade inga .xlsx/.xls i aktuell mapp. Ange sökväg manuellt:")
        path = input("> ").strip().strip('"')
        return path or None
    print("Välj fil att konvertera:")
    for i, f in enumerate(files, 1):
        print(f"  {i}. {f}")
    choice = input("Nummer (eller ange sökväg): ").strip()
    if choice.isdigit():
        idx = int(choice) - 1
        if 0 <= idx < len(files):
            return os.path.abspath(files[idx])
    return choice if choice else None

def parse_args(argv: List[str]) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Steg 1: Lägg till OB + Emergency-kolumn.")
    p.add_argument("--input","-i",help="Sökväg till Addici Excel-fil (om utelämnad öppnas filväljare)")
    p.add_argument("--output","-o",help="Outputfil (default: <input>_konverterad.xlsx)")
    p.add_argument("--sheet-raw",default="Submissions",help="Bladnamn (default: Submissions)")
    p.add_argument("--no-summary",action="store_true",help="Skapa inte sammanställningsblad")
    p.add_argument("--summary-by",default="order,fornamn,efternamn,date,vakttyp",
                   help="Summeringsnycklar: order,fornamn,efternamn,vakttyp,date")
    return p.parse_args(argv)

def ensure_expected_columns(df: pd.DataFrame) -> None:
    missing = [c for c in EXPECTED_COLS if c not in df.columns]
    if missing:
        raise ValueError(f"Saknade kolumner i rådata: {missing}")

def calc_hours(row) -> float:
    v = row.get("Timmar")
    if pd.notna(v):
        try:
            return float(v)
        except Exception:
            pass
    start, end = row.get("Startdatum/-tid"), row.get("Slutdatum/-tid")
    if pd.notna(start) and pd.notna(end):
        return round((end-start).total_seconds()/3600.0,2)
    return float("nan")

def calc_days(row) -> float:
    v = row.get("Kalkylerad tid (dygn)")
    if pd.notna(v):
        try:
            return float(v)
        except Exception:
            pass
    hrs = row.get("Timmar")
    if pd.notna(hrs):
        return round(float(hrs)/24.0,2)
    return float("nan")

def _overlap_hours(a_start,a_end,b_start,b_end)->float:
    start = max(a_start,b_start); end = min(a_end,b_end)
    if end<=start:
        return 0.0
    return (end-start).total_seconds()/3600.0

def calc_inconv_hours(start: Optional[datetime], end: Optional[datetime]):
    """OB = 18–06 vardagar + hela helgen"""
    if pd.isna(start) or pd.isna(end):
        return pd.NA
    if end<=start:
        return pd.NA
    total=0.0
    day=start.date()
    while day<=end.date():
        wd = day.weekday()  # 0=mån … 6=sön
        if wd>=5:
            total += _overlap_hours(start,end,datetime.combine(day,time(0,0)),datetime.combine(day+timedelta(days=1),time(0,0)))
        else:
            total += _overlap_hours(start,end,datetime.combine(day,time(18,0)),datetime.combine(day+timedelta(days=1),time(0,0)))
            total += _overlap_hours(start,end,datetime.combine(day,time(0,0)),datetime.combine(day,time(6,0)))
        day+=timedelta(days=1)
    total=round(total,2)
    return total if total>0 else pd.NA

def build_summary(converted: pd.DataFrame, keys: List[str]) -> pd.DataFrame:
    df=converted.copy()
    if "Datum" not in df.columns:
        df["Datum"]=pd.to_datetime(df["Startdatum/-tid"], errors="coerce").dt.date
    group_cols=[SUMMARY_DIM_ALIASES[k] for k in keys]
    return (df.groupby(group_cols,dropna=False,as_index=False)["Timmar"]
              .sum().rename(columns={"Timmar":"Summa timmar"}))

def resolve_paths(args)->Tuple[str,str]:
    input_path=args.input or choose_file_gui() or choose_file_console()
    if not input_path:
        raise SystemExit("Ingen indatafil vald/angiven. Avslutar.")
    input_path=os.path.abspath(os.path.expanduser(input_path))
    if not os.path.exists(input_path):
        raise SystemExit(f"Hittar inte filen: {input_path}")
    output_path=os.path.abspath(os.path.expanduser(args.output)) if args.output else os.path.splitext(input_path)[0]+"_konverterad.xlsx"
    return input_path,output_path

def main(argv=None):
    args=parse_args(argv if argv is not None else sys.argv[1:])
    input_path,output_path=resolve_paths(args)
    print(f"📥 Input:  {input_path}")
    print(f"📤 Output: {output_path}")

    df=pd.read_excel(input_path,sheet_name=args.sheet_raw,engine="openpyxl")
    ensure_expected_columns(df)

    for col in ["Submission Date","Startdatum/-tid","Slutdatum/-tid"]:
        df[col]=pd.to_datetime(df[col],errors="coerce")

    df["Timmar"]=df.apply(calc_hours,axis=1)
    df["Kalkylerad tid (dygn)"]=df.apply(calc_days,axis=1)
    df["Inconvincient hours"]=df.apply(lambda r: calc_inconv_hours(r["Startdatum/-tid"],r["Slutdatum/-tid"]),axis=1)
    if "Emergency" not in df.columns:
        df["Emergency"]=pd.NA
    else:
        # Låt befintliga värden vara kvar men normalisera "1"/1
        df["Emergency"]=df["Emergency"].apply(lambda x: 1 if str(x).strip()=="1" else (pd.NA if pd.isna(x) or str(x).strip()=="" else x))

    converted=df[TARGET_COLS].copy()

    with pd.ExcelWriter(output_path,engine="openpyxl",datetime_format="yyyy-mm-dd hh:mm:ss") as writer:
        converted.to_excel(writer,sheet_name="Konverterad",index=False)
        if not args.no_summary:
            keys_in=[k.strip().lower() for k in args.summary_by.split(",") if k.strip()]
            invalid=[k for k in keys_in if k not in SUMMARY_DIM_ALIASES]
            if invalid:
                raise SystemExit(f"Ogiltiga nycklar i --summary-by: {invalid}")
            build_summary(converted,keys_in).to_excel(writer,sheet_name="Summering",index=False)

    print(f"✅ Klart! Skrev: {output_path}")

if __name__=="__main__":
    main()
