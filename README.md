# Borealis SAP4 – Konvertering (v2)

Denna mapp innehåller uppdaterade konverteringssteg 1–3 för att matcha Borealis nya format (SAP4) från och med 2026-01-13.

## Flöde
1) **Steg 1**: Addici rådata -> `_konverterad.xlsx`
   - Lägger till kolumnerna **Inconvincient hours** och **Emergency**.
   - Fyll i `Emergency = 1` manuellt på de rader som ska faktureras som emergency/sen beställning.

2) **Steg 2 (NYT FORMAT)**: `_konverterad.xlsx` -> `_steg2.xlsx`
   - Skapar fil i samma kolumnformat som Borealis exempel: `Worksheet Borealis Tidsrapportering`.
   - Mallen ligger i `Rör ej/Worksheet Borealis Tidsrapportering.xlsx`.
   - Anpassa konstanter i scriptet vid behov (PO/Vendor/Account).

3) **Steg 3**: `_steg2.xlsx` -> `_steg2_uträknat.xlsx`
   - Lägger till fliken **Fakturering** med summeringar och per-person.

## Körning (Windows)
Öppna PowerShell i mappen och kör:
```bash
python "Konvertera Steg 1 - Addici Rådata (v2).py" -i Test.xlsx
python "Konvertera Steg 2 - Borealis SAP4 (v2).py" -i Test_konverterad.xlsx
python "Konvertera Steg 3 - Uträkning (v2).py" -i Test_konverterad_steg2.xlsx
```

> Om du inte anger `-i` öppnas en filväljare.

## Viktigt
- Helgdagar beräknas dynamiskt per år (Sverige: påsk, midsommar, alla helgons dag osv.).
- Om Borealis vill att **Order/Cost center/Account** ska vara tomma (som i exemplet) kan ni bara tömma dessa konstanter / logik i Steg2.

