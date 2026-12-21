# Transcribed scanned reports

Some monthly port reports in `data_mentah/` exist only as scanned images, with no text layer, so the PDF
readers in `build_datasets.py` get nothing from them. The tables were transcribed by hand from the scans into
the CSV files in this folder, and `build_datasets.py` reads them alongside the digital reports. If a digital
report later turns up for the same port and month, the digital one is used and the transcription is skipped
with a warning.

| File | Source scan in `data_mentah/` | Rows |
|---|---|---|
| `simopel_2026_01_benteng.csv` | `Benteng/2026/2026_01_730101_BENTENG _ SELAYAR.PDF` (pages 2–3) | 73 |
| `simopel_2026_02_benteng.csv` | `Benteng/2026/2026_02_730101_BENTENG _ SELAYAR.PDF` (page 2, recap on page 3) | 67 |
| `simopel_2026_02_pamatata.csv` | `Pamatata/2026/2026_02_730102_PAMATATA.PDF` | 89 |
| `simopel_2026_01_pattumbukang.csv` | `Pattumbukkan/2026/2026_01_730103_PATTUMBUKAN.PDF` | 7 |
| `simopel_2026_02_pattumbukang.csv` | `Pattumbukkan/2026/2026_02_730103_PATTUMBUKAN.PDF` | 12 |
| `jampea_2026_04.csv` | `Jampea/2026/2026_04_730104_JAMPEA.PDF` (5 pages) | 147 visits |

There is no Pamatata report for January 2026 in the Drive folder.

## Format

`simopel_YYYY_MM_<port>.csv` has one row per vessel visit, in report order, and a last row `JUMLAH` that
copies the report's total row (cargo as total tonnes). Cargo cells list `TYPE=quantity` pairs separated by
`;`. Dates are converted to `YYYY-MM-DD HH:MM`; the January reports print them as month/day/year and the
February reports as day/month/year. Every departure date falls in the report's month, which confirms the
order. `kendaraan_turun`/`kendaraan_naik` are used only by the January 2026 Pattumbukang report, which counts
vehicles without splitting them into motorcycles, cars and trucks.

`jampea_YYYY_MM.csv` keeps the 35 columns of the Jampea report (the first row holds the column numbers 1–35)
so it goes through the same reader as the digital Jampea reports, section headings and the `JUMLAH TOTAL`
row included. Cell text is as printed, except that a decimal comma (`29,24`) is written with a point. The
report leaves two Kalaotoa Perintis visits (SABUK NUSANTARA-85 on 5 and 19 April) without a number; they are
numbered 2 and 3 here so they stay separate visits. The two Jinato Pelayaran Dalam Negeri vessels have
`12.00` in the vessel-type cell (a time shifted from the berthing column); that cell is left blank.

## Checks against the reports

Each file was checked column by column against the report's own total rows; `TranscriptionFilesTest` in
`tests/test_build_datasets.py` repeats the check. Everything matches except the differences below, which come
from the reports themselves and are left as transcribed.

- **Benteng, February 2026**: boarding passengers add up to 915 in the cells, while the total row and the
  recap page both say 902 (total people 2,034 = 1,132 + 902). The 31 cells were re-read at higher zoom and no
  single cell explains the 13.
- **Pamatata, February 2026**: passengers add up to 5,779 alighting and 6,222 boarding against 5,774 and
  6,219 in the report. The last digit of each passenger cell is cut by the cell border in the scan, so 1/7,
  2/7, 8/9 and 5/6 cannot always be told apart; repeated zooms gave conflicting readings, so the first reading
  is kept. Vehicles, cargo, GT and length match exactly.
- **Jampea, April 2026**: several section subtotals stop short of the last rows of their section, and the
  `JUMLAH TOTAL` row adds up those subtotals:
  - Ferry Sangke Palangga (Pelabuhan Jampea): every vehicle and passenger subtotal equals rows 1–11 of 14.
  - Ferry Takabonerate (Pelabuhan Jampea): motorcycles boarding (42 vs 51) and through cars (12 vs 14) leave
    out row 12.
  - Ferry Takabonerate (Wilker Kalaotoa): cars (4 vs 5 alighting, 9 vs 11 boarding) leave out row 4.
  - Perintis (Pelabuhan Jampea): through cargo cells read 3 + 1 + 2 + 3 + 1 = 10 against a subtotal of 9.

  As a result the transcribed totals are higher than the `JUMLAH TOTAL` row for passengers (3,449 vs 3,328
  alighting, 2,917 vs 2,873 boarding; not compared by `build_datasets.py`, which checks cargo, animals and
  vehicles only), motorcycles (320 vs 303, 250 vs 230), cars (57 vs 52, 57 vs 43) and through cargo
  (1,595 vs 1,594). Cargo (757 t unloaded, 416 t loaded) and animals (202) match exactly.
