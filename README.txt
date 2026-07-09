Windows Downloader - No Oracle Login Required
=============================================

Purpose
-------
Downloads the latest RUN folder from the Raspberry Pi HTTP server, converts the
files into the final in-house software structure using Target Code / ITEM_CODE
already saved in the Raspberry Pi manifest.csv.

It also includes a separate "Generate Digital List" button to create the Excel
summary file on the Windows Desktop.

Windows no longer needs Oracle username, password, or DSN.

Final output format
-------------------
TargetResults_Final\
  <Target Code>\
    <Target ID>_Auto_<WindowsDatetime>.csv

Example:
TargetResults_Final\
  HH0SH009350\
    I723Y260-01_Auto_20260617153022.csv
    I723Y260-02_Auto_20260617153022.csv

Digital List Excel output
-------------------------
Saved directly on Desktop:

Desktop\
  Target_Result_Summary_<WindowsDatetime>.xlsx

The Digital List Excel includes all chamber-position rows in this order:
P1 F1, P1 F2, P1 R1, P1 R2,
P2 F1, P2 F2, P2 R1, P2 R2,
...
P27 F1, P27 F2, P27 R1, P27 R2,
P0 F1, P0 F2, P0 R1, P0 R2.

Columns:
Date, Product, Chamber, Target Type, Target ID, KWHr Used,
End Thickness, End Weight, End Date.

Rules:
- Date = current Windows date.
- End Date = current Windows date.
- KWHr Used = blank.
- Rows without downloaded data remain blank except Date, Chamber, End Date.

Raw/debug output
----------------
The raw Raspberry Pi RUN folder is still saved separately for debugging:

TargetResults_Raw\
  DOWNLOAD_<WindowsDatetime>_<RUN_FOLDER>\
    manifest.csv
    P0\...
    P1\...

How to use
----------
1. On Raspberry Pi UI, click "Export to PC".
2. Wait until it says "Ready for PC download".
3. On Windows, run:

   python download_latest_run_ui.py

4. Click "Test RPi Connection".
5. Click "Download + Convert Latest RUN Folder".
6. Click "Generate Digital List" to create:

   Desktop\Target_Result_Summary_<WindowsDatetime>.xlsx

Install dependency if needed
----------------------------
This version generates .xlsx files and requires openpyxl:

   pip install openpyxl

Notes
-----
- The final CSV conversion depends on manifest.csv containing Item Code / Target Code.
- If Item Code is missing, the file will not be converted and will be listed in conversion_manifest_<datetime>.csv.
- The Digital List is generated from the latest RUN folder downloaded in the current UI session.


Update: Digital List now removes the first Date column. Product is filled only from the RPi manifest Product field, which should come from the Target Admin yellow Product row. It does not fall back to Target Type. End Date remains current Windows date.
