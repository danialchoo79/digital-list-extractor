import csv
import json
import re
import shutil
import threading
import urllib.request
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    Workbook = None
    Font = PatternFill = Border = Side = Alignment = get_column_letter = None


# =========================================================
# DEFAULT CONFIG
# =========================================================

DEFAULT_RPI_IP = "128.53.70.19"
DEFAULT_RPI_PORT = "9000"

# Keep the raw RPi RUN folder for debugging/traceability
DEFAULT_RAW_OUTPUT_DIR = Path.home() / "Desktop" / "TargetResults_Raw"

# Final output folder for in-house software
DEFAULT_FINAL_OUTPUT_DIR = Path.home() / "Desktop" / "TargetResults_Final"

# Digital list Excel summaries are saved under Desktop\TargetResults_Summary
DEFAULT_DIGITAL_LIST_DIR = Path.home() / "Desktop" / "TargetResults_Summary"

CONFIG_FILE = Path(__file__).with_name("windows_downloader_settings.json")

WINDOWS_FORBIDDEN_CHARS = r'<>:"/\\|?*'


# =========================================================
# GENERIC HELPERS
# =========================================================

def url_join(base_url, relative_path):
    return base_url.rstrip("/") + "/" + relative_path.replace("\\", "/").lstrip("/")


def download_text(url):
    with urllib.request.urlopen(url, timeout=10) as response:
        return response.read().decode("utf-8")


def download_file(url, output_path):
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with urllib.request.urlopen(url, timeout=20) as response:
        data = response.read()

    with open(output_path, "wb") as f:
        f.write(data)


def safe_relative_path(path_text):
    path_text = str(path_text).replace("\\", "/").strip()

    if path_text.startswith("/") or ".." in Path(path_text).parts:
        raise ValueError(f"Unsafe path from manifest: {path_text}")

    return Path(path_text)


def safe_windows_name(name, fallback="UNKNOWN"):
    """Make a folder/file component safe for Windows."""
    text = str(name or "").strip()
    if not text:
        text = fallback

    for ch in WINDOWS_FORBIDDEN_CHARS:
        text = text.replace(ch, "_")

    text = text.rstrip(". ")
    return text or fallback


def normalize_key(text):
    return str(text or "").strip().upper()


def extract_serial_from_filename(relative_file):
    """
    Derive SERIAL_NO / Target ID from filename if manifest does not provide it.
    Example: P0/I723Y260-01_Auto_000001.csv -> I723Y260-01
    """
    stem = Path(str(relative_file).replace("\\", "/")).stem
    if "_Auto_" in stem:
        return stem.split("_Auto_", 1)[0].strip()
    return stem.strip()

def get_manifest_value(row, column_name):
    if not column_name:
        return ""
    return str(row.get(column_name, "") or "").strip()


def is_real_item_code(value):
    text = str(value or "").strip()
    return bool(text) and normalize_key(text) not in {"N/A", "NA", "NONE", "NULL", "NOT_FOUND", "DUPLICATE"}


def load_config():
    if not CONFIG_FILE.exists():
        return {}
    try:
        return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_config(data):
    CONFIG_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")


# =========================================================
# MANIFEST HELPERS
# =========================================================

def find_manifest_column(fieldnames, candidates):
    if not fieldnames:
        return None

    normalized_map = {normalize_key(col).replace(" ", "").replace("_", ""): col for col in fieldnames}

    for candidate in candidates:
        key = normalize_key(candidate).replace(" ", "").replace("_", "")
        if key in normalized_map:
            return normalized_map[key]

    return None


def read_manifest_rows(manifest_path):
    with open(manifest_path, "r", newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames:
            raise RuntimeError("manifest.csv has no header row")

        rows = list(reader)
        fieldnames = reader.fieldnames

    file_column = find_manifest_column(fieldnames, [
        "Exported File",
        "ExportedFile",
        "File",
        "Relative File",
        "RelativePath",
        "Relative Path",
    ])

    if file_column is None:
        raise RuntimeError(
            "Cannot find exported file path column in manifest.csv. "
            f"Available columns: {fieldnames}"
        )

    serial_column = find_manifest_column(fieldnames, [
        "SERIAL_NO",
        "Serial No",
        "Serial_No",
        "Target ID",
        "TargetID",
        "Target Id",
        "Target",
    ])

    item_code_column = find_manifest_column(fieldnames, [
        "ITEM_CODE",
        "Item Code",
        "ItemCode",
        "Target Code",
        "Target_Code",
    ])

    chamber_column = find_manifest_column(fieldnames, [
        "Chamber",
        "Process",
        "Process/Chamber",
    ])

    orientation_column = find_manifest_column(fieldnames, [
        "Orientation",
        "Pos",
        "Position",
    ])

    line_column = find_manifest_column(fieldnames, [
        "Line",
        "Sheet",
    ])

    return {
        "rows": rows,
        "fieldnames": fieldnames,
        "file_column": file_column,
        "serial_column": serial_column,
        "item_code_column": item_code_column,
        "chamber_column": chamber_column,
        "orientation_column": orientation_column,
        "line_column": line_column,
    }



# =========================================================
# SUMMARY EXCEL HELPERS
# =========================================================

SUMMARY_HEADERS = [
    "Product",
    "Chamber",
    "Target Type",
    "Target ID",
    "KWHr Used",
    "End Thickness",
    "End Weight",
    "End Date",
]

POSITION_ORDER_FOR_SUMMARY = ["F1", "F2", "R1", "R2"]
CHAMBER_ORDER_FOR_SUMMARY = [f"P{i}" for i in range(1, 28)] + ["P0"]


def find_value_column(fieldnames, candidates):
    return find_manifest_column(fieldnames, candidates)


def clean_text(value):
    return str(value or "").strip()


def normalize_chamber(value):
    """Return chamber/process only, e.g. P1 from P1 F1."""
    text = clean_text(value).upper()
    m = re.search(r"\bP\d+\b", text)
    return m.group(0) if m else text


def normalize_orientation(value):
    """Return F1/F2/R1/R2 when possible."""
    text = clean_text(value).upper()
    m = re.search(r"\b(F1|F2|R1|R2)\b", text)
    return m.group(1) if m else text


def parse_chamber_orientation_from_row(row, chamber_column, orientation_column, relative_file=""):
    chamber = clean_text(row.get(chamber_column, "")) if chamber_column else ""
    orientation = clean_text(row.get(orientation_column, "")) if orientation_column else ""

    # Some manifests may store Chamber as "P1 F1". Split it if orientation is missing.
    combined = f"{chamber} {orientation}".strip()
    if combined:
        chamber_norm = normalize_chamber(combined)
        orientation_norm = normalize_orientation(combined)
        if chamber_norm:
            chamber = chamber_norm
        if orientation_norm:
            orientation = orientation_norm

    # Fallback from relative file path, e.g. P1/T636Z-1_Auto_000001.csv
    if not chamber and relative_file:
        parts = Path(str(relative_file).replace("\\", "/")).parts
        for part in parts:
            if re.fullmatch(r"P\d+", str(part).upper()):
                chamber = str(part).upper()
                break

    return normalize_chamber(chamber), normalize_orientation(orientation)


def read_field_value_csv(csv_path):
    """
    Read an exported target CSV. Supports the common Field,Value format and also
    simple header-row CSVs. Returns a case-insensitive dictionary.
    """
    values = {}
    try:
        with open(csv_path, "r", newline="", encoding="utf-8-sig") as f:
            rows = list(csv.reader(f))
    except Exception:
        return values

    if not rows:
        return values

    # Field,Value style
    for row in rows:
        if len(row) >= 2:
            key = clean_text(row[0])
            val = clean_text(row[1])
            if key:
                values[normalize_key(key)] = val

    # Header row style fallback
    if len(rows) >= 2 and len(rows[0]) == len(rows[1]):
        for key, val in zip(rows[0], rows[1]):
            key = clean_text(key)
            if key:
                values[normalize_key(key)] = clean_text(val)

    return values


def get_any(mapping, candidates, default=""):
    for candidate in candidates:
        key = normalize_key(candidate)
        if key in mapping and clean_text(mapping[key]):
            return clean_text(mapping[key])
    return default


def build_summary_data(download_info):
    """
    Build rows for the Excel summary. Always returns all chambers P1-P27, then P0,
    with positions F1, F2, R1, R2. Unmeasured target rows remain blank except for
    Chamber and End Date.
    """
    manifest_info = download_info["manifest_info"]
    rows = manifest_info["rows"]
    file_column = manifest_info["file_column"]
    fieldnames = manifest_info["fieldnames"]
    serial_column = manifest_info["serial_column"]
    chamber_column = manifest_info["chamber_column"]
    orientation_column = manifest_info["orientation_column"]
    windows_run_dir = Path(download_info["windows_run_dir"])

    product_column = find_value_column(fieldnames, ["Product", "Product Name"])
    target_type_column = find_value_column(fieldnames, ["Target Type", "TargetType", "Target_Type", "Type"])
    thickness_column = find_value_column(fieldnames, ["Thickness", "End Thickness", "Measured Thickness", "Raw Thickness"])
    weight_column = find_value_column(fieldnames, ["Weight", "End Weight", "Measured Weight"])

    by_key = {}

    for row in rows:
        relative_file = clean_text(row.get(file_column, ""))
        if not relative_file:
            continue

        chamber, orientation = parse_chamber_orientation_from_row(row, chamber_column, orientation_column, relative_file)
        if not chamber or not orientation:
            continue

        target_id = get_manifest_value(row, serial_column) if serial_column else ""
        if not target_id:
            target_id = extract_serial_from_filename(relative_file)

        source_csv = windows_run_dir / safe_relative_path(relative_file)
        csv_values = read_field_value_csv(source_csv)

        product = clean_text(row.get(product_column, "")) if product_column else ""
        if not product:
            product = get_any(csv_values, ["Product"])

        target_type = clean_text(row.get(target_type_column, "")) if target_type_column else ""
        if not target_type:
            target_type = get_any(csv_values, ["Target Type", "TargetType", "Type"])

        # Product must come from the Target Admin yellow Product row.
        # Do not fall back to Target Type here, because Target Type is the
        # orange chamber-position value and is a different field.

        thickness = clean_text(row.get(thickness_column, "")) if thickness_column else ""
        if not thickness:
            thickness = get_any(csv_values, ["Thickness", "End Thickness", "Measured Thickness", "Raw Thickness"])

        weight = clean_text(row.get(weight_column, "")) if weight_column else ""
        if not weight:
            weight = get_any(csv_values, ["Weight", "End Weight", "Measured Weight"])

        by_key[(chamber, orientation)] = {
            "Product": product,
            "Target Type": target_type,
            "Target ID": target_id,
            "End Thickness": thickness,
            "End Weight": weight,
        }

    current_date = datetime.now().strftime("%d-%b-%y")
    summary_rows = []

    for chamber in CHAMBER_ORDER_FOR_SUMMARY:
        for orientation in POSITION_ORDER_FOR_SUMMARY:
            data = by_key.get((chamber, orientation), {})
            chamber_pos = f"{chamber} {orientation}"
            summary_rows.append({
                "Product": data.get("Product", ""),
                "Chamber": chamber_pos,
                "Target Type": data.get("Target Type", ""),
                "Target ID": data.get("Target ID", ""),
                "KWHr Used": "",
                "End Thickness": data.get("End Thickness", ""),
                "End Weight": data.get("End Weight", ""),
                "End Date": current_date,
            })

    return summary_rows


def generate_target_result_summary_xlsx(download_info, output_dir, log_callback, status_callback):
    """Create the Digital List Excel table for copying into the in-house format."""
    if Workbook is None:
        raise RuntimeError("openpyxl is required to generate .xlsx summary. Run: pip install openpyxl")

    windows_datetime = download_info.get("windows_datetime") or datetime.now().strftime("%Y%m%d%H%M%S")
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    summary_rows = build_summary_data(download_info)
    output_path = output_dir / f"Target_Result_Summary_{windows_datetime}.xlsx"

    status_callback("Generating Digital List Excel...")
    log_callback(f"[DIGITAL LIST] Generating: {output_path}")

    wb = Workbook()
    ws = wb.active
    ws.title = "Target Result Summary"

    ws.append(SUMMARY_HEADERS)
    for row in summary_rows:
        ws.append([row.get(h, "") for h in SUMMARY_HEADERS])

    # Styling similar to the sample: green vertical-ish headers, yellow editable measurement columns.
    header_fill = PatternFill("solid", fgColor="92F28A")
    yellow_fill = PatternFill("solid", fgColor="FFF86B")
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.font = Font(bold=True, color="000000")
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", text_rotation=90, wrap_text=True)

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=len(SUMMARY_HEADERS)):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)

    # Yellow columns: KWHr Used, End Thickness, End Weight, End Date
    for col_idx in [5, 6, 7, 8]:
        for cell in ws.iter_cols(min_col=col_idx, max_col=col_idx, min_row=2, max_row=ws.max_row):
            for c in cell:
                c.fill = yellow_fill

    # Column widths
    widths = {
        "A": 18,  # Product
        "B": 12,  # Chamber
        "C": 20,  # Target Type
        "D": 24,  # Target ID
        "E": 12,  # KWHr
        "F": 14,  # End Thickness
        "G": 14,  # End Weight
        "H": 13,  # End Date
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    ws.row_dimensions[1].height = 82
    for row_idx in range(2, ws.max_row + 1):
        ws.row_dimensions[row_idx].height = 20

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{ws.max_row}"

    wb.save(output_path)
    log_callback(f"[DIGITAL LIST] Saved: {output_path}")
    return output_path


# =========================================================
# DOWNLOAD + CONVERT LOGIC
# =========================================================

def download_latest_run(rpi_ip, rpi_port, raw_output_dir, log_callback, status_callback):
    base_url = f"http://{rpi_ip}:{rpi_port}"
    latest_run_url = url_join(base_url, "latest_run.json")
    windows_datetime = datetime.now().strftime("%Y%m%d%H%M%S")

    status_callback("Reading latest run information...")
    log_callback(f"[INFO] Reading: {latest_run_url}")

    latest_json_text = download_text(latest_run_url)
    latest_info = json.loads(latest_json_text)

    run_folder = latest_info.get("run_folder")
    manifest_path = latest_info.get("manifest_path")

    if not run_folder:
        raise RuntimeError("latest_run.json does not contain 'run_folder'")

    if not manifest_path:
        manifest_path = f"{run_folder}/manifest.csv"

    download_batch_folder = f"DOWNLOAD_{windows_datetime}_{safe_windows_name(run_folder)}"

    log_callback(f"[INFO] Latest run folder: {run_folder}")
    log_callback(f"[INFO] Manifest path: {manifest_path}")
    log_callback(f"[INFO] Windows download batch: {download_batch_folder}")

    raw_output_dir = Path(raw_output_dir)
    windows_run_dir = raw_output_dir / download_batch_folder

    # Do not overwrite previous Windows downloads. If the same second is reused,
    # append a counter.
    suffix = 1
    base_windows_run_dir = windows_run_dir
    while windows_run_dir.exists():
        suffix += 1
        windows_run_dir = raw_output_dir / f"{download_batch_folder}_{suffix:02d}"
        download_batch_folder = windows_run_dir.name

    windows_run_dir.mkdir(parents=True, exist_ok=False)

    latest_json_out = windows_run_dir / "latest_run.json"
    latest_json_out.write_text(json.dumps(latest_info, indent=2), encoding="utf-8")

    manifest_url = url_join(base_url, manifest_path)
    local_manifest_path = windows_run_dir / "manifest.csv"

    status_callback("Downloading manifest...")
    log_callback(f"[INFO] Downloading manifest: {manifest_url}")

    download_file(manifest_url, local_manifest_path)

    manifest_info = read_manifest_rows(local_manifest_path)
    rows = manifest_info["rows"]
    file_column = manifest_info["file_column"]

    status_callback(f"Downloading {len(rows)} raw files...")

    downloaded_files = []

    for row in rows:
        relative_file = row.get(file_column, "").strip()

        if not relative_file:
            continue

        relative_path = safe_relative_path(relative_file)

        file_url = url_join(base_url, f"{run_folder}/{relative_path.as_posix()}")
        local_file_path = windows_run_dir / relative_path

        log_callback(f"[DOWNLOAD] {relative_path}")
        download_file(file_url, local_file_path)

        downloaded_files.append(local_file_path)

    timestamp_file = windows_run_dir / "windows_download_info.txt"
    timestamp_file.write_text(
        f"Windows Download Datetime: {windows_datetime}\n"
        f"Raspberry Pi URL: {base_url}\n"
        f"Run Folder: {run_folder}\n"
        f"Files Downloaded: {len(downloaded_files)}\n",
        encoding="utf-8"
    )

    status_callback("Raw download completed")
    log_callback(f"[DONE] Raw RUN folder saved to: {windows_run_dir}")
    log_callback(f"[DONE] Raw files downloaded: {len(downloaded_files)}")

    return {
        "run_folder": run_folder,
        "download_batch_folder": download_batch_folder,
        "windows_run_dir": windows_run_dir,
        "manifest_path": local_manifest_path,
        "manifest_info": manifest_info,
        "downloaded_files": downloaded_files,
        "windows_datetime": windows_datetime,
    }




def convert_run_to_final_structure(download_info, final_output_dir, log_callback, status_callback):
    """
    Convert raw RPi RUN folder into final in-house software structure using
    ITEM_CODE / Target Code already saved by the Raspberry Pi manifest.

        TargetResults_Final/
        └── <ITEM_CODE>/
            └── <SERIAL_NO>_Auto_<WindowsDatetime>.csv

    Windows does NOT connect to Oracle in this version.
    """
    run_folder = download_info["run_folder"]
    windows_run_dir = Path(download_info["windows_run_dir"])
    manifest_info = download_info["manifest_info"]
    rows = manifest_info["rows"]
    file_column = manifest_info["file_column"]
    serial_column = manifest_info["serial_column"]
    item_code_column = manifest_info["item_code_column"]
    chamber_column = manifest_info["chamber_column"]
    orientation_column = manifest_info["orientation_column"]
    line_column = manifest_info["line_column"]

    windows_datetime = download_info.get("windows_datetime") or datetime.now().strftime("%Y%m%d%H%M%S")
    final_output_dir = Path(final_output_dir)
    final_output_dir.mkdir(parents=True, exist_ok=True)

    converted_count = 0
    missing_item_code = []
    copy_errors = []
    conversion_rows = []

    status_callback("Creating final target-code folders...")
    log_callback("[INFO] Using Item Code / Target Code from Raspberry Pi manifest. No Windows Oracle login required.")

    for row in rows:
        relative_file = row.get(file_column, "").strip()
        if not relative_file:
            continue

        serial_no = get_manifest_value(row, serial_column) if serial_column else ""
        if not serial_no:
            serial_no = extract_serial_from_filename(relative_file)

        item_code = get_manifest_value(row, item_code_column) if item_code_column else ""
        chamber = row.get(chamber_column, "") if chamber_column else ""
        orientation = row.get(orientation_column, "") if orientation_column else ""
        line = row.get(line_column, "") if line_column else ""
        target_no = row.get("Target No", "") or row.get("TARGET_NO", "") or ""
        db_serial_no = row.get("DB Serial No", "") or serial_no

        if not is_real_item_code(item_code):
            missing_item_code.append((line, chamber, orientation, serial_no))
            conversion_rows.append({
                "Status": "MISSING_ITEM_CODE",
                "Run Folder": run_folder,
                "Line": line,
                "Chamber": chamber,
                "Orientation": orientation,
                "Target No": target_no,
                "Serial No": serial_no,
                "DB Serial No": db_serial_no,
                "Item Code": item_code,
                "Raw File": relative_file,
                "Final File": "",
                "Windows Datetime": windows_datetime,
                "Message": "Manifest does not contain a valid Item Code / Target Code. Re-export from RPi after Oracle tally passes.",
            })
            continue

        safe_item_code = safe_windows_name(item_code, fallback="UNKNOWN_ITEM_CODE")
        safe_serial_no = safe_windows_name(serial_no, fallback="UNKNOWN_SERIAL")

        source_path = windows_run_dir / safe_relative_path(relative_file)
        final_rel_path = Path(safe_item_code) / f"{safe_serial_no}_Auto_{windows_datetime}.csv"
        final_path = final_output_dir / final_rel_path

        try:
            final_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source_path, final_path)
            converted_count += 1
            log_callback(f"[FINAL] {serial_no} -> {final_rel_path}")

            conversion_rows.append({
                "Status": "OK_FROM_RPI_MANIFEST",
                "Run Folder": run_folder,
                "Line": line,
                "Chamber": chamber,
                "Orientation": orientation,
                "Target No": target_no,
                "Serial No": serial_no,
                "DB Serial No": db_serial_no,
                "Item Code": item_code,
                "Raw File": relative_file,
                "Final File": str(final_rel_path).replace("\\", "/"),
                "Windows Datetime": windows_datetime,
                "Message": "",
            })

        except Exception as e:
            copy_errors.append((relative_file, str(e)))
            conversion_rows.append({
                "Status": "COPY_ERROR",
                "Run Folder": run_folder,
                "Line": line,
                "Chamber": chamber,
                "Orientation": orientation,
                "Target No": target_no,
                "Serial No": serial_no,
                "DB Serial No": db_serial_no,
                "Item Code": item_code,
                "Raw File": relative_file,
                "Final File": str(final_rel_path).replace("\\", "/"),
                "Windows Datetime": windows_datetime,
                "Message": str(e),
            })

    # Put traceability files directly in TargetResults_Final with datetime name.
    conversion_manifest_path = final_output_dir / f"conversion_manifest_{windows_datetime}.csv"

    fieldnames = [
        "Status", "Run Folder", "Line", "Chamber", "Orientation", "Target No",
        "Serial No", "DB Serial No", "Item Code", "Raw File", "Final File",
        "Windows Datetime", "Message",
    ]

    with open(conversion_manifest_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(conversion_rows)

    summary_path = final_output_dir / f"conversion_summary_{windows_datetime}.txt"
    summary_path.write_text(
        f"Run Folder: {run_folder}\n"
        f"Windows Datetime: {windows_datetime}\n"
        f"Raw RUN Folder: {windows_run_dir}\n"
        f"Final Output Folder: {final_output_dir}\n"
        f"Converted Files: {converted_count}\n"
        f"Missing Item Codes: {len(missing_item_code)}\n"
        f"Copy Errors: {len(copy_errors)}\n",
        encoding="utf-8",
    )

    status_callback("Final conversion completed")
    log_callback(f"[DONE] Final output saved to: {final_output_dir}")
    log_callback(f"[DONE] Converted files: {converted_count}")
    log_callback(f"[DONE] Missing item codes: {len(missing_item_code)} | Copy errors: {len(copy_errors)}")
    log_callback(f"[DONE] Conversion manifest: {conversion_manifest_path}")

    return {
        "final_output_dir": final_output_dir,
        "converted_count": converted_count,
        "missing_item_code": missing_item_code,
        "copy_errors": copy_errors,
        "conversion_manifest_path": conversion_manifest_path,
    }


# =========================================================
# TKINTER UI
# =========================================================

class DownloadUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Download and Convert Target Results")
        self.root.geometry("900x620")
        self.root.resizable(True, True)

        config = load_config()

        self.rpi_ip_var = tk.StringVar(value=config.get("rpi_ip", DEFAULT_RPI_IP))
        self.rpi_port_var = tk.StringVar(value=config.get("rpi_port", DEFAULT_RPI_PORT))
        self.raw_output_dir_var = tk.StringVar(value=config.get("raw_output_dir", str(DEFAULT_RAW_OUTPUT_DIR)))
        self.final_output_dir_var = tk.StringVar(value=config.get("final_output_dir", str(DEFAULT_FINAL_OUTPUT_DIR)))
        self.status_var = tk.StringVar(value="Ready")
        self.last_download_info = None

        self._build_ui()

    def _build_ui(self):
        main = ttk.Frame(self.root, padding=15)
        main.pack(fill="both", expand=True)

        title = ttk.Label(
            main,
            text="Download and Convert Latest RUN Folder from Raspberry Pi",
            font=("Arial", 14, "bold")
        )
        title.pack(anchor="w", pady=(0, 12))

        connection = ttk.LabelFrame(main, text="Raspberry Pi Connection", padding=10)
        connection.pack(fill="x", pady=(0, 8))

        ttk.Label(connection, text="Raspberry Pi IP:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(connection, textvariable=self.rpi_ip_var, width=22).grid(row=0, column=1, sticky="w", pady=4)

        ttk.Label(connection, text="Port:").grid(row=0, column=2, sticky="w", padx=(20, 8), pady=4)
        ttk.Entry(connection, textvariable=self.rpi_port_var, width=10).grid(row=0, column=3, sticky="w", pady=4)

        folder_frame = ttk.LabelFrame(main, text="Windows Output Folders", padding=10)
        folder_frame.pack(fill="x", pady=(0, 8))

        ttk.Label(folder_frame, text="Raw/debug folder:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(folder_frame, textvariable=self.raw_output_dir_var, width=85).grid(row=0, column=1, sticky="we", pady=4)

        ttk.Label(folder_frame, text="Final folder:").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(folder_frame, textvariable=self.final_output_dir_var, width=85).grid(row=1, column=1, sticky="we", pady=4)

        folder_frame.columnconfigure(1, weight=1)

        info_frame = ttk.LabelFrame(main, text="Target Code Source", padding=10)
        info_frame.pack(fill="x", pady=(0, 8))
        ttk.Label(
            info_frame,
            text="Target Code / ITEM_CODE is read from the Raspberry Pi manifest. Windows does not need Oracle username or password.",
            foreground="gray"
        ).pack(anchor="w")

        action_frame = ttk.Frame(main)
        action_frame.pack(fill="x", pady=(0, 8))

        self.download_convert_btn = ttk.Button(
            action_frame,
            text="Download + Convert Latest RUN Folder",
            command=self._on_download_and_convert
        )
        self.download_convert_btn.pack(side="left")

        self.digital_list_btn = ttk.Button(
            action_frame,
            text="Generate Digital List",
            command=self._on_generate_digital_list
        )
        self.digital_list_btn.pack(side="left", padx=(10, 0))

        self.download_only_btn = ttk.Button(
            action_frame,
            text="Download Raw Only",
            command=self._on_download_raw_only
        )
        self.download_only_btn.pack(side="left", padx=(10, 0))

        self.test_rpi_btn = ttk.Button(
            action_frame,
            text="Test RPi Connection",
            command=self._on_test_rpi_connection
        )
        self.test_rpi_btn.pack(side="left", padx=(10, 0))

        self.save_settings_btn = ttk.Button(
            action_frame,
            text="Save Settings",
            command=self._on_save_settings
        )
        self.save_settings_btn.pack(side="left", padx=(10, 0))

        status_frame = ttk.LabelFrame(main, text="Status", padding=10)
        status_frame.pack(fill="x", pady=(0, 8))

        self.status_label = ttk.Label(
            status_frame,
            textvariable=self.status_var,
            font=("Arial", 11, "bold")
        )
        self.status_label.pack(anchor="w")

        log_frame = ttk.LabelFrame(main, text="Log", padding=10)
        log_frame.pack(fill="both", expand=True)

        self.log_text = tk.Text(log_frame, height=18, wrap="word")
        self.log_text.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.log_text.configure(yscrollcommand=scrollbar.set)

        hint = ttk.Label(
            main,
            text=(
                "Before downloading, click 'Export to PC' on the Raspberry Pi UI and wait for 'Ready for PC download'. "
                "Final output will be TargetResults_Final/<Target Code>/<Target ID>_Auto_<WindowsDatetime>.csv. Click Generate Digital List to create Target_Result_Summary_<WindowsDatetime>.xlsx on Desktop."
            ),
            foreground="gray"
        )
        hint.pack(anchor="w", pady=(8, 0))

    def log(self, message):
        self.root.after(0, self._append_log, message)

    def _append_log(self, message):
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")

    def set_status(self, message):
        self.root.after(0, self.status_var.set, message)

    def _set_buttons_enabled(self, enabled):
        state = "normal" if enabled else "disabled"
        for btn in [
            self.download_convert_btn,
            self.digital_list_btn,
            self.download_only_btn,
            self.test_rpi_btn,
            self.save_settings_btn,
        ]:
            btn.configure(state=state)

    def _get_common_values(self):
        rpi_ip = self.rpi_ip_var.get().strip()
        rpi_port = self.rpi_port_var.get().strip()
        raw_output_dir = self.raw_output_dir_var.get().strip()
        final_output_dir = self.final_output_dir_var.get().strip()

        if not rpi_ip:
            raise ValueError("Raspberry Pi IP is empty")
        if not rpi_port:
            raise ValueError("Port is empty")
        if not raw_output_dir:
            raise ValueError("Raw output folder is empty")
        if not final_output_dir:
            raise ValueError("Final output folder is empty")

        return {
            "rpi_ip": rpi_ip,
            "rpi_port": rpi_port,
            "raw_output_dir": raw_output_dir,
            "final_output_dir": final_output_dir,
        }

    def _on_save_settings(self):
        try:
            data = self._get_common_values()
            save_config(data)
            self.log(f"[SETTINGS] Saved to {CONFIG_FILE}")
            messagebox.showinfo("Settings Saved", f"Settings saved to:\n{CONFIG_FILE}")
        except Exception as e:
            messagebox.showerror("Save Failed", str(e))

    def _on_test_rpi_connection(self):
        def worker():
            self.root.after(0, self._set_buttons_enabled, False)
            try:
                values = self._get_common_values()
                base_url = f"http://{values['rpi_ip']}:{values['rpi_port']}"
                latest_url = url_join(base_url, "latest_run.json")

                self.set_status("Testing Raspberry Pi connection...")
                self.log(f"[TEST RPI] Trying: {latest_url}")

                text = download_text(latest_url)
                info = json.loads(text)

                run_folder = info.get("run_folder", "UNKNOWN")
                self.set_status(f"RPi connection OK. Latest run: {run_folder}")
                self.log("[TEST RPI] Connection OK.")
                self.log(f"[TEST RPI] Latest run: {run_folder}")

            except Exception as e:
                self.set_status("RPi connection failed")
                self.log(f"[ERROR] RPi connection failed: {e}")
                messagebox.showerror("RPi Connection Failed", str(e))

            finally:
                self.root.after(0, self._set_buttons_enabled, True)

        threading.Thread(target=worker, daemon=True).start()

    def _download_raw_only(self, values):
        self.log("")
        self.log("[START] Download raw latest RUN folder")
        self.set_status("Starting raw download...")

        return download_latest_run(
            rpi_ip=values["rpi_ip"],
            rpi_port=values["rpi_port"],
            raw_output_dir=values["raw_output_dir"],
            log_callback=self.log,
            status_callback=self.set_status,
        )

    def _on_download_raw_only(self):
        def worker():
            self.root.after(0, self._set_buttons_enabled, False)
            try:
                values = self._get_common_values()
                save_config(values)

                download_info = self._download_raw_only(values)
                self.last_download_info = download_info
                windows_run_dir = download_info["windows_run_dir"]
                file_count = len(download_info["downloaded_files"])

                messagebox.showinfo(
                    "Raw Download Completed",
                    f"Raw download completed successfully.\n\n"
                    f"Saved to:\n{windows_run_dir}\n\n"
                    f"Files downloaded: {file_count}"
                )

            except Exception as e:
                self.set_status("Raw download failed")
                self.log(f"[ERROR] Raw download failed: {e}")
                messagebox.showerror("Raw Download Failed", str(e))

            finally:
                self.root.after(0, self._set_buttons_enabled, True)

        threading.Thread(target=worker, daemon=True).start()

    def _on_generate_digital_list(self):
        def worker():
            self.root.after(0, self._set_buttons_enabled, False)
            try:
                if not self.last_download_info:
                    raise RuntimeError(
                        "No RUN folder has been downloaded in this session yet.\n\n"
                        "Please click 'Download + Convert Latest RUN Folder' or 'Download Raw Only' first, "
                        "then click 'Generate Digital List'."
                    )

                self.log("")
                self.log("[START] Generate Digital List")

                output_path = generate_target_result_summary_xlsx(
                    download_info=self.last_download_info,
                    output_dir=DEFAULT_DIGITAL_LIST_DIR,
                    log_callback=self.log,
                    status_callback=self.set_status,
                )

                self.set_status("Digital List generated")
                messagebox.showinfo(
                    "Digital List Generated",
                    f"Digital List generated successfully.\n\nSaved to:\n{output_path}"
                )

            except Exception as e:
                self.set_status("Digital List generation failed")
                self.log(f"[ERROR] Digital List generation failed: {e}")
                messagebox.showerror("Digital List Failed", str(e))

            finally:
                self.root.after(0, self._set_buttons_enabled, True)

        threading.Thread(target=worker, daemon=True).start()

    def _on_download_and_convert(self):
        def worker():
            self.root.after(0, self._set_buttons_enabled, False)
            try:
                values = self._get_common_values()
                save_config(values)

                self.log("")
                self.log("[START] Download + convert latest RUN folder")

                download_info = self._download_raw_only(values)
                self.last_download_info = download_info

                conversion_info = convert_run_to_final_structure(
                    download_info=download_info,
                    final_output_dir=values["final_output_dir"],
                    log_callback=self.log,
                    status_callback=self.set_status,
                )

                final_output_dir = conversion_info["final_output_dir"]
                converted_count = conversion_info["converted_count"]
                missing_item_code = conversion_info["missing_item_code"]
                copy_errors = conversion_info["copy_errors"]

                summary = (
                    f"Download + conversion completed.\n\n"
                    f"Final output:\n{final_output_dir}\n\n"
                    f"Converted files: {converted_count}\n"
                    f"Missing item codes: {len(missing_item_code)}\n"
                    f"Copy errors: {len(copy_errors)}\n\n"
                    f"Click Generate Digital List to create the Excel summary on Desktop.\n\n"
                    f"See conversion_manifest_<datetime>.csv for details."
                )

                if missing_item_code or copy_errors:
                    messagebox.showwarning("Completed With Warnings", summary)
                else:
                    messagebox.showinfo("Download + Convert Completed", summary)

            except Exception as e:
                self.set_status("Download + conversion failed")
                self.log(f"[ERROR] Download + conversion failed: {e}")
                messagebox.showerror("Download + Conversion Failed", str(e))

            finally:
                self.root.after(0, self._set_buttons_enabled, True)

        threading.Thread(target=worker, daemon=True).start()


def main():
    root = tk.Tk()
    app = DownloadUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
