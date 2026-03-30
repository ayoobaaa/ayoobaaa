#!/usr/bin/env python3
"""
Property Management REST API Server
Manages rent payment tracking and EWA electricity bill processing
"""

import os
import sys
import re
import json
import logging
from datetime import datetime
from pathlib import Path
from threading import Thread, Lock
from collections import defaultdict

# Third-party imports with graceful fallback
try:
    from flask import Flask, jsonify, request
    from flask_cors import CORS
except ImportError:
    print("ERROR: Flask not installed. Install with: pip install flask flask-cors")
    sys.exit(1)

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl not installed. Install with: pip install openpyxl")
    sys.exit(1)

try:
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler
except ImportError:
    print("ERROR: watchdog not installed. Install with: pip install watchdog")
    sys.exit(1)

try:
    import PyPDF2
except ImportError:
    print("WARNING: PyPDF2 not installed. PDF text extraction may not work.")
    print("Install with: pip install PyPDF2")
    PyPDF2 = None


# ============================================================================
# Configuration
# ============================================================================

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

UNITS = [
    {"id": "N-11A", "property": "Building Naim", "unit": "Flat 11A", "rent": 130},
    {"id": "N-11B", "property": "Building Naim", "unit": "Flat 11B", "rent": 230},
    {"id": "N-12", "property": "Building Naim", "unit": "Flat 12", "rent": 0},
    {"id": "N-21", "property": "Building Naim", "unit": "Flat 21", "rent": 500},
    {"id": "N-22", "property": "Building Naim", "unit": "Flat 22", "rent": 345},
    {"id": "N-31A", "property": "Building Naim", "unit": "Flat 31A", "rent": 240},
    {"id": "N-31B", "property": "Building Naim", "unit": "Flat 31B", "rent": 230},
    {"id": "N-32A", "property": "Building Naim", "unit": "Flat 32A", "rent": 0},
    {"id": "N-32B", "property": "Building Naim", "unit": "Flat 32B", "rent": 0},
    {"id": "N-41", "property": "Building Naim", "unit": "Flat 41", "rent": 330},
    {"id": "N-42A", "property": "Building Naim", "unit": "Flat 42A", "rent": 230},
    {"id": "N-42B", "property": "Building Naim", "unit": "Flat 42B", "rent": 230},
    {"id": "N-51A", "property": "Building Naim", "unit": "Flat 51A", "rent": 240},
    {"id": "N-51B", "property": "Building Naim", "unit": "Flat 51B", "rent": 120},
    {"id": "C-SHP", "property": "Building Naim Shops", "unit": "Shops 1-4", "rent": 1100},
    {"id": "M-01", "property": "Building Manama", "unit": "Flat 1", "rent": 110},
    {"id": "M-02", "property": "Building Manama", "unit": "Flat 2", "rent": 110},
    {"id": "M-03", "property": "Building Manama", "unit": "Flat 3", "rent": 110},
    {"id": "M-10", "property": "Building Manama", "unit": "Flat 10", "rent": 200},
    {"id": "M-11", "property": "Building Manama", "unit": "Flat 11", "rent": 110},
    {"id": "M-12", "property": "Building Manama", "unit": "Flat 12", "rent": 110},
    {"id": "M-13", "property": "Building Manama", "unit": "Flat 13", "rent": 150},
    {"id": "M-21", "property": "Building Manama", "unit": "Flat 21", "rent": 110},
    {"id": "M-22", "property": "Building Manama", "unit": "Flat 22", "rent": 110},
    {"id": "M-23", "property": "Building Manama", "unit": "Flat 23", "rent": 0},
    {"id": "V-01", "property": "Villa Al-Hidd", "unit": "Villa", "rent": 500},
]

# EWA Account Mappings (10-digit accounts to unit names)
ACC10_UNIT = {
    "1043881695": "Flat 31",
    "1047876634": "Flat 42",
    "1063402398": "Flat 21",
    "1066419647": "Entrance 01 (Naim)",
    "1066419951": "Entrance 02 (Naim)",
    "1077163242": "Entrance (Bin Salloum)",
    "1077166617": "Flat 32",
    "1083026631": "Flat 22",
    "1083308385": "Flat 51",
    "1088461239": "Flat 11",
    "1100681517": "Flat 41",
    "1100771276": "Flat 22",
    "1100771375": "Flat 51",
    "1100771441": "Villa Bsaiteen",
    "1100981156": "Flat 32",
    "1101309472": "Flat 12",
    "1101625935": "Flat 12",
    "1102203856": "Flat 42",
    "1102203864": "Flat 31",
    "1102205059": "Flat 11",
    "1102205067": "Entrance 02 (Naim)",
    "1102205075": "Commercial",
    "1102358437": "Flat 12",
    "1102358494": "Flat 21",
}

# EWA Account Mappings (7-digit accounts to unit names)
ACC7_UNIT = {
    "4388169": "Flat 31",
    "4787663": "Flat 42",
    "6340239": "Flat 21",
    "6641964": "Commercial",
    "6641995": "Entrance 02 (Naim)",
    "7716324": "Entrance (Bin Salloum)",
    "7716661": "Flat 32",
    "8302663": "Flat 22",
    "8330838": "Flat 51",
    "8846123": "Flat 11",
}

EXCLUDED_ACCOUNT = "1075827806"
EXCLUDED_FOLDERS = {"Asad Company", "Payments"}
EXCLUDED_FILENAME_PATTERNS = ["pay", "payment"]

EXCEL_PATH = "Master_Property_Dashboard.xlsx"
EWA_FOLDER = "."

# Setup logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


# ============================================================================
# Flask App Setup
# ============================================================================

app = Flask(__name__)
CORS(app)

# Global state
state = {
    "rent_data": {},  # {year: {unit_id: {month: {status, received, date}}}}
    "ewa_data": [],   # [{unit, month, year, total_bd, source}]
    "last_reload": None,
    "excel_path": EXCEL_PATH,
}

state_lock = Lock()


# ============================================================================
# Excel I/O Functions
# ============================================================================

def load_excel_state():
    """Load rent and EWA data from Excel file."""
    if not Path(EXCEL_PATH).exists():
        logger.warning(f"Excel file not found: {EXCEL_PATH}")
        return

    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)

        # Load rent data from Rent Tracker sheets
        for year in range(2023, 2027):
            sheet_name = f"Rent Tracker {year}"
            if sheet_name not in wb.sheetnames:
                continue

            ws = wb[sheet_name]
            rent_data_year = defaultdict(lambda: {})

            # Data starts at row 4
            for row_idx in range(4, ws.max_row + 1):
                unit_id = ws.cell(row=row_idx, column=2).value  # Column B
                if not unit_id:
                    continue

                unit_data = {}
                # For each month (0-based index)
                for month_idx in range(12):
                    base_col = 5 + month_idx * 4  # Column E, I, M, etc.
                    status_col = base_col
                    date_col = base_col + 1
                    received_col = base_col + 2

                    status = ws.cell(row=row_idx, column=status_col).value or ""
                    date_paid = ws.cell(row=row_idx, column=date_col).value
                    received = ws.cell(row=row_idx, column=received_col).value

                    # Convert date to string if it's a datetime
                    date_str = ""
                    if date_paid:
                        if isinstance(date_paid, datetime):
                            date_str = date_paid.strftime("%Y-%m-%d")
                        else:
                            date_str = str(date_paid)

                    unit_data[MONTHS[month_idx]] = {
                        "status": str(status) if status else "",
                        "received": float(received) if received else 0,
                        "date": date_str
                    }

                if unit_data:
                    rent_data_year[unit_id] = unit_data

            state["rent_data"][year] = dict(rent_data_year)

        # Load EWA data
        if "EWA Data" in wb.sheetnames:
            ws = wb["EWA Data"]
            ewa_data = []

            # Assuming headers in row 1: Unit, Month, Year, Total Bill (BD), Source File
            for row_idx in range(2, ws.max_row + 1):
                unit = ws.cell(row=row_idx, column=1).value
                month = ws.cell(row=row_idx, column=2).value
                year = ws.cell(row=row_idx, column=3).value
                total_bd = ws.cell(row=row_idx, column=4).value
                source = ws.cell(row=row_idx, column=5).value

                if not unit or not month:  # Stop at empty rows
                    break

                ewa_data.append({
                    "unit": str(unit),
                    "month": str(month),
                    "year": int(year) if year else 0,
                    "total_bd": float(total_bd) if total_bd else 0,
                    "source": str(source) if source else ""
                })

            state["ewa_data"] = ewa_data

        wb.close()
        state["last_reload"] = datetime.now().isoformat()
        logger.info(f"Successfully loaded Excel state from {EXCEL_PATH}")

    except Exception as e:
        logger.error(f"Error loading Excel state: {e}", exc_info=True)


def write_rent_to_excel(year, unit_id, month, received, date_paid, status):
    """Write a single rent payment record to Excel."""
    if not Path(EXCEL_PATH).exists():
        logger.error(f"Excel file not found: {EXCEL_PATH}")
        return False

    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        sheet_name = f"Rent Tracker {year}"

        if sheet_name not in wb.sheetnames:
            logger.error(f"Sheet {sheet_name} not found")
            wb.close()
            return False

        ws = wb[sheet_name]
        month_idx = MONTHS.index(month) if month in MONTHS else -1
        if month_idx < 0:
            logger.error(f"Invalid month: {month}")
            wb.close()
            return False

        # Find the row for this unit (starting from row 4)
        row_idx = None
        for r in range(4, ws.max_row + 1):
            if ws.cell(row=r, column=2).value == unit_id:
                row_idx = r
                break

        if row_idx is None:
            logger.error(f"Unit {unit_id} not found in {sheet_name}")
            wb.close()
            return False

        # Calculate column: base_col = 5 + month_idx * 4
        base_col = 5 + month_idx * 4
        date_col = base_col + 1
        received_col = base_col + 2

        # Write values
        if date_paid:
            ws.cell(row=row_idx, column=date_col).value = date_paid
        if received is not None:
            ws.cell(row=row_idx, column=received_col).value = received

        wb.save(EXCEL_PATH)
        wb.close()
        logger.info(f"Wrote rent record: {unit_id}/{year}/{month}")
        return True

    except Exception as e:
        logger.error(f"Error writing rent to Excel: {e}", exc_info=True)
        return False


def append_ewa_to_excel(unit, month, year, total_bd, source_file):
    """Append a new EWA record to the Excel sheet."""
    if not Path(EXCEL_PATH).exists():
        logger.error(f"Excel file not found: {EXCEL_PATH}")
        return False

    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)

        # Create sheet if it doesn't exist
        if "EWA Data" not in wb.sheetnames:
            ws = wb.create_sheet("EWA Data")
            # Add headers
            ws["A1"] = "Unit"
            ws["B1"] = "Month"
            ws["C1"] = "Year"
            ws["D1"] = "Total Bill (BD)"
            ws["E1"] = "Source File"
            next_row = 2
        else:
            ws = wb["EWA Data"]
            # Find the next empty row after data (before totals)
            next_row = 2
            for r in range(2, ws.max_row + 1):
                if ws.cell(row=r, column=1).value:
                    next_row = r + 1
                else:
                    break

        # Append data
        ws.cell(row=next_row, column=1).value = unit
        ws.cell(row=next_row, column=2).value = month
        ws.cell(row=next_row, column=3).value = year
        ws.cell(row=next_row, column=4).value = total_bd
        ws.cell(row=next_row, column=5).value = source_file

        wb.save(EXCEL_PATH)
        wb.close()
        logger.info(f"Appended EWA record: {unit}/{month}/{year} = {total_bd} BD")
        return True

    except Exception as e:
        logger.error(f"Error appending EWA to Excel: {e}", exc_info=True)
        return False


# ============================================================================
# EWA PDF Processing Functions
# ============================================================================

def extract_text_from_pdf(pdf_path):
    """Extract text from PDF file."""
    if not PyPDF2:
        return ""

    try:
        with open(pdf_path, 'rb') as f:
            reader = PyPDF2.PdfReader(f)
            text = ""
            for page in reader.pages:
                text += page.extract_text()
            return text
    except Exception as e:
        logger.warning(f"Error extracting text from PDF {pdf_path}: {e}")
        return ""


def extract_ewa_from_pdf(pdf_path, filename, folder_path):
    """
    Extract EWA data from PDF file.
    Returns: {unit, month, year, total_bd} or None
    """
    unit = None
    month = None
    year = None
    total_bd = None

    # Try to extract account from filename (TIPLET pattern for 10-digit)
    match = re.search(r'(\d{10})', filename)
    if match:
        account = match.group(1)
        if account != EXCLUDED_ACCOUNT and account in ACC10_UNIT:
            unit = ACC10_UNIT[account]

    # If not found, try EWA_ pattern for 7-digit
    if not unit:
        match = re.search(r'EWA[_\s]?(\d{7})', filename, re.IGNORECASE)
        if match:
            account = match.group(1)
            if account in ACC7_UNIT:
                unit = ACC7_UNIT[account]

    # Extract month and year from folder path
    # Expected format: .../year/month/...
    path_parts = Path(folder_path).parts
    if len(path_parts) >= 2:
        potential_year = path_parts[-2]
        potential_month = path_parts[-1]

        # Check if year is a 4-digit number
        try:
            y = int(potential_year)
            if 2020 <= y <= 2030:
                year = y
                # Check if month matches MONTHS list
                if potential_month in MONTHS:
                    month = potential_month
        except (ValueError, IndexError):
            pass

    # Extract total bill amount from PDF text
    if PyPDF2:
        text = extract_text_from_pdf(pdf_path)

        # Look for "bill is X BD" pattern (English)
        match = re.search(r'bill\s+is\s+([\d.]+)\s*BD', text, re.IGNORECASE)
        if match:
            try:
                total_bd = float(match.group(1))
            except ValueError:
                pass

        # Look for Arabic patterns (e.g., "الإجمالي" or similar)
        # Common Arabic pattern for total
        if not total_bd:
            match = re.search(r'([\d.]+)\s*د\.ب', text)
            if match:
                try:
                    total_bd = float(match.group(1))
                except ValueError:
                    pass

    # Return result if we have minimum required info
    if unit and month and year and total_bd:
        return {
            "unit": unit,
            "month": month,
            "year": year,
            "total_bd": total_bd,
            "source": filename
        }

    return None


def is_excluded_file(filename):
    """Check if file should be excluded."""
    filename_lower = filename.lower()
    for pattern in EXCLUDED_FILENAME_PATTERNS:
        if filename_lower.startswith(pattern):
            return True
    return False


def scan_ewa_folder():
    """Scan EWA folder for PDF files and extract data."""
    new_records = []

    if not Path(EWA_FOLDER).exists():
        logger.warning(f"EWA folder not found: {EWA_FOLDER}")
        return new_records

    try:
        for pdf_file in Path(EWA_FOLDER).rglob("*.pdf"):
            # Check if file is in excluded folder
            if any(excluded in pdf_file.parts for excluded in EXCLUDED_FOLDERS):
                continue

            # Check if filename is excluded
            if is_excluded_file(pdf_file.name):
                continue

            # Extract EWA data
            ewa_data = extract_ewa_from_pdf(str(pdf_file), pdf_file.name, pdf_file.parent)
            if ewa_data:
                # Check if already in state
                already_exists = any(
                    r["unit"] == ewa_data["unit"] and
                    r["month"] == ewa_data["month"] and
                    r["year"] == ewa_data["year"]
                    for r in state["ewa_data"]
                )

                if not already_exists:
                    new_records.append(ewa_data)

    except Exception as e:
        logger.error(f"Error scanning EWA folder: {e}", exc_info=True)

    return new_records


# ============================================================================
# File Watcher
# ============================================================================

class PDFFileHandler(FileSystemEventHandler):
    """Handles new PDF files in EWA folder."""

    def on_created(self, event):
        if event.is_directory:
            return

        if not event.src_path.lower().endswith('.pdf'):
            return

        # Check exclusions
        if any(excluded in Path(event.src_path).parts for excluded in EXCLUDED_FOLDERS):
            return

        if is_excluded_file(Path(event.src_path).name):
            return

        logger.info(f"New PDF detected: {event.src_path}")

        try:
            ewa_data = extract_ewa_from_pdf(
                event.src_path,
                Path(event.src_path).name,
                str(Path(event.src_path).parent)
            )

            if ewa_data:
                with state_lock:
                    # Check if already exists
                    already_exists = any(
                        r["unit"] == ewa_data["unit"] and
                        r["month"] == ewa_data["month"] and
                        r["year"] == ewa_data["year"]
                        for r in state["ewa_data"]
                    )

                    if not already_exists:
                        state["ewa_data"].append(ewa_data)
                        # Append to Excel
                        append_ewa_to_excel(
                            ewa_data["unit"],
                            ewa_data["month"],
                            ewa_data["year"],
                            ewa_data["total_bd"],
                            ewa_data["source"]
                        )
                        logger.info(f"Processed EWA PDF: {ewa_data}")

        except Exception as e:
            logger.error(f"Error processing PDF {event.src_path}: {e}", exc_info=True)


def start_file_watcher():
    """Start watching the EWA folder for new PDFs."""
    if not Path(EWA_FOLDER).exists():
        logger.warning(f"EWA folder does not exist: {EWA_FOLDER}")
        return None

    try:
        observer = Observer()
        event_handler = PDFFileHandler()
        observer.schedule(event_handler, EWA_FOLDER, recursive=True)
        observer.start()
        logger.info(f"File watcher started for: {EWA_FOLDER}")
        return observer
    except Exception as e:
        logger.error(f"Error starting file watcher: {e}", exc_info=True)
        return None


# ============================================================================
# API Endpoints
# ============================================================================

@app.route('/api/status', methods=['GET'])
def api_status():
    """Get server status and statistics."""
    with state_lock:
        ewa_count = len(state["ewa_data"])
        return jsonify({
            "status": "running",
            "excel": state["excel_path"],
            "ewa_count": ewa_count,
            "last_reload": state["last_reload"]
        })


@app.route('/api/units', methods=['GET'])
def api_units():
    """Get list of units with current data."""
    return jsonify(UNITS)


@app.route('/api/rent/<int:year>', methods=['GET'])
def api_rent_by_year(year):
    """Get rent data for a specific year."""
    with state_lock:
        if year not in state["rent_data"]:
            return jsonify({}), 404
        return jsonify(state["rent_data"][year])


@app.route('/api/rent/update', methods=['POST'])
def api_rent_update():
    """Update a single rent payment record."""
    data = request.get_json()

    if not data:
        return jsonify({"error": "No data provided"}), 400

    year = data.get("year")
    unit_id = data.get("unit_id")
    month = data.get("month")
    received = data.get("received")
    date = data.get("date")
    status = data.get("status", "")

    if not all([year, unit_id, month]):
        return jsonify({"error": "Missing required fields"}), 400

    success = write_rent_to_excel(year, unit_id, month, received, date, status)

    if success:
        with state_lock:
            if year not in state["rent_data"]:
                state["rent_data"][year] = {}
            if unit_id not in state["rent_data"][year]:
                state["rent_data"][year][unit_id] = {}

            state["rent_data"][year][unit_id][month] = {
                "status": status,
                "received": received or 0,
                "date": date or ""
            }

        return jsonify({"success": True})
    else:
        return jsonify({"error": "Failed to write to Excel"}), 500


@app.route('/api/rent/bulk-update', methods=['POST'])
def api_rent_bulk_update():
    """Bulk update multiple rent records."""
    data = request.get_json()

    if not isinstance(data, list):
        return jsonify({"error": "Expected a list of records"}), 400

    processed = 0
    failed = 0

    for record in data:
        year = record.get("year")
        unit_id = record.get("unit_id")
        month = record.get("month")
        received = record.get("received")
        date = record.get("date")
        status = record.get("status", "")

        if all([year, unit_id, month]):
            if write_rent_to_excel(year, unit_id, month, received, date, status):
                with state_lock:
                    if year not in state["rent_data"]:
                        state["rent_data"][year] = {}
                    if unit_id not in state["rent_data"][year]:
                        state["rent_data"][year][unit_id] = {}

                    state["rent_data"][year][unit_id][month] = {
                        "status": status,
                        "received": received or 0,
                        "date": date or ""
                    }
                processed += 1
            else:
                failed += 1
        else:
            failed += 1

    return jsonify({"processed": processed, "failed": failed})


@app.route('/api/rent/mark-all-paid', methods=['POST'])
def api_mark_all_paid():
    """Mark all units as paid for a month."""
    data = request.get_json()

    if not data:
        return jsonify({"error": "No data provided"}), 400

    year = data.get("year")
    month = data.get("month")
    property_filter = data.get("property")  # Optional: filter by property name

    if not year or not month:
        return jsonify({"error": "Missing year or month"}), 400

    marked = 0

    for unit in UNITS:
        if property_filter and unit["property"] != property_filter:
            continue

        unit_id = unit["id"]
        rent_amount = unit["rent"]

        # Write to Excel
        if write_rent_to_excel(year, unit_id, month, rent_amount, str(datetime.now().date()), "Paid"):
            with state_lock:
                if year not in state["rent_data"]:
                    state["rent_data"][year] = {}
                if unit_id not in state["rent_data"][year]:
                    state["rent_data"][year][unit_id] = {}

                state["rent_data"][year][unit_id][month] = {
                    "status": "Paid",
                    "received": rent_amount,
                    "date": str(datetime.now().date())
                }
            marked += 1

    return jsonify({"marked": marked})


@app.route('/api/ewa', methods=['GET'])
def api_ewa():
    """Get all EWA records."""
    with state_lock:
        return jsonify(state["ewa_data"])


@app.route('/api/ewa/upload', methods=['POST'])
def api_ewa_upload():
    """Upload and process EWA PDF files."""
    if 'files' not in request.files:
        return jsonify({"error": "No files provided"}), 400

    files = request.files.getlist('files')
    processed = []
    skipped = []

    for file in files:
        if not file.filename.lower().endswith('.pdf'):
            skipped.append({"file": file.filename, "reason": "Not a PDF"})
            continue

        try:
            # Save to temp location
            temp_path = f"/tmp/{file.filename}"
            file.save(temp_path)

            # Extract EWA data
            ewa_data = extract_ewa_from_pdf(
                temp_path,
                file.filename,
                "/tmp"
            )

            if ewa_data:
                with state_lock:
                    # Check if already exists
                    already_exists = any(
                        r["unit"] == ewa_data["unit"] and
                        r["month"] == ewa_data["month"] and
                        r["year"] == ewa_data["year"]
                        for r in state["ewa_data"]
                    )

                    if not already_exists:
                        state["ewa_data"].append(ewa_data)
                        # Append to Excel
                        append_ewa_to_excel(
                            ewa_data["unit"],
                            ewa_data["month"],
                            ewa_data["year"],
                            ewa_data["total_bd"],
                            ewa_data["source"]
                        )
                        processed.append(ewa_data)
                    else:
                        skipped.append({"file": file.filename, "reason": "Already exists"})
                else:
                    skipped.append({"file": file.filename, "reason": "Could not extract data"})

            # Clean up
            Path(temp_path).unlink(missing_ok=True)

        except Exception as e:
            logger.error(f"Error processing uploaded file {file.filename}: {e}")
            skipped.append({"file": file.filename, "reason": str(e)})

    return jsonify({
        "processed": processed,
        "skipped": skipped
    })


@app.route('/api/reload', methods=['GET'])
def api_reload():
    """Reload state from Excel file."""
    with state_lock:
        state["rent_data"] = {}
        state["ewa_data"] = []

    load_excel_state()

    with state_lock:
        return jsonify({
            "success": True,
            "last_reload": state["last_reload"],
            "ewa_count": len(state["ewa_data"])
        })


@app.route('/api/expenses', methods=['GET'])
def api_expenses():
    """Get expense records (placeholder for future implementation)."""
    # This would typically read from an Expenses sheet if it exists
    return jsonify([])


# ============================================================================
# Error Handlers
# ============================================================================

@app.errorhandler(404)
def not_found(error):
    """Handle 404 errors."""
    return jsonify({"error": "Endpoint not found"}), 404


@app.errorhandler(500)
def internal_error(error):
    """Handle 500 errors."""
    logger.error(f"Internal server error: {error}")
    return jsonify({"error": "Internal server error"}), 500


# ============================================================================
# Initialization and Shutdown
# ============================================================================

def initialize_server():
    """Initialize server on startup."""
    logger.info("Initializing property management server...")

    # Load initial state from Excel
    load_excel_state()

    # Scan EWA folder for existing PDFs
    logger.info("Scanning EWA folder for existing PDFs...")
    initial_records = scan_ewa_folder()
    with state_lock:
        state["ewa_data"].extend(initial_records)
    logger.info(f"Found {len(initial_records)} EWA records")

    # Start file watcher
    watcher = start_file_watcher()

    return watcher


# ============================================================================
# Main Entry Point
# ============================================================================

if __name__ == '__main__':
    # Check for required dependencies
    required_packages = {
        'flask': 'Flask',
        'openpyxl': 'openpyxl',
        'watchdog': 'watchdog',
    }

    missing = []
    for module, package in required_packages.items():
        try:
            __import__(module)
        except ImportError:
            missing.append(package)

    if missing:
        print("\n" + "="*70)
        print("MISSING DEPENDENCIES")
        print("="*70)
        print(f"\nThe following packages are required but not installed:\n")
        for pkg in missing:
            print(f"  - {pkg}")
        print(f"\nInstall them with:\n")
        print(f"  pip install {' '.join(missing)}")
        print("\nOptional (for better PDF processing):\n")
        print("  pip install PyPDF2")
        print("\n" + "="*70 + "\n")
        sys.exit(1)

    try:
        print("\n" + "="*70)
        print("PROPERTY MANAGEMENT SERVER")
        print("="*70)
        print(f"\nExcel file: {EXCEL_PATH}")
        print(f"EWA folder: {EWA_FOLDER}")
        print(f"Server running on: http://localhost:5000")
        print(f"API documentation available at: http://localhost:5000/api/status")
        print("\n" + "="*70 + "\n")

        # Initialize server
        watcher = initialize_server()

        # Run Flask app
        try:
            app.run(host='0.0.0.0', port=5000, debug=False, use_reloader=False)
        finally:
            if watcher:
                watcher.stop()
                watcher.join()

    except KeyboardInterrupt:
        logger.info("Server stopped by user")
        sys.exit(0)
    except Exception as e:
        logger.error(f"Fatal error: {e}", exc_info=True)
        sys.exit(1)
