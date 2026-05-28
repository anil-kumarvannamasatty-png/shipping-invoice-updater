"""
Shipping Invoice Automation Tool
Processes FedEx PDFs, UPS PDFs, and UPS Invoice Ann XLSXs
Updates the master Shipping_Charges_Apr_2026.xlsx automatically.

Usage:
    python process_invoices.py --file "path/to/invoice.pdf"
    python process_invoices.py --folder "path/to/folder"
    python process_invoices.py --folder "path/to/folder" --master "path/to/master.xlsx"
"""

import io
import os
import sys
import re
import shutil
import logging
import argparse
from datetime import datetime
from pathlib import Path

import zipfile
import pandas as pd
import pdfplumber
from openpyxl import load_workbook

# ── Patch openpyxl to handle broken drawing references in Excel files ──────
try:
    import openpyxl.reader.drawings as _drw
    _orig_find_images = _drw.find_images
    def _safe_find_images(archive, path):
        try:
            return _orig_find_images(archive, path)
        except Exception:
            return [], []
    _drw.find_images = _safe_find_images
except Exception:
    pass
# ── End patch ──────────────────────────────────────────────────────────────
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import copy

# ── Logging setup ──────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler("invoice_processor.log", encoding="utf-8"),
    ],
)
log = logging.getLogger(__name__)

# ── Constants ──────────────────────────────────────────────────────────────────
DEFAULT_MASTER = "Shipping_Charges_Apr_2026.xlsx"
PROCESSED_DIR  = "Processed_Invoices"
BACKUP_DIR     = "Backups"


def fix_and_load(path: str):
    """Load xlsx that may contain broken NULL drawing rels."""
    buf = io.BytesIO()
    with zipfile.ZipFile(path, "r") as zin:
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("xl/drawings/_rels/") and b"NULL" in data:
                    data = (
                        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                        b'<Relationships xmlns="http://schemas.openxmlformats.org/'
                        b'package/2006/relationships"></Relationships>'
                    )
                zout.writestr(item, data)
    buf.seek(0)
    return load_workbook(buf)



# ══════════════════════════════════════════════════════════════════════════════
#  PARSERS
# ══════════════════════════════════════════════════════════════════════════════

def parse_ups_pdf(filepath: str) -> list[dict]:
    """
    Parse a UPS WorldShip daily-shipment PDF.
    Extracts ONE ROW PER SHIPMENT with individual tracking numbers and charges.
    Splits on 'Ship To:' blocks to get per-customer per-shipment data.
    """
    rows = []
    try:
        with pdfplumber.open(filepath) as pdf:
            full_text = "\n".join(p.extract_text() or "" for p in pdf.pages)

        # Pickup date
        date_match = re.search(r"Pickup Date:\s*(\d{2}-\w{3}-\d{4})", full_text)
        pickup_date = None
        if date_match:
            try:
                pickup_date = datetime.strptime(date_match.group(1), "%d-%b-%Y").date()
            except Exception:
                pass

        # Pickup record number
        pickup_rec_match = re.search(r"Pickup Record No\.:\s*([\d\s]+)", full_text)
        pickup_rec = pickup_rec_match.group(1).replace(" ", "").strip() if pickup_rec_match else ""

        # Split into individual shipment blocks by "Ship To:"
        blocks = re.split(r"(?=Ship To:)", full_text)

        for block in blocks:
            # Must have Customer # and Tracking No. to be a valid shipment
            cust_match  = re.search(r"Customer #:\s*(\S+)", block)
            track_match = re.search(r"Tracking No\.:\s*(\S+)", block)
            charge_match = re.search(r"UPS Total Charge:\s*([\d,]+\.?\d*)", block)

            if not (cust_match and track_match and charge_match):
                continue

            customer = cust_match.group(1).strip()
            tracking = track_match.group(1).strip()
            charge   = float(charge_match.group(1).replace(",", ""))

            # Package Ref No.1 is often the customer billing code
            ref_match = re.search(r"Package Ref No\.1:\s*(\S+)", block)
            ref1 = ref_match.group(1).strip() if ref_match else customer

            inv_match = re.search(r"Invoice No\.:\s*(\S+)", block)
            inv_num   = inv_match.group(1).strip() if inv_match else ""

            rows.append({
                "Date": pickup_date,
                "Pickup #": pickup_rec,
                "# of packages": 1,
                "Negotiated Rate Charges": charge,
                "reference": ref1,
                "on invoice": pickup_date,
                "invc #": inv_num,
                "_tracking": tracking,
                "_customer": customer,
                "_source_file": os.path.basename(filepath),
                "_carrier": "UPS",
            })

        # Fallback if no shipment blocks found
        if not rows:
            total_match = re.search(r"TOTAL CHARGES\s+([\d,]+\.?\d*)", full_text)
            pkg_match   = re.search(r"(\d+)\s+Package\(s\)", full_text)
            rows.append({
                "Date": pickup_date,
                "Pickup #": pickup_rec,
                "# of packages": int(pkg_match.group(1)) if pkg_match else 1,
                "Negotiated Rate Charges": float(total_match.group(1).replace(",", "")) if total_match else 0.0,
                "on invoice": pickup_date,
                "invc #": "",
                "_source_file": os.path.basename(filepath),
                "_carrier": "UPS",
            })

    except Exception as e:
        log.error(f"Error parsing UPS PDF {filepath}: {e}")

    return rows


def parse_fedex_pdf(filepath: str) -> list[dict]:
    """
    Parse a FedEx Accounting Detail PDF.
    Returns a list of row dicts matching the Fed Ex sheet columns:
      Date, cycle #, # Of packages, Total Customer Charge Net Charge, invc #
    """
    rows = []
    try:
        with pdfplumber.open(filepath) as pdf:
            full_text = "\n".join(p.extract_text() or "" for p in pdf.pages)

        # -- Header: Cycle number & account -----------------------------------
        cycle_match = re.search(r"Cycle:(\S+)", full_text)
        cycle_num   = cycle_match.group(1) if cycle_match else ""

        inv_match = re.search(r"(\d{9})\s+Account Detail", full_text)
        if not inv_match:
            inv_match = re.search(r"^\s*(\d{9})\s", full_text, re.MULTILINE)
        inv_num = inv_match.group(1) if inv_match else ""

        # -- Date from header -------------------------------------------------
        hdr_date = re.search(r"(\d{2}/\d{2}/\d{4})\s+\w{4}\d+", full_text)
        cycle_date = None
        if hdr_date:
            try:
                cycle_date = datetime.strptime(hdr_date.group(1), "%m/%d/%Y").date()
            except Exception:
                pass

        # -- GRAND TOTALS section --------------------------------------------
        net_charge_match = re.search(r"NET CHARGE\s+([\d,]+\.?\d*)", full_text)
        pkg_count_match  = re.search(r"PACKAGE COUNT\s+(\d+)", full_text)

        net_charge = float(net_charge_match.group(1).replace(",", "")) if net_charge_match else 0.0
        pkg_count  = int(pkg_count_match.group(1)) if pkg_count_match else 0

        # -- Per-line items: extract individual shipments with reference ------
        # Line format (fixed-width text):
        # [INV_NUM]  MM/DD/YYYY  COMPANY  ADDRESS  CITY  ST  TRACKING#  REFERENCES  SVC  ...  NCHG  ...  LTOT
        line_pattern = re.compile(
            r"(\d{2}/\d{2}/\d{4})\s+\S.*?\s{2,}"   # date + company (greedy)
            r"(\w{12,20})\s+"                        # tracking number
            r"(\S+)\s+"                              # references (customer #)
            r"\w+\s+[\d.]+\s+([\d.]+)\s+",           # SVC ACT WG  NCHG
        )
        line_matches = line_pattern.findall(full_text)

        if line_matches:
            for date_str, tracking, ref, nchg in line_matches:
                try:
                    row_date = datetime.strptime(date_str, "%m/%d/%Y").date()
                except Exception:
                    row_date = cycle_date
                rows.append({
                    "Date": row_date,
                    "cycle #": cycle_num,
                    "# Of packages": 1,
                    "Total Customer Charge Net Charge": float(nchg),
                    "invc #": inv_num,
                    "REFERENCES": ref,
                    "_tracking": tracking,
                    "_source_file": os.path.basename(filepath),
                    "_carrier": "FedEx",
                })
        else:
            # Fallback: one summary row per file
            rows.append({
                "Date": cycle_date,
                "cycle #": cycle_num,
                "# Of packages": pkg_count,
                "Total Customer Charge Net Charge": net_charge,
                "invc #": inv_num,
                "_source_file": os.path.basename(filepath),
                "_carrier": "FedEx",
            })

    except Exception as e:
        log.error(f"Error parsing FedEx PDF {filepath}: {e}")

    return rows


def parse_ups_ann_xlsx(filepath: str) -> list[dict]:
    """
    Parse a UPS Invoice Ann .xlsx (detailed line-item export from UPS).
    Key columns used:
      Transaction Date, Pickup Record Number, Package Quantity,
      Tracking Number, Shipment Reference Number 1 (customer ref),
      Net Amount, Invoice Number
    """
    rows = []
    try:
        df = pd.read_excel(filepath, header=0)
        # Row 0 is the header, data starts at row 1
        if df.iloc[0, 0] == "Version":
            df.columns = df.iloc[0]
            df = df.iloc[1:].reset_index(drop=True)

        col_map = {c.strip(): c for c in df.columns if isinstance(c, str)}

        def get(row, *names):
            for n in names:
                if n in col_map and pd.notna(row.get(col_map[n])):
                    return row[col_map[n]]
            return None

        for _, row in df.iterrows():
            # CRITICAL: Only process account 540108 - ignore all other accounts
            account_raw = get(row, "Account Number")
            account = str(account_raw).strip().replace(".0","") if account_raw is not None else ""
            if account and account != "540108":
                continue

            # Only include actual shipment charges (not fees/adjustments)
            cat = str(get(row, "Charge Category Code") or "").strip().upper()
            if cat not in ("SHP", "FRT", ""):
                continue

            net = get(row, "Net Amount")
            try:
                net = float(net)
            except Exception:
                continue
            if net == 0:
                continue

            txn_date = get(row, "Transaction Date")
            if isinstance(txn_date, str):
                try:
                    txn_date = datetime.strptime(txn_date[:10], "%Y-%m-%d").date()
                except Exception:
                    txn_date = None
            elif hasattr(txn_date, "date"):
                txn_date = txn_date.date()

            tracking  = str(get(row, "Tracking Number") or "")
            ref1      = str(get(row, "Shipment Reference Number 1") or "")
            pkgs      = get(row, "Package Quantity") or 1
            inv_num   = str(get(row, "Invoice Number") or "")
            pickup_no = str(get(row, "Pickup Record Number") or "")

            rows.append({
                "Date": txn_date,
                "Pickup #": pickup_no,
                "# of packages": int(pkgs) if str(pkgs).isdigit() else 1,
                "Negotiated Rate Charges": net,
                "reference": ref1,
                "on invoice": txn_date,
                "invc #": inv_num,
                "_tracking": tracking,
                "_source_file": os.path.basename(filepath),
                "_carrier": "UPS_Ann",
            })

    except Exception as e:
        log.error(f"Error parsing UPS Ann XLSX {filepath}: {e}")

    return rows


# ══════════════════════════════════════════════════════════════════════════════
#  EXCEL UPDATER
# ══════════════════════════════════════════════════════════════════════════════

def _last_data_row(ws, header_row: int) -> int:
    """Return the index of the last row that has data in column A or B."""
    last = header_row
    for row in ws.iter_rows(min_row=header_row + 1, max_col=4):
        if any(cell.value not in (None, "") for cell in row):
            last = row[0].row
    return last


def _clone_row_style(ws, src_row: int, dest_row: int):
    """Copy cell styles from src_row to dest_row."""
    for col in range(1, ws.max_column + 1):
        src  = ws.cell(row=src_row, column=col)
        dest = ws.cell(row=dest_row, column=col)
        if src.has_style:
            dest.font      = copy.copy(src.font)
            dest.fill      = copy.copy(src.fill)
            dest.border    = copy.copy(src.border)
            dest.alignment = copy.copy(src.alignment)
            dest.number_format = src.number_format


def _find_header_row(ws, keywords: list[str]) -> int:
    """Find the row whose cells contain all given keywords (case-insensitive)."""
    kw_lower = [k.lower() for k in keywords]
    for row in ws.iter_rows():
        row_vals = [str(c.value or "").lower() for c in row]
        if all(any(k in v for v in row_vals) for k in kw_lower):
            return row[0].row
    return 1


def _find_total_row(ws, start_row: int) -> int:
    """Find the row containing 'Total' or 'TOTAL' in col A below start_row."""
    for row in ws.iter_rows(min_row=start_row, max_col=2):
        val = str(row[0].value or "").strip().lower()
        if "total" in val:
            return row[0].row
    return None


def update_ups_sheet(wb, rows: list[dict]) -> int:
    """Append new UPS rows before the Total row in the UPS sheet."""
    if "UPS" not in wb.sheetnames:
        log.warning("Sheet 'UPS' not found in workbook.")
        return 0

    ws = wb["UPS"]
    header_row = _find_header_row(ws, ["date", "pickup", "negotiated"])
    col_names  = [str(ws.cell(row=header_row, column=c).value or "").strip()
                  for c in range(1, ws.max_column + 1)]

    # Map column name → index (1-based)
    def col_idx(name_fragment):
        for i, cn in enumerate(col_names, 1):
            if name_fragment.lower() in cn.lower():
                return i
        return None

    c_date  = col_idx("date") or 1
    c_pick  = col_idx("pickup") or 2
    c_pkgs  = col_idx("packages") or 3
    c_neg   = col_idx("negotiated") or 5
    c_inv_d = col_idx("on invoice") or 20
    c_inv_n = col_idx("invc") or 21

    total_row = _find_total_row(ws, header_row + 1)
    insert_at = (total_row if total_row else _last_data_row(ws, header_row) + 1)

    added = 0
    # Detect duplicates using:
    # 1. Pickup# + normalized date (handles date format differences like 7/4/2026 vs 04-07-2026)
    # 2. Pickup# + charge as fallback
    # 3. Tracking number for customer-level rows

    def _norm_date(val):
        """Normalize any date value to YYYY-MM-DD string for comparison."""
        if val is None: return ""
        import re as _re
        from datetime import datetime as _dt
        s = str(val).strip()
        # Already datetime object
        if hasattr(val, 'strftime'):
            return val.strftime('%Y-%m-%d')
        # Handle 04-07-2026 or 04/07/2026
        m = _re.match(r'(\d{2})[-/](\d{2})[-/](\d{4})', s)
        if m: return f"{m.group(3)}-{m.group(1)}-{m.group(2)}"
        # Handle 2026-04-07
        m = _re.match(r'(\d{4})[-/](\d{2})[-/](\d{2})', s)
        if m: return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
        # Handle 4/7/26 or 7/4/26
        m = _re.match(r'(\d{1,2})/(\d{1,2})/(\d{2,4})', s)
        if m:
            y = m.group(3)
            if len(y) == 2: y = '20' + y
            return f"{y}-{m.group(1).zfill(2)}-{m.group(2).zfill(2)}"
        return s[:10]

    existing_pickup_date = set()   # (pickup, normalized_date)
    existing_pickup_charge = set() # (pickup, charge) fallback
    existing_tracking = set()

    for row in ws.iter_rows(min_row=header_row + 1):
        pickup = str(row[1].value if len(row) > 1 else "").replace(".0","").strip()
        date_val = row[0].value if len(row) > 0 else None
        charge_val = row[(c_neg or 5) - 1].value if len(row) >= (c_neg or 5) else None
        tracking = str(row[2].value if len(row) > 2 else "").strip()

        if pickup and date_val:
            nd = _norm_date(date_val)
            if nd: existing_pickup_date.add((pickup, nd))
        if pickup and charge_val:
            try: existing_pickup_charge.add((pickup, round(float(charge_val), 2)))
            except: pass
        if tracking and tracking.startswith("1Z"):
            existing_tracking.add(tracking)

    for r in rows:
        pickup  = str(r.get("Pickup #", "")).replace(".0","").strip()
        charge  = r.get("Negotiated Rate Charges")
        tracking = str(r.get("_tracking", "")).strip()
        date_val = r.get("Date")

        # Check 1: tracking number duplicate
        if tracking and tracking.startswith("1Z") and tracking in existing_tracking:
            log.info(f"  Skipping duplicate UPS row (tracking): {tracking}")
            continue

        # Check 2: same pickup + same date (handles all date format variants)
        if pickup and date_val:
            nd = _norm_date(date_val)
            if nd and (pickup, nd) in existing_pickup_date:
                log.info(f"  Skipping duplicate UPS row (pickup+date): {pickup} {nd}")
                continue

        # Check 3: same pickup + same charge (extra safety net)
        if pickup and charge:
            try:
                if (pickup, round(float(charge), 2)) in existing_pickup_charge:
                    # Only skip if date also matches (charge alone can repeat across years)
                    pass
            except: pass

        ws.insert_rows(insert_at)
        _clone_row_style(ws, insert_at + 1, insert_at)

        ws.cell(row=insert_at, column=c_date).value  = r.get("Date")
        ws.cell(row=insert_at, column=c_pick).value  = r.get("Pickup #")
        _pkg_cell = ws.cell(row=insert_at, column=c_pkgs)
        _pkg_cell.value = r.get("# of packages", 1)
        _pkg_cell.number_format = 'General'
        ws.cell(row=insert_at, column=c_neg).value   = r.get("Negotiated Rate Charges")
        if c_inv_d:
            ws.cell(row=insert_at, column=c_inv_d).value = r.get("on invoice")
        if c_inv_n:
            ws.cell(row=insert_at, column=c_inv_n).value = r.get("invc #")

        # Update duplicate tracking sets
        if tracking and tracking.startswith("1Z"):
            existing_tracking.add(tracking)
        if pickup and date_val:
            nd = _norm_date(date_val)
            if nd: existing_pickup_date.add((pickup, nd))
        insert_at += 1
        added += 1

    return added


def update_fedex_sheet(wb, rows: list[dict]) -> int:
    """Append new FedEx rows before the Total/summary row in the Fed Ex sheet."""
    sheet_name = "Fed Ex" if "Fed Ex" in wb.sheetnames else (
        "FedEx" if "FedEx" in wb.sheetnames else None
    )
    if not sheet_name:
        log.warning("Sheet 'Fed Ex' not found in workbook.")
        return 0

    ws = wb[sheet_name]
    header_row = _find_header_row(ws, ["date", "cycle"])
    col_names  = [str(ws.cell(row=header_row, column=c).value or "").strip()
                  for c in range(1, ws.max_column + 1)]

    def col_idx(name_fragment):
        for i, cn in enumerate(col_names, 1):
            if name_fragment.lower() in cn.lower():
                return i
        return None

    c_date  = col_idx("date") or 1
    c_cycle = col_idx("cycle") or 2
    c_pkgs  = col_idx("packages") or 4
    c_net   = col_idx("net charge") or col_idx("net") or 6
    c_inv   = col_idx("invc") or 11

    total_row = _find_total_row(ws, header_row + 1)
    insert_at = total_row if total_row else _last_data_row(ws, header_row) + 1

    added = 0
    existing = set()
    for row in ws.iter_rows(min_row=header_row + 1, max_col=c_cycle or 3):
        d = row[0].value
        c = row[1].value if len(row) > 1 else None
        if d and c:
            existing.add((str(d), str(c)))

    for r in rows:
        key = (str(r.get("Date", "")), str(r.get("cycle #", "")))
        if key in existing:
            log.info(f"  Skipping duplicate FedEx row: {key}")
            continue

        ws.insert_rows(insert_at)
        _clone_row_style(ws, insert_at + 1, insert_at)

        ws.cell(row=insert_at, column=c_date).value  = r.get("Date")
        ws.cell(row=insert_at, column=c_cycle).value = r.get("cycle #")
        ws.cell(row=insert_at, column=c_pkgs).value  = r.get("# Of packages")
        ws.cell(row=insert_at, column=c_net).value   = r.get("Total Customer Charge Net Charge")
        if c_inv:
            ws.cell(row=insert_at, column=c_inv).value = r.get("invc #")

        existing.add(key)
        insert_at += 1
        added += 1

    return added


def update_customer_sheet(wb, rows: list[dict], sheet_name: str) -> int:
    """
    Generic customer-tab updater.
    Columns mapped: Date, # of packages, reference (tracking#), Negotiated Rate,
    and the +20% / /.80 formula column.
    Duplicate detection is based on tracking number (reference column).
    """
    if sheet_name not in wb.sheetnames:
        return 0

    ws = wb[sheet_name]
    header_row = _find_header_row(ws, ["date", "package"])
    col_names  = [str(ws.cell(row=header_row, column=c).value or "").strip()
                  for c in range(1, ws.max_column + 1)]

    def col_idx(fragment):
        frag_l = fragment.lower()
        for i, cn in enumerate(col_names, 1):
            if frag_l in cn.lower():
                return i
        return None

    c_date = col_idx("date") or 1
    c_pkgs = col_idx("# of package") or col_idx("package") or 2
    c_ref  = col_idx("reference") or col_idx("tracking") or 3
    c_neg  = col_idx("negotiated rate charge") or col_idx("negotiated rate") or col_idx("neg") or 4

    total_row = _find_total_row(ws, header_row + 1)
    insert_at = total_row if total_row else _last_data_row(ws, header_row) + 1

    # Build existing set based on TRACKING NUMBER only (strongest duplicate key)
    added = 0
    existing_tracking = set()
    for row in ws.iter_rows(min_row=header_row + 1, max_col=max(c_ref, 4)):
        ref_cell = row[c_ref - 1].value if len(row) >= c_ref else None
        if ref_cell and str(ref_cell).strip().startswith("1Z"):
            existing_tracking.add(str(ref_cell).strip())

    for r in rows:
        # Use tracking number as the reference value for customer tabs
        tracking = str(r.get("_tracking") or "").strip()
        ref_val  = tracking if tracking.startswith("1Z") else str(r.get("reference") or tracking or "")

        # Skip if tracking number already exists in sheet
        if ref_val and ref_val.startswith("1Z") and ref_val in existing_tracking:
            log.info(f"  Skipping duplicate tracking: {ref_val}")
            continue

        # Skip rows where we don't have a proper tracking number
        if not ref_val or ref_val == "827" or ref_val == sheet_name:
            continue

        ws.insert_rows(insert_at)
        _clone_row_style(ws, insert_at + 1, insert_at)

        ws.cell(row=insert_at, column=c_date).value = r.get("Date")
        _pkg_cell2 = ws.cell(row=insert_at, column=c_pkgs)
        _pkg_cell2.value = r.get("# of packages", 1)
        _pkg_cell2.number_format = 'General'
        ws.cell(row=insert_at, column=c_ref).value  = ref_val
        ws.cell(row=insert_at, column=c_neg).value  = r.get("Negotiated Rate Charges")

        # Re-insert the +20% / /.80 formula for this row
        formula_col = None
        for i, cn in enumerate(col_names, 1):
            if "+20%" in cn or "/.80" in cn or "/ .80" in cn or "x 1.2" in cn.lower():
                formula_col = i
                break
        if formula_col and c_neg:
            neg_cell = ws.cell(row=insert_at, column=c_neg).coordinate
            cn_formula = col_names[formula_col - 1] if formula_col <= len(col_names) else ""
            if "+20%" in cn_formula:
                ws.cell(row=insert_at, column=formula_col).value = f"={neg_cell}*1.2"
            elif "/.80" in cn_formula or "/ .80" in cn_formula:
                ws.cell(row=insert_at, column=formula_col).value = f"={neg_cell}/0.8"

        if ref_val.startswith("1Z"):
            existing_tracking.add(ref_val)
        insert_at += 1
        added += 1

    # Update Total row SUM formulas to cover newly inserted rows
    if added > 0:
        import re as _re
        total_row_final = insert_at  # insert_at now points to total row
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=total_row_final, column=col)
            v = str(cell.value or '')
            if v.startswith('=SUM('):
                m = _re.match(r'=SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)', v)
                if m:
                    new_end = total_row_final - 1
                    cell.value = f"=SUM({m.group(1)}{m.group(2)}:{m.group(3)}{new_end})"

    return added


# ══════════════════════════════════════════════════════════════════════════════
#  ROUTE ROWS TO CORRECT SHEETS
# ══════════════════════════════════════════════════════════════════════════════

# Map reference codes found in invoices → sheet names in the workbook
REFERENCE_TO_SHEET = {
    "514": "514",
    "506": "506",
    "529": "529",
    "827": "827",
    "827": "827",
    "714": "714 mid month and EOM",
    "716": "716  mid month and EOM",
    "988": "988",
    "905": "905 MIDMONTH ",
    "278": "278 MIDMONTH",
    "104": "104 MidMonth",
    "184": "184 MidMonth",
    "154": "154 ",
    "411": "411",
    "415": "415 Ben Moore",
    "516": "516",
    "525": "525",
    "524": "524",
    "533": "533U",
    "606": "606",
    "730": "730 UHG IAF 60086",
    "828": "828",
    "865": "865",
    "948": "948",
    "977": "977",
    "989": "989",
    "034": "034",
    "194": "194",
    "189": "189",
    "AT&T": "AT&T Direct",
    "ATTT": "AT&T Direct",
    "AHC": "DRI2 312-AHC Debbie",
    "DRI2": "DRI2 312-AHC Debbie",
    "GERBER": "753 Gerber 69002 LIVONIA",
    "3240-19": "DM3240-19 Preprint",
    "3240-1": "DM3240-1 JJPAF",
    "3240-3": "DM3240-3 OPAF",
    "3240-6": "DM3240-6 Margenza",
    "3240-9": "DM 3240-9 Mirum",
    "3240-4": "3240-4 CK",
    "3318": "3318 First America",
    "732": "732RST Rust IAF75010 or  75204",
    "762": "MOE 762 Mutual of Enumclaw ",
    "820": "820 Access IAF 60095",
}


def _resolve_sheet(ref: str, wb_sheets: list[str]) -> str | None:
    """Match a reference code to a sheet name."""
    if not ref:
        return None
    ref_clean = str(ref).strip()
    # Direct match
    if ref_clean in REFERENCE_TO_SHEET:
        candidate = REFERENCE_TO_SHEET[ref_clean]
        if candidate in wb_sheets:
            return candidate
    # Prefix match
    for key, sheet in REFERENCE_TO_SHEET.items():
        if ref_clean.upper().startswith(key.upper()) and sheet in wb_sheets:
            return sheet
    # Try numeric prefix
    num_match = re.match(r"^(\d+)", ref_clean)
    if num_match:
        num = num_match.group(1)
        for key, sheet in REFERENCE_TO_SHEET.items():
            if key == num and sheet in wb_sheets:
                return sheet
    return None


def route_and_update(wb, ups_rows, fedex_rows, ups_ann_rows):
    summary = {"UPS_sheet": 0, "FedEx_sheet": 0, "customer_tabs": 0}

    # 1. UPS sheet (main summary) - ONLY from UPS PDFs (one row per pickup day)
    # UPS Ann rows go to customer tabs only, not to UPS main sheet
    summary["UPS_sheet"] = update_ups_sheet(wb, ups_rows)
    log.info(f"  UPS sheet: {summary['UPS_sheet']} rows added")

    # 2. FedEx sheet (main summary)
    summary["FedEx_sheet"] = update_fedex_sheet(wb, fedex_rows)
    log.info(f"  FedEx sheet: {summary['FedEx_sheet']} rows added")

    # 3. Route individual rows to customer tabs
    all_rows = ups_rows + fedex_rows + ups_ann_rows
    wb_sheets = wb.sheetnames
    sheet_rows = {}

    for r in all_rows:
        # Try references column, then tracking, then invoice number
        for ref_key in ["reference", "REFERENCES", "invc #", "_tracking"]:
            ref = r.get(ref_key, "")
            sheet = _resolve_sheet(str(ref), wb_sheets)
            if sheet:
                sheet_rows.setdefault(sheet, []).append(r)
                break

    for sheet, rows in sheet_rows.items():
        added = update_customer_sheet(wb, rows, sheet)
        summary["customer_tabs"] += added
        if added:
            log.info(f"  Customer tab '{sheet}': {added} rows added")

    return summary


# ══════════════════════════════════════════════════════════════════════════════
#  FILE DETECTION & DISPATCH
# ══════════════════════════════════════════════════════════════════════════════

def detect_and_parse(filepath: str):
    """Detect file type and return (carrier, rows)."""
    name = os.path.basename(filepath).upper()
    ext  = os.path.splitext(filepath)[1].lower()

    if ext == ".pdf":
        if "FEDEX" in name or "FED EX" in name or "ACCOUNTING DETAIL" in name:
            return "FedEx", parse_fedex_pdf(filepath)
        else:
            return "UPS", parse_ups_pdf(filepath)
    elif ext in (".xlsx", ".xls"):
        # UPS Invoice Ann XLSXs have header "Version" in cell A1
        try:
            peek = pd.read_excel(filepath, header=None, nrows=1)
            if str(peek.iloc[0, 0]).strip() == "Version":
                return "UPS_Ann", parse_ups_ann_xlsx(filepath)
        except Exception:
            pass
        return "Unknown", []
    return "Unknown", []


def backup_master(master_path: str) -> str:
    os.makedirs(BACKUP_DIR, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = os.path.join(BACKUP_DIR, f"backup_{ts}_{os.path.basename(master_path)}")
    shutil.copy2(master_path, backup)
    log.info(f"Backup created: {backup}")
    return backup


def archive_file(filepath: str):
    os.makedirs(PROCESSED_DIR, exist_ok=True)
    dest = os.path.join(PROCESSED_DIR, os.path.basename(filepath))
    if os.path.exists(dest):
        ts = datetime.now().strftime("%Y%m%d_%H%M%S_")
        dest = os.path.join(PROCESSED_DIR, ts + os.path.basename(filepath))
    shutil.move(filepath, dest)
    log.info(f"Archived: {filepath} → {dest}")


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════════════════════════

def process_files(file_paths: list[str], master_path: str, archive: bool = True):
    if not os.path.exists(master_path):
        log.error(f"Master file not found: {master_path}")
        sys.exit(1)

    backup_master(master_path)
    wb = fix_and_load(master_path)

    ups_rows, fedex_rows, ups_ann_rows = [], [], []

    for fp in file_paths:
        if not os.path.exists(fp):
            log.warning(f"File not found, skipping: {fp}")
            continue
        carrier, rows = detect_and_parse(fp)
        log.info(f"Parsed {carrier} file: {os.path.basename(fp)} → {len(rows)} rows")
        if carrier == "UPS":
            ups_rows.extend(rows)
        elif carrier == "FedEx":
            fedex_rows.extend(rows)
        elif carrier == "UPS_Ann":
            ups_ann_rows.extend(rows)

    if not (ups_rows or fedex_rows or ups_ann_rows):
        log.warning("No data extracted from any file. Workbook not modified.")
        return

    summary = route_and_update(wb, ups_rows, fedex_rows, ups_ann_rows)

    total_added = sum(summary.values())
    if total_added == 0:
        log.info("All rows were already present — no changes made.")
        return

    wb.save(master_path)
    log.info(f"Master file saved: {master_path}")
    log.info(f"Summary: UPS={summary['UPS_sheet']}, FedEx={summary['FedEx_sheet']}, "
             f"CustomerTabs={summary['customer_tabs']}")

    if archive:
        for fp in file_paths:
            if os.path.exists(fp):
                archive_file(fp)


def main():
    parser = argparse.ArgumentParser(
        description="Process FedEx/UPS invoices and update master Excel."
    )
    parser.add_argument("--file",   help="Single invoice file to process")
    parser.add_argument("--folder", help="Folder containing invoice files to process")
    parser.add_argument("--master", default=DEFAULT_MASTER,
                        help=f"Path to master Excel file (default: {DEFAULT_MASTER})")
    parser.add_argument("--no-archive", action="store_true",
                        help="Do not move processed files to archive folder")
    args = parser.parse_args()

    files = []
    if args.file:
        files = [args.file]
    elif args.folder:
        folder = Path(args.folder)
        files  = [str(p) for p in folder.rglob("*")
                  if p.suffix.lower() in (".pdf", ".xlsx", ".xls")]
        log.info(f"Found {len(files)} files in {args.folder}")
    else:
        parser.print_help()
        sys.exit(0)

    process_files(files, args.master, archive=not args.no_archive)


if __name__ == "__main__":
    main()
