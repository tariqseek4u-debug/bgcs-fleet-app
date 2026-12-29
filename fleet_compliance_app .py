"""
BGCS Fleet & Driver Daily Entry + Compliance Software
-----------------------------------------------------
Built for daily BGCS-1 / BGCS-3 / RELEASED fleet operations.

Features:
1. Import your existing Worksheet.xlsx once (automatically cleans headers,
   section dividers, unicode markers, manufacturer typos, and 19xx date typos).
2. Daily Entry Form: Add new vehicles/drivers right inside the app.
3. Edit & Renew: Update any vehicle/driver record (renew Iqama, Fahas,
   Insurance, License, Aramco ID, or swap driver with automatic replacement log).
4. Release Vehicle: Move any active vehicle to RELEASED in one click.
5. Persistent Local Storage: Saves automatically to `fleet_data.db` (SQLite)
   in the same folder, so daily entries stay saved when you close the app.
   (If hosted on Streamlit Community Cloud, always click "Export Master Excel"
   at the end of your session to keep a permanent backup on your PC.)
6. One-Click Excel Export: Downloads a clean 5-tab Excel workbook with
   Summary, Compliance Alerts, Active Fleet, Released Vehicles, and Data Audit.

How to run:
  Web App (Daily Entry + Dashboard):  streamlit run fleet_compliance_app.py
  Command Line (Clean Excel only):    python fleet_compliance_app.py Worksheet.xlsx
"""

from __future__ import annotations

import datetime as dt
import io
import re
import sqlite3
import sys
from pathlib import Path
from typing import Any, Tuple

import openpyxl
import pandas as pd

# ---------------------------------------------------------------------------
# 1. CONFIGURATION & STANDARDIZATION
# ---------------------------------------------------------------------------

DB_PATH = Path("fleet_data.db")

STANDARD_MANUFACTURERS = {
    "ISSUZU": "ISUZU",
    "ISUZU": "ISUZU",
    "TOYOTA": "TOYOTA",
    "MITSUBISHI": "MITSUBISHI",
    "CHANGAN": "CHANGAN",
    "GREAT WALL": "GREAT WALL",
    "KINGLONG": "KINGLONG",
    "YOUTONG": "YUTONG",
    "YUTONG": "YUTONG",
    "ASHOK LETYLAND": "ASHOK LEYLAND",
    "ASHOK LEYLAND": "ASHOK LEYLAND",
    "ASHOK": "ASHOK LEYLAND",
}

EXPIRY_COLUMNS = [
    "Insurance Expiry",
    "Fahas Expiry",
    "Iqama Expiry",
    "Driving License Expiry",
    "Aramco Sticker Expiry",
    "Aramco ID Expiry Date",
]

ACTIVE_COLUMNS = [
    "ID",
    "Site",
    "Working Station",
    "Vehicle Type",
    "Plate Number",
    "Manufacturer",
    "Driver Name",
    "Iqama Number",
    "Phone Number",
    "Joining Date",
    "Insurance Expiry",
    "Fahas Expiry",
    "Iqama Expiry",
    "Driving License Expiry",
    "Aramco Sticker Expiry",
    "Aramco ID",
    "Aramco ID Expiry Date",
    "Agreement/Chamber",
    "TAR Documents",
    "Replaced Date",
    "Replaced Remarks",
    "Updated At",
]

RELEASED_COLUMNS = [
    "ID",
    "Site",
    "Vehicle Type",
    "Plate Number",
    "Driver Name",
    "Iqama Number",
    "Joining Date",
    "Released Date",
    "Remarks",
]

SECTION_LABELS = {"mini bus", "large bus", "pick-up", "pickup"}


def clean_text(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, float) and pd.isna(value):
        return None
    s = str(value)
    s = re.sub(r"[\u200b-\u200f\u202a-\u202e\ufeff]", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s if s else None


def normalize_manufacturer(value: Any) -> str | None:
    text = clean_text(value)
    if not text:
        return None
    return STANDARD_MANUFACTURERS.get(text.upper(), text.upper())


def _apply_century_fix(
    ts: pd.Timestamp,
    auto_fix_typos: bool,
    fix_year_min: int,
    fix_year_max: int,
) -> Tuple[pd.Timestamp, str | None, bool]:
    if ts.year < 2005:
        candidate_year = ts.year + 100
        if auto_fix_typos and fix_year_min <= candidate_year <= fix_year_max:
            try:
                fixed = ts.replace(year=candidate_year)
            except ValueError:
                fixed = ts.replace(year=candidate_year, day=28)
            return fixed, f"Auto-fixed century typo: {ts.year} -> {candidate_year}", True
        return ts, f"Suspicious year ({ts.year}) — check typo/Hijri entry", False
    return ts, None, False


def parse_date_cell(
    value: Any,
    auto_fix_typos: bool = True,
    fix_year_min: int = 2015,
    fix_year_max: int = 2030,
) -> Tuple[pd.Timestamp | None, str | None, bool]:
    if value is None:
        return None, None, False
    if isinstance(value, (dt.datetime, dt.date, pd.Timestamp)):
        ts = pd.Timestamp(value)
        return _apply_century_fix(ts, auto_fix_typos, fix_year_min, fix_year_max)
    if isinstance(value, (int, float)):
        ival = int(value)
        if 1990 <= ival <= 2040:
            return pd.Timestamp(year=ival, month=12, day=31), f"Year-only value ({ival})", False
        return None, f"Unrecognized numeric date ({value})", False
    text = clean_text(value)
    if not text:
        return None, None, False
    if re.fullmatch(r"\d{4}", text):
        ival = int(text)
        return pd.Timestamp(year=ival, month=12, day=31), f"Year-only value ({ival})", False
    ts = pd.to_datetime(text, errors="coerce")
    if pd.isna(ts):
        return None, f"Unparseable date ({text})", False
    return _apply_century_fix(ts, auto_fix_typos, fix_year_min, fix_year_max)


def to_iso_date(val: Any) -> str | None:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    if isinstance(val, pd.Timestamp):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, (dt.datetime, dt.date)):
        return val.strftime("%Y-%m-%d")
    text = clean_text(val)
    return text


def from_iso_date(val: Any) -> dt.date | None:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    ts = pd.to_datetime(val, errors="coerce")
    if pd.isna(ts):
        return None
    return ts.date()


def clean_phone(value: Any) -> Tuple[str | None, str | None]:
    if value is None:
        return None, None
    if isinstance(value, (dt.datetime, dt.date, pd.Timestamp)):
        return None, f"Date entered in Phone column ({pd.Timestamp(value).date()})"
    text = clean_text(value)
    if not text:
        return None, None
    digits = re.sub(r"\D", "", text)
    if not digits:
        return None, f"Invalid phone ({text})"
    return digits, None


def clean_iqama(value: Any) -> Tuple[str | None, str | None]:
    if value is None:
        return None, None
    if isinstance(value, float) and pd.isna(value):
        return None, None
    text = clean_text(value)
    if not text:
        return None, None
    digits = re.sub(r"\D", "", text.split(".")[0])
    if len(digits) != 10:
        return digits, f"Iqama length is {len(digits)} (expected 10 digits)"
    return digits, None


# ---------------------------------------------------------------------------
# 2. LOCAL SQLITE DATABASE (SAVES DAILY ENTRIES AUTOMATICALLY)
# ---------------------------------------------------------------------------

def get_conn(db_path: Path = DB_PATH) -> sqlite3.Connection:
    conn = sqlite3.connect(str(db_path), check_same_thread=False)
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS active_fleet (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            site TEXT,
            working_station TEXT,
            vehicle_type TEXT,
            plate_number TEXT,
            manufacturer TEXT,
            driver_name TEXT,
            iqama_number TEXT,
            phone_number TEXT,
            joining_date TEXT,
            insurance_expiry TEXT,
            fahas_expiry TEXT,
            iqama_expiry TEXT,
            driving_license_expiry TEXT,
            aramco_sticker_expiry TEXT,
            aramco_id TEXT,
            aramco_id_expiry TEXT,
            agreement_chamber TEXT,
            tar_documents TEXT,
            replaced_date TEXT,
            replaced_remarks TEXT,
            updated_at TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS released_fleet (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            site TEXT,
            vehicle_type TEXT,
            plate_number TEXT,
            driver_name TEXT,
            iqama_number TEXT,
            joining_date TEXT,
            released_date TEXT,
            remarks TEXT
        )
        """
    )
    conn.commit()
    return conn


def db_has_data(db_path: Path = DB_PATH) -> bool:
    conn = get_conn(db_path)
    a = conn.execute("SELECT COUNT(*) FROM active_fleet").fetchone()[0]
    r = conn.execute("SELECT COUNT(*) FROM released_fleet").fetchone()[0]
    conn.close()
    return (a + r) > 0


def save_dataframes_to_db(active_df: pd.DataFrame, released_df: pd.DataFrame, db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    conn.execute("DELETE FROM active_fleet")
    conn.execute("DELETE FROM released_fleet")

    for _, row in active_df.iterrows():
        conn.execute(
            """
            INSERT INTO active_fleet (
                site, working_station, vehicle_type, plate_number, manufacturer,
                driver_name, iqama_number, phone_number, joining_date,
                insurance_expiry, fahas_expiry, iqama_expiry, driving_license_expiry,
                aramco_sticker_expiry, aramco_id, aramco_id_expiry,
                agreement_chamber, tar_documents, replaced_date, replaced_remarks, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                clean_text(row.get("Site")),
                clean_text(row.get("Working Station")),
                clean_text(row.get("Vehicle Type")),
                clean_text(row.get("Plate Number")),
                normalize_manufacturer(row.get("Manufacturer")),
                clean_text(row.get("Driver Name")),
                clean_text(row.get("Iqama Number")),
                clean_text(row.get("Phone Number")),
                to_iso_date(row.get("Joining Date")),
                to_iso_date(row.get("Insurance Expiry")),
                to_iso_date(row.get("Fahas Expiry")),
                to_iso_date(row.get("Iqama Expiry")),
                to_iso_date(row.get("Driving License Expiry")),
                to_iso_date(row.get("Aramco Sticker Expiry")),
                clean_text(row.get("Aramco ID")),
                to_iso_date(row.get("Aramco ID Expiry Date")),
                clean_text(row.get("Agreement/Chamber")),
                clean_text(row.get("TAR Documents")),
                to_iso_date(row.get("Replaced Date")),
                clean_text(row.get("Replaced Remarks")),
                now_str,
            ),
        )

    for _, row in released_df.iterrows():
        conn.execute(
            """
            INSERT INTO released_fleet (
                site, vehicle_type, plate_number, driver_name,
                iqama_number, joining_date, released_date, remarks
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                clean_text(row.get("Site")),
                clean_text(row.get("Vehicle Type")),
                clean_text(row.get("Plate Number")),
                clean_text(row.get("Driver Name")),
                clean_text(row.get("Iqama Number")),
                to_iso_date(row.get("Joining Date")),
                to_iso_date(row.get("Released Date")),
                clean_text(row.get("Remarks")),
            ),
        )
    conn.commit()
    conn.close()


def load_from_db(db_path: Path = DB_PATH) -> Tuple[pd.DataFrame, pd.DataFrame]:
    conn = get_conn(db_path)
    active_raw = pd.read_sql_query("SELECT * FROM active_fleet ORDER BY site, vehicle_type, id", conn)
    released_raw = pd.read_sql_query("SELECT * FROM released_fleet ORDER BY id DESC", conn)
    conn.close()

    active_rename = {
        "id": "ID",
        "site": "Site",
        "working_station": "Working Station",
        "vehicle_type": "Vehicle Type",
        "plate_number": "Plate Number",
        "manufacturer": "Manufacturer",
        "driver_name": "Driver Name",
        "iqama_number": "Iqama Number",
        "phone_number": "Phone Number",
        "joining_date": "Joining Date",
        "insurance_expiry": "Insurance Expiry",
        "fahas_expiry": "Fahas Expiry",
        "iqama_expiry": "Iqama Expiry",
        "driving_license_expiry": "Driving License Expiry",
        "aramco_sticker_expiry": "Aramco Sticker Expiry",
        "aramco_id": "Aramco ID",
        "aramco_id_expiry": "Aramco ID Expiry Date",
        "agreement_chamber": "Agreement/Chamber",
        "tar_documents": "TAR Documents",
        "replaced_date": "Replaced Date",
        "replaced_remarks": "Replaced Remarks",
        "updated_at": "Updated At",
    }
    released_rename = {
        "id": "ID",
        "site": "Site",
        "vehicle_type": "Vehicle Type",
        "plate_number": "Plate Number",
        "driver_name": "Driver Name",
        "iqama_number": "Iqama Number",
        "joining_date": "Joining Date",
        "released_date": "Released Date",
        "remarks": "Remarks",
    }
    active_df = active_raw.rename(columns=active_rename)
    released_df = released_raw.rename(columns=released_rename)
    return active_df, released_df


def insert_active_record(record: dict[str, Any], db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    conn.execute(
        """
        INSERT INTO active_fleet (
            site, working_station, vehicle_type, plate_number, manufacturer,
            driver_name, iqama_number, phone_number, joining_date,
            insurance_expiry, fahas_expiry, iqama_expiry, driving_license_expiry,
            aramco_sticker_expiry, aramco_id, aramco_id_expiry,
            agreement_chamber, tar_documents, replaced_date, replaced_remarks, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            clean_text(record.get("Site")),
            clean_text(record.get("Working Station")),
            clean_text(record.get("Vehicle Type")),
            clean_text(record.get("Plate Number")),
            normalize_manufacturer(record.get("Manufacturer")),
            clean_text(record.get("Driver Name")),
            clean_text(record.get("Iqama Number")),
            clean_text(record.get("Phone Number")),
            to_iso_date(record.get("Joining Date")),
            to_iso_date(record.get("Insurance Expiry")),
            to_iso_date(record.get("Fahas Expiry")),
            to_iso_date(record.get("Iqama Expiry")),
            to_iso_date(record.get("Driving License Expiry")),
            to_iso_date(record.get("Aramco Sticker Expiry")),
            clean_text(record.get("Aramco ID")),
            to_iso_date(record.get("Aramco ID Expiry Date")),
            clean_text(record.get("Agreement/Chamber")),
            clean_text(record.get("TAR Documents")),
            to_iso_date(record.get("Replaced Date")),
            clean_text(record.get("Replaced Remarks")),
            now_str,
        ),
    )
    conn.commit()
    conn.close()


def update_active_record(record_id: int, record: dict[str, Any], db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    conn.execute(
        """
        UPDATE active_fleet SET
            site = ?, working_station = ?, vehicle_type = ?, plate_number = ?,
            manufacturer = ?, driver_name = ?, iqama_number = ?, phone_number = ?,
            joining_date = ?, insurance_expiry = ?, fahas_expiry = ?, iqama_expiry = ?,
            driving_license_expiry = ?, aramco_sticker_expiry = ?, aramco_id = ?,
            aramco_id_expiry = ?, agreement_chamber = ?, tar_documents = ?,
            replaced_date = ?, replaced_remarks = ?, updated_at = ?
        WHERE id = ?
        """,
        (
            clean_text(record.get("Site")),
            clean_text(record.get("Working Station")),
            clean_text(record.get("Vehicle Type")),
            clean_text(record.get("Plate Number")),
            normalize_manufacturer(record.get("Manufacturer")),
            clean_text(record.get("Driver Name")),
            clean_text(record.get("Iqama Number")),
            clean_text(record.get("Phone Number")),
            to_iso_date(record.get("Joining Date")),
            to_iso_date(record.get("Insurance Expiry")),
            to_iso_date(record.get("Fahas Expiry")),
            to_iso_date(record.get("Iqama Expiry")),
            to_iso_date(record.get("Driving License Expiry")),
            to_iso_date(record.get("Aramco Sticker Expiry")),
            clean_text(record.get("Aramco ID")),
            to_iso_date(record.get("Aramco ID Expiry Date")),
            clean_text(record.get("Agreement/Chamber")),
            clean_text(record.get("TAR Documents")),
            to_iso_date(record.get("Replaced Date")),
            clean_text(record.get("Replaced Remarks")),
            now_str,
            int(record_id),
        ),
    )
    conn.commit()
    conn.close()


def release_active_record(record_id: int, released_date: dt.date, remarks: str = "", db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    row = conn.execute(
        "SELECT site, vehicle_type, plate_number, driver_name, iqama_number, joining_date FROM active_fleet WHERE id = ?",
        (int(record_id),),
    ).fetchone()
    if row:
        conn.execute(
            """
            INSERT INTO released_fleet (
                site, vehicle_type, plate_number, driver_name,
                iqama_number, joining_date, released_date, remarks
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (row[0], row[1], row[2], row[3], row[4], row[5], released_date.strftime("%Y-%m-%d"), clean_text(remarks)),
        )
        conn.execute("DELETE FROM active_fleet WHERE id = ?", (int(record_id),))
        conn.commit()
    conn.close()


# ---------------------------------------------------------------------------
# 3. EXCEL IMPORTER (FOR INITIAL WORKSHEET.XLSX LOAD)
# ---------------------------------------------------------------------------

def parse_excel_workbook(
    file_source: str | Path | io.BytesIO,
    auto_fix_typos: bool = True,
    fix_year_min: int = 2015,
    fix_year_max: int = 2030,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    wb = openpyxl.load_workbook(file_source, data_only=True)
    active_rows: list[dict[str, Any]] = []
    released_rows: list[dict[str, Any]] = []

    for sheet_name in wb.sheetnames:
        if sheet_name.strip().upper() == "RELEASED":
            continue
        ws = wb[sheet_name]
        current_category = "Pick-Up"

        for row_idx in range(4, ws.max_row + 1):
            row = [ws.cell(row_idx, c).value for c in range(1, 22)]
            if not any(v is not None and clean_text(v) is not None for v in row):
                continue

            col0_text = clean_text(row[0])
            if col0_text and col0_text.lower() in SECTION_LABELS:
                current_category = col0_text
                continue

            iqama, _ = clean_iqama(row[11])
            phone, _ = clean_phone(row[13])
            joining_dt, _, _ = parse_date_cell(row[9], auto_fix_typos, fix_year_min, fix_year_max)
            sticker_dt, _, _ = parse_date_cell(row[3], auto_fix_typos, fix_year_min, fix_year_max)
            ins_dt, _, _ = parse_date_cell(row[7], auto_fix_typos, fix_year_min, fix_year_max)
            fahas_dt, _, _ = parse_date_cell(row[8], auto_fix_typos, fix_year_min, fix_year_max)
            iqama_exp_dt, _, _ = parse_date_cell(row[12], auto_fix_typos, fix_year_min, fix_year_max)
            lic_dt, _, _ = parse_date_cell(row[14], auto_fix_typos, fix_year_min, fix_year_max)
            aramco_id_exp_dt, _, _ = parse_date_cell(row[18], auto_fix_typos, fix_year_min, fix_year_max)
            replaced_dt, _, _ = parse_date_cell(row[19], auto_fix_typos, fix_year_min, fix_year_max)

            active_rows.append({
                "Site": clean_text(row[1]) or sheet_name,
                "Working Station": clean_text(row[2]),
                "Vehicle Type": clean_text(row[4]) or current_category,
                "Plate Number": clean_text(row[5]),
                "Manufacturer": normalize_manufacturer(row[6]),
                "Driver Name": clean_text(row[10]),
                "Iqama Number": iqama,
                "Phone Number": phone,
                "Joining Date": to_iso_date(joining_dt),
                "Insurance Expiry": to_iso_date(ins_dt),
                "Fahas Expiry": to_iso_date(fahas_dt),
                "Iqama Expiry": to_iso_date(iqama_exp_dt),
                "Driving License Expiry": to_iso_date(lic_dt),
                "Aramco Sticker Expiry": to_iso_date(sticker_dt),
                "Aramco ID": clean_text(row[17]),
                "Aramco ID Expiry Date": to_iso_date(aramco_id_exp_dt),
                "Agreement/Chamber": clean_text(row[15]),
                "TAR Documents": clean_text(row[16]),
                "Replaced Date": to_iso_date(replaced_dt),
                "Replaced Remarks": clean_text(row.get("Replaced Remarks") if isinstance(row, dict) else row[20]),
            })

    if "RELEASED" in wb.sheetnames:
        ws = wb["RELEASED"]
        for row_idx in range(3, ws.max_row + 1):
            row = [ws.cell(row_idx, c).value for c in range(1, 22)]
            if not any(v is not None and clean_text(v) is not None for v in row):
                continue

            col2 = clean_text(row[2])
            if col2 and col2.lower() == "released":
                joining_dt, _, _ = parse_date_cell(row[9], auto_fix_typos, fix_year_min, fix_year_max)
                iqama, _ = clean_iqama(row[11])
                released_rows.append({
                    "Site": clean_text(row[1]),
                    "Vehicle Type": clean_text(row[4]),
                    "Plate Number": clean_text(row[5]),
                    "Driver Name": clean_text(row[10]),
                    "Iqama Number": iqama,
                    "Joining Date": to_iso_date(joining_dt),
                    "Released Date": None,
                    "Remarks": "Imported from 21-col pasted row",
                })
            else:
                joining_dt, _, _ = parse_date_cell(row[5], auto_fix_typos, fix_year_min, fix_year_max)
                released_dt, _, _ = parse_date_cell(row[6], auto_fix_typos, fix_year_min, fix_year_max)
                iqama, _ = clean_iqama(row[4])
                released_rows.append({
                    "Site": clean_text(row[0]),
                    "Vehicle Type": clean_text(row[1]),
                    "Plate Number": clean_text(row[2]),
                    "Driver Name": clean_text(row[3]),
                    "Iqama Number": iqama,
                    "Joining Date": to_iso_date(joining_dt),
                    "Released Date": to_iso_date(released_dt),
                    "Remarks": None,
                })

    return pd.DataFrame(active_rows), pd.DataFrame(released_rows)


# ---------------------------------------------------------------------------
# 4. LIVE COMPLIANCE ALERTS & DATA QUALITY AUDIT
# ---------------------------------------------------------------------------

def build_alerts_and_audit(
    active_df: pd.DataFrame,
    reference_date: dt.date | None = None,
    warn_days: int = 30,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    if reference_date is None:
        reference_date = dt.date.today()
    ref_ts = pd.Timestamp(reference_date)

    alert_rows: list[dict[str, Any]] = []
    issue_rows: list[dict[str, Any]] = []

    if active_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    # Duplicate plates check
    plate_norm = active_df["Plate Number"].fillna("").str.upper().str.replace(r"\s+", " ", regex=True).str.strip()
    dup_mask = (plate_norm != "") & plate_norm.duplicated(keep=False)
    for _, r in active_df[dup_mask].iterrows():
        issue_rows.append({
            "Site": r.get("Site"),
            "Plate Number": r.get("Plate Number"),
            "Driver Name": r.get("Driver Name"),
            "Severity": "High",
            "Issue Type": "Duplicate Active Plate",
            "Details": f"Plate '{r.get('Plate Number')}' appears more than once in Active Fleet.",
        })

    for _, r in active_df.iterrows():
        if not clean_text(r.get("Driver Name")):
            issue_rows.append({
                "Site": r.get("Site"),
                "Plate Number": r.get("Plate Number"),
                "Driver Name": None,
                "Severity": "High",
                "Issue Type": "Missing Driver Name",
                "Details": "Vehicle has no driver name entered.",
            })

        iq = clean_text(r.get("Iqama Number"))
        if iq:
            iq_digits = re.sub(r"\D", "", iq)
            if len(iq_digits) != 10:
                issue_rows.append({
                    "Site": r.get("Site"),
                    "Plate Number": r.get("Plate Number"),
                    "Driver Name": r.get("Driver Name"),
                    "Severity": "High",
                    "Issue Type": "Invalid Iqama Length",
                    "Details": f"Iqama '{iq}' has {len(iq_digits)} digits (expected 10).",
                })

        for col in EXPIRY_COLUMNS:
            val = r.get(col)
            if val is None or (isinstance(val, float) and pd.isna(val)):
                continue
            ts = pd.to_datetime(val, errors="coerce")
            if pd.isna(ts):
                continue
            if ts.year < 2005:
                status = "Check Date Typo"
                days_left = None
                issue_rows.append({
                    "Site": r.get("Site"),
                    "Plate Number": r.get("Plate Number"),
                    "Driver Name": r.get("Driver Name"),
                    "Severity": "High",
                    "Issue Type": f"Suspicious Date ({col})",
                    "Details": f"Date year is {ts.year} ({ts.date()}). Edit this record to fix it.",
                })
            else:
                days_left = int((ts - ref_ts).days)
                if days_left < 0:
                    status = "EXPIRED"
                elif days_left <= warn_days:
                    status = f"Expiring Soon (≤{warn_days}d)"
                else:
                    status = "Valid"

            if status != "Valid":
                alert_rows.append({
                    "Site": r.get("Site"),
                    "Vehicle Type": r.get("Vehicle Type"),
                    "Plate Number": r.get("Plate Number"),
                    "Driver Name": r.get("Driver Name"),
                    "Phone Number": r.get("Phone Number"),
                    "Document": col,
                    "Expiry Date": ts.date(),
                    "Days Left": days_left,
                    "Status": status,
                })

    alerts_df = pd.DataFrame(alert_rows)
    if not alerts_df.empty:
        alerts_df = alerts_df.sort_values(
            by=["Status", "Days Left", "Site"],
            ascending=[True, True, True],
            na_position="last",
        ).reset_index(drop=True)

    issues_df = pd.DataFrame(issue_rows)
    return alerts_df, issues_df


def export_master_excel(
    active_df: pd.DataFrame,
    released_df: pd.DataFrame,
    alerts_df: pd.DataFrame,
    issues_df: pd.DataFrame,
    output: str | Path | io.BytesIO,
) -> None:
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary_rows = [
            {"Metric": "Total Active Vehicles", "Value": len(active_df)},
            {"Metric": "Active Vehicles — BGCS-1", "Value": int((active_df["Site"] == "BGCS-1").sum()) if not active_df.empty else 0},
            {"Metric": "Active Vehicles — BGCS-3", "Value": int((active_df["Site"] == "BGCS-3").sum()) if not active_df.empty else 0},
            {"Metric": "Total Released Vehicles", "Value": len(released_df)},
            {"Metric": "Expired Documents", "Value": int((alerts_df["Status"] == "EXPIRED").sum()) if not alerts_df.empty else 0},
            {"Metric": "Expiring Soon Documents", "Value": int(alerts_df["Status"].str.startswith("Expiring Soon").sum()) if not alerts_df.empty else 0},
            {"Metric": "Suspicious Date Typos", "Value": int((alerts_df["Status"] == "Check Date Typo").sum()) if not alerts_df.empty else 0},
            {"Metric": "Data Quality Issues", "Value": len(issues_df)},
        ]
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Summary", index=False)
        alerts_df.to_excel(writer, sheet_name="Compliance Alerts", index=False)

        # Clean BGCS-1 and BGCS-3 separate tabs for easy sharing
        if not active_df.empty:
            bgcs1 = active_df[active_df["Site"] == "BGCS-1"].drop(columns=["ID"], errors="ignore")
            bgcs3 = active_df[active_df["Site"] == "BGCS-3"].drop(columns=["ID"], errors="ignore")
            bgcs1.to_excel(writer, sheet_name="BGCS-1", index=False)
            bgcs3.to_excel(writer, sheet_name="BGCS-3", index=False)
            active_df.drop(columns=["ID"], errors="ignore").to_excel(writer, sheet_name="All Active Fleet", index=False)
        else:
            pd.DataFrame().to_excel(writer, sheet_name="All Active Fleet", index=False)

        released_df.drop(columns=["ID"], errors="ignore").to_excel(writer, sheet_name="RELEASED", index=False)
        issues_df.to_excel(writer, sheet_name="Data Quality Audit", index=False)


# ---------------------------------------------------------------------------
# 5. STREAMLIT WEB APP (DAILY ENTRY + EDIT + RELEASE + EXCEL EXPORT)
# ---------------------------------------------------------------------------

def run_streamlit_app() -> None:
    import plotly.express as px
    import streamlit as st

    st.set_page_config(
        page_title="BGCS Fleet Daily Entry & Compliance",
        page_icon="🚚",
        layout="wide",
    )

    st.title("BGCS Fleet Daily Entry & Compliance System")
    st.caption("Add, update, renew, and release vehicles/drivers daily — then export clean Excel anytime.")

    # --- Sidebar: Import, Settings & Export ---
    with st.sidebar:
        st.header("1. Import Master Excel")
        uploaded = st.file_uploader("Upload Worksheet.xlsx", type=["xlsx"])

        st.subheader("Date Typo Auto-Fix (on Import)")
        auto_fix = st.toggle("Auto-fix 19xx typos (e.g. 1930 → 2030)", value=True)
        c_y1, c_y2 = st.columns(2)
        fix_min = c_y1.number_input("From Year", min_value=2005, max_value=2040, value=2015, step=1, disabled=not auto_fix)
        fix_max = c_y2.number_input("To Year", min_value=2005, max_value=2040, value=2030, step=1, disabled=not auto_fix)
        if fix_min > fix_max:
            fix_min, fix_max = fix_max, fix_min

        if uploaded is not None:
            if st.button("Load / Replace Database from Excel", type="primary", use_container_width=True):
                act_imp, rel_imp = parse_excel_workbook(
                    io.BytesIO(uploaded.getvalue()),
                    auto_fix_typos=auto_fix,
                    fix_year_min=int(fix_min),
                    fix_year_max=int(fix_max),
                )
                save_dataframes_to_db(act_imp, rel_imp)
                st.success(f"Loaded {len(act_imp)} active & {len(rel_imp)} released records!")
                st.rerun()

        st.divider()
        st.header("2. Alert Settings")
        ref_date = st.date_input("Today's Date", value=dt.date.today())
        warn_days = st.slider("Expiring Soon Window (Days)", 7, 90, 30, 1)

    # Auto-load local Worksheet.xlsx if database is empty
    if not db_has_data() and Path("Worksheet.xlsx").exists():
        act_init, rel_init = parse_excel_workbook(
            "Worksheet.xlsx",
            auto_fix_typos=auto_fix,
            fix_year_min=int(fix_min),
            fix_year_max=int(fix_max),
        )
        save_dataframes_to_db(act_init, rel_init)

    active_df, released_df = load_from_db()
    alerts_df, issues_df = build_alerts_and_audit(active_df, reference_date=ref_date, warn_days=warn_days)

    # Sidebar Export button (always available)
    with st.sidebar:
        st.divider()
        st.header("3. Export to Excel")
        buf = io.BytesIO()
        export_master_excel(active_df, released_df, alerts_df, issues_df, buf)
        st.download_button(
            label="📥 Export Master Excel",
            data=buf.getvalue(),
            file_name=f"BGCS_Fleet_Master_{ref_date}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        st.caption("Tip: Changes are saved automatically in `fleet_data.db`. If using Streamlit Cloud, click Export Master Excel daily as your backup.")

    # Empty state check
    if active_df.empty and released_df.empty:
        st.info("Upload your `Worksheet.xlsx` in the left sidebar and click **Load / Replace Database from Excel**, or add your first vehicle in the **Daily Entry** tab below.")

    # KPI Row
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Active Vehicles", len(active_df))
    k2.metric("Expired Docs", int((alerts_df["Status"] == "EXPIRED").sum()) if not alerts_df.empty else 0)
    k3.metric(f"Expiring ≤ {warn_days}d", int(alerts_df["Status"].str.startswith("Expiring Soon").sum()) if not alerts_df.empty else 0)
    k4.metric("Check Date Typo", int((alerts_df["Status"] == "Check Date Typo").sum()) if not alerts_df.empty else 0)
    k5.metric("Released Records", len(released_df))

    # Main Tabs
    tab_entry, tab_edit, tab_alerts, tab_fleet, tab_charts, tab_released, tab_audit = st.tabs([
        "➕ Daily Entry (Add)",
        "✏️ Edit / Release",
        "🚨 Compliance Alerts",
        "📋 Active Fleet",
        "📊 Charts",
        "📦 Released",
        "🛠️ Data Audit",
    ])

    # ---- TAB 1: DAILY ENTRY (ADD NEW) ----
    with tab_entry:
        st.subheader("Add New Vehicle / Driver")
        with st.form("add_new_form", clear_on_submit=True):
            col1, col2, col3 = st.columns(3)
            with col1:
                site = st.selectbox("Site *", ["BGCS-1", "BGCS-3"])
                working_station = st.text_input("Working Station")
                vehicle_type = st.selectbox("Vehicle Type *", ["Pick-Up", "Coastor minibus", "Large Bus"])
                plate_number = st.text_input("Plate Number * (e.g. 1234 ABC)")
                manufacturer = st.selectbox("Manufacturer", ["TOYOTA", "ISUZU", "MITSUBISHI", "CHANGAN", "GREAT WALL", "KINGLONG", "YUTONG", "ASHOK LEYLAND", "OTHER"])
                aramco_sticker = st.date_input("Aramco Sticker Expiry", value=None)
            with col2:
                driver_name = st.text_input("Driver Name *")
                iqama_number = st.text_input("Iqama Number (10 digits)")
                phone_number = st.text_input("Phone Number (e.g. 05xxxxxxxx)")
                joining_date = st.date_input("Joining Date", value=dt.date.today())
                aramco_id = st.text_input("Aramco ID")
                aramco_id_exp = st.date_input("Aramco ID Expiry Date", value=None)
            with col3:
                ins_exp = st.date_input("Insurance Expiry", value=None)
                fahas_exp = st.date_input("Fahas Expiry", value=None)
                iqama_exp = st.date_input("Iqama Expiry", value=None)
                lic_exp = st.date_input("Driving License Expiry", value=None)
                agreement = st.text_input("Agreement / Chamber")
                tar_docs = st.text_input("TAR Documents")

            submitted = st.form_submit_button("💾 Save New Entry", type="primary")
            if submitted:
                if not clean_text(plate_number) or not clean_text(driver_name):
                    st.error("Plate Number and Driver Name are required.")
                else:
                    insert_active_record({
                        "Site": site,
                        "Working Station": working_station,
                        "Vehicle Type": vehicle_type,
                        "Plate Number": plate_number.upper(),
                        "Manufacturer": manufacturer,
                        "Driver Name": driver_name.upper(),
                        "Iqama Number": iqama_number,
                        "Phone Number": phone_number,
                        "Joining Date": joining_date,
                        "Insurance Expiry": ins_exp,
                        "Fahas Expiry": fahas_exp,
                        "Iqama Expiry": iqama_exp,
                        "Driving License Expiry": lic_exp,
                        "Aramco Sticker Expiry": aramco_sticker,
                        "Aramco ID": aramco_id,
                        "Aramco ID Expiry Date": aramco_id_exp,
                        "Agreement/Chamber": agreement,
                        "TAR Documents": tar_docs,
                    })
                    st.success(f"Saved {plate_number.upper()} — {driver_name.upper()} to {site}!")
                    st.rerun()

    # ---- TAB 2: EDIT / RENEW / RELEASE ----
    with tab_edit:
        st.subheader("Edit Existing Vehicle / Driver or Move to Released")
        if active_df.empty:
            st.info("No active vehicles to edit yet.")
        else:
            options = {
                f"[{row['ID']}] {row['Site']} | {row['Plate Number']} | {row['Driver Name'] or 'NO DRIVER'}": int(row["ID"])
                for _, row in active_df.iterrows()
            }
            selected_label = st.selectbox("Select Vehicle / Driver to Edit or Release", list(options.keys()))
            sel_id = options[selected_label]
            rec = active_df[active_df["ID"] == sel_id].iloc[0]

            with st.form("edit_form"):
                c1, c2, c3 = st.columns(3)
                with c1:
                    site_opts = ["BGCS-1", "BGCS-3"]
                    e_site = st.selectbox("Site", site_opts, index=site_opts.index(rec["Site"]) if rec["Site"] in site_opts else 0)
                    e_station = st.text_input("Working Station", value=rec["Working Station"] or "")
                    vt_opts = ["Pick-Up", "Coastor minibus", "Large Bus"]
                    e_vtype = st.selectbox("Vehicle Type", vt_opts, index=vt_opts.index(rec["Vehicle Type"]) if rec["Vehicle Type"] in vt_opts else 0)
                    e_plate = st.text_input("Plate Number", value=rec["Plate Number"] or "")
                    e_mfg = st.text_input("Manufacturer", value=rec["Manufacturer"] or "")
                    e_sticker = st.date_input("Aramco Sticker Expiry", value=from_iso_date(rec["Aramco Sticker Expiry"]))
                with c2:
                    e_driver = st.text_input("Driver Name", value=rec["Driver Name"] or "")
                    e_iqama = st.text_input("Iqama Number", value=rec["Iqama Number"] or "")
                    e_phone = st.text_input("Phone Number", value=rec["Phone Number"] or "")
                    e_join = st.date_input("Joining Date", value=from_iso_date(rec["Joining Date"]))
                    e_aramco_id = st.text_input("Aramco ID", value=rec["Aramco ID"] or "")
                    e_aramco_exp = st.date_input("Aramco ID Expiry Date", value=from_iso_date(rec["Aramco ID Expiry Date"]))
                with c3:
                    e_ins = st.date_input("Insurance Expiry", value=from_iso_date(rec["Insurance Expiry"]))
                    e_fahas = st.date_input("Fahas Expiry", value=from_iso_date(rec["Fahas Expiry"]))
                    e_iqama_exp = st.date_input("Iqama Expiry", value=from_iso_date(rec["Iqama Expiry"]))
                    e_lic_exp = st.date_input("Driving License Expiry", value=from_iso_date(rec["Driving License Expiry"]))
                    e_rep_date = st.date_input("Replaced Date (if driver/vehicle swapped)", value=from_iso_date(rec["Replaced Date"]))
                    e_rep_rem = st.text_input("Replaced Remarks", value=rec["Replaced Remarks"] or "")

                save_btn = st.form_submit_button("💾 Save Changes", type="primary")
                if save_btn:
                    update_active_record(sel_id, {
                        "Site": e_site,
                        "Working Station": e_station,
                        "Vehicle Type": e_vtype,
                        "Plate Number": e_plate.upper(),
                        "Manufacturer": e_mfg,
                        "Driver Name": e_driver.upper(),
                        "Iqama Number": e_iqama,
                        "Phone Number": e_phone,
                        "Joining Date": e_join,
                        "Insurance Expiry": e_ins,
                        "Fahas Expiry": e_fahas,
                        "Iqama Expiry": e_iqama_exp,
                        "Driving License Expiry": e_lic_exp,
                        "Aramco Sticker Expiry": e_sticker,
                        "Aramco ID": e_aramco_id,
                        "Aramco ID Expiry Date": e_aramco_exp,
                        "Agreement/Chamber": rec["Agreement/Chamber"],
                        "TAR Documents": rec["TAR Documents"],
                        "Replaced Date": e_rep_date,
                        "Replaced Remarks": e_rep_rem,
                    })
                    st.success(f"Updated {e_plate.upper()} successfully!")
                    st.rerun()

            st.divider()
            st.markdown("#### Move This Vehicle to RELEASED")
            r_col1, r_col2 = st.columns([1, 2])
            rel_date = r_col1.date_input("Release Date", value=dt.date.today(), key="rel_date")
            rel_rem = r_col2.text_input("Release Remarks (optional)", key="rel_rem")
            if st.button("📦 Move to Released", type="secondary"):
                release_active_record(sel_id, rel_date, rel_rem)
                st.success(f"Moved {rec['Plate Number']} to RELEASED.")
                st.rerun()

    # ---- TAB 3: COMPLIANCE ALERTS ----
    with tab_alerts:
        st.subheader("Expired, Expiring Soon & Suspicious Dates")
        st.dataframe(alerts_df, use_container_width=True, hide_index=True)

    # ---- TAB 4: ACTIVE FLEET ----
    with tab_fleet:
        st.subheader("Active Fleet Records")
        search = st.text_input("Search by Plate, Driver Name, or Iqama")
        view_df = active_df.copy()
        if search and not view_df.empty:
            mask = (
                view_df["Plate Number"].fillna("").str.contains(search, case=False)
                | view_df["Driver Name"].fillna("").str.contains(search, case=False)
                | view_df["Iqama Number"].fillna("").str.contains(search, case=False)
            )
            view_df = view_df[mask]
        st.dataframe(view_df.drop(columns=["ID"], errors="ignore"), use_container_width=True, hide_index=True)

    # ---- TAB 5: CHARTS ----
    with tab_charts:
        if active_df.empty:
            st.info("Add or import vehicles to view charts.")
        else:
            ca, cb = st.columns(2)
            with ca:
                fig_site = px.histogram(active_df, x="Site", color="Vehicle Type", barmode="group", title="Active Fleet by Site & Type")
                st.plotly_chart(fig_site, use_container_width=True)
            with cb:
                mfg_counts = active_df["Manufacturer"].fillna("Unknown").value_counts().reset_index()
                mfg_counts.columns = ["Manufacturer", "Count"]
                fig_mfg = px.bar(mfg_counts, x="Manufacturer", y="Count", title="Vehicles by Manufacturer")
                st.plotly_chart(fig_mfg, use_container_width=True)
            if not alerts_df.empty:
                fig_alerts = px.histogram(alerts_df, x="Document", color="Status", barmode="stack", title="Alerts by Document Type")
                st.plotly_chart(fig_alerts, use_container_width=True)

    # ---- TAB 6: RELEASED ----
    with tab_released:
        st.subheader("Released Vehicles")
        st.dataframe(released_df.drop(columns=["ID"], errors="ignore"), use_container_width=True, hide_index=True)

    # ---- TAB 7: DATA QUALITY AUDIT ----
    with tab_audit:
        st.subheader("Data Quality Audit")
        st.dataframe(issues_df, use_container_width=True, hide_index=True)


# ---------------------------------------------------------------------------
# 6. ENTRYPOINT
# ---------------------------------------------------------------------------

def is_running_in_streamlit() -> bool:
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        return get_script_run_ctx() is not None
    except Exception:
        return False


if __name__ == "__main__":
    if is_running_in_streamlit():
        run_streamlit_app()
    else:
        input_file = sys.argv[1] if len(sys.argv) > 1 else "Worksheet.xlsx"
        output_file = sys.argv[2] if len(sys.argv) > 2 else "Fleet_Compliance_Report.xlsx"
        act_df, rel_df = parse_excel_workbook(input_file, auto_fix_typos=True, fix_year_min=2015, fix_year_max=2030)
        al_df, iss_df = build_alerts_and_audit(act_df, reference_date=dt.date.today(), warn_days=30)
        export_master_excel(act_df, rel_df, al_df, iss_df, output_file)
        print(f"Done! Report saved to: {output_file}")
        print(f"  Active Vehicles : {len(act_df)}")
        print(f"  Released Records: {len(rel_df)}")
        print(f"  Alerts Found    : {len(al_df)}")
        print(f"  Audit Issues    : {len(iss_df)}")
