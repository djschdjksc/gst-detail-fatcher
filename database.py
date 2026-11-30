import csv
import json
import os
import re
import sqlite3
import sys
import urllib.request
from datetime import datetime
from typing import Dict, List, Optional, Set, Tuple

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DB_FILE = os.path.join(BASE_DIR, "gst_data.db")

# Standard 15-character Indian GSTIN pattern:
# 2 digits (state) + 5 letters + 4 digits + 1 letter + 1 alphanumeric + Z + 1 alphanumeric
GSTIN_REGEX = re.compile(r"\b\d{2}[A-Z]{5}\d{4}[A-Z][A-Z\d]Z[A-Z\d]\b", re.IGNORECASE)
PINCODE_REGEX = re.compile(r"\b([1-9]\d{5})\b")


def is_valid_gstin(value: str) -> bool:
    """Return True if value is a valid 15-character GSTIN."""
    if not value:
        return False
    cleaned = value.strip().upper()
    return len(cleaned) == 15 and bool(GSTIN_REGEX.fullmatch(cleaned))


def extract_address_parts(principal_address: str) -> Tuple[str, str, str]:
    """
    Extract (pincode, district, state) directly from GST Principal Address.
    Standard GST portal address format ends with:
      ..., <City/Town>, <District>, <State>, <6-digit Pin Code>
    """
    if not principal_address or principal_address.strip().upper() == "N/A":
        return "", "", ""

    text = principal_address.strip()
    pins = PINCODE_REGEX.findall(text)
    pincode = pins[-1] if pins else ""

    district = ""
    state = ""

    parts = [p.strip() for p in text.split(",") if p.strip()]
    if pincode and parts:
        # Find the part containing the pincode (usually the last part)
        pin_idx = -1
        for i in range(len(parts) - 1, -1, -1):
            if pincode in parts[i]:
                pin_idx = i
                break
        if pin_idx >= 2:
            state = parts[pin_idx - 1]
            district = parts[pin_idx - 2]
        elif pin_idx == 1:
            state = parts[0]

    # Clean up if state/district accidentally contains digits only
    if state.isdigit():
        state = ""
    if district.isdigit():
        district = ""

    return pincode, district, state


def lookup_pincode_api(pincode: str, timeout: int = 5) -> Tuple[str, str]:
    """
    Free India Post PIN code API fallback: https://api.postalpincode.in/pincode/{pincode}
    Returns (district, state) or ("", "") on failure.
    """
    pin = (pincode or "").strip()
    if not PINCODE_REGEX.fullmatch(pin):
        return "", ""
    url = f"https://api.postalpincode.in/pincode/{pin}"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "GST-AutoPilot-Pro/1.0"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            payload = json.loads(resp.read().decode("utf-8", errors="replace"))
        if isinstance(payload, list) and payload and payload[0].get("Status") == "Success":
            post_offices = payload[0].get("PostOffice") or []
            if post_offices:
                po = post_offices[0]
                return (po.get("District") or "").strip(), (po.get("State") or "").strip()
    except Exception:
        pass
    return "", ""


class GSTDatabase:
    """SQLite persistence layer for GST AutoPilot Pro."""

    def __init__(self, db_path: str = DB_FILE):
        self.db_path = db_path
        self.init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def init_db(self) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS gst_records (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    gstin TEXT UNIQUE NOT NULL,
                    legal_name TEXT DEFAULT 'N/A',
                    trade_name TEXT DEFAULT 'N/A',
                    effective_date TEXT DEFAULT 'N/A',
                    constitution TEXT DEFAULT 'N/A',
                    status TEXT DEFAULT 'N/A',
                    admin_office TEXT DEFAULT 'N/A',
                    principal_address TEXT DEFAULT 'N/A',
                    core_activity TEXT DEFAULT 'N/A',
                    phone_no TEXT DEFAULT '',
                    email TEXT DEFAULT '',
                    pincode TEXT DEFAULT '',
                    district TEXT DEFAULT '',
                    state TEXT DEFAULT '',
                    extra_info TEXT DEFAULT '',
                    source_file TEXT DEFAULT '',
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
                """
            )
            cols = {r["name"] for r in conn.execute("PRAGMA table_info(gst_records)").fetchall()}
            migrations = {
                "phone_no": "TEXT DEFAULT ''",
                "email": "TEXT DEFAULT ''",
                "pincode": "TEXT DEFAULT ''",
                "district": "TEXT DEFAULT ''",
                "state": "TEXT DEFAULT ''",
                "extra_info": "TEXT DEFAULT ''",
            }
            for col_name, col_def in migrations.items():
                if col_name not in cols:
                    conn.execute(f"ALTER TABLE gst_records ADD COLUMN {col_name} {col_def}")

            conn.execute("CREATE INDEX IF NOT EXISTS idx_gstin ON gst_records(gstin)")
            conn.commit()

    def backfill_address_parts(self) -> int:
        """Populate pincode, district, and state from principal_address for existing rows missing them."""
        updated = 0
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT id, principal_address, pincode, district, state FROM gst_records"
            ).fetchall()
            for r in rows:
                if r["pincode"] and r["district"] and r["state"]:
                    continue
                pin, dist, st = extract_address_parts(r["principal_address"] or "")
                new_pin = r["pincode"] or pin
                new_dist = r["district"] or dist
                new_st = r["state"] or st
                if (new_pin != (r["pincode"] or "")) or (new_dist != (r["district"] or "")) or (new_st != (r["state"] or "")):
                    conn.execute(
                        "UPDATE gst_records SET pincode = ?, district = ?, state = ? WHERE id = ?",
                        (new_pin, new_dist, new_st, r["id"]),
                    )
                    updated += 1
            conn.commit()
        return updated

    def get_records_missing_location(self) -> List[Dict]:
        """Return records that have a 6-digit pincode but are missing district or state."""
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT id, gstin, pincode, district, state
                FROM gst_records
                WHERE length(trim(pincode)) = 6
                  AND (trim(coalesce(district, '')) = '' OR trim(coalesce(state, '')) = '')
                """
            ).fetchall()
            return [dict(r) for r in rows]

    def update_location_fields(self, record_id: int, district: str, state: str) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE gst_records
                SET district = CASE WHEN trim(coalesce(district, '')) = '' THEN ? ELSE district END,
                    state = CASE WHEN trim(coalesce(state, '')) = '' THEN ? ELSE state END
                WHERE id = ?
                """,
                (district.strip(), state.strip(), record_id),
            )
            conn.commit()

    def update_contact_fields(self, record_id: int, phone_no: str, email: str = "") -> None:
        """Update phone_no (and optionally email if currently empty) for a record."""
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE gst_records
                SET phone_no = CASE WHEN trim(coalesce(phone_no, '')) = '' THEN ? ELSE phone_no END,
                    email = CASE WHEN trim(coalesce(email, '')) = '' AND ? != '' THEN ? ELSE email END,
                    updated_at = ?
                WHERE id = ?
                """,
                (phone_no.strip(), email.strip(), email.strip(), now, record_id),
            )
            conn.commit()

    def get_all_gstins(self) -> Set[str]:
        """Return a set of all uppercase GSTINs currently stored in the database."""
        with self._connect() as conn:
            rows = conn.execute("SELECT gstin FROM gst_records").fetchall()
            return {row["gstin"].strip().upper() for row in rows if row["gstin"]}

    def count_records(self) -> int:
        with self._connect() as conn:
            row = conn.execute("SELECT COUNT(*) AS cnt FROM gst_records").fetchone()
            return int(row["cnt"]) if row else 0

    def get_distinct_filters(self) -> Tuple[List[str], List[str]]:
        """Return sorted distinct status and constitution values for UI filters."""
        with self._connect() as conn:
            statuses = [
                r["status"]
                for r in conn.execute(
                    "SELECT DISTINCT status FROM gst_records WHERE status IS NOT NULL AND status != '' ORDER BY status"
                ).fetchall()
            ]
            constitutions = [
                r["constitution"]
                for r in conn.execute(
                    "SELECT DISTINCT constitution FROM gst_records WHERE constitution IS NOT NULL AND constitution != '' ORDER BY constitution"
                ).fetchall()
            ]
        return statuses, constitutions

    def get_all_records(
        self,
        search_text: str = "",
        status_filter: str = "All",
        constitution_filter: str = "All",
    ) -> List[Dict]:
        """Query records with optional search and dropdown filters."""
        query = "SELECT * FROM gst_records WHERE 1=1"
        params: List[str] = []

        if status_filter and status_filter != "All":
            query += " AND status = ?"
            params.append(status_filter)

        if constitution_filter and constitution_filter != "All":
            query += " AND constitution = ?"
            params.append(constitution_filter)

        if search_text and search_text.strip():
            like = f"%{search_text.strip()}%"
            query += """
                AND (
                    gstin LIKE ? OR
                    legal_name LIKE ? OR
                    trade_name LIKE ? OR
                    effective_date LIKE ? OR
                    constitution LIKE ? OR
                    status LIKE ? OR
                    admin_office LIKE ? OR
                    principal_address LIKE ? OR
                    core_activity LIKE ? OR
                    phone_no LIKE ? OR
                    email LIKE ? OR
                    pincode LIKE ? OR
                    district LIKE ? OR
                    state LIKE ? OR
                    extra_info LIKE ? OR
                    source_file LIKE ?
                )
            """
            params.extend([like] * 16)

        query += " ORDER BY id DESC"

        with self._connect() as conn:
            rows = conn.execute(query, params).fetchall()
            return [dict(r) for r in rows]

    def upsert_record(self, data: Dict) -> int:
        """Insert a new GST record or update existing one by GSTIN."""
        gstin = (data.get("gstin") or data.get("GSTIN") or "").strip().upper()
        if not gstin:
            raise ValueError("GSTIN is required")

        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        legal_name = (data.get("legal_name") or data.get("Legal Name") or "N/A").strip()
        trade_name = (data.get("trade_name") or data.get("Trade Name") or "N/A").strip()
        effective_date = (data.get("effective_date") or data.get("Effective Date") or "N/A").strip()
        constitution = (data.get("constitution") or data.get("Constitution") or "N/A").strip()
        status = (data.get("status") or data.get("Status") or "N/A").strip()
        admin_office = (data.get("admin_office") or data.get("Admin Office") or "N/A").strip()
        principal_address = (data.get("principal_address") or data.get("Principal Address") or "N/A").strip()
        core_activity = (data.get("core_activity") or data.get("Core Activity") or "N/A").strip()
        phone_no = (data.get("phone_no") or data.get("No") or data.get("Contact No") or "").strip()
        email = (data.get("email") or data.get("Email") or "").strip()

        auto_pin, auto_dist, auto_state = extract_address_parts(principal_address)
        pincode = (data.get("pincode") or data.get("Pin Code") or auto_pin or "").strip()
        district = (data.get("district") or data.get("District") or auto_dist or "").strip()
        state = (data.get("state") or data.get("State") or auto_state or "").strip()

        extra_info = (data.get("extra_info") or data.get("New_Col_9") or "").strip()
        source_file = (data.get("source_file") or "").strip()

        with self._connect() as conn:
            existing = conn.execute("SELECT id FROM gst_records WHERE gstin = ?", (gstin,)).fetchone()
            if existing:
                conn.execute(
                    """
                    UPDATE gst_records
                    SET legal_name = ?, trade_name = ?, effective_date = ?,
                        constitution = ?, status = ?, admin_office = ?,
                        principal_address = ?, core_activity = ?,
                        phone_no = CASE WHEN ? != '' THEN ? ELSE phone_no END,
                        email = CASE WHEN ? != '' THEN ? ELSE email END,
                        pincode = CASE WHEN ? != '' THEN ? ELSE pincode END,
                        district = CASE WHEN ? != '' THEN ? ELSE district END,
                        state = CASE WHEN ? != '' THEN ? ELSE state END,
                        extra_info = CASE WHEN ? != '' THEN ? ELSE extra_info END,
                        source_file = CASE WHEN ? != '' THEN ? ELSE source_file END,
                        updated_at = ?
                    WHERE gstin = ?
                    """,
                    (
                        legal_name,
                        trade_name,
                        effective_date,
                        constitution,
                        status,
                        admin_office,
                        principal_address,
                        core_activity,
                        phone_no,
                        phone_no,
                        email,
                        email,
                        pincode,
                        pincode,
                        district,
                        district,
                        state,
                        state,
                        extra_info,
                        extra_info,
                        source_file,
                        source_file,
                        now,
                        gstin,
                    ),
                )
                conn.commit()
                return int(existing["id"])
            else:
                cur = conn.execute(
                    """
                    INSERT INTO gst_records (
                        gstin, legal_name, trade_name, effective_date,
                        constitution, status, admin_office, principal_address,
                        core_activity, phone_no, email, pincode, district, state,
                        extra_info, source_file, created_at, updated_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        gstin,
                        legal_name,
                        trade_name,
                        effective_date,
                        constitution,
                        status,
                        admin_office,
                        principal_address,
                        core_activity,
                        phone_no,
                        email,
                        pincode,
                        district,
                        state,
                        extra_info,
                        source_file,
                        now,
                        now,
                    ),
                )
                conn.commit()
                return int(cur.lastrowid)

    def update_record(self, record_id: int, data: Dict) -> None:
        """Update an existing record by its primary key id."""
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        gstin = (data.get("gstin") or "").strip().upper()
        if not gstin:
            raise ValueError("GSTIN cannot be empty")

        principal_address = data.get("principal_address", "N/A").strip()
        auto_pin, auto_dist, auto_state = extract_address_parts(principal_address)
        pincode = (data.get("pincode") or auto_pin or "").strip()
        district = (data.get("district") or auto_dist or "").strip()
        state = (data.get("state") or auto_state or "").strip()

        with self._connect() as conn:
            conn.execute(
                """
                UPDATE gst_records
                SET gstin = ?, legal_name = ?, trade_name = ?, effective_date = ?,
                    constitution = ?, status = ?, admin_office = ?,
                    principal_address = ?, core_activity = ?, phone_no = ?,
                    email = ?, pincode = ?, district = ?, state = ?,
                    extra_info = ?, source_file = ?, updated_at = ?
                WHERE id = ?
                """,
                (
                    gstin,
                    data.get("legal_name", "N/A").strip(),
                    data.get("trade_name", "N/A").strip(),
                    data.get("effective_date", "N/A").strip(),
                    data.get("constitution", "N/A").strip(),
                    data.get("status", "N/A").strip(),
                    data.get("admin_office", "N/A").strip(),
                    principal_address,
                    data.get("core_activity", "N/A").strip(),
                    data.get("phone_no", "").strip(),
                    data.get("email", "").strip(),
                    pincode,
                    district,
                    state,
                    data.get("extra_info", "").strip(),
                    data.get("source_file", "").strip(),
                    now,
                    record_id,
                ),
            )
            conn.commit()

    def delete_records(self, record_ids: List[int]) -> int:
        """Delete multiple records by id. Returns number of deleted rows."""
        if not record_ids:
            return 0
        placeholders = ",".join("?" for _ in record_ids)
        with self._connect() as conn:
            cur = conn.execute(
                f"DELETE FROM gst_records WHERE id IN ({placeholders})",
                record_ids,
            )
            conn.commit()
            return cur.rowcount

    def import_from_csv(self, csv_path: str) -> Tuple[int, int]:
        """
        Import valid 15-char GSTIN rows from a CSV file (such as legacy gst_output.csv).
        Returns (imported_count, skipped_count).
        """
        if not os.path.exists(csv_path):
            return 0, 0

        imported = 0
        skipped = 0
        file_name = os.path.basename(csv_path)
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        with self._connect() as conn:
            with open(csv_path, "r", encoding="utf-8", errors="replace") as f:
                reader = csv.reader(f)
                for row in reader:
                    if not row:
                        continue
                    candidate = row[0].strip().upper()
                    if not is_valid_gstin(candidate):
                        skipped += 1
                        continue

                    legal_name = row[1].strip() if len(row) > 1 else "N/A"
                    trade_name = row[2].strip() if len(row) > 2 else "N/A"
                    effective_date = row[3].strip() if len(row) > 3 else "N/A"
                    constitution = row[4].strip() if len(row) > 4 else "N/A"

                    col5 = row[5].strip() if len(row) > 5 else "N/A"
                    if col5.startswith("(JURISDICTION"):
                        status = "Active"
                        admin_office = col5
                        principal_address = row[6].strip() if len(row) > 6 else "N/A"
                        core_activity = row[7].strip() if len(row) > 7 else "N/A"
                        phone_no = row[8].strip() if len(row) > 8 else ""
                        extra_info = row[9].strip() if len(row) > 9 else ""
                    else:
                        status = col5
                        admin_office = row[6].strip() if len(row) > 6 else "N/A"
                        principal_address = row[7].strip() if len(row) > 7 else "N/A"
                        core_activity = row[8].strip() if len(row) > 8 else "N/A"
                        phone_no = row[9].strip() if len(row) > 9 else ""
                        extra_info = row[10].strip() if len(row) > 10 else ""

                    pincode, district, state = extract_address_parts(principal_address)

                    existing = conn.execute(
                        "SELECT id FROM gst_records WHERE gstin = ?", (candidate,)
                    ).fetchone()
                    if existing:
                        conn.execute(
                            """
                            UPDATE gst_records
                            SET legal_name = ?, trade_name = ?, effective_date = ?,
                                constitution = ?, status = ?, admin_office = ?,
                                principal_address = ?, core_activity = ?,
                                phone_no = CASE WHEN ? != '' THEN ? ELSE phone_no END,
                                pincode = CASE WHEN ? != '' THEN ? ELSE pincode END,
                                district = CASE WHEN ? != '' THEN ? ELSE district END,
                                state = CASE WHEN ? != '' THEN ? ELSE state END,
                                extra_info = CASE WHEN ? != '' THEN ? ELSE extra_info END,
                                source_file = ?, updated_at = ?
                            WHERE gstin = ?
                            """,
                            (
                                legal_name,
                                trade_name,
                                effective_date,
                                constitution,
                                status,
                                admin_office,
                                principal_address,
                                core_activity,
                                phone_no,
                                phone_no,
                                pincode,
                                pincode,
                                district,
                                district,
                                state,
                                state,
                                extra_info,
                                extra_info,
                                file_name,
                                now,
                                candidate,
                            ),
                        )
                    else:
                        conn.execute(
                            """
                            INSERT INTO gst_records (
                                gstin, legal_name, trade_name, effective_date,
                                constitution, status, admin_office, principal_address,
                                core_activity, phone_no, email, pincode, district, state,
                                extra_info, source_file, created_at, updated_at
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                candidate,
                                legal_name,
                                trade_name,
                                effective_date,
                                constitution,
                                status,
                                admin_office,
                                principal_address,
                                core_activity,
                                phone_no,
                                "",
                                pincode,
                                district,
                                state,
                                extra_info,
                                file_name,
                                now,
                                now,
                            ),
                        )
                    imported += 1
            conn.commit()

        return imported, skipped
