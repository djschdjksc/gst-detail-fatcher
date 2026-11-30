import csv
import os
from dataclasses import dataclass
from typing import Callable, Dict, List, Optional, Set

import openpyxl
from openpyxl.utils import get_column_letter
import xlrd

from database import GSTIN_REGEX


@dataclass
class ScannedGSTItem:
    gstin: str
    file_name: str
    file_path: str
    sheet_name: str
    cell_ref: str
    occurrences: int
    already_exists: bool


def _extract_gstins_from_text(text: str) -> List[str]:
    if not text:
        return []
    return [m.group(0).upper() for m in GSTIN_REGEX.finditer(text)]


def scan_excel_files(
    file_paths: List[str],
    existing_gstins: Set[str],
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
    should_stop: Optional[Callable[[], bool]] = None,
) -> List[ScannedGSTItem]:
    """
    Scan every sheet and every cell of all given Excel/CSV files for 15-char GSTINs.
    Returns a deduplicated list of ScannedGSTItem, marking items already in existing_gstins.
    """
    found: Dict[str, ScannedGSTItem] = {}
    total_files = len(file_paths)

    for idx, path in enumerate(file_paths, 1):
        if should_stop and should_stop():
            break

        base_name = os.path.basename(path)
        if progress_cb:
            progress_cb(idx - 1, total_files, f"Scanning {base_name}...")

        ext = os.path.splitext(path)[1].lower()
        try:
            if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
                _scan_openpyxl(path, base_name, existing_gstins, found, should_stop)
            elif ext == ".xls":
                _scan_xlrd(path, base_name, existing_gstins, found, should_stop)
            elif ext == ".csv":
                _scan_csv(path, base_name, existing_gstins, found, should_stop)
        except Exception as exc:
            if progress_cb:
                progress_cb(idx, total_files, f"Error in {base_name}: {exc}")
            continue

        if progress_cb:
            progress_cb(idx, total_files, f"Finished {base_name}")

    # Sort: New ones first or keep discovery order; keeping discovery order is very natural
    return list(found.values())


def _record_hit(
    gstin: str,
    file_name: str,
    file_path: str,
    sheet_name: str,
    cell_ref: str,
    existing_gstins: Set[str],
    found: Dict[str, ScannedGSTItem],
) -> None:
    if gstin in found:
        found[gstin].occurrences += 1
    else:
        found[gstin] = ScannedGSTItem(
            gstin=gstin,
            file_name=file_name,
            file_path=file_path,
            sheet_name=sheet_name,
            cell_ref=cell_ref,
            occurrences=1,
            already_exists=(gstin in existing_gstins),
        )


def _scan_openpyxl(
    path: str,
    base_name: str,
    existing_gstins: Set[str],
    found: Dict[str, ScannedGSTItem],
    should_stop: Optional[Callable[[], bool]],
) -> None:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for sheet_name in wb.sheetnames:
            if should_stop and should_stop():
                break
            ws = wb[sheet_name]
            for r_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
                if should_stop and should_stop():
                    break
                if not row:
                    continue
                for c_idx, val in enumerate(row, 1):
                    if val is None:
                        continue
                    text = str(val).strip()
                    if len(text) < 15 or not any(ch.isdigit() for ch in text):
                        continue
                    for gstin in _extract_gstins_from_text(text):
                        cell_ref = f"{get_column_letter(c_idx)}{r_idx}"
                        _record_hit(
                            gstin, base_name, path, sheet_name, cell_ref, existing_gstins, found
                        )
    finally:
        wb.close()


def _scan_xlrd(
    path: str,
    base_name: str,
    existing_gstins: Set[str],
    found: Dict[str, ScannedGSTItem],
    should_stop: Optional[Callable[[], bool]],
) -> None:
    wb = xlrd.open_workbook(path, on_demand=True)
    try:
        for sheet_name in wb.sheet_names():
            if should_stop and should_stop():
                break
            ws = wb.sheet_by_name(sheet_name)
            for r_idx in range(ws.nrows):
                if should_stop and should_stop():
                    break
                for c_idx in range(ws.ncols):
                    val = ws.cell_value(r_idx, c_idx)
                    if val is None:
                        continue
                    text = str(val).strip()
                    if len(text) < 15 or not any(ch.isdigit() for ch in text):
                        continue
                    for gstin in _extract_gstins_from_text(text):
                        cell_ref = f"{get_column_letter(c_idx + 1)}{r_idx + 1}"
                        _record_hit(
                            gstin, base_name, path, sheet_name, cell_ref, existing_gstins, found
                        )
            wb.unload_sheet(sheet_name)
    finally:
        wb.release_resources()


def _scan_csv(
    path: str,
    base_name: str,
    existing_gstins: Set[str],
    found: Dict[str, ScannedGSTItem],
    should_stop: Optional[Callable[[], bool]],
) -> None:
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        reader = csv.reader(f)
        for r_idx, row in enumerate(reader, 1):
            if should_stop and should_stop():
                break
            for c_idx, val in enumerate(row, 1):
                if not val or len(val.strip()) < 15:
                    continue
                for gstin in _extract_gstins_from_text(val.strip()):
                    cell_ref = f"{get_column_letter(c_idx)}{r_idx}"
                    _record_hit(
                        gstin, base_name, path, "CSV", cell_ref, existing_gstins, found
                    )
