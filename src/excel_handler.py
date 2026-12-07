"""Excel file reading, format detection, and OpenPyXL workbook management."""

from __future__ import annotations

import io
import logging
import warnings
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
import xlrd

logger = logging.getLogger(__name__)

OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_MAGIC = b"PK\x03\x04"


class ExcelInputError(Exception):
    """Raised when an Excel input file is missing, unreadable, or structurally invalid."""


@dataclass
class LoadedSheet:
    """Container for a validated Excel sheet loaded into a DataFrame."""

    dataframe: pd.DataFrame
    sheet_name: str
    header_row: int  # 1-based Excel row number
    column_indices: dict[str, int]  # canonical column name -> 1-based column index
    detected_format: str


def detect_excel_format(file_path: Path) -> str:
    """Detect the true binary format of an Excel file from its magic bytes."""
    path = Path(file_path)
    if not path.exists():
        raise ExcelInputError(f"Input file not found: {path}")
    if not path.is_file():
        raise ExcelInputError(f"Path is not a file: {path}")
    if path.stat().st_size == 0:
        raise ExcelInputError(f"Input file is empty: {path}")

    try:
        with path.open("rb") as fh:
            header = fh.read(8)
    except OSError as exc:
        raise ExcelInputError(f"Failed to read file {path}: {exc}") from exc

    if header.startswith(ZIP_MAGIC):
        return "xlsx"
    if header.startswith(OLE2_MAGIC):
        return "xls"

    raise ExcelInputError(
        f"Unsupported or corrupted Excel format for '{path.name}' "
        f"(signature: {header[:4]!r}). Expected .xlsx or .xls workbook."
    )


def _normalize_header(value: Any) -> str:
    """Normalize a header cell value for matching against required column names."""
    if value is None:
        return ""
    return " ".join(str(value).strip().split()).lower()


def _find_best_sheet_and_header(
    sheets_rows: dict[str, list[list[Any]]],
    required_columns: list[str],
    preferred_sheet: str | None = None,
) -> tuple[str, int, dict[str, int]]:
    """Locate the worksheet and 1-based header row matching required_columns."""
    req_norm = {_normalize_header(col): col for col in required_columns}
    target_sheets = (
        [preferred_sheet]
        if preferred_sheet and preferred_sheet in sheets_rows
        else list(sheets_rows.keys())
    )
    if preferred_sheet and preferred_sheet not in sheets_rows:
        raise ExcelInputError(
            f"Requested worksheet '{preferred_sheet}' not found. "
            f"Available sheets: {list(sheets_rows.keys())}"
        )

    best_match: tuple[int, str, int, dict[str, int]] | None = None

    for sname in target_sheets:
        rows = sheets_rows[sname]
        scan_limit = min(15, len(rows))
        for row_idx in range(scan_limit):
            row_vals = rows[row_idx]
            col_map: dict[str, int] = {}
            for col_idx, cell_val in enumerate(row_vals, start=1):
                norm_val = _normalize_header(cell_val)
                if norm_val in req_norm and req_norm[norm_val] not in col_map:
                    col_map[req_norm[norm_val]] = col_idx
            score = len(col_map)
            if score == len(required_columns):
                return sname, row_idx + 1, col_map
            if best_match is None or score > best_match[0]:
                best_match = (score, sname, row_idx + 1, col_map)

    if best_match is None or best_match[0] == 0:
        raise ExcelInputError(
            f"Could not detect any required columns {required_columns} in workbook."
        )

    _, sname, _, found_cols = best_match
    missing = [c for c in required_columns if c not in found_cols]
    raise ExcelInputError(
        f"Missing required columns in worksheet '{sname}': {missing}"
    )


def _read_all_sheets_as_rows(file_path: Path, fmt: str) -> dict[str, list[list[Any]]]:
    """Read raw row matrices from all sheets using the appropriate engine."""
    sheets_rows: dict[str, list[list[Any]]] = {}

    if fmt == "xlsx":
        try:
            raw_bytes = file_path.read_bytes()
            with warnings.catch_warnings():
                warnings.simplefilter("ignore", UserWarning)
                wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
            try:
                for sname in wb.sheetnames:
                    ws = wb[sname]
                    rows = [list(row) for row in ws.iter_rows(values_only=True)]
                    sheets_rows[sname] = rows
            finally:
                wb.close()
        except Exception as exc:
            raise ExcelInputError(f"Failed to parse OOXML workbook '{file_path}': {exc}") from exc
    else:
        try:
            book = xlrd.open_workbook(filename=str(file_path))
            for sname in book.sheet_names():
                sheet = book.sheet_by_name(sname)
                rows: list[list[Any]] = []
                for r in range(sheet.nrows):
                    row_vals = []
                    for c in range(sheet.ncols):
                        val = sheet.cell_value(r, c)
                        if sheet.cell_type(r, c) == xlrd.XL_CELL_EMPTY:
                            val = None
                        row_vals.append(val)
                    rows.append(row_vals)
                sheets_rows[sname] = rows
        except Exception as exc:
            raise ExcelInputError(f"Failed to parse legacy .xls workbook '{file_path}': {exc}") from exc

    if not sheets_rows:
        raise ExcelInputError(f"Workbook '{file_path}' contains no worksheets.")
    return sheets_rows


def load_excel_sheet(
    file_path: Path,
    required_columns: list[str],
    optional_columns: list[str] | None = None,
    sheet_name: str | None = None,
) -> LoadedSheet:
    """Load an Excel file (.xlsx or .xls, regardless of extension) into a DataFrame.

    Tracks the original 1-based Excel row index in column `_excel_row` and skips
    completely blank rows.
    """
    fmt = detect_excel_format(file_path)
    logger.info("Detected actual format '%s' for '%s'", fmt, file_path)

    sheets_rows = _read_all_sheets_as_rows(file_path, fmt)
    selected_sheet, header_row, col_indices = _find_best_sheet_and_header(
        sheets_rows, required_columns, preferred_sheet=sheet_name
    )

    raw_rows = sheets_rows[selected_sheet]
    header_cells = raw_rows[header_row - 1]

    # Map optional columns if present
    opt_norm = {_normalize_header(c): c for c in (optional_columns or [])}
    for idx, cell_val in enumerate(header_cells, start=1):
        norm_val = _normalize_header(cell_val)
        if norm_val in opt_norm and opt_norm[norm_val] not in col_indices:
            col_indices[opt_norm[norm_val]] = idx

    # Build records preserving exact Excel row numbers and ignoring trailing/blank rows
    ordered_cols = list(col_indices.keys())
    records: list[dict[str, Any]] = []
    for zero_idx in range(header_row, len(raw_rows)):
        row_vals = raw_rows[zero_idx]
        extracted = {
            col_name: (row_vals[col_idx - 1] if col_idx - 1 < len(row_vals) else None)
            for col_name, col_idx in col_indices.items()
        }
        if not any(v is not None and str(v).strip() != "" for v in extracted.values()):
            continue
        extracted["_excel_row"] = zero_idx + 1
        records.append(extracted)

    df = pd.DataFrame(records, columns=ordered_cols + ["_excel_row"])
    logger.info(
        "Loaded %d non-empty rows from '%s' [sheet='%s', header_row=%d]",
        len(df),
        file_path.name,
        selected_sheet,
        header_row,
    )
    return LoadedSheet(
        dataframe=df,
        sheet_name=selected_sheet,
        header_row=header_row,
        column_indices=col_indices,
        detected_format=fmt,
    )


def load_workbook_for_update(file_path: Path) -> openpyxl.Workbook:
    """Load the catalogue workbook with OpenPyXL for cell-level updates.

    Preserves worksheet names, cell styles, column widths, and formulas.
    If the source file is legacy binary .xls, converts it into an OpenPyXL workbook.
    """
    fmt = detect_excel_format(file_path)
    if fmt == "xlsx":
        try:
            raw_bytes = file_path.read_bytes()
            with warnings.catch_warnings():
                warnings.simplefilter("ignore", UserWarning)
                return openpyxl.load_workbook(io.BytesIO(raw_bytes))
        except Exception as exc:
            raise ExcelInputError(f"Failed to open workbook '{file_path}' with OpenPyXL: {exc}") from exc

    # Convert genuine legacy .xls to OpenPyXL Workbook
    try:
        book = xlrd.open_workbook(filename=str(file_path))
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for sname in book.sheet_names():
            src_sheet = book.sheet_by_name(sname)
            dst_sheet = wb.create_sheet(title=sname)
            for r in range(src_sheet.nrows):
                for c in range(src_sheet.ncols):
                    val = src_sheet.cell_value(r, c)
                    if src_sheet.cell_type(r, c) != xlrd.XL_CELL_EMPTY:
                        dst_sheet.cell(row=r + 1, column=c + 1, value=val)
        return wb
    except Exception as exc:
        raise ExcelInputError(f"Failed to convert legacy .xls '{file_path}': {exc}") from exc


def save_workbook(wb: openpyxl.Workbook, output_path: Path) -> Path:
    """Save an OpenPyXL workbook safely to output_path."""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
    except OSError as exc:
        raise ExcelInputError(f"Failed to save workbook to '{path}': {exc}") from exc
    logger.info("Saved workbook to '%s'", path)
    return path
