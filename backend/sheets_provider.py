"""Unified Data Provider for Local Excel (openpyxl) and Google Sheets API v4."""
from __future__ import annotations

import datetime
import os
import re
import threading
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

from .config import CREDENTIALS_PATH, ensure_working_excel

SHEETS_SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

# Minimum expected columns per known sheet so key columns are always addressable
MIN_SHEET_COLS = {
    "HD": 23,
    "PhanCong": 28,
    "KetQua": 76,
    "BC": 19,
    "NhanVienTiepNhan": 9,
    "DanhMucNhom": 4,
    "DanhMucTinh": 2,
    "HeThong": 15,
}

# Sheets whose header row is not row 1
SHEET_HEADER_ROWS = {
    "BC": 5,
}

HIDDEN_SYSTEM_SHEETS = {"_HD_Contracts"}


def col_to_letter(col_idx: int) -> str:
    """Convert 1-based column index to Excel letter (1 -> 'A', 28 -> 'AB')."""
    return get_column_letter(col_idx)


def letter_to_col(letters: str) -> int:
    """Convert Excel column letter to 1-based index."""
    return column_index_from_string(letters.upper())


def get_header_row_index(sheet_name: str) -> int:
    return SHEET_HEADER_ROWS.get(sheet_name, 1)


def normalize_cell_value(val: Any) -> Any:
    """Normalize cell values for JSON/frontend display (dates -> dd/MM/yyyy, None -> '')."""
    if val is None:
        return ""
    if isinstance(val, datetime.datetime):
        return val.strftime("%d/%m/%Y")
    if isinstance(val, datetime.date):
        return val.strftime("%d/%m/%Y")
    if isinstance(val, bool):
        return val
    if isinstance(val, float):
        if val.is_integer():
            return int(val)
        return val
    return val


def _hex_to_rgb_dict(hex_color: str) -> Dict[str, float]:
    h = hex_color.lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    r = int(h[0:2], 16) / 255.0
    g = int(h[2:4], 16) / 255.0
    b = int(h[4:6], 16) / 255.0
    return {"red": r, "green": g, "blue": b}


def _parse_a1_range(a1: str) -> Tuple[int, int, Optional[int], Optional[int]]:
    """Parse A1 range like 'A2:O', 'BX2:BX', 'K2:K100', 'A1:I50' -> (r1, c1, r2, c2)."""
    parts = a1.split(":")
    m1 = re.match(r"^([A-Za-z]+)(\d+)?$", parts[0].strip())
    if not m1:
        raise ValueError(f"Invalid A1 range: {a1}")
    c1 = letter_to_col(m1.group(1))
    r1 = int(m1.group(2)) if m1.group(2) else 1
    if len(parts) == 1:
        return r1, c1, r1, c1
    m2 = re.match(r"^([A-Za-z]+)(\d+)?$", parts[1].strip())
    if not m2:
        raise ValueError(f"Invalid A1 range: {a1}")
    c2 = letter_to_col(m2.group(1))
    r2 = int(m2.group(2)) if m2.group(2) else None
    return r1, c1, r2, c2


def _trim_matrix(matrix: List[List[Any]], sheet_name: str) -> Tuple[List[List[Any]], int]:
    """Trim completely empty trailing rows while preserving header & min columns."""
    header_row = get_header_row_index(sheet_name)
    min_cols = MIN_SHEET_COLS.get(sheet_name, 1)

    last_non_empty_row = header_row
    max_col = min_cols

    for r_idx, row in enumerate(matrix, start=1):
        row_has_val = False
        for c_idx in range(len(row) - 1, -1, -1):
            v = row[c_idx]
            if v is not None and str(v).strip() != "":
                row_has_val = True
                if c_idx + 1 > max_col:
                    max_col = c_idx + 1
                break
        if row_has_val:
            last_non_empty_row = r_idx

    trimmed = matrix[:last_non_empty_row]
    # Pad each row to max_col
    for row in trimmed:
        if len(row) < max_col:
            row.extend([""] * (max_col - len(row)))
        elif len(row) > max_col:
            del row[max_col:]
    return trimmed, max_col


class BaseSheetsProvider:
    mode: str = "base"

    def get_title(self) -> str:
        raise NotImplementedError

    def list_sheets(self, include_hidden: bool = False) -> List[Dict[str, Any]]:
        raise NotImplementedError

    def has_sheet(self, name: str) -> bool:
        raise NotImplementedError

    def get_sheet_values(self, name: str, refresh: bool = False) -> List[List[Any]]:
        raise NotImplementedError

    def update_cells(self, name: str, cell_ops: List[Tuple[int, int, Any]]) -> None:
        raise NotImplementedError

    def append_rows(self, name: str, rows_list: List[List[Any]]) -> List[int]:
        raise NotImplementedError

    def delete_row(self, name: str, row_index: int) -> None:
        raise NotImplementedError

    def clear_range(self, name: str, a1_range: str) -> None:
        raise NotImplementedError

    def ensure_sheet(self, name: str, headers: Optional[List[str]] = None) -> None:
        raise NotImplementedError

    def write_full_sheet(
        self,
        name: str,
        rows: List[List[Any]],
        header_bg: str = "#1f4e78",
        header_fg: str = "#ffffff",
        row_colors: Optional[List[Tuple[str, str]]] = None,
    ) -> None:
        raise NotImplementedError

    def apply_cell_colors(
        self,
        name: str,
        color_ops: List[Dict[str, Any]],
        clear_rect: Optional[Tuple[int, int, int, int]] = None,
    ) -> None:
        raise NotImplementedError

    def test_connection(self) -> Dict[str, Any]:
        raise NotImplementedError


class LocalExcelProvider(BaseSheetsProvider):
    """Thread-safe openpyxl provider backed by data/chamcong_working.xlsx."""

    mode = "local_excel"

    def __init__(self, source_excel_path: Optional[str] = None) -> None:
        self._lock = threading.RLock()
        self.source_excel_path = source_excel_path
        self.working_path: Path = ensure_working_excel(source_excel_path)
        self._wb: Optional[openpyxl.Workbook] = None
        self._cache: Dict[str, List[List[Any]]] = {}
        self._load_workbook()

    def _load_workbook(self) -> None:
        with self._lock:
            self.working_path = ensure_working_excel(self.source_excel_path)
            self._wb = openpyxl.load_workbook(self.working_path, data_only=False)
            self._cache.clear()

    def _save_workbook(self) -> None:
        with self._lock:
            assert self._wb is not None
            tmp_path = self.working_path.with_suffix(".xlsx.tmp")
            self._wb.save(tmp_path)
            os.replace(tmp_path, self.working_path)

    def get_title(self) -> str:
        return f"Local Excel ({self.working_path.name})"

    def has_sheet(self, name: str) -> bool:
        with self._lock:
            assert self._wb is not None
            return name in self._wb.sheetnames

    def list_sheets(self, include_hidden: bool = False) -> List[Dict[str, Any]]:
        with self._lock:
            assert self._wb is not None
            tabs: List[Dict[str, Any]] = []
            for name in self._wb.sheetnames:
                if not include_hidden and name in HIDDEN_SYSTEM_SHEETS:
                    continue
                vals = self.get_sheet_values(name)
                row_count = len(vals)
                col_count = len(vals[0]) if vals else MIN_SHEET_COLS.get(name, 1)
                tabs.append(
                    {
                        "name": name,
                        "row_count": row_count,
                        "col_count": col_count,
                        "header_row": get_header_row_index(name),
                    }
                )
            return tabs

    def get_sheet_values(self, name: str, refresh: bool = False) -> List[List[Any]]:
        with self._lock:
            if refresh:
                self._load_workbook()
            if name in self._cache:
                return [list(r) for r in self._cache[name]]

            assert self._wb is not None
            if name not in self._wb.sheetnames:
                raise KeyError(f"Không tìm thấy sheet '{name}'.")

            ws = self._wb[name]
            raw_rows: List[List[Any]] = []
            for row in ws.iter_rows(
                min_row=1,
                max_row=ws.max_row,
                min_col=1,
                max_col=ws.max_column,
                values_only=True,
            ):
                raw_rows.append([normalize_cell_value(v) for v in row])

            trimmed, _ = _trim_matrix(raw_rows, name)
            self._cache[name] = trimmed
            return [list(r) for r in trimmed]

    def update_cells(self, name: str, cell_ops: List[Tuple[int, int, Any]]) -> None:
        if not cell_ops:
            return
        with self._lock:
            assert self._wb is not None
            if name not in self._wb.sheetnames:
                raise KeyError(f"Không tìm thấy sheet '{name}'.")
            ws = self._wb[name]
            for row_idx, col_idx, val in cell_ops:
                if row_idx < 1 or col_idx < 1:
                    continue
                ws.cell(row=row_idx, column=col_idx, value="" if val is None else val)
            self._save_workbook()
            self._cache.pop(name, None)

    def append_rows(self, name: str, rows_list: List[List[Any]]) -> List[int]:
        if not rows_list:
            return []
        with self._lock:
            assert self._wb is not None
            if name not in self._wb.sheetnames:
                raise KeyError(f"Không tìm thấy sheet '{name}'.")
            existing = self.get_sheet_values(name)
            start_row = len(existing) + 1
            ws = self._wb[name]
            added_indices: List[int] = []
            for offset, row_vals in enumerate(rows_list):
                r = start_row + offset
                for c_idx, val in enumerate(row_vals, start=1):
                    ws.cell(row=r, column=c_idx, value="" if val is None else val)
                added_indices.append(r)
            self._save_workbook()
            self._cache.pop(name, None)
            return added_indices

    def delete_row(self, name: str, row_index: int) -> None:
        with self._lock:
            assert self._wb is not None
            if name not in self._wb.sheetnames:
                raise KeyError(f"Không tìm thấy sheet '{name}'.")
            ws = self._wb[name]
            if 1 <= row_index <= ws.max_row:
                ws.delete_rows(row_index, 1)
                self._save_workbook()
                self._cache.pop(name, None)

    def clear_range(self, name: str, a1_range: str) -> None:
        with self._lock:
            assert self._wb is not None
            if name not in self._wb.sheetnames:
                return
            ws = self._wb[name]
            r1, c1, r2, c2 = _parse_a1_range(a1_range)
            max_r = r2 if r2 is not None else ws.max_row
            max_c = c2 if c2 is not None else ws.max_column
            for r in range(r1, max_r + 1):
                for c in range(c1, max_c + 1):
                    ws.cell(row=r, column=c, value=None)
            self._save_workbook()
            self._cache.pop(name, None)

    def ensure_sheet(self, name: str, headers: Optional[List[str]] = None) -> None:
        with self._lock:
            assert self._wb is not None
            if name not in self._wb.sheetnames:
                ws = self._wb.create_sheet(title=name)
                if headers:
                    for c_idx, h in enumerate(headers, start=1):
                        ws.cell(row=1, column=c_idx, value=h)
                self._save_workbook()
                self._cache.pop(name, None)

    def write_full_sheet(
        self,
        name: str,
        rows: List[List[Any]],
        header_bg: str = "#1f4e78",
        header_fg: str = "#ffffff",
        row_colors: Optional[List[Tuple[str, str]]] = None,
    ) -> None:
        with self._lock:
            assert self._wb is not None
            if name in self._wb.sheetnames:
                idx = self._wb.sheetnames.index(name)
                del self._wb[name]
                ws = self._wb.create_sheet(title=name, index=idx)
            else:
                ws = self._wb.create_sheet(title=name)

            thin = Side(border_style="thin", color="D9D9D9")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)

            for r_idx, row in enumerate(rows, start=1):
                for c_idx, val in enumerate(row, start=1):
                    cell = ws.cell(row=r_idx, column=c_idx, value=val)
                    cell.border = border
                    cell.alignment = Alignment(vertical="center", wrap_text=True)
                    if r_idx == 1:
                        cell.fill = PatternFill("solid", fgColor=header_bg.lstrip("#"))
                        cell.font = Font(bold=True, color=header_fg.lstrip("#"))
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif row_colors and (r_idx - 2) < len(row_colors):
                        bg, fg = row_colors[r_idx - 2]
                        if bg and bg.lower() != "#ffffff":
                            cell.fill = PatternFill("solid", fgColor=bg.lstrip("#"))
                        if fg and fg.lower() != "#000000":
                            cell.font = Font(color=fg.lstrip("#"))

            self._save_workbook()
            self._cache.pop(name, None)

    def apply_cell_colors(
        self,
        name: str,
        color_ops: List[Dict[str, Any]],
        clear_rect: Optional[Tuple[int, int, int, int]] = None,
    ) -> None:
        with self._lock:
            assert self._wb is not None
            if name not in self._wb.sheetnames:
                raise KeyError(f"Không tìm thấy sheet '{name}'.")
            ws = self._wb[name]
            default_fill = PatternFill(fill_type=None)
            default_font = Font(color="000000")

            if clear_rect:
                r1, c1, r2, c2 = clear_rect
                for r in range(r1, min(r2, ws.max_row) + 1):
                    for c in range(c1, min(c2, ws.max_column) + 1):
                        cell = ws.cell(row=r, column=c)
                        cell.fill = default_fill
                        cell.font = default_font

            for op in color_ops:
                r = int(op["row"])
                c = int(op["col"])
                bg = op.get("bg")
                fg = op.get("fg")
                cell = ws.cell(row=r, column=c)
                if bg:
                    cell.fill = PatternFill("solid", fgColor=bg.lstrip("#"))
                else:
                    cell.fill = default_fill
                if fg:
                    cell.font = Font(color=fg.lstrip("#"))
                else:
                    cell.font = default_font

            self._save_workbook()

    def test_connection(self) -> Dict[str, Any]:
        try:
            tabs = [t["name"] for t in self.list_sheets()]
            return {
                "ok": True,
                "sheet_title": self.get_title(),
                "tabs": tabs,
                "error": None,
            }
        except Exception as exc:
            return {
                "ok": False,
                "sheet_title": "",
                "tabs": [],
                "error": str(exc),
            }


class GoogleSheetsProvider(BaseSheetsProvider):
    """Google Sheets API v4 provider using Service Account credentials."""

    mode = "google_sheets"

    def __init__(
        self,
        spreadsheet_id: str,
        credentials_path: str = str(CREDENTIALS_PATH),
    ) -> None:
        self._lock = threading.RLock()
        self.spreadsheet_id = spreadsheet_id
        self.credentials_path = Path(credentials_path)
        self._cache: Dict[str, List[List[Any]]] = {}
        self._sheet_ids: Dict[str, int] = {}
        self._title: str = ""
        self._service = self._build_service()

    def _build_service(self):
        from google.oauth2.service_account import Credentials
        from googleapiclient.discovery import build

        if not self.credentials_path.exists():
            raise FileNotFoundError(
                f"Không tìm thấy file credentials.json tại {self.credentials_path}"
            )
        if not self.spreadsheet_id:
            raise ValueError("Chưa cấu hình Google Spreadsheet ID / URL.")

        creds = Credentials.from_service_account_file(
            str(self.credentials_path), scopes=SHEETS_SCOPES
        )
        return build("sheets", "v4", credentials=creds, cache_discovery=False)

    def _fetch_metadata(self) -> Dict[str, Any]:
        meta = (
            self._service.spreadsheets()
            .get(spreadsheetId=self.spreadsheet_id, includeGridData=False)
            .execute()
        )
        self._title = meta.get("properties", {}).get("title", "")
        self._sheet_ids = {}
        for sh in meta.get("sheets", []):
            props = sh.get("properties", {})
            self._sheet_ids[props["title"]] = props["sheetId"]
        return meta

    def get_title(self) -> str:
        with self._lock:
            if not self._title:
                self._fetch_metadata()
            return self._title

    def has_sheet(self, name: str) -> bool:
        with self._lock:
            if not self._sheet_ids:
                self._fetch_metadata()
            return name in self._sheet_ids

    def list_sheets(self, include_hidden: bool = False) -> List[Dict[str, Any]]:
        with self._lock:
            meta = self._fetch_metadata()
            tabs: List[Dict[str, Any]] = []
            for sh in meta.get("sheets", []):
                props = sh.get("properties", {})
                name = props["title"]
                if not include_hidden and (
                    name in HIDDEN_SYSTEM_SHEETS or props.get("hidden", False)
                ):
                    continue
                grid = props.get("gridProperties", {})
                tabs.append(
                    {
                        "name": name,
                        "row_count": grid.get("rowCount", 0),
                        "col_count": grid.get("columnCount", 0),
                        "header_row": get_header_row_index(name),
                    }
                )
            return tabs

    def get_sheet_values(self, name: str, refresh: bool = False) -> List[List[Any]]:
        with self._lock:
            if not refresh and name in self._cache:
                return [list(r) for r in self._cache[name]]

            res = (
                self._service.spreadsheets()
                .values()
                .get(
                    spreadsheetId=self.spreadsheet_id,
                    range=f"'{name}'",
                    valueRenderOption="FORMATTED_VALUE",
                )
                .execute()
            )
            raw_rows = res.get("values", [])
            norm_rows = [[normalize_cell_value(v) for v in r] for r in raw_rows]
            trimmed, _ = _trim_matrix(norm_rows, name)
            self._cache[name] = trimmed
            return [list(r) for r in trimmed]

    def update_cells(self, name: str, cell_ops: List[Tuple[int, int, Any]]) -> None:
        if not cell_ops:
            return
        with self._lock:
            data = []
            for r, c, val in cell_ops:
                if r < 1 or c < 1:
                    continue
                a1 = f"'{name}'!{col_to_letter(c)}{r}"
                data.append({"range": a1, "values": [["" if val is None else val]]})
            if data:
                self._service.spreadsheets().values().batchUpdate(
                    spreadsheetId=self.spreadsheet_id,
                    body={"valueInputOption": "USER_ENTERED", "data": data},
                ).execute()
            self._cache.pop(name, None)

    def append_rows(self, name: str, rows_list: List[List[Any]]) -> List[int]:
        if not rows_list:
            return []
        with self._lock:
            existing = self.get_sheet_values(name)
            start_row = len(existing) + 1
            num_cols = max((len(r) for r in rows_list), default=1)
            end_row = start_row + len(rows_list) - 1
            a1 = f"'{name}'!A{start_row}:{col_to_letter(num_cols)}{end_row}"
            self._service.spreadsheets().values().update(
                spreadsheetId=self.spreadsheet_id,
                range=a1,
                valueInputOption="USER_ENTERED",
                body={"values": rows_list},
            ).execute()
            self._cache.pop(name, None)
            return list(range(start_row, end_row + 1))

    def delete_row(self, name: str, row_index: int) -> None:
        with self._lock:
            if name not in self._sheet_ids:
                self._fetch_metadata()
            sheet_id = self._sheet_ids.get(name)
            if sheet_id is None:
                raise KeyError(f"Không tìm thấy sheet '{name}'.")
            self._service.spreadsheets().batchUpdate(
                spreadsheetId=self.spreadsheet_id,
                body={
                    "requests": [
                        {
                            "deleteDimension": {
                                "range": {
                                    "sheetId": sheet_id,
                                    "dimension": "ROWS",
                                    "startIndex": row_index - 1,
                                    "endIndex": row_index,
                                }
                            }
                        }
                    ]
                },
            ).execute()
            self._cache.pop(name, None)

    def clear_range(self, name: str, a1_range: str) -> None:
        with self._lock:
            self._service.spreadsheets().values().clear(
                spreadsheetId=self.spreadsheet_id,
                range=f"'{name}'!{a1_range}",
                body={},
            ).execute()
            self._cache.pop(name, None)

    def ensure_sheet(self, name: str, headers: Optional[List[str]] = None) -> None:
        with self._lock:
            if not self._sheet_ids:
                self._fetch_metadata()
            if name not in self._sheet_ids:
                res = (
                    self._service.spreadsheets()
                    .batchUpdate(
                        spreadsheetId=self.spreadsheet_id,
                        body={"requests": [{"addSheet": {"properties": {"title": name}}}]},
                    )
                    .execute()
                )
                new_id = res["replies"][0]["addSheet"]["properties"]["sheetId"]
                self._sheet_ids[name] = new_id
                if headers:
                    self._service.spreadsheets().values().update(
                        spreadsheetId=self.spreadsheet_id,
                        range=f"'{name}'!A1",
                        valueInputOption="USER_ENTERED",
                        body={"values": [headers]},
                    ).execute()
            self._cache.pop(name, None)

    def write_full_sheet(
        self,
        name: str,
        rows: List[List[Any]],
        header_bg: str = "#1f4e78",
        header_fg: str = "#ffffff",
        row_colors: Optional[List[Tuple[str, str]]] = None,
    ) -> None:
        with self._lock:
            self.ensure_sheet(name)
            self._service.spreadsheets().values().clear(
                spreadsheetId=self.spreadsheet_id, range=f"'{name}'", body={}
            ).execute()
            if rows:
                self._service.spreadsheets().values().update(
                    spreadsheetId=self.spreadsheet_id,
                    range=f"'{name}'!A1",
                    valueInputOption="USER_ENTERED",
                    body={"values": rows},
                ).execute()
            self._cache.pop(name, None)

    def apply_cell_colors(
        self,
        name: str,
        color_ops: List[Dict[str, Any]],
        clear_rect: Optional[Tuple[int, int, int, int]] = None,
    ) -> None:
        with self._lock:
            if name not in self._sheet_ids:
                self._fetch_metadata()
            sheet_id = self._sheet_ids.get(name)
            if sheet_id is None:
                raise KeyError(f"Không tìm thấy sheet '{name}'.")

            requests: List[Dict[str, Any]] = []
            if clear_rect:
                r1, c1, r2, c2 = clear_rect
                requests.append(
                    {
                        "repeatCell": {
                            "range": {
                                "sheetId": sheet_id,
                                "startRowIndex": r1 - 1,
                                "endRowIndex": r2,
                                "startColumnIndex": c1 - 1,
                                "endColumnIndex": c2,
                            },
                            "cell": {
                                "userEnteredFormat": {
                                    "backgroundColor": {"red": 1, "green": 1, "blue": 1},
                                    "textFormat": {
                                        "foregroundColor": {"red": 0, "green": 0, "blue": 0}
                                    },
                                }
                            },
                            "fields": "userEnteredFormat(backgroundColor,textFormat.foregroundColor)",
                        }
                    }
                )

            for op in color_ops:
                r = int(op["row"])
                c = int(op["col"])
                bg = op.get("bg")
                fg = op.get("fg")
                fmt: Dict[str, Any] = {}
                if bg:
                    fmt["backgroundColor"] = _hex_to_rgb_dict(bg)
                if fg:
                    fmt["textFormat"] = {"foregroundColor": _hex_to_rgb_dict(fg)}
                if fmt:
                    requests.append(
                        {
                            "repeatCell": {
                                "range": {
                                    "sheetId": sheet_id,
                                    "startRowIndex": r - 1,
                                    "endRowIndex": r,
                                    "startColumnIndex": c - 1,
                                    "endColumnIndex": c,
                                },
                                "cell": {"userEnteredFormat": fmt},
                                "fields": "userEnteredFormat(backgroundColor,textFormat.foregroundColor)",
                            }
                        }
                    )

            if requests:
                # Batch in chunks of 500 to avoid API limits
                for i in range(0, len(requests), 500):
                    self._service.spreadsheets().batchUpdate(
                        spreadsheetId=self.spreadsheet_id,
                        body={"requests": requests[i : i + 500]},
                    ).execute()

    def test_connection(self) -> Dict[str, Any]:
        try:
            tabs = [t["name"] for t in self.list_sheets()]
            return {
                "ok": True,
                "sheet_title": self.get_title(),
                "tabs": tabs,
                "error": None,
            }
        except Exception as exc:
            return {
                "ok": False,
                "sheet_title": "",
                "tabs": [],
                "error": str(exc),
            }
