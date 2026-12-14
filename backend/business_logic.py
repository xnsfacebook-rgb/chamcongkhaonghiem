"""Complete business logic ported from Google Apps Script (.gs) files."""
from __future__ import annotations

import datetime
import math
import re
import unicodedata
from typing import Any, Dict, List, Optional, Set, Tuple

from .sheets_provider import BaseSheetsProvider, col_to_letter

# =============================================================================
# Constants
# =============================================================================

PHANCONG_STATUS_VALUES = [
    "Chưa thực hiện",
    "Đang điều tra",
    "Đang xử lý số liệu",
    "Dừng",
    "Hoàn thành",
]

PHANCONG_STATUS_COLORS = {
    "Chưa thực hiện": "#E0E0E0",
    "Đang điều tra": "#FFF59D",
    "Đang xử lý số liệu": "#FFCC80",
    "Dừng": "#EF9A9A",
    "Hoàn thành": "#C8E6C9",
}

RELEVANT_HD_COLUMNS = {2, 4, 10, 11, 13, 14, 15, 16}

WORKLOAD_MAX_TRIALS_PER_DAY = 4
WORKLOAD_ERROR_BG = "#ffcccc"
WORKLOAD_ERROR_FG = "#990000"
WORKLOAD_WARNING_BG = "#fff2cc"
WORKLOAD_WARNING_FG = "#7f6000"

DEFAULT_OFFSET_DAY_TO_COL: Dict[int, int] = {d: 13 + d for d in range(1, 57)}  # 1->14(N)..56->69(BQ)

# Built-in fallback province -> region mapping (MB / MN) when DanhMucTinh!B is empty
FALLBACK_PROVINCE_REGION: Dict[str, str] = {
    # Miền Bắc (MB)
    "ha noi": "MB", "tp ha noi": "MB", "hai phong": "MB", "tp hai phong": "MB",
    "quang ninh": "MB", "bac ninh": "MB", "bac giang": "MB", "hai duong": "MB",
    "hung yen": "MB", "thai binh": "MB", "ha nam": "MB", "nam dinh": "MB",
    "ninh binh": "MB", "vinh phuc": "MB", "phu tho": "MB", "thai nguyen": "MB",
    "bac kan": "MB", "cao bang": "MB", "lang son": "MB", "tuyen quang": "MB",
    "ha giang": "MB", "yen bai": "MB", "lao cai": "MB", "lai chau": "MB",
    "dien bien": "MB", "son la": "MB", "hoa binh": "MB", "thanh hoa": "MB",
    "nghe an": "MB", "ha tinh": "MB", "quang binh": "MB", "quang tri": "MB",
    "thua thien hue": "MB", "hue": "MB",
    # Miền Nam / Miền Trung Nam Bộ & Tây Nguyên (MN)
    "da nang": "MN", "tp da nang": "MN", "quang nam": "MN", "quang ngai": "MN",
    "binh dinh": "MN", "phu yen": "MN", "khanh hoa": "MN", "ninh thuan": "MN",
    "binh thuan": "MN", "kon tum": "MN", "gia lai": "MN", "dak lak": "MN",
    "dak nong": "MN", "lam dong": "MN", "binh phuoc": "MN", "tay ninh": "MN",
    "binh duong": "MN", "dong nai": "MN", "ba ria vung tau": "MN", "ba ria - vung tau": "MN",
    "ho chi minh": "MN", "tp ho chi minh": "MN", "tp hcm": "MN", "tphcm": "MN",
    "long an": "MN", "tien giang": "MN", "ben tre": "MN", "tra vinh": "MN",
    "vinh long": "MN", "dong thap": "MN", "an giang": "MN", "kien giang": "MN",
    "can tho": "MN", "tp can tho": "MN", "hau giang": "MN", "soc trang": "MN",
    "bac lieu": "MN", "ca mau": "MN",
}


# =============================================================================
# Text & Date Helpers
# =============================================================================

def to_clean_str(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def normalize_vi(val: Any) -> str:
    """Strip Vietnamese diacritics, đ->d, lowercase, collapse whitespace."""
    s = to_clean_str(val).lower()
    if not s:
        return ""
    s = s.replace("đ", "d")
    nfd = unicodedata.normalize("NFD", s)
    stripped = "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", stripped).strip()


def parse_date(val: Any) -> Optional[datetime.date]:
    """Parse dd/MM/yyyy, d/M/yyyy, dd/MM/yy, yyyy-MM-dd, date/datetime, Excel serial."""
    if val is None or val == "":
        return None
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if 20000 <= val <= 80000:
            base = datetime.date(1899, 12, 30)
            return base + datetime.timedelta(days=int(round(val)))
        return None

    text = str(val).strip().strip("'\"")
    if not text:
        return None

    # Take date portion if time is appended
    date_part = text.split(" ")[0]

    # dd/MM/yyyy or dd-MM-yyyy or dd/MM/yy
    m = re.match(r"^(\d{1,2})[/\-](\d{1,2})[/\-](\d{2,4})$", date_part)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        try:
            return datetime.date(y, mo, d)
        except ValueError:
            return None

    # yyyy-MM-dd or yyyy/MM/dd
    m_iso = re.match(r"^(\d{4})[/\-](\d{1,2})[/\-](\d{1,2})$", date_part)
    if m_iso:
        y, mo, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        try:
            return datetime.date(y, mo, d)
        except ValueError:
            return None

    return None


def fmt_date(d: Optional[datetime.date]) -> str:
    if not d:
        return ""
    return d.strftime("%d/%m/%Y")


def compute_ky_bc_21(d: Optional[datetime.date]) -> str:
    """Compute Kỳ BC with 21st-day cutoff: day < 21 -> previous month, format T{MM:02d}/{yyyy}."""
    if not d:
        return ""
    m = d.month
    y = d.year
    if d.day < 21:
        m -= 1
        if m < 1:
            m = 12
            y -= 1
    return f"T{m:02d}/{y}"


def _safe_cell(row: List[Any], col_1based: int) -> Any:
    idx = col_1based - 1
    if 0 <= idx < len(row):
        return row[idx]
    return ""


def _parse_number(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    try:
        return float(val)
    except (ValueError, TypeError):
        return 0.0


# =============================================================================
# Province & Technician Lookups
# =============================================================================

def _build_province_region_map(provider: BaseSheetsProvider) -> Dict[str, str]:
    """Build normalized province -> 'MB'/'MN' map from DanhMucTinh!A:B + KetQua + fallback."""
    mapping: Dict[str, str] = dict(FALLBACK_PROVINCE_REGION)

    # Scan existing KetQua I -> J pairs (gives ground truth from actual data)
    if provider.has_sheet("KetQua"):
        kq_vals = provider.get_sheet_values("KetQua")
        for r_idx in range(1, len(kq_vals)):
            row = kq_vals[r_idx]
            prov = normalize_vi(_safe_cell(row, 9))
            region = to_clean_str(_safe_cell(row, 10))
            if prov and region in ("MB", "MN"):
                mapping[prov] = region

    # DanhMucTinh!A:B overrides if column B has values
    if provider.has_sheet("DanhMucTinh"):
        tinh_vals = provider.get_sheet_values("DanhMucTinh")
        for r_idx in range(1, len(tinh_vals)):
            row = tinh_vals[r_idx]
            prov = normalize_vi(_safe_cell(row, 1))
            region = to_clean_str(_safe_cell(row, 2))
            if prov and region:
                mapping[prov] = region

    return mapping


def _get_danh_muc_tinh_list(provider: BaseSheetsProvider) -> List[str]:
    if not provider.has_sheet("DanhMucTinh"):
        return []
    vals = provider.get_sheet_values("DanhMucTinh")
    seen: Set[str] = set()
    result: List[str] = []
    for r_idx in range(1, len(vals)):
        t = to_clean_str(_safe_cell(vals[r_idx], 1))
        if t and t not in seen:
            seen.add(t)
            result.append(t)
    return result


def _get_danh_muc_nhom_rows(provider: BaseSheetsProvider) -> List[Tuple[str, List[str]]]:
    """Return list of (group_name, [normalized_provinces]) from DanhMucNhom."""
    if not provider.has_sheet("DanhMucNhom"):
        return []
    vals = provider.get_sheet_values("DanhMucNhom")
    rows: List[Tuple[str, List[str]]] = []
    for r_idx in range(1, len(vals)):
        name = to_clean_str(_safe_cell(vals[r_idx], 1))
        prov_raw = to_clean_str(_safe_cell(vals[r_idx], 4))
        provs = [normalize_vi(p) for p in re.split(r"[,;\n]+", prov_raw) if to_clean_str(p)]
        if name:
            rows.append((name, provs))
    return rows


def _filter_groups_by_province(provider: BaseSheetsProvider, province_cell: Any) -> List[str]:
    """Cascading dropdown: return DanhMucNhom!A matching any comma-separated province in Q."""
    raw = to_clean_str(province_cell)
    if not raw:
        return []
    selected = {normalize_vi(p) for p in re.split(r"[,;\n]+", raw) if to_clean_str(p)}
    if not selected:
        return []
    nhom_rows = _get_danh_muc_nhom_rows(provider)
    matched: List[str] = []
    seen: Set[str] = set()
    for name, provs in nhom_rows:
        if any(p in provs for p in selected):
            if name not in seen:
                seen.add(name)
                matched.append(name)
    return matched


def _get_technicians_list(provider: BaseSheetsProvider) -> List[str]:
    """Get technician list from DanhMucKyThuat!A, or fallback to KetQua odd rows + DanhMucNhom!A."""
    names: List[str] = []
    seen: Set[str] = set()

    if provider.has_sheet("DanhMucKyThuat"):
        vals = provider.get_sheet_values("DanhMucKyThuat")
        for r_idx in range(1, len(vals)):
            n = to_clean_str(_safe_cell(vals[r_idx], 1))
            if n and n not in seen:
                seen.add(n)
                names.append(n)
        if names:
            return sorted(names)

    # Fallback: unique technician names from KetQua odd rows (L..BS) + DanhMucNhom!A
    if provider.has_sheet("KetQua"):
        kq_vals = provider.get_sheet_values("KetQua")
        for r_idx in range(2, len(kq_vals), 2):  # 0-based index 2 -> sheet row 3 (odd)
            row = kq_vals[r_idx]
            for c_idx in range(11, min(71, len(row))):
                for emp in _split_employees(row[c_idx]):
                    if emp not in seen:
                        seen.add(emp)
                        names.append(emp)

    if provider.has_sheet("DanhMucNhom"):
        nhom_vals = provider.get_sheet_values("DanhMucNhom")
        for r_idx in range(1, len(nhom_vals)):
            raw = to_clean_str(_safe_cell(nhom_vals[r_idx], 1))
            for part in re.split(r"[,;\n]+", raw):
                p = part.strip()
                if p and p not in seen:
                    seen.add(p)
                    names.append(p)

    return sorted(names)


# =============================================================================
# Dropdowns API Helper
# =============================================================================

def get_dropdowns_for_sheet(provider: BaseSheetsProvider, sheet_name: str) -> Dict[str, Any]:
    """Return dropdown options, row-specific cascading options, status colors, and metadata."""
    columns: Dict[str, List[str]] = {}
    row_specific: Dict[str, List[str]] = {}
    status_colors: Dict[str, str] = {}
    multi_select_cols: List[int] = []
    odd_only_cols: List[int] = []
    even_only_cols: List[int] = []

    if sheet_name == "PhanCong":
        columns["15"] = list(PHANCONG_STATUS_VALUES)
        columns["17"] = _get_danh_muc_tinh_list(provider)
        nhom_rows = _get_danh_muc_nhom_rows(provider)
        columns["20"] = [name for name, _ in nhom_rows]
        status_colors = dict(PHANCONG_STATUS_COLORS)
        multi_select_cols = [17]

        # Build row-specific cascading dropdowns for col 20 (T) based on col 17 (Q)
        if provider.has_sheet("PhanCong"):
            pc_vals = provider.get_sheet_values("PhanCong")
            for r_idx in range(1, len(pc_vals)):
                sheet_row = r_idx + 1
                q_val = _safe_cell(pc_vals[r_idx], 17)
                if to_clean_str(q_val):
                    filtered = _filter_groups_by_province(provider, q_val)
                    if filtered:
                        row_specific[f"{sheet_row}_20"] = filtered

    elif sheet_name == "KetQua":
        # Col G (7): contracts from HD!B
        contracts: List[str] = []
        if provider.has_sheet("HD"):
            hd_vals = provider.get_sheet_values("HD")
            seen_c: Set[str] = set()
            for r_idx in range(1, len(hd_vals)):
                c_val = to_clean_str(_safe_cell(hd_vals[r_idx], 2))
                if c_val and c_val not in seen_c:
                    seen_c.add(c_val)
                    contracts.append(c_val)
        columns["7"] = contracts
        columns["9"] = _get_danh_muc_tinh_list(provider)
        columns["73"] = ["Hẹp", "Rộng"]

        techs = _get_technicians_list(provider)
        for col_idx in range(12, 72):  # L (12) .. BS (71)
            columns[str(col_idx)] = techs
        columns["72"] = techs  # BT - KÝ BC

        multi_select_cols = list(range(12, 72))
        odd_only_cols = list(range(12, 72))
        even_only_cols = [7, 9, 72, 73]

        # Row-specific BT (72) options: technicians who appear in paired odd row (r+1) L..BS
        if provider.has_sheet("KetQua"):
            kq_vals = provider.get_sheet_values("KetQua")
            for r_even_idx in range(1, len(kq_vals), 2):
                r_odd_idx = r_even_idx + 1
                if r_odd_idx < len(kq_vals):
                    odd_row = kq_vals[r_odd_idx]
                    row_techs: List[str] = []
                    seen_rt: Set[str] = set()
                    for c_idx in range(11, min(71, len(odd_row))):
                        for emp in _split_employees(odd_row[c_idx]):
                            if emp not in seen_rt:
                                seen_rt.add(emp)
                                row_techs.append(emp)
                    if row_techs:
                        row_specific[f"{r_even_idx + 1}_72"] = row_techs

    elif sheet_name == "DanhMucNhom":
        columns["4"] = _get_danh_muc_tinh_list(provider)
        multi_select_cols = [4]

    return {
        "columns": columns,
        "row_specific": row_specific,
        "status_colors": status_colors,
        "multi_select_cols": multi_select_cols,
        "odd_only_cols": odd_only_cols,
        "even_only_cols": even_only_cols,
    }


# =============================================================================
# onEdit Triggers
# =============================================================================

def process_cell_edit(
    provider: BaseSheetsProvider,
    sheet_name: str,
    row: int,
    col: int,
    value: Any,
) -> Dict[str, Any]:
    """Write a cell edit and execute all Apps Script onEdit triggers."""
    provider.update_cells(sheet_name, [(row, col, value)])

    updated_cells: List[Dict[str, Any]] = [
        {"sheet": sheet_name, "row": row, "col": col, "value": value}
    ]
    affected_sheets: Set[str] = {sheet_name}
    dropdown_updates: Dict[str, List[str]] = {}
    messages: List[str] = []

    if sheet_name == "HD" and row >= 2 and col in RELEVANT_HD_COLUMNS:
        res = _trigger_hd_edit(provider, row)
        updated_cells.extend(res["updated_cells"])
        affected_sheets.update(res["affected_sheets"])
        if res["message"]:
            messages.append(res["message"])

    elif sheet_name == "KetQua" and row >= 2:
        if col == 7:  # G -> auto-fill C, D, E, F from HD
            res = _trigger_kq_col_g(provider, row, value)
            updated_cells.extend(res["updated_cells"])
            if res["message"]:
                messages.append(res["message"])
        elif col == 9 and row % 2 == 0:  # I (even row) -> auto-fill J (MB/MN)
            res = _trigger_kq_col_i(provider, row, value)
            updated_cells.extend(res["updated_cells"])
            if res["message"]:
                messages.append(res["message"])
        elif col in (11, 13) and row % 2 == 0:  # K or M (even row) -> fill NSXL dates
            res = _trigger_kq_offset_dates(provider, row)
            updated_cells.extend(res["updated_cells"])
            if res["message"]:
                messages.append(res["message"])

    elif sheet_name == "PhanCong" and row >= 2:
        if col in (11, 12):  # K or L -> update M & N
            res = _trigger_pc_dates(provider, row)
            updated_cells.extend(res["updated_cells"])
            if res["message"]:
                messages.append(res["message"])
        elif col == 17:  # Q -> clear T & cascade dropdown
            res = _trigger_pc_province(provider, row, value)
            updated_cells.extend(res["updated_cells"])
            dropdown_updates.update(res["dropdown_updates"])
            if res["message"]:
                messages.append(res["message"])

    return {
        "ok": True,
        "updated_cells": updated_cells,
        "affected_sheets": sorted(affected_sheets),
        "dropdown_updates": dropdown_updates,
        "message": " | ".join(messages) if messages else "Đã lưu thay đổi.",
    }


def process_batch_edits(
    provider: BaseSheetsProvider,
    sheet_name: str,
    edits: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Process multiple cell edits sequentially so triggers run cleanly."""
    all_updated: List[Dict[str, Any]] = []
    affected_sheets: Set[str] = {sheet_name}
    dropdown_updates: Dict[str, List[str]] = {}
    messages: List[str] = []

    for ed in edits:
        res = process_cell_edit(
            provider, sheet_name, int(ed["row"]), int(ed["col"]), ed.get("value", "")
        )
        all_updated.extend(res["updated_cells"])
        affected_sheets.update(res["affected_sheets"])
        dropdown_updates.update(res["dropdown_updates"])
        if res["message"] and res["message"] != "Đã lưu thay đổi.":
            messages.append(res["message"])

    return {
        "ok": True,
        "updated_cells": all_updated,
        "affected_sheets": sorted(affected_sheets),
        "dropdown_updates": dropdown_updates,
        "message": " | ".join(messages) if messages else f"Đã lưu {len(edits)} ô.",
    }


def _trigger_hd_edit(provider: BaseSheetsProvider, hd_row_num: int) -> Dict[str, Any]:
    """Port of Code.gs handleHdEdit + syncHdRowsToKetQua_."""
    updated_cells: List[Dict[str, Any]] = []
    affected_sheets: Set[str] = set()
    messages: List[str] = []

    hd_vals = provider.get_sheet_values("HD")
    if hd_row_num - 1 >= len(hd_vals):
        return {"updated_cells": [], "affected_sheets": set(), "message": ""}

    hd_row = hd_vals[hd_row_num - 1]
    if all(to_clean_str(c) == "" for c in hd_row):
        return {"updated_cells": [], "affected_sheets": set(), "message": ""}

    contract_id = to_clean_str(_safe_cell(hd_row, 2))  # HD!B
    if not contract_id:
        return {"updated_cells": [], "affected_sheets": set(), "message": ""}

    val_for_e = _safe_cell(hd_row, 16)  # HD!P -> KQ!E
    val_for_f = _safe_cell(hd_row, 15)  # HD!O -> KQ!F

    # 1. Sync HD -> KetQua (E, F, G)
    if provider.has_sheet("KetQua"):
        kq_vals = provider.get_sheet_values("KetQua")
        matching_rows: List[int] = []
        for idx in range(1, len(kq_vals)):
            if to_clean_str(_safe_cell(kq_vals[idx], 7)) == contract_id:
                matching_rows.append(idx + 1)

        kq_ops: List[Tuple[int, int, Any]] = []
        if matching_rows:
            for r_num in matching_rows:
                kq_ops.extend([(r_num, 5, val_for_e), (r_num, 6, val_for_f), (r_num, 7, contract_id)])
        else:
            # Find first empty G even row (row 2, 4, 6...)
            target_r: Optional[int] = None
            for idx in range(1, len(kq_vals), 2):  # 0-based odd idx = even sheet row
                if not to_clean_str(_safe_cell(kq_vals[idx], 7)):
                    target_r = idx + 1
                    break
            if target_r is None:
                next_r = len(kq_vals) + 1
                if next_r % 2 != 0:
                    next_r += 1
                target_r = next_r
            kq_ops.extend([(target_r, 5, val_for_e), (target_r, 6, val_for_f), (target_r, 7, contract_id)])

        if kq_ops:
            provider.update_cells("KetQua", kq_ops)
            affected_sheets.add("KetQua")
            for r_num, c_num, v in kq_ops:
                updated_cells.append({"sheet": "KetQua", "row": r_num, "col": c_num, "value": v})
            messages.append(f"Đã đồng bộ HĐ {contract_id} sang KetQua")

    # 2. Auto-generate rows in PhanCong
    if provider.has_sheet("PhanCong"):
        provider.ensure_sheet("_HD_Contracts", ["Row", "ContractID"])
        cache_vals = provider.get_sheet_values("_HD_Contracts")
        cache_map: Dict[int, str] = {}
        for r in cache_vals:
            if r and str(r[0]).isdigit():
                cache_map[int(r[0])] = to_clean_str(r[1]) if len(r) > 1 else ""

        if cache_map.get(hd_row_num) == contract_id:
            return {
                "updated_cells": updated_cells,
                "affected_sheets": affected_sheets,
                "message": " | ".join(messages),
            }

        pc_vals = provider.get_sheet_values("PhanCong")
        existing_pc_ids = {
            to_clean_str(_safe_cell(r, 5)) for r in pc_vals[1:] if to_clean_str(_safe_cell(r, 5))
        }
        if contract_id in existing_pc_ids:
            return {
                "updated_cells": updated_cells,
                "affected_sheets": affected_sheets,
                "message": " | ".join(messages),
            }

        m_val = int(_parse_number(_safe_cell(hd_row, 13)))  # HD!M (Diện hẹp)
        n_val = int(_parse_number(_safe_cell(hd_row, 14)))  # HD!N (Diện rộng)
        total_rows = max(0, m_val) + max(0, n_val)
        if total_rows <= 0:
            return {
                "updated_cells": updated_cells,
                "affected_sheets": affected_sheets,
                "message": " | ".join(messages),
            }

        # Parse HD!J -> B, C, F
        drug_full = to_clean_str(_safe_cell(hd_row, 10))
        before_paren = drug_full.split("(")[0].strip()
        col_b = before_paren
        m_paren = re.search(r"\(([^)]+)\)", drug_full)
        col_c = m_paren.group(1).strip() if m_paren else ""
        before_parts = before_paren.split(" ") if before_paren else [""]
        last_part = before_parts[-1] if before_parts else ""
        m_suf = re.search(r"[A-Za-z]+$", last_part)
        col_f = m_suf.group(0) if m_suf else ""

        # Region from HD!K
        region_text = normalize_vi(_safe_cell(hd_row, 11))
        has_north = "bac" in region_text
        has_south = "nam" in region_text
        if has_north and has_south:
            region_mode = "BOTH"
        elif has_north:
            region_mode = "MB"
        elif has_south:
            region_mode = "MN"
        else:
            region_mode = ""

        # Next auto-increment ID in PhanCong!AB (col 28)
        max_id = 0
        for r in pc_vals[1:]:
            v = _parse_number(_safe_cell(r, 28))
            if v > max_id:
                max_id = int(v)
        next_id = max_id + 1

        col_d = _safe_cell(hd_row, 4)   # HD!D
        col_p = _safe_cell(hd_row, 16)  # HD!P
        col_o = _safe_cell(hd_row, 15)  # HD!O

        new_pc_rows: List[List[Any]] = []
        for i in range(total_rows):
            scale = "Hẹp" if i < m_val else "Rộng"
            if region_mode in ("MB", "MN"):
                region_for_row = region_mode
            elif region_mode == "BOTH":
                if i < m_val:
                    half_m = math.ceil(m_val / 2)
                    region_for_row = "MB" if i < half_m else "MN"
                else:
                    idx_in_n = i - m_val
                    half_n = math.ceil(n_val / 2)
                    region_for_row = "MB" if idx_in_n < half_n else "MN"
            else:
                region_for_row = ""

            row_arr: List[Any] = [""] * 28
            row_arr[0] = "ISATS"
            row_arr[1] = col_b
            row_arr[2] = col_c
            row_arr[3] = col_d
            row_arr[4] = contract_id
            row_arr[5] = col_f
            row_arr[6] = col_p
            row_arr[7] = col_o
            row_arr[8] = scale
            row_arr[9] = region_for_row
            row_arr[12] = "00/01/1900 - 00/01/1900"
            row_arr[14] = "Chưa thực hiện"
            row_arr[27] = next_id
            next_id += 1
            new_pc_rows.append(row_arr)

        added_indices = provider.append_rows("PhanCong", new_pc_rows)
        provider.append_rows("_HD_Contracts", [[hd_row_num, contract_id]])
        affected_sheets.add("PhanCong")
        messages.append(f"Đã tạo {len(added_indices)} dòng PhanCong cho HĐ {contract_id}")

    return {
        "updated_cells": updated_cells,
        "affected_sheets": affected_sheets,
        "message": " | ".join(messages),
    }


def _trigger_kq_col_g(provider: BaseSheetsProvider, row: int, value: Any) -> Dict[str, Any]:
    """KetQua!G -> lookup HD!B -> auto-fill C(HD!D), D(HD!J before '('), E(HD!P), F(HD!O)."""
    contract_no = to_clean_str(value)
    c_val = d_val = e_val = f_val = ""

    if contract_no and provider.has_sheet("HD"):
        hd_vals = provider.get_sheet_values("HD")
        for r in hd_vals[1:]:
            if to_clean_str(_safe_cell(r, 2)) == contract_no:
                c_val = _safe_cell(r, 4)
                d_val = to_clean_str(_safe_cell(r, 10)).split("(")[0].strip()
                e_val = _safe_cell(r, 16)
                f_val = _safe_cell(r, 15)
                break

    ops = [(row, 3, c_val), (row, 4, d_val), (row, 5, e_val), (row, 6, f_val)]
    provider.update_cells("KetQua", ops)
    return {
        "updated_cells": [{"sheet": "KetQua", "row": r, "col": c, "value": v} for r, c, v in ops],
        "message": f"Đã điền thông tin HĐ {contract_no}" if contract_no and d_val else "",
    }


def _trigger_kq_col_i(provider: BaseSheetsProvider, row: int, value: Any) -> Dict[str, Any]:
    """KetQua!I (even row) -> auto-fill J (MB/MN)."""
    tinh_norm = normalize_vi(value)
    if not tinh_norm:
        region = ""
    else:
        region_map = _build_province_region_map(provider)
        region = region_map.get(tinh_norm, "")

    provider.update_cells("KetQua", [(row, 10, region)])
    return {
        "updated_cells": [{"sheet": "KetQua", "row": row, "col": 10, "value": region}],
        "message": f"Đã tự điền Miền: {region}" if region else "",
    }


def _get_kq_offset_columns(kq_vals: List[List[Any]]) -> Dict[int, int]:
    """Build day_offset -> 1-based col index from KetQua row 1 headers + defaults."""
    mapping = dict(DEFAULT_OFFSET_DAY_TO_COL)
    if not kq_vals:
        return mapping
    headers = kq_vals[0]
    for idx, h in enumerate(headers):
        norm = normalize_vi(h)
        m = re.match(r"^(\d+)\s*nsxl$", norm)
        if m:
            mapping[int(m.group(1))] = idx + 1
    return mapping


def _trigger_kq_offset_dates(provider: BaseSheetsProvider, row: int) -> Dict[str, Any]:
    """KetQua!K or M (even row) -> clear NSXL cols and fill base + offset as dd/MM/yyyy."""
    kq_vals = provider.get_sheet_values("KetQua")
    if row - 1 >= len(kq_vals):
        return {"updated_cells": [], "message": ""}

    offset_cols = _get_kq_offset_columns(kq_vals)
    target_cols = sorted(set(offset_cols.values()))
    if not target_cols:
        return {"updated_cells": [], "message": ""}

    row_data = kq_vals[row - 1]
    offset_text = to_clean_str(_safe_cell(row_data, 11))  # K
    base_date = parse_date(_safe_cell(row_data, 13))      # M

    # Clear all NSXL target columns first
    ops_map: Dict[int, Any] = {c: "" for c in target_cols}

    filled_count = 0
    if offset_text and base_date:
        for token in re.split(r"[,;\n]+", offset_text):
            t = token.strip()
            if not t:
                continue
            try:
                d_off = int(float(t))
            except ValueError:
                continue
            if d_off >= 0 and d_off in offset_cols:
                target_c = offset_cols[d_off]
                target_date = base_date + datetime.timedelta(days=d_off)
                ops_map[target_c] = fmt_date(target_date)
                filled_count += 1

    ops = [(row, c, v) for c, v in sorted(ops_map.items())]
    provider.update_cells("KetQua", ops)
    return {
        "updated_cells": [{"sheet": "KetQua", "row": r, "col": c, "value": v} for r, c, v in ops],
        "message": f"Đã tự điền {filled_count} ngày NSXL" if filled_count else "",
    }


def _trigger_pc_dates(provider: BaseSheetsProvider, row: int) -> Dict[str, Any]:
    """PhanCong!K or L -> update M (range string) and N (T{m}/{y})."""
    pc_vals = provider.get_sheet_values("PhanCong")
    if row - 1 >= len(pc_vals):
        return {"updated_cells": [], "message": ""}
    r_data = pc_vals[row - 1]
    start_d = parse_date(_safe_cell(r_data, 11))  # K
    end_d = parse_date(_safe_cell(r_data, 12))    # L

    if not start_d and not end_d:
        val_m = "00/01/1900 - 00/01/1900"
        val_n = ""
    else:
        val_m = f"{fmt_date(start_d)} - {fmt_date(end_d)}" if (start_d and end_d) else ""
        val_n = f"T{start_d.month}/{start_d.year}" if start_d else ""

    ops = [(row, 13, val_m), (row, 14, val_n)]
    provider.update_cells("PhanCong", ops)
    return {
        "updated_cells": [{"sheet": "PhanCong", "row": r, "col": c, "value": v} for r, c, v in ops],
        "message": "Đã cập nhật thời gian thực hiện (M) & kỳ BC (N)",
    }


def _trigger_pc_province(provider: BaseSheetsProvider, row: int, value: Any) -> Dict[str, Any]:
    """PhanCong!Q -> clear T (col 20) and compute cascading dropdown list from DanhMucNhom."""
    provider.update_cells("PhanCong", [(row, 20, "")])
    options = _filter_groups_by_province(provider, value)
    return {
        "updated_cells": [{"sheet": "PhanCong", "row": row, "col": 20, "value": ""}],
        "dropdown_updates": {f"{row}_20": options},
        "message": f"Đã lọc {len(options)} nhóm phù hợp" if options else "Đã xóa nhóm (chưa có nhóm khớp tỉnh)",
    }


# =============================================================================
# Sys_KQ_PC Full 7-Step Sync
# =============================================================================

def sync_kq_to_pc(provider: BaseSheetsProvider) -> Dict[str, Any]:
    """Exact 7-step port of Update_KQ_PC_A_1..7.gs (Sys_KQ_PC)."""
    if not provider.has_sheet("KetQua"):
        raise ValueError("Không tìm thấy sheet 'KetQua'!")
    if not provider.has_sheet("PhanCong"):
        raise ValueError("Không tìm thấy sheet 'PhanCong'!")

    kq_vals = provider.get_sheet_values("KetQua")
    pc_vals = provider.get_sheet_values("PhanCong")

    # Step B1 & B2: Extract KQ even rows with non-empty (G, D, J, BU), sort by M asc, assign 1-based group seq
    kq_items: List[Dict[str, Any]] = []
    for idx in range(1, len(kq_vals)):
        sheet_row = idx + 1
        if sheet_row % 2 != 0:
            continue
        row = kq_vals[idx]
        val_g = to_clean_str(_safe_cell(row, 7))
        val_d = to_clean_str(_safe_cell(row, 4))
        val_j = to_clean_str(_safe_cell(row, 10))
        val_bu = to_clean_str(_safe_cell(row, 73))
        if not (val_g and val_d and val_j and val_bu):
            continue
        val_m_raw = _safe_cell(row, 13)
        dt_m = parse_date(val_m_raw) or datetime.date(1970, 1, 1)
        kq_items.append(
            {
                "kq_row": sheet_row,
                "g": val_g,
                "d": val_d,
                "j": val_j,
                "bu": val_bu,
                "m_raw": val_m_raw,
                "dt_m": dt_m,
                "group_key": f"{val_g}|{val_d}|{val_j}|{val_bu}",
            }
        )

    # Stable sort by date ascending
    kq_items.sort(key=lambda x: x["dt_m"])
    kq_counter: Dict[str, int] = {}
    for item in kq_items:
        gk = item["group_key"]
        kq_counter[gk] = kq_counter.get(gk, 0) + 1
        item["seq"] = kq_counter[gk]
        item["key5"] = f"{gk}|{item['seq']}"

    # Step B3 & B4: Extract PC rows with non-empty (E, B, J, I), assign 1-based group seq in sheet order
    pc_items: List[Dict[str, Any]] = []
    pc_counter: Dict[str, int] = {}
    pc_lookup: Dict[str, int] = {}
    for idx in range(1, len(pc_vals)):
        sheet_row = idx + 1
        row = pc_vals[idx]
        val_e = to_clean_str(_safe_cell(row, 5))
        val_b = to_clean_str(_safe_cell(row, 2))
        val_j = to_clean_str(_safe_cell(row, 10))
        val_i = to_clean_str(_safe_cell(row, 9))
        if not (val_e and val_b and val_j and val_i):
            continue
        gk = f"{val_e}|{val_b}|{val_j}|{val_i}"
        pc_counter[gk] = pc_counter.get(gk, 0) + 1
        seq = pc_counter[gk]
        key5 = f"{gk}|{seq}"
        pc_items.append(
            {"pc_row": sheet_row, "e": val_e, "b": val_b, "j": val_j, "i": val_i, "seq": seq, "key5": key5}
        )
        pc_lookup[key5] = sheet_row  # last wins, matching B5_vlookup

    # Step B5: Match on 5-key
    matches: List[Tuple[int, int]] = []
    for item in kq_items:
        pc_row = pc_lookup.get(item["key5"])
        if pc_row:
            item["matched_pc_row"] = pc_row
            matches.append((item["kq_row"], pc_row))
        else:
            item["matched_pc_row"] = ""

    # Step B6: Clear PC cols K(11), L(12), M(13), N(14), P(16), S(19); reset non-empty O(15) to 'Chưa thực hiện'
    pc_len = len(pc_vals)
    col_k: List[Any] = [pc_vals[0][10] if len(pc_vals[0]) > 10 else ""] + [""] * (pc_len - 1)
    col_l: List[Any] = [pc_vals[0][11] if len(pc_vals[0]) > 11 else ""] + [""] * (pc_len - 1)
    col_m: List[Any] = [pc_vals[0][12] if len(pc_vals[0]) > 12 else ""] + [""] * (pc_len - 1)
    col_n: List[Any] = [pc_vals[0][13] if len(pc_vals[0]) > 13 else ""] + [""] * (pc_len - 1)
    col_o: List[Any] = [pc_vals[0][14] if len(pc_vals[0]) > 14 else ""]
    col_p: List[Any] = [pc_vals[0][15] if len(pc_vals[0]) > 15 else ""] + [""] * (pc_len - 1)
    col_s: List[Any] = [pc_vals[0][18] if len(pc_vals[0]) > 18 else ""] + [""] * (pc_len - 1)

    for idx in range(1, pc_len):
        cur_o = to_clean_str(_safe_cell(pc_vals[idx], 15))
        col_o.append("Chưa thực hiện" if cur_o else "")

    col_bw: List[Any] = [_safe_cell(r, 75) for r in kq_vals]

    # Cutoff date: 20th of previous month
    today = datetime.date.today()
    first_of_this_month = today.replace(day=1)
    prev_month_last = first_of_this_month - datetime.timedelta(days=1)
    n20_last_month = prev_month_last.replace(day=20)

    # Step B7: Fill matched values
    for kq_row_num, pc_row_num in matches:
        kq_idx = kq_row_num - 1
        pc_idx = pc_row_num - 1
        if kq_idx >= len(kq_vals) or pc_idx >= pc_len:
            continue
        kq_row = kq_vals[kq_idx]

        # 1. KQ!H (8) -> PC!P (16)
        val_h = _safe_cell(kq_row, 8)
        col_p[pc_idx] = val_h
        p_str = to_clean_str(val_h)
        cur_o = to_clean_str(col_o[pc_idx])
        if p_str and cur_o in ("Chưa thực hiện", "Hoàn thành"):
            col_o[pc_idx] = "Đang điều tra"
        elif not p_str:
            col_o[pc_idx] = "Chưa thực hiện"

        # 2. KQ!M (13) -> PC!K (11)
        val_m = _safe_cell(kq_row, 13)
        col_k[pc_idx] = val_m

        # 3. KQ!BS (71) -> PC!L (12), fallback scan BR(70) down to N(14)
        val_bs = _safe_cell(kq_row, 71)
        if not to_clean_str(val_bs):
            for c_scan in range(70, 13, -1):
                candidate = _safe_cell(kq_row, c_scan)
                if to_clean_str(candidate):
                    val_bs = candidate
                    break
        col_l[pc_idx] = val_bs

        # Auto-complete if dateBS <= 20th of previous month
        dt_bs = parse_date(val_bs)
        if dt_bs and dt_bs <= n20_last_month:
            col_o[pc_idx] = "Hoàn thành"

        # 4. PC!M = fmt(K) + ' - ' + fmt(L)
        dt_m = parse_date(val_m)
        text_start = fmt_date(dt_m) if dt_m else (to_clean_str(val_m) or "00/01/1900")
        text_end = fmt_date(dt_bs) if dt_bs else (to_clean_str(val_bs) or "00/01/1900")
        col_m[pc_idx] = f"{text_start} - {text_end}"

        # 5. PC!N = Kỳ BC from KQ!M with 21st-day cutoff
        col_n[pc_idx] = compute_ky_bc_21(dt_m)

        # 6. KQ!BT (72) -> PC!S (19)
        col_s[pc_idx] = _safe_cell(kq_row, 72)

        # 7. Write pc_row_num into KQ!BW (75)
        col_bw[kq_idx] = pc_row_num

    # Persist PC updates
    pc_ops: List[Tuple[int, int, Any]] = []
    for idx in range(1, pc_len):
        r_num = idx + 1
        pc_ops.append((r_num, 11, col_k[idx]))
        pc_ops.append((r_num, 12, col_l[idx]))
        pc_ops.append((r_num, 13, col_m[idx]))
        pc_ops.append((r_num, 14, col_n[idx]))
        pc_ops.append((r_num, 15, col_o[idx]))
        pc_ops.append((r_num, 16, col_p[idx]))
        pc_ops.append((r_num, 19, col_s[idx]))
    provider.update_cells("PhanCong", pc_ops)

    # Persist KQ!BW updates
    kq_ops: List[Tuple[int, int, Any]] = [
        (idx + 1, 75, col_bw[idx]) for idx in range(1, len(kq_vals))
    ]
    provider.update_cells("KetQua", kq_ops)

    # Write staging data + timestamp into HeThong
    timestamp = datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    ht_headers = [
        "KQ_Row", "KQ_HD", "KQ_Thuoc", "KQ_Mien", "KQ_Dien", "KQ_NgayXL", "KQ_Seq",
        "Matched_PC_Row", timestamp,
        "PC_Row", "PC_HD", "PC_Thuoc", "PC_Mien", "PC_Dien", "PC_Seq",
    ]
    max_ht_rows = max(len(kq_items), len(pc_items))
    ht_rows: List[List[Any]] = [ht_headers]
    for i in range(max_ht_rows):
        row_out: List[Any] = [""] * 15
        if i < len(kq_items):
            ki = kq_items[i]
            row_out[0] = ki["kq_row"]
            row_out[1] = ki["g"]
            row_out[2] = ki["d"]
            row_out[3] = ki["j"]
            row_out[4] = ki["bu"]
            row_out[5] = ki["m_raw"]
            row_out[6] = ki["seq"]
            row_out[7] = ki["matched_pc_row"]
        if i < len(pc_items):
            pi = pc_items[i]
            row_out[9] = pi["pc_row"]
            row_out[10] = pi["e"]
            row_out[11] = pi["b"]
            row_out[12] = pi["j"]
            row_out[13] = pi["i"]
            row_out[14] = pi["seq"]
        ht_rows.append(row_out)

    provider.write_full_sheet("HeThong", ht_rows)

    return {
        "ok": True,
        "matched_count": len(matches),
        "kq_count": len(kq_items),
        "pc_count": len(pc_items),
        "timestamp": timestamp,
        "summary": (
            f"Đã đồng bộ thành công {len(matches)} cặp khớp "
            f"(KetQua: {len(kq_items)} dòng hợp lệ, PhanCong: {len(pc_items)} dòng hợp lệ)."
        ),
    }


# =============================================================================
# Dien_KyBaoCao (KetQua!BX)
# =============================================================================

def fill_ky_bao_cao(provider: BaseSheetsProvider) -> Dict[str, Any]:
    """Port of Update_KQ.gs Dien_KyBaoCao: compute Kỳ BC into KetQua!BX (col 76)."""
    if not provider.has_sheet("KetQua"):
        raise ValueError("Không tìm thấy sheet 'KetQua'!")

    kq_vals = provider.get_sheet_values("KetQua")
    if len(kq_vals) < 2:
        return {"ok": True, "updated_count": 0}

    ops: List[Tuple[int, int, Any]] = []
    updated_count = 0
    for idx in range(1, len(kq_vals)):
        sheet_row = idx + 1
        if sheet_row % 2 == 0:
            dt_m = parse_date(_safe_cell(kq_vals[idx], 13))
            ky = compute_ky_bc_21(dt_m)
            ops.append((sheet_row, 76, ky))
            if ky:
                updated_count += 1
        else:
            ops.append((sheet_row, 76, ""))

    provider.update_cells("KetQua", ops)
    return {"ok": True, "updated_count": updated_count}


# =============================================================================
# KetQua Workload Analyzer
# =============================================================================

def _split_employees(val: Any) -> List[str]:
    clean = to_clean_str(val).strip("'\" ")
    if not clean:
        return []
    if parse_date(clean) is not None:
        return []
    parts = [p.strip() for p in re.split(r"[,;\n]+", clean) if p.strip()]
    seen: Set[str] = set()
    out: List[str] = []
    for p in parts:
        if parse_date(p) is not None:
            continue
        key = normalize_vi(p)
        if key and key not in seen:
            seen.add(key)
            out.append(p)
    return out


def _extract_province(location: Any) -> str:
    text = to_clean_str(location)
    if not text:
        return ""
    m = re.search(r"(?:tỉnh|tp\.?|thành phố|t\.)\s*([^,\-]+)$", text, flags=re.IGNORECASE)
    if m:
        return m.group(1).strip()
    parts = [p.strip() for p in re.split(r"[,\-]", text) if p.strip()]
    if parts:
        return re.sub(r"^T\.\s*", "", parts[-1], flags=re.IGNORECASE).strip()
    return text


def _build_workload_tables(provider: BaseSheetsProvider) -> Tuple[List[Dict[str, Any]], Dict[str, Dict[str, Any]]]:
    """Port of buildKetQuaWorkloadTempTable_ & buildKetQuaWorkloadIndexFromTempTable_."""
    if not provider.has_sheet("KetQua"):
        return [], {}

    vals = provider.get_sheet_values("KetQua")
    if len(vals) <= 1:
        return [], {}

    # Header offsets (0-based col index -> day offset)
    header_offsets: Dict[int, int] = {}
    headers = vals[0]
    for c_idx, h in enumerate(headers):
        norm = normalize_vi(h)
        m = re.match(r"^(\d+)\s*nsxl$", norm)
        if m:
            header_offsets[c_idx] = int(m.group(1))
        elif norm == "ngay xl":
            header_offsets[c_idx] = 0
    if 11 not in header_offsets:
        header_offsets[11] = 0  # L

    def find_row_base_date(r_idx: int) -> Optional[datetime.date]:
        rows_to_try = [r_idx]
        if r_idx > 1:
            rows_to_try.append(r_idx - 1)
        if r_idx + 1 < len(vals):
            rows_to_try.append(r_idx + 1)
        for rr in rows_to_try:
            for cc in (11, 12, 10):  # L, M, K
                if cc < len(vals[rr]):
                    d = parse_date(vals[rr][cc])
                    if d:
                        return d
        return None

    temp_table: List[Dict[str, Any]] = []
    num_rows = len(vals)

    for r_even in range(1, num_rows, 2):  # 0-based 1, 3, 5 -> sheet row 2, 4, 6
        r_odd = r_even + 1
        has_odd = r_odd < num_rows

        row_base_date = find_row_base_date(r_even)
        if not row_base_date and has_odd:
            row_base_date = find_row_base_date(r_odd)

        def get_static(col_1based: int) -> str:
            v = to_clean_str(_safe_cell(vals[r_even], col_1based))
            if v:
                return v
            if has_odd:
                v2 = to_clean_str(_safe_cell(vals[r_odd], col_1based))
                if v2:
                    return v2
            return ""

        location = get_static(8)
        raw_province = get_static(9) or location
        province = _extract_province(raw_province)
        trial_name = get_static(4)
        contract = get_static(7) or get_static(5)

        for c_idx in range(11, 71):  # L(12) .. BS(71)
            d = parse_date(vals[r_even][c_idx]) if c_idx < len(vals[r_even]) else None
            if not d and has_odd and c_idx < len(vals[r_odd]):
                d = parse_date(vals[r_odd][c_idx])
            if not d and row_base_date:
                off = header_offsets.get(c_idx, c_idx - 11)
                d = row_base_date + datetime.timedelta(days=off)
            if not d:
                continue

            emps: List[str] = []
            emp_row_0based = r_odd
            if has_odd and c_idx < len(vals[r_odd]):
                emps = _split_employees(vals[r_odd][c_idx])
            if not emps and c_idx < len(vals[r_even]):
                emps = _split_employees(vals[r_even][c_idx])
                emp_row_0based = r_even
            if not emps:
                continue

            date_key = d.strftime("%Y-%m-%d")
            date_text = d.strftime("%d/%m/%Y")
            main_row = r_even + 1
            emp_row = emp_row_0based + 1
            emp_col = c_idx + 1
            a1 = f"{col_to_letter(emp_col)}{emp_row}"

            for emp in emps:
                temp_table.append(
                    {
                        "row": main_row,
                        "employee_row": emp_row,
                        "column": emp_col,
                        "a1": a1,
                        "row_a1": f"{col_to_letter(emp_col)}{main_row}",
                        "province_a1": f"I{main_row}",
                        "employee": emp,
                        "employee_key": normalize_vi(emp),
                        "date_key": date_key,
                        "date_text": date_text,
                        "province": province,
                        "location": location,
                        "trial_name": trial_name,
                        "contract": contract,
                    }
                )

    index_table: Dict[str, Dict[str, Any]] = {}
    for item in temp_table:
        key = f"{item['date_key']}||{item['employee_key']}"
        if key not in index_table:
            index_table[key] = {
                "date_key": item["date_key"],
                "date_text": item["date_text"],
                "employee": item["employee"],
                "count": 0,
                "provinces": set(),
                "items": [],
            }
        entry = index_table[key]
        entry["count"] += 1
        if item["province"]:
            entry["provinces"].add(item["province"])
        entry["items"].append(item)

    return temp_table, index_table


def analyze_ketqua_workload(provider: BaseSheetsProvider) -> Dict[str, Any]:
    """Analyze KetQua workload violations and return highlights & summary."""
    temp_table, index_table = _build_workload_tables(provider)

    violations: List[Dict[str, Any]] = []
    cell_highlights: Dict[str, Dict[str, Any]] = {}
    cross_province_count = 0
    overload_count = 0

    for key, entry in index_table.items():
        count = entry["count"]
        provs = sorted(entry["provinces"])
        multiple_provinces = len(provs) > 1 and count >= 2
        exceeds_max = count > WORKLOAD_MAX_TRIALS_PER_DAY
        if not multiple_provinces and not exceeds_max:
            continue

        if multiple_provinces:
            cross_province_count += 1
        if exceeds_max:
            overload_count += 1

        if multiple_provinces and exceeds_max:
            severity = "error"
            alert_type = f"Khác tỉnh & Quá {WORKLOAD_MAX_TRIALS_PER_DAY} KN/ngày ({count} KN)"
            bg, fg = WORKLOAD_ERROR_BG, WORKLOAD_ERROR_FG
        elif multiple_provinces:
            severity = "error"
            alert_type = "Làm ở nhiều Tỉnh trong cùng 1 ngày"
            bg, fg = WORKLOAD_ERROR_BG, WORKLOAD_ERROR_FG
        else:
            severity = "warning"
            alert_type = f"Vượt quá {WORKLOAD_MAX_TRIALS_PER_DAY} KN/ngày ({count} KN)"
            bg, fg = WORKLOAD_WARNING_BG, WORKLOAD_WARNING_FG

        items_summary = [
            {
                "a1": it["a1"],
                "row": it["row"],
                "employee_row": it["employee_row"],
                "col": it["column"],
                "province": it["province"],
                "location": it["location"],
                "trial_name": it["trial_name"],
                "contract": it["contract"],
            }
            for it in entry["items"]
        ]

        violations.append(
            {
                "date_key": entry["date_key"],
                "date": entry["date_text"],
                "employee": entry["employee"],
                "count": count,
                "provinces": provs,
                "is_cross_province": multiple_provinces,
                "is_overload": exceeds_max,
                "severity": severity,
                "alert_type": alert_type,
                "bg": bg,
                "fg": fg,
                "items": items_summary,
            }
        )

        # Highlight 3 cells per violating item: (rOdd, c), (rEven, c), (rEven, 9)
        for it in entry["items"]:
            targets = [
                (it["employee_row"], it["column"]),
                (it["row"], it["column"]),
                (it["row"], 9),
            ]
            tooltip = (
                f"{alert_type}\n"
                f"NV: {entry['employee']} | Ngày: {entry['date_text']} | "
                f"{count} KN | Tỉnh: {', '.join(provs) or 'Chưa rõ'}"
            )
            for rr, cc in targets:
                ckey = f"{rr}_{cc}"
                existing = cell_highlights.get(ckey)
                # Error (red) takes priority over warning (yellow)
                if existing and existing.get("severity") == "error" and severity != "error":
                    continue
                cell_highlights[ckey] = {
                    "row": rr,
                    "col": cc,
                    "bg": bg,
                    "fg": fg,
                    "severity": severity,
                    "tooltip": tooltip,
                }

    violations.sort(key=lambda v: (0 if v["severity"] == "error" else 1, v["date_key"], v["employee"]))

    return {
        "max_allowed": WORKLOAD_MAX_TRIALS_PER_DAY,
        "warning_count": len(violations),
        "cross_province_count": cross_province_count,
        "overload_count": overload_count,
        "violations": violations,
        "cell_highlights": cell_highlights,
        "temp_table_count": len(temp_table),
    }


def apply_workload_sheet_action(provider: BaseSheetsProvider, mode: str) -> Dict[str, Any]:
    """Execute workload sheet actions: temp_table | violations | clear | highlight."""
    if not provider.has_sheet("KetQua"):
        raise ValueError("Không tìm thấy sheet 'KetQua'!")

    kq_vals = provider.get_sheet_values("KetQua")
    max_row = max(len(kq_vals), 2)
    clear_rect = (2, 9, max_row, 71)  # I2:BS{max_row}

    if mode == "clear":
        provider.apply_cell_colors("KetQua", [], clear_rect=clear_rect)
        return {"ok": True, "message": "Đã xóa màu cảnh báo trên sheet KetQua.", "count": 0}

    temp_table, index_table = _build_workload_tables(provider)
    analysis = analyze_ketqua_workload(provider)
    color_ops = [
        {"row": h["row"], "col": h["col"], "bg": h["bg"], "fg": h["fg"]}
        for h in analysis["cell_highlights"].values()
    ]

    if mode == "highlight":
        provider.apply_cell_colors("KetQua", color_ops, clear_rect=clear_rect)
        return {
            "ok": True,
            "message": f"Đã tô màu {len(color_ops)} ô cảnh báo trên sheet KetQua.",
            "sheet_name": "KetQua",
            "count": len(color_ops),
        }

    if mode == "temp_table":
        headers = [
            "STT", "Ngày XL", "Tên Nhân Viên", "Số KN / Ngày", "Trạng Thái Tải",
            "Tỉnh Thành", "Tên Thuốc / Khảo Nghiệm", "Hợp Đồng", "Vị Trí Ô Gốc",
        ]
        rows: List[List[Any]] = [headers]
        row_colors: List[Tuple[str, str]] = []
        seen_keys: Set[str] = set()
        stt = 1
        for item in temp_table:
            ukey = f"{item['employee_key']}||{item['a1']}"
            if ukey in seen_keys:
                continue
            seen_keys.add(ukey)
            wl = index_table.get(f"{item['date_key']}||{item['employee_key']}")
            cnt = wl["count"] if wl else 1
            exceeds = cnt > WORKLOAD_MAX_TRIALS_PER_DAY
            multi_p = bool(wl and len(wl["provinces"]) > 1 and cnt >= 2)

            if exceeds and multi_p:
                alert, bg, fg = "🚨 Khác tỉnh & Quá 4 KN/ngày", WORKLOAD_ERROR_BG, WORKLOAD_ERROR_FG
            elif multi_p:
                alert, bg, fg = "🚨 Khác tỉnh trong ngày", WORKLOAD_ERROR_BG, WORKLOAD_ERROR_FG
            elif exceeds:
                alert, bg, fg = f"⚠️ Quá 4 KN/ngày ({cnt} KN)", WORKLOAD_WARNING_BG, WORKLOAD_WARNING_FG
            else:
                alert, bg, fg = "Bình thường", "#ffffff", "#000000"

            rows.append([
                stt, item["date_text"], item["employee"], cnt, alert,
                item["province"] or "Chưa rõ", item["trial_name"], item["contract"], item["a1"],
            ])
            row_colors.append((bg, fg))
            stt += 1

        provider.write_full_sheet("KetQua_TempTable", rows, row_colors=row_colors)
        provider.apply_cell_colors("KetQua", color_ops, clear_rect=clear_rect)
        return {
            "ok": True,
            "message": f"Đã xuất {len(rows) - 1} dòng ra KetQua_TempTable & bôi màu KetQua.",
            "sheet_name": "KetQua_TempTable",
            "count": len(rows) - 1,
        }

    if mode == "violations":
        headers = [
            "STT", "Ngày XL", "Tên Nhân Viên", "Số KN / Ngày", "Loại Cảnh Báo",
            "Tỉnh Thành", "Tên Thuốc / Khảo Nghiệm", "Hợp Đồng", "Vị Trí Ô Gốc",
        ]
        rows = [headers]
        row_colors = []
        seen_keys = set()
        stt = 1
        for item in temp_table:
            wl = index_table.get(f"{item['date_key']}||{item['employee_key']}")
            if not wl:
                continue
            cnt = wl["count"]
            exceeds = cnt > WORKLOAD_MAX_TRIALS_PER_DAY
            multi_p = len(wl["provinces"]) > 1 and cnt >= 2
            if not exceeds and not multi_p:
                continue
            ukey = f"{item['employee_key']}||{item['a1']}"
            if ukey in seen_keys:
                continue
            seen_keys.add(ukey)

            if exceeds and multi_p:
                alert, bg, fg = "🚨 Khác tỉnh & Quá 4 KN/ngày", WORKLOAD_ERROR_BG, WORKLOAD_ERROR_FG
            elif multi_p:
                alert, bg, fg = "🚨 Làm ở nhiều Tỉnh trong cùng 1 ngày", WORKLOAD_ERROR_BG, WORKLOAD_ERROR_FG
            else:
                alert, bg, fg = f"⚠️ Vượt quá {WORKLOAD_MAX_TRIALS_PER_DAY} KN/ngày ({cnt} KN)", WORKLOAD_WARNING_BG, WORKLOAD_WARNING_FG

            rows.append([
                stt, item["date_text"], item["employee"], cnt, alert,
                item["province"] or "Chưa rõ", item["trial_name"], item["contract"], item["a1"],
            ])
            row_colors.append((bg, fg))
            stt += 1

        provider.write_full_sheet("BaoCao_QuaTai", rows, row_colors=row_colors)
        provider.apply_cell_colors("KetQua", color_ops, clear_rect=clear_rect)
        return {
            "ok": True,
            "message": f"Đã xuất {len(rows) - 1} vi phạm ra BaoCao_QuaTai & bôi màu KetQua.",
            "sheet_name": "BaoCao_QuaTai",
            "count": len(rows) - 1,
        }

    raise ValueError(f"Chế độ không hợp lệ: {mode}")
