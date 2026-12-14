"""Excel exporters for NhanVienTiepNhan and BC Reports."""
from __future__ import annotations

import datetime
import io
import re
from typing import Any, Dict, List, Optional, Set, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .business_logic import fmt_date, normalize_vi, parse_date, to_clean_str
from .sheets_provider import BaseSheetsProvider

NV_HEADERS = [
    "STT",
    "Tên thuốc BVTV",
    "Cây trồng",
    "Đối tượng phòng trừ",
    "Quy Mô",
    "Địa điểm khảo nghiệm dự kiến",
    "Dự kiến thời gian thực hiện",
    "Nhóm thực hiện KN",
    "Ghi chú",
]

BC_ORG_NAME = "VIỆN GIẢI PHÁP KỸ THUẬT NÔNG NGHIỆP BỀN VỮNG (ISATS)"
BC_DEFAULT_UNIT = "Viện Giải pháp Kỹ thuật Nông nghiệp Bền vững"

BC_HEADERS = [
    "STT",
    "Đơn vị BC",
    "Tên thuốc BVTV",
    "Hoạt chất",
    "Tên tổ chức, cá nhân có thuốc BVTV",
    "Hợp đồng KN",
    "Số lượng thuốc KN",
    "Dạng thuốc (1)",
    "Cây trồng",
    "Đối tượng phòng trừ",
    "Số KN PHI",
    "Số KNDH",
    "Số KNDR",
    "Thời gian thực hiện KN",
    "Tiến độ (2)",
    "Địa điểm khảo nghiệm (ghi xã, huyện, tỉnh)",
    "Người thực hiện KN",
    "Tổ chức thực hiện khảo nghiệm (ghi tên đơn vị thực hiện hoặc đơn vị màng lưới nếu có ký với đơn vị màng lưới)",
    "Ghi chú",
]


def _safe(row: List[Any], idx_0based: int) -> Any:
    if 0 <= idx_0based < len(row):
        return row[idx_0based]
    return ""


def _sanitize_filename(name: str, fallback: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", to_clean_str(name))
    cleaned = re.sub(r"\.xlsx?$", "", cleaned, flags=re.IGNORECASE).strip()
    return cleaned or fallback


def _split_tokens(val: Any) -> List[str]:
    text = to_clean_str(val)
    if not text:
        return []
    return [t.strip() for t in re.split(r"[,;\n]+", text) if t.strip()]


def _prev_month_date(year: int, month: int, day: int) -> datetime.date:
    m = month - 1
    y = year
    if m < 1:
        m = 12
        y -= 1
    return datetime.date(y, m, day)


# =============================================================================
# 1. NhanVienTiepNhan Export
# =============================================================================

def get_nv_tiep_nhan_options(provider: BaseSheetsProvider) -> Dict[str, Any]:
    if not provider.has_sheet("PhanCong"):
        raise ValueError("Không tìm thấy sheet 'PhanCong'.")

    pc_vals = provider.get_sheet_values("PhanCong")
    groups: Set[str] = set()
    regions: Set[str] = set()
    scales: Set[str] = set()
    statuses: Set[str] = set()

    for row in pc_vals[1:]:
        for tok in _split_tokens(_safe(row, 19)):  # T
            groups.add(tok)
        r = to_clean_str(_safe(row, 9))   # J
        s = to_clean_str(_safe(row, 8))   # I
        st = to_clean_str(_safe(row, 14)) # O
        if r:
            regions.add(r)
        if s:
            scales.add(s)
        if st:
            statuses.add(st)

    if provider.has_sheet("DanhMucNhom"):
        nhom_vals = provider.get_sheet_values("DanhMucNhom")
        for row in nhom_vals[1:]:
            n = to_clean_str(_safe(row, 0))
            if n:
                groups.add(n)

    now_str = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    sorted_statuses = sorted(statuses, key=normalize_vi)
    default_statuses = [
        st for st in sorted_statuses
        if normalize_vi(st) in ("chua thuc hien", "dang dieu tra")
    ] or sorted_statuses

    return {
        "groups": sorted(groups, key=normalize_vi),
        "scales": sorted(scales, key=normalize_vi),
        "regions": sorted(regions, key=normalize_vi),
        "statuses": sorted_statuses,
        "default_file_name": f"NhanVienTiepNhan_{now_str}",
        "default_statuses": default_statuses,
    }


def build_nv_tiep_nhan_data(provider: BaseSheetsProvider, payload: Dict[str, Any]) -> Dict[str, Any]:
    if not provider.has_sheet("PhanCong"):
        raise ValueError("Không tìm thấy sheet 'PhanCong'.")

    filters = payload or {}
    sel_groups = {normalize_vi(x) for x in (filters.get("groups") or []) if normalize_vi(x)}
    sel_regions = {normalize_vi(x) for x in (filters.get("regions") or []) if normalize_vi(x)}
    sel_scales = {normalize_vi(x) for x in (filters.get("scales") or []) if normalize_vi(x)}
    sel_statuses = {normalize_vi(x) for x in (filters.get("statuses") or []) if normalize_vi(x)}
    include_blank_group = bool(
        filters.get("include_blank_group", filters.get("includeBlankGroup", False))
    )
    only_blank_group = bool(
        filters.get("only_blank_group", filters.get("onlyBlankGroup", False))
    )

    pc_vals = provider.get_sheet_values("PhanCong")
    exported_rows: List[List[Any]] = []

    for row in pc_vals[1:]:
        # Skip completely empty rows
        if all(to_clean_str(c) == "" for c in row):
            continue

        group_text = to_clean_str(_safe(row, 19))  # T
        group_tokens = _split_tokens(group_text)

        if sel_groups:
            has_sel = any(normalize_vi(tok) in sel_groups for tok in group_tokens) or (
                normalize_vi(group_text) in sel_groups
            )
            if not has_sel and not (include_blank_group and not group_text):
                continue
        elif not include_blank_group and only_blank_group and group_text:
            continue

        if sel_regions and normalize_vi(_safe(row, 9)) not in sel_regions:
            continue
        if sel_scales and normalize_vi(_safe(row, 8)) not in sel_scales:
            continue
        if sel_statuses and normalize_vi(_safe(row, 14)) not in sel_statuses:
            continue

        exported_rows.append(
            [
                len(exported_rows) + 1,
                to_clean_str(_safe(row, 1)),   # B - Tên thuốc BVTV
                to_clean_str(_safe(row, 6)),   # G - Cây trồng
                to_clean_str(_safe(row, 7)),   # H - Đối tượng phòng trừ
                to_clean_str(_safe(row, 8)),   # I - Quy Mô
                to_clean_str(_safe(row, 16)),  # Q - Địa điểm khảo nghiệm dự kiến
                to_clean_str(_safe(row, 17)),  # R - Dự kiến thời gian thực hiện
                group_text,                    # T - Nhóm thực hiện KN
                to_clean_str(_safe(row, 22)),  # W - Ghi chú
            ]
        )

    now_str = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    raw_fname = filters.get("file_name") or filters.get("fileName") or f"NhanVienTiepNhan_{now_str}"
    file_name = _sanitize_filename(raw_fname, f"NhanVienTiepNhan_{now_str}")

    return {
        "headers": list(NV_HEADERS),
        "rows": exported_rows,
        "total_rows": len(exported_rows),
        "preview_rows": exported_rows[:200],
        "file_name": file_name,
    }


def generate_nv_tiep_nhan_xlsx(data: Dict[str, Any]) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NhanVienTiepNhan"

    headers = data["headers"]
    rows = data["rows"]

    thin = Side(border_style="thin", color="777777")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="D9EAD3")
    header_font = Font(name="Arial", size=10, bold=True)
    body_font = Font(name="Arial", size=10)

    ws.append(headers)
    ws.row_dimensions[1].height = 28
    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_offset, row in enumerate(rows, start=2):
        ws.append(row)
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=r_offset, column=c_idx)
            cell.font = body_font
            cell.border = border
            horiz = "center" if c_idx in (1, 5) else "left"
            cell.alignment = Alignment(horizontal=horiz, vertical="center", wrap_text=True)

    # Auto column widths
    min_widths = [6, 26, 16, 22, 10, 26, 24, 22, 24]
    for c_idx in range(1, len(headers) + 1):
        max_len = min_widths[c_idx - 1] if c_idx - 1 < len(min_widths) else 15
        for r_idx in range(1, len(rows) + 2):
            v = ws.cell(row=r_idx, column=c_idx).value
            if v is not None:
                max_len = max(max_len, min(len(str(v)) + 4, 48))
        ws.column_dimensions[get_column_letter(c_idx)].width = max_len

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# =============================================================================
# 2. BC Report Export
# =============================================================================

def get_bc_defaults() -> Dict[str, Any]:
    today = datetime.date.today()
    start = _prev_month_date(today.year, today.month, 21)
    end = datetime.date(today.year, today.month, 20)
    return {
        "from_date": fmt_date(start),
        "to_date": fmt_date(end),
        "default_file_name": f"BaoCaoBC_{start.strftime('%Y%m%d')}_{end.strftime('%Y%m%d')}",
    }


def _normalize_bc_contract(val: Any) -> str:
    s = to_clean_str(val)
    return re.sub(r"\s+ngày\s+\d{1,2}[/\-]\d{1,2}[/\-]\d{4}.*$", "", s, flags=re.IGNORECASE).strip()


def _bc_contract_time_key(contract_str: str) -> Tuple[int, int, int, str]:
    clean = to_clean_str(contract_str)
    if not clean:
        return (999999, 999999, 999999, "")
    norm = normalize_vi(clean)

    m3 = re.search(r"(\d+)[/\-.](\d+)[/\-.](\d{4})", clean)
    if m3:
        return (int(m3.group(3)), int(m3.group(1)), int(m3.group(2)), norm)

    m2 = re.search(r"(\d+)[/\-.](\d{4})", clean)
    if m2:
        return (int(m2.group(2)), int(m2.group(1)), 0, norm)

    return (999999, 999999, 999999, norm)


def _compute_bc_merge_spans(rows: List[List[Any]]) -> List[Dict[str, int]]:
    """Compute vertical merge spans for col G (index 6) grouped by consecutive contract (index 5) & qty (index 6)."""
    spans: List[Dict[str, int]] = []
    n = len(rows)
    start = 0
    while start < n:
        contract = normalize_vi(rows[start][5])
        qty = normalize_vi(rows[start][6])
        end = start + 1
        while (
            end < n
            and contract
            and contract == normalize_vi(rows[end][5])
            and qty == normalize_vi(rows[end][6])
        ):
            end += 1
        span = end - start
        if span > 1 and qty:
            spans.append(
                {
                    "start_row_idx": start,
                    "end_row_idx": end - 1,
                    "span": span,
                    "col_idx": 6,
                }
            )
        start = end
    return spans


def build_bc_data(provider: BaseSheetsProvider, payload: Dict[str, Any]) -> Dict[str, Any]:
    if not provider.has_sheet("PhanCong"):
        raise ValueError("Không tìm thấy sheet 'PhanCong'.")

    filters = payload or {}
    from_raw = filters.get("from_date") or filters.get("fromDate")
    to_raw = filters.get("to_date") or filters.get("toDate")
    if not from_raw or not to_raw:
        defs = get_bc_defaults()
        from_raw = from_raw or defs["from_date"]
        to_raw = to_raw or defs["to_date"]

    from_date = parse_date(from_raw)
    to_date = parse_date(to_raw)
    if not from_date:
        raise ValueError("Từ ngày phải đúng định dạng dd/MM/yyyy.")
    if not to_date:
        raise ValueError("Đến ngày phải đúng định dạng dd/MM/yyyy.")
    if from_date > to_date:
        raise ValueError("Từ ngày không được lớn hơn Đến ngày.")

    pc_vals = provider.get_sheet_values("PhanCong")
    required_start = _prev_month_date(from_date.year, from_date.month, 21)
    required_end = datetime.date(from_date.year, from_date.month, 20)

    rows: List[List[Any]] = []
    for row in pc_vals[1:]:
        if all(to_clean_str(c) == "" for c in row):
            continue

        start_d = parse_date(_safe(row, 10))  # K
        end_d = parse_date(_safe(row, 11))    # L
        raw_status = to_clean_str(_safe(row, 14))  # O
        norm_status = normalize_vi(raw_status)

        is_not_started_status = (
            norm_status == "chua thuc hien"
            or "chua thuc hien" in norm_status
            or "chua tien hanh" in norm_status
        )
        is_completed_status = norm_status == "hoan thanh"
        is_in_progress_status = norm_status == "dang dieu tra"

        if not (is_not_started_status or is_completed_status or is_in_progress_status):
            continue

        is_not_started = is_not_started_status or (not start_d and not end_d)

        if is_completed_status and end_d:
            if end_d < required_start or end_d > required_end:
                continue

        scale = normalize_vi(_safe(row, 8))  # I
        kndh: Any = 1 if "hep" in scale else ""
        kndr: Any = 1 if "rong" in scale else ""

        if is_not_started:
            status = raw_status or "Chưa thực hiện"
        else:
            status = raw_status
            if is_completed_status:
                comp_date = parse_date(_safe(row, 23))  # X
                if comp_date and to_date < comp_date:
                    status = "Đang điều tra"

        loc = to_clean_str(_safe(row, 15)) or to_clean_str(_safe(row, 16))
        org_unit = to_clean_str(_safe(row, 20)) or BC_DEFAULT_UNIT

        rows.append(
            [
                len(rows) + 1,
                to_clean_str(_safe(row, 0)),              # A - Đơn vị BC
                to_clean_str(_safe(row, 1)),              # B - Tên thuốc BVTV
                to_clean_str(_safe(row, 2)),              # C - Hoạt chất
                to_clean_str(_safe(row, 3)),              # D - Tổ chức/cá nhân
                _normalize_bc_contract(_safe(row, 4)),    # E - Hợp đồng KN
                1,                                        # G - Số lượng thuốc KN
                to_clean_str(_safe(row, 5)),              # F - Dạng thuốc
                to_clean_str(_safe(row, 6)),              # G - Cây trồng
                to_clean_str(_safe(row, 7)),              # H - Đối tượng phòng trừ
                "",                                       # K - Số KN PHI
                kndh,                                     # L - Số KNDH
                kndr,                                     # M - Số KNDR
                to_clean_str(_safe(row, 12)),             # M - Thời gian thực hiện KN
                status,                                   # O - Tiến độ
                loc,                                      # P / Q - Địa điểm
                to_clean_str(_safe(row, 18)),             # S - Người thực hiện KN
                org_unit,                                 # U - Tổ chức thực hiện
                to_clean_str(_safe(row, 22)),             # W - Ghi chú
            ]
        )

    rows.sort(key=lambda r: _bc_contract_time_key(r[5]))
    for i, r in enumerate(rows, start=1):
        r[0] = i

    merge_spans = _compute_bc_merge_spans(rows)
    title = (
        f"BÁO CÁO TIẾN ĐỘ THỰC HIỆN KHẢO NGHIỆM THUỐC BVTV "
        f"từ ngày {from_date.day} tháng {from_date.month} năm {from_date.year} "
        f"đến ngày {to_date.day} tháng {to_date.month} năm {to_date.year}"
    )
    default_fn = f"BaoCaoBC_{from_date.strftime('%Y%m%d')}_{to_date.strftime('%Y%m%d')}"
    raw_fn = filters.get("file_name") or filters.get("fileName") or default_fn
    file_name = _sanitize_filename(raw_fn, default_fn)

    return {
        "org_name": BC_ORG_NAME,
        "title": title,
        "headers": list(BC_HEADERS),
        "rows": rows,
        "total_rows": len(rows),
        "preview_rows": rows[:200],
        "merge_spans": merge_spans,
        "from_date": fmt_date(from_date),
        "to_date": fmt_date(to_date),
        "file_name": file_name,
    }


def generate_bc_xlsx(data: Dict[str, Any]) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BC"

    headers = data["headers"]
    rows = data["rows"]
    merge_spans = data.get("merge_spans", [])
    num_cols = len(headers)  # 19 (A..S)

    thin = Side(border_style="thin", color="777777")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="D9EAD3")

    # Row 1: Org name
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    c1 = ws.cell(row=1, column=1, value=data.get("org_name", BC_ORG_NAME))
    c1.font = Font(name="Arial", size=11, bold=True)
    c1.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    # Row 3: Report Title
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=num_cols)
    c3 = ws.cell(row=3, column=1, value=data.get("title", ""))
    c3.font = Font(name="Arial", size=13, bold=True)
    c3.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 28

    # Row 5: Headers
    header_row = 5
    ws.row_dimensions[header_row].height = 38
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=c_idx, value=h)
        cell.fill = header_fill
        cell.font = Font(name="Arial", size=10, bold=True)
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Row 6+: Data
    data_start_row = 6
    body_font = Font(name="Arial", size=10)
    center_cols = {1, 2, 7, 8, 11, 12, 13, 14, 15}
    for r_i, row in enumerate(rows):
        excel_r = data_start_row + r_i
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=excel_r, column=c_idx, value=val)
            cell.font = body_font
            cell.border = border
            horiz = "center" if c_idx in center_cols else "left"
            cell.alignment = Alignment(horizontal=horiz, vertical="center", wrap_text=True)

    # Apply vertical merges on col G (1-based col 7)
    for sp in merge_spans:
        r1 = data_start_row + int(sp["start_row_idx"])
        r2 = data_start_row + int(sp["end_row_idx"])
        col_1based = int(sp.get("col_idx", 6)) + 1
        if r2 > r1:
            ws.merge_cells(start_row=r1, start_column=col_1based, end_row=r2, end_column=col_1based)
            ws.cell(row=r1, column=col_1based).alignment = Alignment(
                horizontal="center", vertical="center"
            )

    # Column widths tuned for BC report readability
    widths = [6, 10, 22, 24, 28, 24, 10, 10, 14, 18, 9, 9, 9, 22, 16, 26, 20, 32, 20]
    for c_idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
