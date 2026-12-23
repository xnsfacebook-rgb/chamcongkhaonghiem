"""FastAPI application for Chấm Công Web App."""
from __future__ import annotations

import io
import mimetypes
from pathlib import Path
from typing import Any, Dict, List, Optional
from urllib.parse import quote

from fastapi import FastAPI, HTTPException, Query, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from pydantic import BaseModel

from .business_logic import (
    analyze_ketqua_workload,
    apply_workload_sheet_action,
    fill_ky_bao_cao,
    get_dropdowns_for_sheet,
    process_batch_edits,
    process_cell_edit,
    sync_kq_to_pc,
)
from .config import (
    BASE_DIR,
    CREDENTIALS_PATH,
    get_service_account_email,
    load_config,
    save_config,
    save_credentials_json,
)
from .exporters import (
    build_bc_data,
    build_nv_tiep_nhan_data,
    generate_bc_xlsx,
    generate_nv_tiep_nhan_xlsx,
    get_bc_defaults,
    get_nv_tiep_nhan_options,
)
from .sheets_provider import (
    BaseSheetsProvider,
    GoogleSheetsProvider,
    col_to_letter,
    get_header_row_index,
)

FRONTEND_DIR = BASE_DIR / "frontend"

app = FastAPI(title="Chấm Công Web App", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# =============================================================================
# Provider State Management
# =============================================================================

class AppState:
    provider: Optional[BaseSheetsProvider] = None
    last_error: Optional[str] = None
    sheet_title: str = ""

    def reload(self) -> Optional[BaseSheetsProvider]:
        cfg = load_config()
        self.last_error = None
        self.sheet_title = ""
        self.provider = None

        spreadsheet_id = (cfg.get("spreadsheet_id") or "").strip()
        credentials_path = cfg.get("credentials_path", str(CREDENTIALS_PATH))

        if not spreadsheet_id:
            self.last_error = "Chưa cấu hình đường dẫn Google Sheet (Spreadsheet ID trống)."
            return None
        if not Path(credentials_path).exists():
            self.last_error = f"Không tìm thấy file credentials.json tại {credentials_path}."
            return None

        try:
            self.provider = GoogleSheetsProvider(
                spreadsheet_id=spreadsheet_id,
                credentials_path=credentials_path,
            )
            return self.provider
        except Exception as exc:
            self.last_error = _friendly_gsheet_error(exc)
            self.provider = None
            return None

    def get_provider(self) -> BaseSheetsProvider:
        if self.provider is None:
            self.reload()
        if self.provider is None:
            raise HTTPException(
                status_code=503,
                detail=self.last_error or "Chưa kết nối được tới Google Sheet trực tuyến.",
            )
        return self.provider


def _friendly_gsheet_error(exc: Any) -> str:
    msg = str(exc)
    low = msg.lower()
    if "account not found" in low:
        return (
            "Service Account trong credentials.json không tồn tại hoặc đã bị xóa trên Google Cloud "
            "(invalid_grant: account not found). Vui lòng tạo/tải lại file credentials.json mới."
        )
    if "service_disabled" in low or "has not been used in project" in low or "it is disabled" in low:
        return (
            "Project Google Cloud của credentials.json chưa bật Google Sheets API (SERVICE_DISABLED). "
            "Hãy vào Google Cloud Console -> APIs & Services -> Enable 'Google Sheets API', chờ 1-2 phút rồi thử lại."
        )
    if "403" in low or "permission" in low or "does not have permission" in low:
        return (
            "Service Account chưa được cấp quyền truy cập Google Sheet này (403 Forbidden). "
            "Hãy chia sẻ Google Sheet với email Service Account quyền Người chỉnh sửa (Editor)."
        )
    if "404" in low or "not found" in low:
        return "Không tìm thấy Google Sheet theo đường dẫn đã cấu hình (404 Not Found)."
    return msg


state = AppState()


def _build_config_response() -> Dict[str, Any]:
    cfg = load_config()
    cred_path = Path(cfg.get("credentials_path", str(CREDENTIALS_PATH)))
    has_creds = cred_path.exists()
    sa_email = get_service_account_email(cred_path) if has_creds else ""

    if state.provider is None:
        state.reload()

    connected = state.last_error is None and state.provider is not None
    return {
        "sheet_url": cfg.get("sheet_url", ""),
        "spreadsheet_id": cfg.get("spreadsheet_id", ""),
        "data_source_mode": "google_sheets",
        "has_credentials": has_creds,
        "service_account_email": sa_email,
        "looker_studio_url": cfg.get("looker_studio_url", ""),
        "sheet_title": state.sheet_title,
        "connected": connected,
        "error": state.last_error,
    }


# =============================================================================
# Request Models
# =============================================================================

class ConfigUpdateReq(BaseModel):
    sheet_url: Optional[str] = None
    spreadsheet_id: Optional[str] = None
    data_source_mode: Optional[str] = None
    local_excel_path: Optional[str] = None
    looker_studio_url: Optional[str] = None


class CellEditReq(BaseModel):
    row: int
    col: int
    value: Any = ""


class BatchEditReq(BaseModel):
    edits: List[CellEditReq]


class AddRowsReq(BaseModel):
    count: int = 1
    values: Optional[List[List[Any]]] = None


class WorkloadHighlightReq(BaseModel):
    mode: str = "highlight"


# =============================================================================
# Config Endpoints
# =============================================================================

@app.get("/api/config")
def api_get_config() -> Dict[str, Any]:
    return _build_config_response()


@app.post("/api/config")
def api_update_config(body: ConfigUpdateReq) -> Dict[str, Any]:
    save_config(body.model_dump(exclude_none=True))
    state.reload()
    return _build_config_response()


@app.post("/api/config/credentials")
async def api_upload_credentials(request: Request) -> Dict[str, Any]:
    content_type = request.headers.get("content-type", "").lower()
    cfg = load_config()
    cred_path = Path(cfg.get("credentials_path", str(CREDENTIALS_PATH)))

    try:
        if "multipart/form-data" in content_type:
            form = await request.form()
            file_obj = form.get("file")
            if file_obj is None:
                raise ValueError("Thiếu trường 'file' trong multipart form.")
            raw_bytes = await file_obj.read()
            email = save_credentials_json(raw_bytes, cred_path)
        else:
            payload = await request.json()
            cred_data = payload.get("credentials_json", payload)
            email = save_credentials_json(cred_data, cred_path)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    state.reload()
    return {"ok": True, "service_account_email": email}


@app.post("/api/config/test")
def api_test_config() -> Dict[str, Any]:
    cfg = load_config()
    try:
        gprov = GoogleSheetsProvider(
            spreadsheet_id=cfg.get("spreadsheet_id", ""),
            credentials_path=cfg.get("credentials_path", str(CREDENTIALS_PATH)),
        )
        res = gprov.test_connection()
        if res["ok"]:
            state.provider = gprov
            state.last_error = None
            state.sheet_title = res.get("sheet_title", "")
        else:
            friendly = _friendly_gsheet_error(res.get("error", ""))
            res["error"] = friendly
            state.last_error = friendly
            state.provider = None
        return res
    except Exception as exc:
        friendly = _friendly_gsheet_error(exc)
        state.last_error = friendly
        state.provider = None
        return {"ok": False, "sheet_title": "", "tabs": [], "error": friendly}


# =============================================================================
# Sheets CRUD Endpoints
# =============================================================================

@app.get("/api/sheets")
def api_list_sheets() -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        tabs = prov.list_sheets()
        state.last_error = None
        return {"tabs": tabs}
    except HTTPException:
        raise
    except Exception as exc:
        friendly = _friendly_gsheet_error(exc)
        state.last_error = friendly
        raise HTTPException(status_code=503, detail=friendly)


@app.get("/api/sheets/{sheet_name}")
def api_get_sheet(sheet_name: str, refresh: bool = Query(False)) -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        vals = prov.get_sheet_values(sheet_name, refresh=refresh)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))

    header_row = get_header_row_index(sheet_name)
    total_cols = len(vals[0]) if vals else 1
    col_letters = [col_to_letter(c) for c in range(1, total_cols + 1)]
    headers = vals[header_row - 1] if len(vals) >= header_row else [""] * total_cols

    rows = [
        {"row_index": r_idx, "values": row_vals}
        for r_idx, row_vals in enumerate(vals, start=1)
        if r_idx > header_row
    ]

    return {
        "sheet_name": sheet_name,
        "header_row": header_row,
        "headers": headers,
        "col_letters": col_letters,
        "rows": rows,
        "meta": {
            "total_rows": len(rows),
            "total_cols": total_cols,
            "paired_mode": sheet_name == "KetQua",
        },
    }


@app.post("/api/sheets/{sheet_name}/cell")
def api_edit_cell(sheet_name: str, body: CellEditReq) -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        return process_cell_edit(prov, sheet_name, body.row, body.col, body.value)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/sheets/{sheet_name}/cells/batch")
def api_batch_edit(sheet_name: str, body: BatchEditReq) -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        edits = [e.model_dump() for e in body.edits]
        return process_batch_edits(prov, sheet_name, edits)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/sheets/{sheet_name}/rows/add")
def api_add_rows(sheet_name: str, body: AddRowsReq) -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        existing = prov.get_sheet_values(sheet_name)
        num_cols = len(existing[0]) if existing else 1

        if body.values:
            rows_to_add = [
                (list(r) + [""] * max(0, num_cols - len(r)))[: max(num_cols, len(r))]
                for r in body.values
            ]
        else:
            cnt = max(1, min(body.count, 50))
            rows_to_add = [[""] * num_cols for _ in range(cnt)]

        added_indices = prov.append_rows(sheet_name, rows_to_add)
        return {
            "ok": True,
            "added_rows": [
                {"row_index": idx, "values": vals}
                for idx, vals in zip(added_indices, rows_to_add)
            ],
        }
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.delete("/api/sheets/{sheet_name}/rows/{row_index}")
def api_delete_row(
    sheet_name: str,
    row_index: int,
    delete_pair: bool = Query(False),
) -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        header_row = get_header_row_index(sheet_name)
        if row_index <= header_row:
            raise HTTPException(status_code=400, detail="Không thể xóa dòng tiêu đề.")

        deleted: List[int] = []
        if delete_pair and sheet_name == "KetQua":
            if row_index % 2 == 0:
                prov.delete_row(sheet_name, row_index + 1)
                prov.delete_row(sheet_name, row_index)
                deleted = [row_index, row_index + 1]
            else:
                prov.delete_row(sheet_name, row_index)
                if row_index - 1 > header_row:
                    prov.delete_row(sheet_name, row_index - 1)
                    deleted = [row_index - 1, row_index]
                else:
                    deleted = [row_index]
        else:
            prov.delete_row(sheet_name, row_index)
            deleted = [row_index]

        return {"ok": True, "deleted_rows": deleted}
    except HTTPException:
        raise
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# =============================================================================
# Dropdowns & Business Actions
# =============================================================================

@app.get("/api/dropdowns/{sheet_name}")
def api_get_dropdowns(sheet_name: str) -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        return get_dropdowns_for_sheet(prov, sheet_name)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/actions/sync-kq-pc")
def api_sync_kq_pc() -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        return sync_kq_to_pc(prov)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/actions/fill-ky-bc")
def api_fill_ky_bc() -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        return fill_ky_bao_cao(prov)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# =============================================================================
# Workload Analyzer
# =============================================================================

@app.get("/api/workload/analyze")
def api_workload_analyze() -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        return analyze_ketqua_workload(prov)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/workload/apply-sheet-highlights")
def api_workload_apply(body: WorkloadHighlightReq) -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        return apply_workload_sheet_action(prov, body.mode)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# =============================================================================
# Exporters: NhanVienTiepNhan & BC
# =============================================================================

@app.get("/api/export/nv-tiep-nhan/options")
def api_nv_options() -> Dict[str, Any]:
    try:
        prov = state.get_provider()
        return get_nv_tiep_nhan_options(prov)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/export/nv-tiep-nhan/preview")
async def api_nv_preview(request: Request) -> Dict[str, Any]:
    try:
        payload = await request.json() if await request.body() else {}
        prov = state.get_provider()
        data = build_nv_tiep_nhan_data(prov, payload)
        return {
            "total_rows": data["total_rows"],
            "preview_rows": data["preview_rows"],
            "headers": data["headers"],
        }
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/export/nv-tiep-nhan/download")
async def api_nv_download(request: Request) -> StreamingResponse:
    try:
        payload = await request.json() if await request.body() else {}
        prov = state.get_provider()
        data = build_nv_tiep_nhan_data(prov, payload)
        xlsx_bytes = generate_nv_tiep_nhan_xlsx(data)
        fname = f"{data['file_name']}.xlsx"
        headers = {
            "Content-Disposition": f"attachment; filename=\"{quote(fname)}\"; filename*=UTF-8''{quote(fname)}"
        }
        return StreamingResponse(
            io.BytesIO(xlsx_bytes),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers=headers,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/api/export/bc/defaults")
def api_bc_defaults() -> Dict[str, Any]:
    return get_bc_defaults()


@app.post("/api/export/bc/preview")
async def api_bc_preview(request: Request) -> Dict[str, Any]:
    try:
        payload = await request.json() if await request.body() else {}
        prov = state.get_provider()
        data = build_bc_data(prov, payload)
        return {
            "title": data["title"],
            "org_name": data["org_name"],
            "total_rows": data["total_rows"],
            "headers": data["headers"],
            "preview_rows": data["preview_rows"],
            "merge_spans": data["merge_spans"],
        }
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/export/bc/download")
async def api_bc_download(request: Request) -> StreamingResponse:
    try:
        payload = await request.json() if await request.body() else {}
        prov = state.get_provider()
        data = build_bc_data(prov, payload)
        xlsx_bytes = generate_bc_xlsx(data)
        fname = f"{data['file_name']}.xlsx"
        headers = {
            "Content-Disposition": f"attachment; filename=\"{quote(fname)}\"; filename*=UTF-8''{quote(fname)}"
        }
        return StreamingResponse(
            io.BytesIO(xlsx_bytes),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers=headers,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# =============================================================================
# Frontend Static Serving (Graceful if frontend/ is still being built)
# =============================================================================

NO_CACHE_HEADERS = {
    "Cache-Control": "no-cache, no-store, must-revalidate",
    "Pragma": "no-cache",
    "Expires": "0",
}


@app.get("/")
def serve_index():
    index_file = FRONTEND_DIR / "index.html"
    if index_file.exists():
        return FileResponse(index_file, headers=NO_CACHE_HEADERS)
    return JSONResponse(
        {
            "status": "ok",
            "message": "Chấm Công Web Backend is running. Frontend index.html not found yet.",
        }
    )


@app.get("/{full_path:path}")
def serve_frontend_asset(full_path: str):
    if full_path.startswith("api/"):
        raise HTTPException(status_code=404, detail="API endpoint not found.")
    if FRONTEND_DIR.exists():
        target = (FRONTEND_DIR / full_path).resolve()
        if str(target).startswith(str(FRONTEND_DIR.resolve())) and target.is_file():
            media_type, _ = mimetypes.guess_type(str(target))
            return FileResponse(target, media_type=media_type, headers=NO_CACHE_HEADERS)
        index_file = FRONTEND_DIR / "index.html"
        if index_file.exists():
            return FileResponse(index_file, headers=NO_CACHE_HEADERS)
    raise HTTPException(status_code=404, detail="Not found.")
