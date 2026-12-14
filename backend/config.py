"""Configuration manager for Chấm Công Web App."""
from __future__ import annotations

import base64
import json
import os
import re
import shutil
from pathlib import Path
from typing import Any, Dict, Optional

BASE_DIR = Path(__file__).resolve().parent.parent
CONFIG_PATH = BASE_DIR / "config.json"
CREDENTIALS_PATH = BASE_DIR / "credentials.json"
DATA_DIR = BASE_DIR / "data"
WORKING_EXCEL_PATH = DATA_DIR / "chamcong_working.xlsx"
DEFAULT_SOURCE_EXCEL = Path(r"D:\AI\chamcong\chamcong.xlsx")
DEFAULT_LOOKER_STUDIO_URL = (
    "https://datastudio.google.com/reporting/b5da31ec-5d91-4abe-afe7-febe8b77c64a"
)

SPREADSHEET_ID_RE = re.compile(r"/spreadsheets/d/([a-zA-Z0-9-_]+)")


def extract_spreadsheet_id(sheet_url_or_id: str) -> str:
    """Extract Google Spreadsheet ID from full URL or return raw ID."""
    if not sheet_url_or_id:
        return ""
    text = sheet_url_or_id.strip()
    m = SPREADSHEET_ID_RE.search(text)
    if m:
        return m.group(1)
    # If it looks like a raw ID (no slashes / spaces, length >= 15)
    if "/" not in text and " " not in text and len(text) >= 15:
        return text
    return ""


def get_service_account_email(credentials_path: Path = CREDENTIALS_PATH) -> str:
    """Read client_email from credentials.json if present and valid."""
    if not credentials_path.exists():
        return ""
    try:
        with open(credentials_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return str(data.get("client_email", "") or "")
    except Exception:
        return ""


def ensure_credentials_from_env(credentials_path: Path = CREDENTIALS_PATH) -> Path:
    """If GOOGLE_CREDENTIALS_JSON env var is set (raw JSON or base64), write credentials.json."""
    env_raw = (os.environ.get("GOOGLE_CREDENTIALS_JSON") or "").strip()
    if not env_raw:
        return credentials_path
    if credentials_path.exists() and credentials_path.stat().st_size > 20:
        return credentials_path
    try:
        try:
            data = json.loads(env_raw)
        except json.JSONDecodeError:
            decoded = base64.b64decode(env_raw).decode("utf-8")
            data = json.loads(decoded)
        if isinstance(data, dict) and data.get("client_email") and data.get("private_key"):
            credentials_path.parent.mkdir(parents=True, exist_ok=True)
            with open(credentials_path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return credentials_path


def default_config() -> Dict[str, Any]:
    env_url = (os.environ.get("GOOGLE_SHEET_URL") or "").strip()
    env_looker = (os.environ.get("LOOKER_STUDIO_URL") or "").strip()
    return {
        "sheet_url": env_url,
        "spreadsheet_id": extract_spreadsheet_id(env_url) if env_url else "",
        "data_source_mode": "google_sheets",
        "credentials_path": str(CREDENTIALS_PATH),
        "looker_studio_url": env_looker or DEFAULT_LOOKER_STUDIO_URL,
    }


def load_config() -> Dict[str, Any]:
    ensure_credentials_from_env(CREDENTIALS_PATH)
    cfg = default_config()
    if CONFIG_PATH.exists():
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                cfg.update(saved)
        except Exception:
            pass
    # Allow GOOGLE_SHEET_URL env var to supply URL if config.json has none
    env_url = (os.environ.get("GOOGLE_SHEET_URL") or "").strip()
    if env_url and not cfg.get("sheet_url"):
        cfg["sheet_url"] = env_url
    # Keep spreadsheet_id in sync with sheet_url if missing
    if cfg.get("sheet_url") and not cfg.get("spreadsheet_id"):
        cfg["spreadsheet_id"] = extract_spreadsheet_id(cfg["sheet_url"])
    # Cross-platform fix: always resolve credentials.json inside BASE_DIR if saved path is missing/Windows-only
    saved_cred = str(cfg.get("credentials_path") or "")
    if not saved_cred or not Path(saved_cred).exists():
        cfg["credentials_path"] = str(CREDENTIALS_PATH)
    # Online Google Sheets only
    cfg["data_source_mode"] = "google_sheets"
    return cfg


def save_config(updates: Dict[str, Any]) -> Dict[str, Any]:
    cfg = load_config()
    for k in (
        "sheet_url",
        "spreadsheet_id",
        "credentials_path",
        "looker_studio_url",
    ):
        if k in updates and updates[k] is not None:
            cfg[k] = updates[k]

    # Auto-extract spreadsheet_id whenever sheet_url is provided
    if "sheet_url" in updates and updates["sheet_url"] is not None:
        extracted = extract_spreadsheet_id(str(updates["sheet_url"]))
        if extracted:
            cfg["spreadsheet_id"] = extracted
        elif not updates.get("spreadsheet_id"):
            cfg["spreadsheet_id"] = ""

    # Always enforce online Google Sheets mode
    cfg["data_source_mode"] = "google_sheets"

    CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    return cfg


def ensure_working_excel(source_path: Optional[str] = None, force_reset: bool = False) -> Path:
    """Copy source chamcong.xlsx to data/chamcong_working.xlsx if not yet present."""
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    src = Path(source_path) if source_path else DEFAULT_SOURCE_EXCEL
    if force_reset or not WORKING_EXCEL_PATH.exists():
        if src.exists():
            shutil.copy2(src, WORKING_EXCEL_PATH)
        else:
            # Create empty workbook if source doesn't exist
            import openpyxl

            wb = openpyxl.Workbook()
            wb.save(WORKING_EXCEL_PATH)
    return WORKING_EXCEL_PATH


def save_credentials_json(raw_json: Any, credentials_path: Path = CREDENTIALS_PATH) -> str:
    """Validate and save Google Service Account credentials.json; return client_email."""
    if isinstance(raw_json, (bytes, bytearray)):
        data = json.loads(raw_json.decode("utf-8"))
    elif isinstance(raw_json, str):
        data = json.loads(raw_json)
    elif isinstance(raw_json, dict):
        data = raw_json
    else:
        raise ValueError("Invalid credentials payload.")

    if not isinstance(data, dict) or not data.get("client_email") or not data.get("private_key"):
        raise ValueError(
            "File credentials.json không hợp lệ: thiếu 'client_email' hoặc 'private_key'."
        )

    credentials_path.parent.mkdir(parents=True, exist_ok=True)
    with open(credentials_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return str(data["client_email"])
