import json
import os
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List


APP_NAME = "MaritimeLOPManager"


def resource_path(relative_path: str) -> str:
    """Resolve bundled asset/template paths for both source runs and PyInstaller builds."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        base_dir = sys._MEIPASS
    else:
        base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_dir, relative_path)


def get_data_dir() -> Path:
    """Return persistent user data directory (%APPDATA%\\MaritimeLOPManager on Windows)."""
    if os.name == "nt":
        appdata = os.environ.get("APPDATA")
        if appdata:
            base = Path(appdata) / APP_NAME
        else:
            base = Path.home() / f".{APP_NAME}"
    else:
        base = Path.home() / f".{APP_NAME}"
    base.mkdir(parents=True, exist_ok=True)
    (base / "drafts").mkdir(parents=True, exist_ok=True)
    (base / "custom_forms").mkdir(parents=True, exist_ok=True)
    return base


def get_custom_forms_dir() -> Path:
    d = get_data_dir() / "custom_forms"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _atomic_write_json(path: Path, payload: Any) -> None:
    """Write JSON safely via temp file + atomic replace to prevent corruption."""
    tmp_path = path.with_suffix(path.suffix + ".tmp")
    tmp_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp_path, path)


DEFAULT_PROFILE: Dict[str, Any] = {
    "vessel_name": "",
    "imo_no": "",
    "flag": "",
    "call_sign": "",
    "port_of_registry": "",
    "gt": "",
    "nt": "",
    "master_name": "",
    "chief_officer_name": "",
    "chief_engineer_name": "",
    "default_port": "",
    "default_voyage": "",
    "default_cargo": "",
    "default_cp_date": "",
    "stamp_image_path": "",
    "export_clean_text": True,
    "auto_open_exported": True,
    "last_export_dir": "",
    "window_geometry": {"width": 1320, "height": 840, "x": 80, "y": 40, "maximized": False},
}


DEFAULT_WORKSPACE: Dict[str, Any] = {
    "last_form_code": "1.01",
    "last_tab_index": 0,
    "splitter_sizes": [350, 950],
    "forms_data": {},
    "last_saved_at": "",
}


def load_profile() -> Dict[str, Any]:
    path = get_data_dir() / "ship_profile.json"
    data = dict(DEFAULT_PROFILE)
    if path.exists():
        try:
            loaded = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                data.update(loaded)
        except Exception:
            pass
    return data


def save_profile(profile: Dict[str, Any]) -> None:
    path = get_data_dir() / "ship_profile.json"
    _atomic_write_json(path, profile)


def load_workspace() -> Dict[str, Any]:
    """Load last saved working session (open form, tab, splitter, and all edited form inputs)."""
    path = get_data_dir() / "workspace_state.json"
    data: Dict[str, Any] = {
        "last_form_code": DEFAULT_WORKSPACE["last_form_code"],
        "last_tab_index": DEFAULT_WORKSPACE["last_tab_index"],
        "splitter_sizes": list(DEFAULT_WORKSPACE["splitter_sizes"]),
        "forms_data": {},
        "last_saved_at": "",
    }
    if path.exists():
        try:
            loaded = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                data.update(loaded)
                if not isinstance(data.get("forms_data"), dict):
                    data["forms_data"] = {}
        except Exception:
            pass
    return data


def save_workspace(workspace: Dict[str, Any]) -> None:
    """Persist current working session so reopening restores exact last state."""
    path = get_data_dir() / "workspace_state.json"
    _atomic_write_json(path, workspace)


def load_custom_forms_manifest() -> List[Dict[str, Any]]:
    """Load metadata list of all user-added custom LOP forms."""
    path = get_custom_forms_dir() / "custom_forms.json"
    if not path.exists():
        return []
    try:
        loaded = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(loaded, list):
            return [x for x in loaded if isinstance(x, dict) and x.get("code")]
    except Exception:
        pass
    return []


def save_custom_forms_manifest(entries: List[Dict[str, Any]]) -> None:
    path = get_custom_forms_dir() / "custom_forms.json"
    _atomic_write_json(path, entries)


def get_custom_form_docx_path(code: str) -> Path:
    safe_code = "".join(ch if ch.isalnum() else "_" for ch in code)
    return get_custom_forms_dir() / f"custom_form_{safe_code}.docx"


def delete_custom_form_record(code: str) -> None:
    entries = load_custom_forms_manifest()
    kept = []
    for e in entries:
        if e.get("code") == code:
            docx_file = e.get("docx_filename", "")
            if docx_file:
                p = get_custom_forms_dir() / docx_file
                if p.exists():
                    try:
                        p.unlink()
                    except Exception:
                        pass
        else:
            kept.append(e)
    save_custom_forms_manifest(kept)
    # Also remove fallback path if present
    fp = get_custom_form_docx_path(code)
    if fp.exists():
        try:
            fp.unlink()
        except Exception:
            pass


def list_drafts() -> List[Dict[str, Any]]:
    drafts_dir = get_data_dir() / "drafts"
    items: List[Dict[str, Any]] = []
    for p in sorted(drafts_dir.glob("*.json"), key=lambda x: x.stat().st_mtime, reverse=True):
        try:
            d = json.loads(p.read_text(encoding="utf-8"))
            d["_filepath"] = str(p)
            items.append(d)
        except Exception:
            continue
    return items


def save_draft(
    form_code: str,
    form_title: str,
    values: Dict[str, Any],
    voyage: str = "",
    port: str = "",
    note: str = "",
    existing_path: str = "",
) -> str:
    drafts_dir = get_data_dir() / "drafts"
    now_str = datetime.now().strftime("%d/%b/%y %H:%M")
    if existing_path and os.path.exists(existing_path):
        target = Path(existing_path)
    else:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_code = form_code.replace(".", "_")
        safe_port = "".join(ch if ch.isalnum() else "_" for ch in (port or "PORT"))[:20].strip("_")
        target = drafts_dir / f"Form_{safe_code}_{safe_port}_{stamp}.json"

    payload = {
        "form_code": form_code,
        "form_title": form_title,
        "voyage": voyage,
        "port": port,
        "note": note,
        "saved_at": now_str,
        "values": values,
    }
    _atomic_write_json(target, payload)
    return str(target)


def delete_draft(filepath: str) -> None:
    if filepath and os.path.exists(filepath):
        os.remove(filepath)
