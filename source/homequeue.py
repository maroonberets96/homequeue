"""
HomeQueue — Desktop Application (pywebview + Edge WebView2)
Combined Housing Waiting List, Pyramid Tenant Reconciliation, Wix CSV Importer
for Oakridge Housing.
"""

from __future__ import annotations

import ctypes
import datetime as dt
import os
import subprocess
import sys
import webbrowser
from pathlib import Path
from typing import Any

import webview

from applicant_email import open_email_draft

from waiting_list_store import (
    current_user,
    APP_ROOT,
    IS_LIVE_COPY,
    AREA_OPTIONS,
    BEDROOM_OPTIONS,
    DATA_DIR,
    EXPORT_DIR,
    GENDER_OPTIONS,
    PRIORITY_BANDS,
    STATUS_OPTIONS,
    WaitingListStore,
)


def _resource_dir() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / "ui"  # type: ignore[attr-defined]
    return Path(__file__).resolve().parent / "ui"


def _read_version(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8").strip()
    except OSError:
        return ""


# Build stamp baked into this exe (uiuild_version.txt), and the stamp of the newest published
# version (app_version.txt next to the exe, written by build_exe.bat / publish_to_live.bat).
# The exe itself can't change while it is running, so the small text file is what tells an open
# copy that a new version has been published.
RUNNING_VERSION = _read_version(_resource_dir() / "build_version.txt")
PUBLISHED_VERSION_FILE = APP_ROOT / "app_version.txt"


def _flash_taskbar() -> None:
    try:
        class FLASHWINFO(ctypes.Structure):
            _fields_ = [("cbSize", ctypes.c_uint), ("hwnd", ctypes.c_void_p), ("dwFlags", ctypes.c_uint),
                        ("uCount", ctypes.c_uint), ("dwTimeout", ctypes.c_uint)]
        hwnd = ctypes.windll.user32.FindWindowW(None, WINDOW_TITLE)
        if hwnd:
            info = FLASHWINFO(ctypes.sizeof(FLASHWINFO), hwnd, 0x3 | 0xC, 0, 0)  # flash until focused
            ctypes.windll.user32.FlashWindowEx(ctypes.byref(info))
    except Exception:
        pass


class Api:
    def __init__(self, store: WaitingListStore) -> None:
        self._store = store
        self._window: webview.Window | None = None
        self._update_flashed = False

    def attach_window(self, window: webview.Window) -> None:
        self._window = window

    def bootstrap(self) -> dict[str, Any]:
        return {
            "statuses": STATUS_OPTIONS,
            "bedrooms": BEDROOM_OPTIONS,
            "areas": AREA_OPTIONS,
            "bands": PRIORITY_BANDS,
            "is_test": not IS_LIVE_COPY,
            "app_version": RUNNING_VERSION,
            "app_root": str(APP_ROOT),
            "genders": GENDER_OPTIONS,
            "today": dt.date.today().strftime("%Y-%m-%d"),
            "settings": self._store.get_settings(),
            "user": current_user(),
            "properties": self._store.get_properties(),
            "sync": self._store.get_sync_status(),
            "applicants": self._store.list_applicants(),
            "summary": self._store.get_summary(),
        }

    def check_for_update(self) -> dict[str, Any]:
        """True when a newer version has been published than the one running."""
        published = _read_version(PUBLISHED_VERSION_FILE)
        newer = bool(RUNNING_VERSION and published and published > RUNNING_VERSION)
        if newer and not self._update_flashed:
            self._update_flashed = True
            _flash_taskbar()
        return {"update": newer, "running": RUNNING_VERSION, "published": published}

    def close_app(self) -> None:
        if self._window is not None:
            self._window.destroy()

    def save_text_size(self, zoom: float) -> dict[str, Any]:
        return {"ok": True, "settings": self._store.save_text_size(current_user(), zoom)}

    def save_settings(self, patch: dict[str, Any]) -> dict[str, Any]:
        saved = self._store.save_settings(patch or {})
        return {"ok": True, "settings": saved}

    def create_applicant(self, payload: dict[str, Any]) -> dict[str, Any]:
        if not (payload.get("first_name") or payload.get("last_name")):
            return {"ok": False, "error": "Please enter the applicant's name."}
        created = self._store.create_applicant(payload)
        return {
            "ok": True,
            "applicant": created,
            "applicants": self._store.list_applicants(),
            "summary": self._store.get_summary(),
        }

    def update_applicant(self, app_id: str, patch: dict[str, Any], note: str | None = None) -> dict[str, Any]:
        try:
            updated = self._store.update_applicant(app_id, patch, note=note)
        except (KeyError, ValueError) as exc:
            return {"ok": False, "error": str(exc)}
        return {
            "ok": True,
            "applicant": updated,
            "applicants": self._store.list_applicants(),
            "summary": self._store.get_summary(),
        }

    def add_note(self, app_id: str, note: str) -> dict[str, Any]:
        try:
            updated = self._store.add_note(app_id, note)
        except (KeyError, ValueError) as exc:
            return {"ok": False, "error": str(exc)}
        return {
            "ok": True,
            "applicant": updated,
            "applicants": self._store.list_applicants(),
            "summary": self._store.get_summary(),
        }

    def _note_result(self, fn) -> dict[str, Any]:
        try:
            updated = fn()
        except (KeyError, ValueError) as exc:
            return {"ok": False, "error": str(exc).strip("'\"")}
        return {
            "ok": True,
            "applicant": updated,
            "applicants": self._store.list_applicants(),
            "summary": self._store.get_summary(),
        }

    def email_applicant(self, app_id: str) -> dict[str, Any]:
        rec = self._store.get_applicant(app_id)
        if not rec:
            return {"ok": False, "error": f"Applicant not found: {app_id}"}
        res = open_email_draft(rec)
        if not res.get("ok"):
            return res
        how = {
            "shared": "from housingapplications@",
            "own": f"from {res.get('from') or 'own mailbox'} (Housing Applications copied in)",
            "mailto": "in the default mail app (Housing Applications copied in)",
        }[res["mode"]]
        text = f"Reference number email opened {how} to {res['to']} (staff to check and send)."
        out = self._note_result(lambda: self._store.log_event(app_id, text))
        out.update({"mode": res["mode"], "from": res.get("from", "")})
        return out

    def edit_note(self, app_id: str, note_id: str, note: str) -> dict[str, Any]:
        return self._note_result(lambda: self._store.edit_note(app_id, note_id, note))

    def delete_note(self, app_id: str, note_id: str) -> dict[str, Any]:
        return self._note_result(lambda: self._store.delete_note(app_id, note_id))

    def set_pinned(self, app_id: str, pinned: bool) -> dict[str, Any]:
        return self._note_result(lambda: self._store.set_pinned(app_id, bool(pinned)))

    def import_wix_dialog(self) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False, "error": "Window not ready"}
        res = self._window.create_file_dialog(
            webview.OPEN_DIALOG,
            directory=str(APP_ROOT),
            file_types=("CSV Files (*.csv)",),
        )
        if not res:
            return {"ok": False, "cancelled": True}
        chosen = Path(res[0] if isinstance(res, (list, tuple)) else str(res))
        try:
            stats = self._store.import_wix_csv(chosen)
            return {
                "ok": True,
                "stats": stats,
                "file": chosen.name,
                "sync": self._store.get_sync_status(),
                "applicants": self._store.list_applicants(),
                "summary": self._store.get_summary(),
            }
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def resync_omniprint_dialog(self) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False, "error": "Window not ready"}
        res = self._window.create_file_dialog(
            webview.OPEN_DIALOG,
            directory=str(APP_ROOT),
            file_types=("Pyramid Contact Data OmniPrint report (*.xlsx;*.csv)", "Excel Workbook (*.xlsx)", "CSV Files (*.csv)"),
        )
        if not res:
            return {"ok": False, "cancelled": True}
        chosen = Path(res[0] if isinstance(res, (list, tuple)) else str(res))
        try:
            stats = self._store.resync_omniprint_csv(chosen)
            return {
                "ok": True,
                "stats": stats,
                "file": chosen.name,
                "sync": self._store.get_sync_status(),
                "applicants": self._store.list_applicants(),
                "summary": self._store.get_summary(),
            }
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def import_properties_dialog(self) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False, "error": "Window not ready"}
        res = self._window.create_file_dialog(
            webview.OPEN_DIALOG,
            directory=str(APP_ROOT),
            file_types=("Excel Workbook (*.xlsx)",),
        )
        if not res:
            return {"ok": False, "cancelled": True}
        chosen = Path(res[0] if isinstance(res, (list, tuple)) else str(res))
        try:
            stats = self._store.import_properties(chosen)
            return {
                "ok": True,
                "stats": stats,
                "file": chosen.name,
                "properties": self._store.get_properties(),
                "sync": self._store.get_sync_status(),
            }
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def export_excel_dialog(self) -> dict[str, Any]:
        default_name = f"HomeQueue_Master_Waiting_List_{dt.date.today().strftime('%Y-%m-%d')}.xlsx"
        target_path: Path | None = None
        if self._window is not None:
            try:
                EXPORT_DIR.mkdir(parents=True, exist_ok=True)
                res = self._window.create_file_dialog(
                    webview.SAVE_DIALOG,
                    directory=str(EXPORT_DIR),
                    save_filename=default_name,
                    file_types=("Excel Workbook (*.xlsx)",),
                )
                if not res:
                    return {"ok": False, "cancelled": True}
                chosen = res[0] if isinstance(res, (list, tuple)) else res
                target_path = Path(str(chosen))
                if target_path.suffix.lower() != ".xlsx":
                    target_path = target_path.with_suffix(".xlsx")
            except Exception:
                target_path = APP_ROOT / default_name
        try:
            saved = self._store.export_excel(target_path)
            return {"ok": True, "path": str(saved)}
        except PermissionError:
            return {"ok": False, "error": "File is currently open in Excel. Close it and try again."}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def open_scanned_pdf(self, filename: str) -> dict[str, Any]:
        p = self._store.resolve_scanned_pdf_path(filename)
        if not p:
            return {"ok": False, "error": f"Could not find '{filename}' in data/imports subfolders."}
        try:
            os.startfile(str(p))  # type: ignore[attr-defined]
            return {"ok": True, "path": str(p)}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def open_external_url(self, url: str) -> dict[str, Any]:
        clean = (url or "").strip()
        if not clean.startswith(("http://", "https://")):
            return {"ok": False, "error": "Invalid URL"}
        webbrowser.open(clean)
        return {"ok": True}

    def find_old_applicants(self) -> dict[str, Any]:
        try:
            return {"ok": True, **self._store.find_old_applicants()}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def cleanup_old_applicants(self, delete_ids: list[str], archive_ids: list[str]) -> dict[str, Any]:
        try:
            stats = self._store.cleanup_old_applicants(list(delete_ids or []), list(archive_ids or []))
            return {
                "ok": True,
                "stats": stats,
                "old": self._store.find_old_applicants(),
                "applicants": self._store.list_applicants(),
                "summary": self._store.get_summary(),
            }
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def restore_archived(self, app_ids: list[str]) -> dict[str, Any]:
        try:
            stats = self._store.restore_archived(list(app_ids or []))
            return {
                "ok": True,
                "stats": stats,
                "old": self._store.find_old_applicants(),
                "applicants": self._store.list_applicants(),
                "summary": self._store.get_summary(),
            }
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def open_import_report(self, path: str) -> dict[str, Any]:
        try:
            os.startfile(str(self._store.open_import_report(path)))  # type: ignore[attr-defined]
            return {"ok": True}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def open_reports_folder(self) -> dict[str, Any]:
        try:
            folder = APP_ROOT / "exports" / "Import reports"
            folder.mkdir(parents=True, exist_ok=True)
            os.startfile(str(folder))  # type: ignore[attr-defined]
            return {"ok": True}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def open_data_folder(self) -> dict[str, Any]:
        try:
            os.startfile(str(APP_ROOT))  # type: ignore[attr-defined]
            return {"ok": True}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}


# A test copy gets its own title and mutex so it can't be mistaken for the live one
WINDOW_TITLE = "HomeQueue" if IS_LIVE_COPY else "HomeQueue (TEST COPY)"
SINGLE_INSTANCE_MUTEX = "Local\\HomeQueue_SingleInstance_Mutex" + ("" if IS_LIVE_COPY else "_Test")
ERROR_ALREADY_EXISTS = 183
SW_RESTORE = 9


def _acquire_single_instance() -> int | None:
    if not sys.platform.startswith("win"):
        return 1
    kernel32 = ctypes.windll.kernel32
    user32 = ctypes.windll.user32
    handle = kernel32.CreateMutexW(None, False, SINGLE_INSTANCE_MUTEX)
    if kernel32.GetLastError() == ERROR_ALREADY_EXISTS:
        hwnd = user32.FindWindowW(None, WINDOW_TITLE)
        if hwnd:
            if user32.IsIconic(hwnd):
                user32.ShowWindow(hwnd, SW_RESTORE)
            user32.SetForegroundWindow(hwnd)
        if handle:
            kernel32.CloseHandle(handle)
        return None
    return handle


def _enable_windows_dpi_awareness() -> None:
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


def main() -> None:
    _enable_windows_dpi_awareness()
    mutex = _acquire_single_instance()
    if mutex is None:
        sys.exit(0)

    store = WaitingListStore()
    api = Api(store)
    index_html = _resource_dir() / "index.html"

    window = webview.create_window(
        title=WINDOW_TITLE,
        url=str(index_html),
        js_api=api,
        width=1440,
        height=890,
        min_size=(1100, 680),
        background_color="#000000",
        text_select=True,
    )
    api.attach_window(window)
    webview.start(debug=False, gui="edgechromium")


if __name__ == "__main__":
    main()
