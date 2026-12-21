"""
Data store and day-to-day operations for HomeQueue desktop app.
Supports:
  - Searching, filtering, and updating all 917+ combined applicants
  - 1-click Import of new Wix 'Housing Application Form.csv' exports (auto-deduplicating)
  - 1-click Re-Sync against Pyramid 'OmniPrint.csv' tenant exports (auto-flagging newly housed applicants)
  - Opening scanned paper application PDFs from data/imports/
  - Multi-sheet Master Excel (.xlsx) export
"""

from __future__ import annotations

import csv
import datetime as dt
import json
import os
import shutil
import sys
import threading
import uuid
from pathlib import Path
from typing import Any

from build_master_waiting_list import (
    CSV_FIELDS,
    FOLDER_WL,
    LIVE_FOLDER_NAME,
    IS_LIVE_COPY,
    GENDER_OPTIONS,
    PROPERTIES_PATTERN,
    TENANTS_PATTERN,
    WIX_PATTERN,
    PROPERTY_FIELDS,
    load_pyramid_properties,
    wix_row_to_record,
    calculate_priority_points,
    find_possible_duplicates,
    clean_str,
    determine_status_and_housed_flag,
    export_master_excel,
    find_unlinked_folder_pdfs,
    fmt_iso,
    fmt_uk,
    format_phone_uk,
    load_omniprint_tenants,
    match_applicant_to_tenant,
    names_compatible,
    norm_email,
    norm_name,
    norm_ni,
    norm_tokens,
    norm_phone,
    normalise_bedroom_need,
    normalise_gender,
    parse_any_date,
    read_tenant_export,
    run_reconciliation,
)


def _resolve_app_root() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


APP_ROOT: Path = _resolve_app_root()
DATA_DIR: Path = APP_ROOT / "data"
BACKUP_DIR: Path = APP_ROOT / "backups"
EXPORT_DIR: Path = APP_ROOT / "exports"
WL_CSV: Path = DATA_DIR / "waiting_list.csv"
DUP_CSV: Path = DATA_DIR / "duplicates_log.csv"
PROPERTIES_CSV: Path = DATA_DIR / "properties.csv"
SETTINGS_PATH: Path = DATA_DIR / "settings.json"
SYNC_PATH: Path = DATA_DIR / "sync_status.json"
# Pins live in their own file, not the CSV, so an older copy of the app that is still open
# somewhere (and writes the CSV without these columns) can never wipe them.
PINS_PATH: Path = DATA_DIR / "pins.json"
IMPORTS_DIR: Path = DATA_DIR / "imports"
IMPORT_HISTORY_CSV: Path = DATA_DIR / "import_history.csv"
ARCHIVE_CSV: Path = DATA_DIR / "archive.csv"
CLEANUP_LOG_CSV: Path = DATA_DIR / "cleanup_log.csv"
CLEANUP_LOG_FIELDS = ["Date", "By", "App ID", "Action", "Reason"]
ARCHIVE_EXTRA_FIELDS = ["archived_at", "archived_by"]
RETENTION_YEARS = 6
# Current and former HomeQueue tenants are never removed by the clean-up
TENANT_STATUSES = {
    "Already Housed",
    "Current Tenant - Transfer / Move-On",
    "Former Tenant (Re-Applying)",
}
REPORTS_DIR: Path = EXPORT_DIR / "Import reports"
IMPORT_HISTORY_FIELDS = ["Imported", "By", "Import", "Original file", "Saved as", "Summary", "Report"]
IMPORT_NAMES = {"wix": "Wix applications", "tenants": "Pyramid tenants", "properties": "Pyramid properties"}

STATUS_OPTIONS: list[str] = [
    "Active - Approved on Waiting List",
    "Active - Under Assessment",
    "Shortlisted / Viewing",
    "Offered Accommodation",
    "Already Housed",
    "Current Tenant - Transfer / Move-On",
    "Former Tenant (Re-Applying)",
    "Housed Elsewhere / No Longer Looking",
    "Rejected / Closed",
]

ACTIVE_STATUSES: set[str] = {
    "Active - Approved on Waiting List",
    "Active - Under Assessment",
    "Shortlisted / Viewing",
    "Offered Accommodation",
}

BEDROOM_OPTIONS: list[str] = [
    "Studio / Hostel",
    "1 Bed",
    "2 Bed",
    "3 Bed",
    "4+ Bed",
    "Unspecified",
]

AREA_OPTIONS: list[str] = [
    "North",
    "South",
    "East",
    "West",
    "Central",
    "Any / Other",
]

PRIORITY_BANDS: list[str] = [
    "Band A (Urgent / High Need)",
    "Band B (Significant Need)",
    "Band C (Moderate Need)",
    "Band D (General Register)",
]


SYSTEM_NOTE_PREFIXES: tuple[str, ...] = (
    "Merged into", "Matched to Pyramid", "Historical Combine Sheet record", "Imported from Wix",
    "New Wix submission", "Applicant HQ-WL", "Status changed", "Assigned Property",
    "A note from",
)


def current_user() -> str:
    return os.environ.get("USERNAME") or os.environ.get("USER") or ""


def now_iso() -> str:
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


FIELD_LABELS = {
    "ni_number": "NI number", "present_address": "Address", "preferred_area": "Preferred area",
    "current_tenancy_type": "Tenancy type", "referred_by": "Referred by", "household_details": "Household",
    "household_size": "Household members",
    "homeless_status": "Homeless status", "medical_disability": "Medical / disability",
    "poor_condition_details": "Property condition", "difficulties_description": "Difficulties",
    "council_register": "Council register", "council_name": "Council", "council_ref": "Council ref",
    "wix_id_urls": "ID upload", "wix_benefit_urls": "Benefit upload", "wix_address_urls": "Address upload",
    "wix_extra_urls": "Other uploads",
    "first_name": "First name", "last_name": "Last name", "bedroom_need": "Bedroom need", "priority_points": "Priority points", "priority_band": "Priority band",
    "combine_sheet_decision": "Combine Sheet decision", "referred_to_sea": "Referred to SEA",
    "offer_1": "Offer 1", "offer_2": "Offer 2", "offer_3": "Offer 3", "staff_notes": "General notes",
    "officer_notes": "Calls & follow-ups", "hq_moved_in_date": "Moved-in date", "email": "Email", "phone": "Phone",
    "gender": "Gender", "title": "Title", "postcode": "Postcode",
}


def _is_current_tenancy(t: dict[str, str]) -> bool:
    """Ten Status 0 = current in the Contact Data OmniPrint report; older exports without it use the keys."""
    st = clean_str(t.get("Ten Status"))
    if st != "":
        return st == "0"
    return "X" not in clean_str(t.get("Cont Key")).upper() and clean_str(t.get("Ten Key")).upper() != "EMPTY"


def _current_tenancies(rows: list[dict[str, str]]) -> dict[tuple[str, str], dict[str, str]]:
    """Current tenancies keyed by (Prop Key, Ten Key); joint tenants are combined into one entry."""
    out: dict[tuple[str, str], dict[str, str]] = {}
    for t in rows:
        if not _is_current_tenancy(t):
            continue
        key = (clean_str(t.get("Prop Key")), clean_str(t.get("Ten Key")))
        if not key[0]:
            continue
        name = f"{clean_str(t.get('Forename'))} {clean_str(t.get('Surname'))}".strip()
        if key in out:
            if name and name not in out[key]["tenant"]:
                out[key]["tenant"] += f" & {name}"
            continue
        out[key] = {
            "prop_key": key[0],
            "ten_key": key[1],
            "address": clean_str(t.get("Address Line 1")),
            "tenant": name,
            "moved_in": fmt_uk(t.get("Moved In")),
        }
    return out


def retention_cutoff(today: dt.date | None = None) -> dt.date:
    """Applications last made before this date are older than the retention period."""
    today = today or dt.date.today()
    try:
        return today.replace(year=today.year - RETENTION_YEARS)
    except ValueError:  # 29 February
        return today.replace(year=today.year - RETENTION_YEARS, day=28)


def last_application_date(r: dict[str, str]) -> dt.date | None:
    dates = [d for d in (parse_any_date(r.get("first_applied_date")), parse_any_date(r.get("latest_submission_date"))) if d]
    return max(dates) if dates else None


def is_tenant_record(r: dict[str, str]) -> bool:
    return r.get("status", "") in TENANT_STATUSES or bool(clean_str(r.get("hq_prop_key")))


class WaitingListStore:
    def __init__(self) -> None:
        self._lock = threading.RLock()
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        BACKUP_DIR.mkdir(parents=True, exist_ok=True)
        EXPORT_DIR.mkdir(parents=True, exist_ok=True)
        if not WL_CSV.exists():
            run_reconciliation()
        self._daily_backup_if_needed()
        self._normalise_genders()
        self._tag_staff_notes()

    def _tag_staff_notes(self) -> None:
        """Older hand-added notes had no type: mark them as staff notes so they can be edited/deleted."""
        with self._lock:
            rows = self._read_all_unlocked()
            changed = False
            for r in rows:
                try:
                    log = json.loads(r.get("activity_log") or "[]")
                except Exception:
                    continue
                touched = False
                for e in log:
                    if not e.get("type"):
                        is_note = not str(e.get("note", "")).startswith(SYSTEM_NOTE_PREFIXES)
                        e["type"] = "note" if is_note else "system"
                        if is_note:
                            e["id"] = e.get("id") or uuid.uuid4().hex[:10]
                        touched = True
                if touched:
                    r["activity_log"] = json.dumps(log, ensure_ascii=False)
                    changed = True
            if changed:
                self._write_all_unlocked(rows)

    def _normalise_genders(self) -> None:
        """Tidy gender values (Men/Women -> Male/Female) and fill blanks from the title (Mr/Ms/Mrs)."""
        with self._lock:
            rows = self._read_all_unlocked()
            changed = 0
            for r in rows:
                g = normalise_gender(r.get("gender"), r.get("title"))
                if g != r.get("gender", ""):
                    # Never blank out a value staff typed that we don't recognise
                    if not g and r.get("gender"):
                        continue
                    r["gender"] = g
                    changed += 1
            if changed:
                self._write_all_unlocked(rows)

    def get_settings(self) -> dict[str, Any]:
        defaults = {"theme": "system"}
        if not SETTINGS_PATH.exists():
            return defaults
        try:
            with SETTINGS_PATH.open("r", encoding="utf-8") as f:
                d = json.load(f)
            if isinstance(d, dict):
                defaults.update(d)
        except Exception:
            pass
        return defaults

    def save_settings(self, patch: dict[str, Any]) -> dict[str, Any]:
        with self._lock:
            cur = self.get_settings()
            if isinstance(patch, dict):
                cur.update(patch)
            tmp = SETTINGS_PATH.with_suffix(".json.tmp")
            with tmp.open("w", encoding="utf-8") as f:
                json.dump(cur, f, indent=2)
            os.replace(tmp, SETTINGS_PATH)
            return cur

    def save_text_size(self, user: str, zoom: float) -> dict[str, Any]:
        """Text size is per Windows user; merged here so two people saving at once don't clash."""
        try:
            zoom = float(zoom)
        except (TypeError, ValueError):
            zoom = 1.15
        zoom = min(1.5, max(1.0, zoom))
        with self._lock:
            sizes = dict(self.get_settings().get("text_sizes") or {})
        sizes[user or "default"] = zoom
        return self.save_settings({"text_sizes": sizes})

    # ---------- Last sync tracking ----------
    def get_sync_status(self) -> dict[str, Any]:
        try:
            with SYNC_PATH.open("r", encoding="utf-8") as f:
                d = json.load(f)
            return d if isinstance(d, dict) else {}
        except Exception:
            return {}

    def _record_sync(self, kind: str, source: Path, pattern: str, summary: str,
                     stats: dict[str, Any] | None = None) -> dict[str, str]:
        """
        After an import: keep a dated copy of the file in data/imports, save an Excel import report
        in exports/Import reports, add a line to data/import_history.csv and update the
        "Last updated" panel. Returns the details shown in the import report popup.
        """
        now = dt.datetime.now()
        at = now.strftime("%Y-%m-%d %H:%M:%S")
        stamp = now.strftime("%Y-%m-%d %H%M")  # time included so two imports on one day both keep their file
        base = pattern.replace("*", f" {stamp}").replace("  ", " ")
        IMPORTS_DIR.mkdir(parents=True, exist_ok=True)
        dest = IMPORTS_DIR / base
        try:
            if Path(source).resolve() != dest.resolve():
                shutil.copy2(source, dest)
        except Exception:
            pass
        info = {"source_file": Path(source).name, "saved_as": dest.name, "imported_at": at,
                "imported_by": current_user(), "report_path": ""}
        try:
            info["report_path"] = str(self._save_import_report(kind, info, summary, stats or {}, now))
        except Exception:
            pass
        with self._lock:
            status = self.get_sync_status()
            status[kind] = {"at": at, "file": Path(source).name, "summary": summary}
            tmp = SYNC_PATH.with_suffix(".json.tmp")
            with tmp.open("w", encoding="utf-8") as f:
                json.dump(status, f, indent=2)
            os.replace(tmp, SYNC_PATH)
            try:
                new_file = not IMPORT_HISTORY_CSV.exists()
                with IMPORT_HISTORY_CSV.open("a", encoding="utf-8-sig", newline="") as f:
                    w = csv.DictWriter(f, fieldnames=IMPORT_HISTORY_FIELDS)
                    if new_file:
                        w.writeheader()
                    w.writerow({
                        "Imported": at, "By": info["imported_by"], "Import": IMPORT_NAMES.get(kind, kind),
                        "Original file": info["source_file"], "Saved as": info["saved_as"], "Summary": summary,
                        "Report": Path(info["report_path"]).name if info["report_path"] else "",
                    })
            except Exception:
                pass
        return info

    def get_import_history(self) -> list[dict[str, str]]:
        if not IMPORT_HISTORY_CSV.exists():
            return []
        with IMPORT_HISTORY_CSV.open("r", encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))

    def _save_import_report(self, kind: str, info: dict[str, str], summary: str,
                            st: dict[str, Any], now: dt.datetime) -> Path:
        """Write the import report (what the import changed) to an Excel file."""
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill

        def uk(ts: str) -> str:
            try:
                return dt.datetime.strptime(ts, "%Y-%m-%d %H:%M:%S").strftime("%d/%m/%Y %H:%M")
            except Exception:
                return ts

        prop_cols = [("Prop key", "prop_key"), ("Address", "address"), ("Postcode", "postcode"), ("Scheme", "scheme")]
        if kind == "wix":
            totals = [("New applicants added", st.get("added", 0)), ("Repeat submissions", st.get("updated", 0)),
                      ("Rows in the file", st.get("rows_in_file", 0)), ("Applicants in the app now", st.get("total", 0))]
            sections = [
                ("New applicants", "Added to the waiting list as Active - Under Assessment.", st.get("new", []),
                 [("App ID", "app_id"), ("Name", "name"), ("Submitted", "submitted"), ("Bedroom need", "bedroom_need"),
                  ("Preferred area", "preferred_area"), ("Phone", "phone")]),
                ("Repeat submissions", "Already on the list. Latest submission date updated and blank fields filled in.",
                 st.get("repeats", []),
                 [("App ID", "app_id"), ("Name", "name"), ("Submitted", "submitted"), ("Status", "status"),
                  ("Fields filled in", "filled")]),
            ]
        elif kind == "tenants":
            totals = [("Applicants found as HomeQueue tenants", st.get("newly_matched", 0)),
                      ("Tenants now at a different property", len(st.get("moved", []))),
                      ("New tenancies since last import", len(st.get("new_tenancies", []))),
                      ("Tenancies ended since last import", len(st.get("ended_tenancies", []))),
                      ("Compared with", st.get("compared_with") or "No earlier import"),
                      ("Tenants in the file", st.get("tenants_in_file", 0)), ("Applicants checked", st.get("total", 0))]
            sections = [
                ("Status changed", "Matched to a tenancy in Pyramid; status changed.", st.get("housed", []),
                 [("App ID", "app_id"), ("Name", "name"), ("Old status", "old_status"), ("New status", "new_status"),
                  ("Prop key", "prop_key"), ("Address", "address"), ("Moved in", "moved_in"), ("Matched on", "match")]),
                ("Different property", "Pyramid now shows a different property. Status unchanged.", st.get("moved", []),
                 [("App ID", "app_id"), ("Name", "name"), ("Status", "status"), ("Was", "old_prop"),
                  ("Now", "new_prop"), ("Moved in", "moved_in")]),
                ("New tenancies", "Current tenancies that were not in the previous tenant import.", st.get("new_tenancies", []),
                 [("Prop key", "prop_key"), ("Address", "address"), ("Tenant", "tenant"), ("Moved in", "moved_in"),
                  ("On waiting list", "applicant"), ("App ID", "app_id")]),
                ("Tenancies ended", "Current at the previous tenant import, not current now.", st.get("ended_tenancies", []),
                 [("Prop key", "prop_key"), ("Address", "address"), ("Tenant", "tenant"), ("Moved in", "moved_in"),
                  ("On waiting list", "applicant"), ("App ID", "app_id")]),
            ]
        else:
            totals = [("Void now", st.get("void", 0)), ("Void at last import", st.get("old_void", 0)),
                      ("Newly void", len(st.get("now_void", []))), ("Newly let", len(st.get("now_let", []))),
                      ("Properties in total", st.get("total", 0))]
            sections = [
                ("Newly void", "Let at the last import, empty now.", st.get("now_void", []),
                 prop_cols + [("Previous tenant", "old_tenant")]),
                ("Newly let", "Void at the last import, let now.", st.get("now_let", []), prop_cols + [("Tenant", "tenant")]),
                ("Different tenant", "Let at both imports, to a different tenant.", st.get("new_tenant", []),
                 prop_cols + [("Was", "old_tenant"), ("Now", "tenant")]),
                ("New properties", "", st.get("added", []), prop_cols + [("Status", "status"), ("Tenant", "tenant")]),
                ("No longer in Pyramid", "", st.get("removed", []), prop_cols + [("Was", "status")]),
            ]

        bold = Font(bold=True)
        head_fill = PatternFill("solid", fgColor="DDEBF7")
        wb = Workbook()
        ws = wb.active
        ws.title = "Summary"
        ws.append([f"{IMPORT_NAMES.get(kind, kind)} import report"])
        ws["A1"].font = Font(bold=True, size=14)
        ws.append([])
        for label, val in [("Imported", uk(info["imported_at"])), ("By", info["imported_by"]),
                           ("Original file", info["source_file"]), ("Saved as", f"data\\imports\\{info['saved_as']}"),
                           ("Result", summary)]:
            ws.append([label, val])
            ws.cell(ws.max_row, 1).font = bold
        ws.append([])
        for label, val in totals:
            ws.append([label, val])
        ws.append([])
        for title, _note, rows, _cols in sections:
            ws.append([title, len(rows)])
        ws.column_dimensions["A"].width = 36
        ws.column_dimensions["B"].width = 60

        for title, note, rows, cols in sections:
            sh = wb.create_sheet(title[:31])
            sh.append([title])
            sh["A1"].font = Font(bold=True, size=12)
            sh.append([note] if note else [])
            sh.append([c[0] for c in cols])
            for cell in sh[3]:
                cell.font = bold
                cell.fill = head_fill
            for r in rows:
                sh.append([r.get(k, "") for _, k in cols])
            if not rows:
                sh.append(["None."])
            else:
                sh.auto_filter.ref = f"A3:{sh.cell(3, len(cols)).column_letter}{sh.max_row}"
            sh.freeze_panes = "A4"
            for i, (label, key) in enumerate(cols, start=1):
                longest = max([len(label)] + [len(str(r.get(key, ""))) for r in rows])
                sh.column_dimensions[sh.cell(3, i).column_letter].width = min(max(10, longest + 2), 60)

        REPORTS_DIR.mkdir(parents=True, exist_ok=True)
        path = REPORTS_DIR / f"{now.strftime('%Y-%m-%d %H%M')} {IMPORT_NAMES.get(kind, kind)} import report.xlsx"
        wb.save(path)
        return path

    def open_import_report(self, path: str) -> Path:
        """Only files inside exports/Import reports can be opened this way."""
        p = Path(path).resolve()
        if REPORTS_DIR.resolve() not in p.parents or not p.exists():
            raise ValueError("Report not found.")
        return p

    def get_properties(self) -> list[dict[str, str]]:
        if not PROPERTIES_CSV.exists():
            return []
        out: list[dict[str, str]] = []
        with PROPERTIES_CSV.open("r", encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                pk = clean_str(r.get("Prop Key"))
                addr = clean_str(r.get("Property"))
                pc = clean_str(r.get("Postcode"))
                if pk or addr:
                    out.append({
                        "prop_key": pk,
                        "address": addr,
                        "postcode": pc,
                        "scheme": clean_str(r.get("Scheme")),
                        "housing_group": clean_str(r.get("Housing Group")),
                        "status": clean_str(r.get("Status")),
                        "tenant": clean_str(r.get("Tenant")),
                    })
        # Void properties first
        out.sort(key=lambda p: (p["status"] != "Void", p["prop_key"]))
        return out

    def import_properties(self, xlsx_path: Path) -> dict[str, Any]:
        """Replace data/properties.csv with an OmniLedger/Pyramid property grid export (.xlsx)."""
        props = load_pyramid_properties(xlsx_path)
        if not props:
            raise ValueError("No properties found. Is this the OmniLedger property grid export?")
        old = {p["prop_key"]: p for p in self.get_properties() if p["prop_key"]}
        changes: dict[str, list[dict[str, str]]] = {"now_void": [], "now_let": [], "new_tenant": [], "added": [], "removed": []}
        new_keys = set()
        for p in props:
            k = p["Prop Key"]
            new_keys.add(k)
            item = {"prop_key": k, "address": p["Property"], "postcode": p["Postcode"], "scheme": p["Scheme"],
                    "status": p["Status"], "tenant": p["Tenant"]}
            o = old.get(k)
            if o is None:
                if old:
                    changes["added"].append(item)
            elif o["status"] != "Void" and p["Status"] == "Void":
                changes["now_void"].append({**item, "old_tenant": o["tenant"]})
            elif o["status"] == "Void" and p["Status"] != "Void":
                changes["now_let"].append(item)
            elif p["Status"] != "Void" and o["tenant"] and p["Tenant"] and o["tenant"] != p["Tenant"]:
                changes["new_tenant"].append({**item, "old_tenant": o["tenant"]})
        for k, o in old.items():
            if k not in new_keys:
                changes["removed"].append({"prop_key": k, "address": o["address"], "postcode": o["postcode"],
                                           "scheme": o["scheme"], "status": o["status"], "tenant": o["tenant"]})
        old_void = sum(1 for o in old.values() if o["status"] == "Void")
        with self._lock:
            tmp = PROPERTIES_CSV.with_suffix(".csv.tmp")
            with tmp.open("w", encoding="utf-8-sig", newline="") as f:
                w = csv.DictWriter(f, fieldnames=PROPERTY_FIELDS)
                w.writeheader()
                w.writerows(props)
            os.replace(tmp, PROPERTIES_CSV)
        void = sum(1 for p in props if p["Status"] == "Void")
        result = {"total": len(props), "void": void, "old_total": len(old), "old_void": old_void, **changes}
        result.update(self._record_sync("properties", xlsx_path, PROPERTIES_PATTERN, f"{len(props)} properties, {void} void", result))
        return result

    def _read_all_unlocked(self) -> list[dict[str, str]]:
        if not WL_CSV.exists():
            return []
        with WL_CSV.open("r", encoding="utf-8-sig", newline="") as f:
            rows = [{k: clean_str(r.get(k, "")) for k in CSV_FIELDS} for r in csv.DictReader(f)]
        pins = self._read_pins()
        for r in rows:
            pin = pins.get(r.get("app_id", ""))
            r["pinned_by"] = pin.get("by", "") if pin else ""
            r["pinned_at"] = pin.get("at", "") if pin else ""
        return rows

    def _read_pins(self) -> dict[str, dict[str, str]]:
        try:
            data = json.loads(PINS_PATH.read_text(encoding="utf-8"))
            return data if isinstance(data, dict) else {}
        except (OSError, ValueError):
            return {}

    def _write_pins(self, pins: dict[str, dict[str, str]]) -> None:
        tmp = PINS_PATH.with_suffix(".json.tmp")
        tmp.write_text(json.dumps(pins, indent=1, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, PINS_PATH)

    def _write_all_unlocked(self, rows: list[dict[str, str]]) -> None:
        tmp = WL_CSV.with_suffix(".csv.tmp")
        with tmp.open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
            writer.writeheader()
            for r in rows:
                writer.writerow({k: clean_str(r.get(k, "")) for k in CSV_FIELDS})
        os.replace(tmp, WL_CSV)

    def _daily_backup_if_needed(self) -> None:
        if not WL_CSV.exists() or WL_CSV.stat().st_size == 0:
            return
        stamp = dt.date.today().strftime("%Y-%m-%d")
        dest = BACKUP_DIR / f"waiting_list_{stamp}.csv"
        if not dest.exists():
            shutil.copy2(WL_CSV, dest)
        cutoff = dt.date.today() - dt.timedelta(days=60)
        for p in BACKUP_DIR.glob("waiting_list_*.csv"):
            try:
                d_str = p.stem.replace("waiting_list_", "")
                if dt.datetime.strptime(d_str, "%Y-%m-%d").date() < cutoff:
                    p.unlink()
            except ValueError:
                continue

    def _enrich(self, rows: list[dict[str, str]], dup_map: dict[str, str] | None = None) -> list[dict[str, Any]]:
        if dup_map is None:
            # Single-record callers: check against the whole (already saved) list
            dup_map = find_possible_duplicates(self._read_all_unlocked())
        out: list[dict[str, Any]] = []
        for r in rows:
            item: dict[str, Any] = dict(r)
            item["first_applied_uk"] = fmt_uk(r.get("first_applied_date"))
            item["latest_submission_uk"] = fmt_uk(r.get("latest_submission_date"))
            item["hq_moved_in_uk"] = fmt_uk(r.get("hq_moved_in_date"))
            item["priority_points_int"] = int(r.get("priority_points") or 0)
            item["is_active"] = r.get("status") in ACTIVE_STATUSES
            item["is_housed_hq"] = r.get("status") == "Already Housed"
            item["is_transfer"] = r.get("status") == "Current Tenant - Transfer / Move-On"
            item["possible_duplicate"] = dup_map.get(r.get("app_id", ""), "")
            try:
                item["activity"] = json.loads(r.get("activity_log") or "[]")
            except Exception:
                item["activity"] = []
            note_times = [
                max(e.get("ts", ""), e.get("edited", "") or "")
                for e in item["activity"]
                if isinstance(e, dict) and e.get("type") == "note"
            ]
            item["last_note_ts"] = max(note_times) if note_times else ""
            item["note_count"] = len(note_times)
            item["is_pinned"] = bool(r.get("pinned_at"))
            out.append(item)
        return out

    def list_applicants(self) -> list[dict[str, Any]]:
        with self._lock:
            rows = self._read_all_unlocked()
        return self._enrich(rows, find_possible_duplicates(rows))

    # ------------------------------------------------------------------ clean-up of old applicants
    def _old_applicants_unlocked(self, rows: list[dict[str, str]]) -> dict[str, Any]:
        cutoff = retention_cutoff()
        to_delete: list[dict[str, str]] = []
        to_archive: list[dict[str, str]] = []
        kept_tenants = 0
        for r in rows:
            last = last_application_date(r)
            old = last is None or last < cutoff
            if not old:
                continue
            if is_tenant_record(r):
                kept_tenants += 1
                continue
            item = {
                "app_id": r.get("app_id", ""),
                "name": r.get("full_name") or f"{r.get('first_name', '')} {r.get('last_name', '')}".strip(),
                "status": r.get("status", ""),
                "first_applied": fmt_uk(r.get("first_applied_date")),
                "last_applied": fmt_uk(last) if last else "",
                "source": r.get("source", ""),
            }
            (to_archive if last is None else to_delete).append(item)
        to_delete.sort(key=lambda x: parse_any_date(x["last_applied"]) or dt.date.min)
        return {"cutoff": fmt_uk(cutoff), "years": RETENTION_YEARS, "delete": to_delete,
                "archive": to_archive, "kept_tenants": kept_tenants}

    def find_old_applicants(self) -> dict[str, Any]:
        with self._lock:
            rows = self._read_all_unlocked()
            out = self._old_applicants_unlocked(rows)
        out["archived"] = self.list_archived()
        return out

    def _read_archive_unlocked(self) -> list[dict[str, str]]:
        if not ARCHIVE_CSV.exists():
            return []
        with ARCHIVE_CSV.open("r", encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))

    def _write_archive_unlocked(self, rows: list[dict[str, str]]) -> None:
        fields = CSV_FIELDS + ARCHIVE_EXTRA_FIELDS
        tmp = ARCHIVE_CSV.with_suffix(".csv.tmp")
        with tmp.open("w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=fields)
            w.writeheader()
            for r in rows:
                w.writerow({k: clean_str(r.get(k, "")) for k in fields})
        os.replace(tmp, ARCHIVE_CSV)

    def list_archived(self) -> list[dict[str, str]]:
        with self._lock:
            rows = self._read_archive_unlocked()
        return [{
            "app_id": r.get("app_id", ""),
            "name": r.get("full_name") or f"{r.get('first_name', '')} {r.get('last_name', '')}".strip(),
            "status": r.get("status", ""),
            "source": r.get("source", ""),
            "archived_at": fmt_uk(r.get("archived_at", "")[:10]),
            "archived_by": r.get("archived_by", ""),
        } for r in rows]

    def _log_cleanup(self, entries: list[tuple[str, str, str]]) -> None:
        """Clean-up log: App ID, action and reason only (no names or personal details)."""
        new_file = not CLEANUP_LOG_CSV.exists()
        with CLEANUP_LOG_CSV.open("a", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=CLEANUP_LOG_FIELDS)
            if new_file:
                w.writeheader()
            for app_id, action, reason in entries:
                w.writerow({"Date": now_iso(), "By": current_user(), "App ID": app_id, "Action": action, "Reason": reason})

    def cleanup_old_applicants(self, delete_ids: list[str], archive_ids: list[str]) -> dict[str, Any]:
        """Permanently delete / archive the chosen applicants. Only people who still qualify are touched."""
        with self._lock:
            self._daily_backup_if_needed()
            rows = self._read_all_unlocked()
            found = self._old_applicants_unlocked(rows)
            ok_delete = {x["app_id"] for x in found["delete"]} & set(delete_ids or [])
            ok_archive = {x["app_id"] for x in found["archive"]} & set(archive_ids or [])
            if not ok_delete and not ok_archive:
                raise ValueError("Nobody selected.")
            cutoff = found["cutoff"]
            deleted = [r for r in rows if r.get("app_id") in ok_delete]
            archived = [r for r in rows if r.get("app_id") in ok_archive]
            remaining = [r for r in rows if r.get("app_id") not in ok_delete and r.get("app_id") not in ok_archive]

            if archived:
                arch = self._read_archive_unlocked()
                stamp, who = now_iso(), current_user()
                for r in archived:
                    arch.append({**r, "archived_at": stamp, "archived_by": who})
                self._write_archive_unlocked(arch)
            self._write_all_unlocked(remaining)

            pins = self._read_pins()
            if any(k in pins for k in ok_delete | ok_archive):
                self._write_pins({k: v for k, v in pins.items() if k not in ok_delete and k not in ok_archive})

            # Remove deleted people from the duplicate-merge audit too
            if deleted and DUP_CSV.exists():
                names = {norm_name(r.get("first_name", ""), r.get("last_name", "")) for r in deleted} - {""}
                nis = {norm_ni(r.get("ni_number")) for r in deleted} - {""}
                emails = {norm_email(r.get("email")) for r in deleted} - {""}
                with DUP_CSV.open("r", encoding="utf-8-sig", newline="") as f:
                    rd = csv.DictReader(f)
                    dup_fields = rd.fieldnames or []
                    dup_rows = list(rd)
                keep = []
                for d in dup_rows:
                    nm = " ".join(norm_tokens(d.get("Applicant Name", "")))
                    if nm in names or (norm_ni(d.get("NI Number")) in nis) or (norm_email(d.get("Email")) in emails):
                        continue
                    keep.append(d)
                if len(keep) != len(dup_rows):
                    tmp = DUP_CSV.with_suffix(".csv.tmp")
                    with tmp.open("w", encoding="utf-8-sig", newline="") as f:
                        w = csv.DictWriter(f, fieldnames=dup_fields)
                        w.writeheader()
                        w.writerows(keep)
                    os.replace(tmp, DUP_CSV)

            self._log_cleanup(
                [(r["app_id"], "Deleted", f"Last application before {cutoff}") for r in deleted]
                + [(r["app_id"], "Archived", "No application date") for r in archived]
            )
        master_updated = True
        try:
            self.export_excel()  # so the master workbook no longer lists them
        except Exception:
            master_updated = False
        return {"deleted": len(deleted), "archived": len(archived), "master_updated": master_updated}

    def restore_archived(self, app_ids: list[str]) -> dict[str, Any]:
        with self._lock:
            arch = self._read_archive_unlocked()
            want = set(app_ids or [])
            back = [r for r in arch if r.get("app_id") in want]
            if not back:
                raise ValueError("Nobody selected.")
            rows = self._read_all_unlocked()
            have = {r.get("app_id") for r in rows}
            now = now_iso()
            for r in back:
                rec = {k: r.get(k, "") for k in CSV_FIELDS}
                try:
                    log = json.loads(rec.get("activity_log") or "[]")
                except Exception:
                    log = []
                log.append({"ts": now, "note": "Restored from the archive."})
                rec["activity_log"] = json.dumps(log, ensure_ascii=False)
                rec["updated_at"] = now
                if rec["app_id"] not in have:
                    rows.append(rec)
            self._write_all_unlocked(rows)
            self._write_archive_unlocked([r for r in arch if r.get("app_id") not in want])
            self._log_cleanup([(r["app_id"], "Restored", "Restored from the archive") for r in back])
        return {"restored": len(back)}

    def get_duplicates_log(self) -> list[dict[str, str]]:
        if not DUP_CSV.exists():
            return []
        with DUP_CSV.open("r", encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))

    def get_summary(self) -> dict[str, Any]:
        rows = self.list_applicants()
        dups = self.get_duplicates_log()

        by_status: dict[str, int] = {}
        by_bedroom_active: dict[str, int] = {}
        by_area_active: dict[str, int] = {}
        by_band_active: dict[str, int] = {}
        by_source: dict[str, int] = {}
        by_gender_active: dict[str, int] = {}

        active_count = 0
        housed_hq = 0
        transfer_count = 0
        former_count = 0
        closed_elsewhere = 0

        for r in rows:
            st = r.get("status", "")
            by_status[st] = by_status.get(st, 0) + 1
            src = r.get("source", "Other")
            by_source[src] = by_source.get(src, 0) + 1

            if st in ACTIVE_STATUSES:
                active_count += 1
                bed = r.get("bedroom_need") or "Unspecified"
                by_bedroom_active[bed] = by_bedroom_active.get(bed, 0) + 1
                area = r.get("preferred_area") or "Unspecified"
                by_area_active[area] = by_area_active.get(area, 0) + 1
                band = r.get("priority_band") or "Band D (General Register)"
                by_band_active[band] = by_band_active.get(band, 0) + 1
                gen = r.get("gender") or "Not recorded"
                by_gender_active[gen] = by_gender_active.get(gen, 0) + 1
            elif st == "Already Housed":
                housed_hq += 1
            elif st == "Current Tenant - Transfer / Move-On":
                transfer_count += 1
            elif st == "Former Tenant (Re-Applying)":
                former_count += 1
            else:
                closed_elsewhere += 1

        return {
            "total_unique": len(rows),
            "duplicates_merged": len(dups),
            "active_waiting": active_count,
            "approved_waiting": by_status.get("Active - Approved on Waiting List", 0),
            "under_assessment": by_status.get("Active - Under Assessment", 0),
            "shortlisted_viewing": by_status.get("Shortlisted / Viewing", 0) + by_status.get("Offered Accommodation", 0),
            "housed_hq": housed_hq,
            "transfer_count": transfer_count,
            "former_count": former_count,
            "closed_elsewhere": closed_elsewhere,
            "by_status": by_status,
            "by_bedroom_active": dict(sorted(by_bedroom_active.items(), key=lambda kv: kv[1], reverse=True)),
            "by_area_active": dict(sorted(by_area_active.items(), key=lambda kv: kv[1], reverse=True)),
            "by_band_active": dict(sorted(by_band_active.items())),
            "by_gender_active": dict(sorted(by_gender_active.items(), key=lambda kv: kv[1], reverse=True)),
            "by_source": dict(sorted(by_source.items(), key=lambda kv: kv[1], reverse=True)),
        }

    def create_applicant(self, payload: dict[str, Any]) -> dict[str, Any]:
        with self._lock:
            rows = self._read_all_unlocked()
            max_n = 0
            for r in rows:
                aid = r.get("app_id", "")
                if aid.startswith("HQ-WL-") and aid[6:].isdigit():
                    max_n = max(max_n, int(aid[6:]))
            new_id = f"HQ-WL-{max_n + 1:04d}"
            now = now_iso()
            fn = clean_str(payload.get("first_name"))
            ln = clean_str(payload.get("last_name"))
            today = dt.date.today().strftime("%Y-%m-%d")

            rec: dict[str, str] = {k: "" for k in CSV_FIELDS}
            rec.update({
                "app_id": new_id,
                "status": clean_str(payload.get("status")) or "Active - Under Assessment",
                "source": clean_str(payload.get("source")) or "Manual Staff Entry",
                "submission_count": "1",
                "submission_dates": f"{clean_str(payload.get('first_applied_date')) or today}|Added in app",
                "first_applied_date": clean_str(payload.get("first_applied_date")) or today,
                "latest_submission_date": clean_str(payload.get("first_applied_date")) or today,
                "title": clean_str(payload.get("title")),
                "first_name": fn,
                "last_name": ln,
                "full_name": f"{fn} {ln}".strip(),
                "gender": normalise_gender(payload.get("gender"), payload.get("title")),
                "phone": format_phone_uk(payload.get("phone")),
                "email": clean_str(payload.get("email")),
                "ni_number": clean_str(payload.get("ni_number")).upper(),
                "present_address": clean_str(payload.get("present_address")),
                "postcode": clean_str(payload.get("postcode")).upper(),
                "bedroom_need": normalise_bedroom_need(clean_str(payload.get("bedroom_need"))),
                "preferred_area": clean_str(payload.get("preferred_area")),
                "referred_by": clean_str(payload.get("referred_by")),
                "homeless_status": clean_str(payload.get("homeless_status")),
                "medical_disability": clean_str(payload.get("medical_disability")),
                "household_details": clean_str(payload.get("household_details")),
                "difficulties_description": clean_str(payload.get("difficulties_description")),
                "staff_notes": clean_str(payload.get("staff_notes")),
                "hq_prop_key": clean_str(payload.get("hq_prop_key")).upper(),
                "hq_property_address": clean_str(payload.get("hq_property_address")),
                "hq_moved_in_date": clean_str(payload.get("hq_moved_in_date")),
                "updated_at": now,
            })

            if rec["status"] == "Already Housed":
                rec["housed_flag"] = f"Yes - Housed ({rec['hq_prop_key'] or 'HomeQueue'})"
            elif rec["status"] == "Current Tenant - Transfer / Move-On":
                rec["housed_flag"] = f"Current Tenant ({rec['hq_prop_key'] or 'Transfer'})"
            elif rec["status"] in ACTIVE_STATUSES:
                rec["housed_flag"] = "No - Active on Waiting List"
            else:
                rec["housed_flag"] = f"No - {rec['status']}"

            pts, band = calculate_priority_points(rec)
            rec["priority_points"] = str(pts)
            rec["priority_band"] = band
            rec["activity_log"] = json.dumps([{"ts": now, "type": "system", "by": current_user(),
                                              "note": f"Applicant {new_id} added ({rec['status']})."}], ensure_ascii=False)

            rows.insert(0, rec)
            self._write_all_unlocked(rows)
            self._daily_backup_if_needed()
            return self._enrich([rec])[0]

    def update_applicant(self, app_id: str, patch: dict[str, Any], note: str | None = None) -> dict[str, Any]:
        with self._lock:
            rows = self._read_all_unlocked()
            target = next((r for r in rows if r.get("app_id") == app_id), None)
            if not target:
                raise KeyError(f"Applicant not found: {app_id}")

            old_status = target.get("status", "")
            old_prop = target.get("hq_prop_key", "")
            now = now_iso()

            editable = [
                "status", "title", "first_name", "last_name", "gender", "phone", "email", "ni_number",
                "present_address", "postcode", "bedroom_need", "preferred_area",
                "current_tenancy_type", "referred_by", "household_details", "household_size",
                "homeless_status", "medical_disability", "poor_condition_details",
                "difficulties_description", "council_register", "council_name",
                "council_ref", "priority_points", "priority_band",
                "combine_sheet_decision", "referred_to_sea",
                "offer_1", "offer_2", "offer_3", "staff_notes", "officer_notes",
                "hq_prop_key", "hq_property_address", "hq_moved_in_date",
            ]
            if "household_size" in patch:
                hs = clean_str(patch.get("household_size"))
                if hs and not (hs.isdigit() and 1 <= int(hs) <= 20):
                    raise ValueError("Household members must be a number from 1 to 20")
                patch["household_size"] = str(int(hs)) if hs else ""
            before = {k: clean_str(target.get(k, "")) for k in editable}
            for k in editable:
                if k in patch and patch[k] is not None:
                    target[k] = clean_str(patch[k])
            quiet = {"status", "hq_prop_key", "hq_property_address"}  # logged in their own words below
            edited = [FIELD_LABELS.get(k, k.replace("_", " ").capitalize()) for k in editable
                      if k not in quiet and clean_str(target.get(k, "")) != before[k]]

            target["full_name"] = f"{target.get('first_name', '')} {target.get('last_name', '')}".strip()

            # Sync housed_flag when status or hq_prop_key changes
            new_status = target.get("status", "")
            pk = target.get("hq_prop_key", "")
            if new_status == "Already Housed":
                target["housed_flag"] = f"Yes - Housed ({pk or 'HomeQueue'})"
                if not target.get("hq_moved_in_date"):
                    target["hq_moved_in_date"] = dt.date.today().strftime("%Y-%m-%d")
                if not target.get("tenant_match_type"):
                    target["tenant_match_type"] = "Staff Marked as Housed"
            elif new_status == "Current Tenant - Transfer / Move-On":
                target["housed_flag"] = f"Current Tenant ({pk or 'Transfer'})"
            elif new_status in ACTIVE_STATUSES:
                target["housed_flag"] = "No - Active on Waiting List"
            else:
                target["housed_flag"] = f"No - {new_status}"

            try:
                log = json.loads(target.get("activity_log") or "[]")
            except Exception:
                log = []

            changes = []
            if new_status != old_status:
                changes.append(f"Status changed: {old_status} -> {new_status}")
            if pk != old_prop and pk:
                changes.append(f"Assigned Property: {pk}")
            if edited:
                changes.append("Updated: " + ", ".join(edited))
            if note and note.strip():
                changes.append(note.strip())
            if changes:
                log.append({"ts": now, "note": " | ".join(changes), "type": "system", "by": current_user()})

            target["updated_at"] = now
            target["activity_log"] = json.dumps(log, ensure_ascii=False)
            self._write_all_unlocked(rows)
            return self._enrich([target])[0]

    def _change_log(self, app_id: str, change) -> dict[str, Any]:
        """Load an applicant's history, let `change(log, now)` edit it, then save."""
        with self._lock:
            rows = self._read_all_unlocked()
            target = next((r for r in rows if r.get("app_id") == app_id), None)
            if not target:
                raise KeyError(f"Applicant not found: {app_id}")
            try:
                log = json.loads(target.get("activity_log") or "[]")
            except Exception:
                log = []
            now = now_iso()
            change(log, now)
            target["activity_log"] = json.dumps(log, ensure_ascii=False)
            target["updated_at"] = now
            self._write_all_unlocked(rows)
            return self._enrich([target])[0]

    def log_event(self, app_id: str, text: str) -> dict[str, Any]:
        """Add an automatic (non-editable) entry to an applicant's history."""
        def change(log, now):
            log.append({"ts": now, "type": "system", "note": text, "by": current_user()})

        return self._change_log(app_id, change)

    def set_pinned(self, app_id: str, pinned: bool) -> dict[str, Any]:
        """Pin or unpin an applicant for the whole team (pinned people stay at the top of the list)."""
        with self._lock:
            rows = self._read_all_unlocked()
            target = next((r for r in rows if r.get("app_id") == app_id), None)
            if not target:
                raise KeyError(f"Applicant not found: {app_id}")
            if bool(target.get("pinned_at")) == pinned:
                return self._enrich([target])[0]
            now = now_iso()
            who = current_user()
            pins = self._read_pins()
            if pinned:
                pins[app_id] = {"by": who, "at": now}
            else:
                pins.pop(app_id, None)
            self._write_pins(pins)
            target["pinned_at"] = now if pinned else ""
            target["pinned_by"] = who if pinned else ""
            try:
                log = json.loads(target.get("activity_log") or "[]")
            except Exception:
                log = []
            log.append({"ts": now, "type": "system", "by": who, "note": "Pinned to the top of the list." if pinned else "Unpinned."})
            target["activity_log"] = json.dumps(log, ensure_ascii=False)
            target["updated_at"] = now
            self._write_all_unlocked(rows)
            return self._enrich([target])[0]

    def get_applicant(self, app_id: str) -> dict[str, str] | None:
        with self._lock:
            return next((r for r in self._read_all_unlocked() if r.get("app_id") == app_id), None)

    def add_note(self, app_id: str, note: str) -> dict[str, Any]:
        text = (note or "").strip()
        if not text:
            raise ValueError("Note cannot be empty.")

        def change(log, now):
            log.append({"id": uuid.uuid4().hex[:10], "ts": now, "note": text, "type": "note", "by": current_user()})

        return self._change_log(app_id, change)

    def edit_note(self, app_id: str, note_id: str, note: str) -> dict[str, Any]:
        text = (note or "").strip()
        if not text:
            raise ValueError("Note cannot be empty. Use Delete to remove it.")

        def change(log, now):
            entry = next((e for e in log if e.get("id") == note_id and e.get("type") == "note"), None)
            if not entry:
                raise KeyError("Note not found (only staff notes can be edited).")
            entry["note"] = text
            entry["edited"] = now
            entry["edited_by"] = current_user()

        return self._change_log(app_id, change)

    def delete_note(self, app_id: str, note_id: str) -> dict[str, Any]:
        def change(log, now):
            entry = next((e for e in log if e.get("id") == note_id and e.get("type") == "note"), None)
            if not entry:
                raise KeyError("Note not found (only staff notes can be deleted).")
            log.remove(entry)
            who = current_user()
            log.append({
                "ts": now,
                "type": "system",
                "by": who,
                "note": f"A note from {fmt_uk(entry.get('ts', '')[:10])} was deleted.",
            })

        return self._change_log(app_id, change)

    def import_wix_csv(self, csv_path: Path) -> dict[str, Any]:
        """
        Import a Wix 'Housing Application Form.csv' export (the full history is fine).
        New people are added with every form field; repeat submissions from people already
        on the list update their latest submission date and fill any blank fields.
        Staff edits and statuses are never overwritten.
        """
        with self._lock:
            rows = self._read_all_unlocked()
            with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
                wix_rows = list(csv.DictReader(f))
            if wix_rows and "First name" not in wix_rows[0]:
                raise ValueError("This doesn't look like the Wix Housing Application Form export.")

            added = 0
            updated = 0
            new_list: list[dict[str, str]] = []
            repeat_list: list[dict[str, str]] = []
            now = now_iso()
            max_n = 0
            for r in rows:
                aid = r.get("app_id", "")
                if aid.startswith("HQ-WL-") and aid[6:].isdigit():
                    max_n = max(max_n, int(aid[6:]))

            fill_fields = [
                "title", "gender", "phone", "email", "ni_number", "present_address", "postcode",
                "preferred_area", "current_tenancy_type", "referred_by", "household_details", "household_size",
                "homeless_status", "medical_disability", "poor_condition_details",
                "difficulties_description", "council_register", "council_name", "council_ref",
                "wix_id_urls", "wix_benefit_urls", "wix_address_urls", "wix_extra_urls",
                "ethnicity", "religion", "languages",
            ]

            for wr in wix_rows:
                new_rec = wix_row_to_record(wr)
                if not new_rec:
                    continue
                fn, ln = new_rec["first_name"], new_rec["last_name"]
                ni = norm_ni(new_rec["ni_number"])
                em = norm_email(new_rec["email"])
                ph = norm_phone(new_rec["phone"])
                full = norm_name(fn, ln)
                d_sub = new_rec["first_applied_date"]
                if d_sub and d_sub < retention_cutoff().isoformat():
                    continue  # older than the retention period: would only be deleted again

                match = None
                for existing in rows:
                    e_fn, e_ln = existing.get("first_name", ""), existing.get("last_name", "")
                    if ni and ni == norm_ni(existing.get("ni_number")) and names_compatible(fn, ln, e_fn, e_ln):
                        match = existing
                        break
                    if em and em == norm_email(existing.get("email")) and names_compatible(fn, ln, e_fn, e_ln):
                        match = existing
                        break
                    e_ph = norm_phone(existing.get("phone"))
                    if full and full == norm_name(e_fn, e_ln) and (not ph or not e_ph or ph == e_ph):
                        match = existing
                        break

                if match is not None:
                    if d_sub and d_sub > (match.get("latest_submission_date") or ""):
                        match["latest_submission_date"] = d_sub
                        match["submission_count"] = str(int(match.get("submission_count") or 1) + 1)
                        match["submission_dates"] = "; ".join(filter(None, [match.get("submission_dates", ""), f"{d_sub}|Wix"]))
                        filled = [k for k in fill_fields if not match.get(k) and new_rec.get(k)]
                        for k in filled:
                            match[k] = new_rec[k]
                        if match.get("bedroom_need") in ("", "Unspecified") and new_rec.get("bedroom_need") not in ("", "Unspecified"):
                            match["bedroom_need"] = new_rec["bedroom_need"]
                        try:
                            log = json.loads(match.get("activity_log") or "[]")
                        except Exception:
                            log = []
                        log.append({"ts": now, "note": f"New Wix submission received ({fmt_uk(d_sub)})."})
                        match["activity_log"] = json.dumps(log, ensure_ascii=False)
                        match["updated_at"] = now
                        updated += 1
                        repeat_list.append({
                            "app_id": match.get("app_id", ""),
                            "name": match.get("full_name") or f"{match.get('first_name', '')} {match.get('last_name', '')}".strip(),
                            "submitted": fmt_uk(d_sub),
                            "status": match.get("status", ""),
                            "filled": ", ".join(FIELD_LABELS.get(k, k.replace("_", " ").capitalize()) for k in filled),
                        })
                    continue

                max_n += 1
                rec: dict[str, str] = {k: "" for k in CSV_FIELDS}
                rec.update(new_rec)
                rec.update({
                    "app_id": f"HQ-WL-{max_n:04d}",
                    "status": "Active - Under Assessment",
                    "housed_flag": "No - Active on Waiting List",
                    "submission_count": "1",
                    "submission_dates": f"{d_sub}|Wix",
                    "full_name": f"{fn} {ln}".strip(),
                    "updated_at": now,
                })
                pts, band = calculate_priority_points(rec)
                rec["priority_points"] = str(pts)
                rec["priority_band"] = band
                rec["activity_log"] = json.dumps([{"ts": now, "note": f"Imported from Wix CSV (submitted {fmt_uk(d_sub)})."}], ensure_ascii=False)
                rows.insert(0, rec)
                added += 1
                new_list.append({
                    "app_id": rec["app_id"],
                    "name": rec["full_name"],
                    "submitted": fmt_uk(d_sub),
                    "bedroom_need": rec.get("bedroom_need", ""),
                    "preferred_area": rec.get("preferred_area", ""),
                    "phone": rec.get("phone", ""),
                })

            self._write_all_unlocked(rows)
        result = {"added": added, "updated": updated, "total": len(rows),
                  "rows_in_file": len(wix_rows), "new": new_list, "repeats": repeat_list}
        result.update(self._record_sync("wix", csv_path, WIX_PATTERN, f"{added} new, {updated} repeat submission(s)", result))
        return result

    def resync_omniprint_csv(self, csv_path: Path) -> dict[str, Any]:
        """Re-check all waiting list applicants against a Pyramid OmniPrint tenant export (.csv or .xlsx)."""
        with self._lock:
            rows = self._read_all_unlocked()
            t_idx = load_omniprint_tenants(csv_path)
            newly_matched = 0
            housed_list: list[dict[str, str]] = []
            moved_list: list[dict[str, str]] = []
            now = now_iso()

            for r in rows:
                t_match = match_applicant_to_tenant(r, t_idx)
                name = r.get("full_name") or f"{r.get('first_name', '')} {r.get('last_name', '')}".strip()
                if t_match.get("hq_prop_key") and not r.get("hq_prop_key"):
                    old_status = r.get("status", "")
                    r.update(t_match)
                    st, hf = determine_status_and_housed_flag(r)
                    r["status"] = st
                    r["housed_flag"] = hf
                    r["updated_at"] = now
                    newly_matched += 1
                    where = f"{t_match['hq_prop_key']} {t_match.get('hq_property_address', '')}".strip()
                    try:
                        log = json.loads(r.get("activity_log") or "[]")
                    except Exception:
                        log = []
                    log.append({"ts": now, "note": f"Pyramid sync: found as HomeQueue tenant at {where}. Status {old_status} -> {st}."})
                    r["activity_log"] = json.dumps(log, ensure_ascii=False)
                    housed_list.append({
                        "app_id": r.get("app_id", ""),
                        "name": name,
                        "old_status": old_status,
                        "new_status": st,
                        "prop_key": t_match["hq_prop_key"],
                        "address": t_match.get("hq_property_address", ""),
                        "moved_in": fmt_uk(t_match.get("hq_moved_in_date", "")),
                        "match": t_match.get("tenant_match_type", ""),
                    })
                elif t_match.get("hq_prop_key"):
                    if t_match["hq_prop_key"] != r.get("hq_prop_key"):
                        moved_list.append({
                            "app_id": r.get("app_id", ""),
                            "name": name,
                            "status": r.get("status", ""),
                            "old_prop": f"{r.get('hq_prop_key', '')} {r.get('hq_property_address', '')}".strip(),
                            "new_prop": f"{t_match['hq_prop_key']} {t_match.get('hq_property_address', '')}".strip(),
                            "moved_in": fmt_uk(t_match.get("hq_moved_in_date", "")),
                        })
                    r.update(t_match)

            self._write_all_unlocked(rows)

            # Compare with the previous tenant import: new and ended tenancies (anyone, not just applicants)
            new_tenancies: list[dict[str, str]] = []
            ended_tenancies: list[dict[str, str]] = []
            compared_with = ""
            prev_files = sorted(
                [f for pat in (TENANTS_PATTERN, TENANTS_PATTERN[:-4] + ".xlsx") for f in IMPORTS_DIR.glob(pat)],
                key=lambda f: f.stat().st_mtime,
            )
            prev_files = [f for f in prev_files if f.resolve() != csv_path.resolve()]
            if prev_files:
                try:
                    prev = _current_tenancies(read_tenant_export(prev_files[-1]))
                    cur = _current_tenancies(t_idx["rows"])
                    compared_with = prev_files[-1].name
                    by_tenancy = {
                        (r.get("hq_prop_key", ""), r.get("hq_ten_key", "")): r
                        for r in rows if r.get("hq_prop_key")
                    }

                    def with_applicant(t: dict[str, str]) -> dict[str, str]:
                        a = by_tenancy.get((t["prop_key"], t["ten_key"]))
                        return {**t, "app_id": a.get("app_id", "") if a else "",
                                "applicant": "Yes" if a else "Not on waiting list"}

                    new_tenancies = [with_applicant(t) for k, t in cur.items() if k not in prev]
                    ended_tenancies = [with_applicant(t) for k, t in prev.items() if k not in cur]
                    new_tenancies.sort(key=lambda t: parse_any_date(t["moved_in"]) or dt.date.min, reverse=True)
                except Exception:
                    compared_with = ""
        pattern = TENANTS_PATTERN if csv_path.suffix.lower() == ".csv" else TENANTS_PATTERN[:-4] + ".xlsx"
        result = {"newly_matched": newly_matched, "total": len(rows), "tenants_in_file": len(t_idx["rows"]),
                  "housed": housed_list, "moved": moved_list, "compared_with": compared_with,
                  "new_tenancies": new_tenancies, "ended_tenancies": ended_tenancies}
        result.update(self._record_sync("tenants", csv_path, pattern, f"{len(t_idx['rows'])} tenants checked, {newly_matched} newly housed", result))
        return result

    def resolve_scanned_pdf_path(self, filename: str) -> Path | None:
        clean = (filename or "").strip()
        if not clean:
            return None
        for sub in ["App Form", "Internal Transfer", "Hostel Applicants", "Referrals", "Archive"]:
            cand = FOLDER_WL / sub / clean
            if cand.exists():
                return cand
            if not clean.lower().endswith(".pdf"):
                cand_pdf = FOLDER_WL / sub / (clean + ".pdf")
                if cand_pdf.exists():
                    return cand_pdf
        # Fallback: the form may have been moved into a subfolder (e.g. App Form\Archive).
        # Listing folder names doesn't download OneDrive online-only files.
        wanted = {clean.lower()} | ({clean.lower() + ".pdf"} if not clean.lower().endswith(".pdf") else set())
        try:
            for dirpath, dirnames, filenames in os.walk(FOLDER_WL):
                dirnames[:] = [d for d in dirnames if d != LIVE_FOLDER_NAME]
                for fn in filenames:
                    if fn.lower() in wanted:
                        return Path(dirpath) / fn
        except OSError:
            pass
        return None

    def export_excel(self, dest_path: Path | None = None) -> Path:
        with self._lock:
            rows = self._read_all_unlocked()
        dups = self.get_duplicates_log()
        unlinked = find_unlinked_folder_pdfs(rows)
        if dest_path is None:
            dest_path = APP_ROOT / "HomeQueue_Master_Waiting_List_Combined.xlsx"
        return export_master_excel(rows, dups, unlinked, dest_path)
