"""
Master Waiting List Reconciliation & Merger for Oakridge Housing.
Combines:
  1. data/imports/Combine Sheet.xlsx
     (Master + Internal Transfer + Sheet1)
  2. data/imports/Supported Exempt Accommodation/Database.xlsx
  3. data/imports/Housing Application Form.csv (Wix)
Cross-checks against:
  4. data/imports/housing_system_export.csv
Outputs:
  - data/waiting_list.csv
  - data/duplicates_log.csv
  - exports/HomeQueue_Master_Waiting_List_Combined.xlsx
"""

from __future__ import annotations

import csv
import datetime as dt
import json
import os
import re
import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

LIVE_FOLDER_NAME = "Waiting List"


def _app_root() -> Path:
    """Folder holding the exe (or the folder above source/ when run from code)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


APPS_WL = _app_root()
DATA_DIR = APPS_WL / "data"
BACKUP_DIR = APPS_WL / "backups"
EXPORT_DIR = APPS_WL / "exports"

IMPORTS_DIR = DATA_DIR / "imports"
# Scanned forms, Combine Sheet and SEA database live under data/imports
FOLDER_WL = IMPORTS_DIR
IS_LIVE_COPY = os.environ.get("HOMEQUEUE_TEST_COPY", "").lower() not in ("1", "true", "yes")
WIX_PATTERN = "Wix Housing Applications*.csv"
TENANTS_PATTERN = "Pyramid Tenants*.csv"
TENANTS_XLSX_PATTERN = "Pyramid Tenants*.xlsx"
PROPERTIES_PATTERN = "Pyramid Properties*.xlsx"


def latest_import(pattern: str) -> Path | None:
    """Newest file in data/imports matching the pattern (names carry the export date)."""
    files = sorted(IMPORTS_DIR.glob(pattern), key=lambda p: (p.stat().st_mtime, p.name))
    return files[-1] if files else None


SUBMISSION_SOURCE_LABELS = {"Paper": "Combine Sheet", "Wix": "Wix online form", "Transfer": "Internal transfer list",
                            "SEA": "SEA database"}

CSV_FIELDS = [
    "app_id",
    "status",
    "housed_flag",
    "source",
    "submission_count",
    "submission_dates",
    "first_applied_date",
    "latest_submission_date",
    "date_processed",
    "title",
    "first_name",
    "last_name",
    "full_name",
    "gender",
    "phone",
    "email",
    "ni_number",
    "present_address",
    "postcode",
    "bedroom_need",
    "preferred_area",
    "current_tenancy_type",
    "referred_by",
    "household_details",
    "household_size",
    "homeless_status",
    "medical_disability",
    "poor_condition_details",
    "difficulties_description",
    "council_register",
    "council_name",
    "council_ref",
    "priority_points",
    "priority_band",
    "combine_sheet_decision",
    "referred_to_sea",
    "offer_1",
    "offer_2",
    "offer_3",
    "staff_notes",
    "officer_notes",
    "scanned_pdf_file",
    "wix_id_urls",
    "wix_benefit_urls",
    "wix_address_urls",
    "wix_extra_urls",
    "ethnicity",
    "religion",
    "languages",
    "hq_prop_key",
    "hq_property_address",
    "hq_moved_in_date",
    "hq_ten_key",
    "hq_cont_key",
    "tenant_match_type",
    "shared_contact_warning",
    "previous_app_id",
    "updated_at",
    "activity_log",
]


def clean_str(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).replace("\r\n", "\n").replace("\r", "\n").strip()
    s = re.sub(r"[\u2060\ufeff\ufffd]+", "", s)
    return s


def norm_tokens(text: str) -> list[str]:
    return [t for t in re.split(r"[^a-z0-9]+", (text or "").lower()) if t]


def norm_name(first: str, last: str) -> str:
    return " ".join(norm_tokens(f"{first} {last}"))


def names_compatible(f1: str, l1: str, f2: str, l2: str) -> bool:
    t1 = set(norm_tokens(f"{f1} {l1}"))
    t2 = set(norm_tokens(f"{f2} {l2}"))
    if not t1 or not t2:
        return False
    if t1 & t2:
        return True
    # Check 4-char prefix match for spelling variations (e.g. Mohamamed vs Mohammed, Sara vs Sarah)
    for a in t1:
        for b in t2:
            if len(a) >= 4 and len(b) >= 4 and (a[:4] == b[:4] or a[-4:] == b[-4:]):
                return True
    return False


def norm_ni(ni: Any) -> str:
    s = re.sub(r"[^A-Z0-9]", "", clean_str(ni).upper())
    if len(s) in (8, 9) and s[:2].isalpha() and any(c.isdigit() for c in s[2:8]):
        return s
    return ""


def norm_phone(p: Any) -> str:
    digits = re.sub(r"\D", "", clean_str(p))
    if digits.startswith("44") and len(digits) >= 11:
        digits = "0" + digits[2:]
    elif len(digits) == 10 and digits.startswith("7"):
        digits = "0" + digits
    return digits[-10:] if len(digits) >= 10 else ""


def format_phone_uk(p: Any) -> str:
    raw = clean_str(p)
    d = norm_phone(raw)
    if len(d) == 10 and d.startswith("7"):
        return "0" + d
    return raw


def norm_email(e: Any) -> str:
    s = clean_str(e).lower()
    return s if "@" in s and "." in s.split("@")[-1] else ""


def parse_any_date(val: Any) -> dt.date | None:
    if not val:
        return None
    if isinstance(val, dt.datetime):
        return val.date()
    if isinstance(val, dt.date):
        return val
    s = clean_str(val)
    m_iso = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m_iso:
        try:
            return dt.date(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))
        except ValueError:
            pass
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y"):
        try:
            return dt.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def fmt_iso(d: dt.date | None) -> str:
    return d.strftime("%Y-%m-%d") if d else ""


def fmt_uk(d: dt.date | str | None) -> str:
    if isinstance(d, dt.date):
        return d.strftime("%d/%m/%Y")
    parsed = parse_any_date(d)
    return parsed.strftime("%d/%m/%Y") if parsed else clean_str(d)


def normalise_bedroom_need(raw: str) -> str:
    s = clean_str(raw).lower()
    if not s:
        return "Unspecified"
    parts = []
    if "hostel" in s or "studio" in s or "room" in s or "bedsit" in s:
        parts.append("Studio / Hostel")
    if "1" in s or "one" in s:
        parts.append("1 Bed")
    if "2" in s or "two" in s:
        parts.append("2 Bed")
    if "3" in s or "three" in s:
        parts.append("3 Bed")
    if "4" in s or "four" in s or "5" in s:
        parts.append("4+ Bed")
    if parts:
        return "; ".join(dict.fromkeys(parts))
    return clean_str(raw)


GENDER_OPTIONS = ["Male", "Female"]


def normalise_gender(raw: Any, title: Any = "") -> str:
    """Return 'Male', 'Female' or '' from a recorded gender value, falling back to the title."""
    s = clean_str(raw).lower()
    if s in ("male", "m", "man", "men"):
        return "Male"
    if s in ("female", "f", "woman", "women"):
        return "Female"
    t = clean_str(title).lower().rstrip(".")
    if t == "mr":
        return "Male"
    if t in ("ms", "mrs", "miss"):
        return "Female"
    return ""


def homeless_summary(raw: Any) -> str:
    """Shorten the ticked Wix homelessness questions into a readable label."""
    s = clean_str(raw).lower()
    if not s or s in ("no", "none", "n/a"):
        return ""
    parts = []
    if "currently homeless" in s:
        parts.append("Homeless now")
    if "28 days" in s:
        parts.append("Homeless within 28 days")
    if "letter from your landlord" in s:
        parts.append("Notice from landlord")
    if "court order" in s:
        parts.append("Court order")
    if "squatting" in s:
        parts.append("Squatting")
    return "; ".join(parts) or clean_str(raw)


def has_medical_need(raw: Any) -> bool:
    s = clean_str(raw).lower()
    return bool(s) and s not in ("no", "none", "n/a", "prefer not to say")


def calculate_priority_points(rec: dict[str, str]) -> tuple[int, str]:
    """
    Calculate indicative priority points based on HomeQueue's Tenant Allocation Policy factors:
    - Homelessness / Threatened within 28 days / Section 21 notice: +40 pts
    - Medical / Disability impact from current housing: +25 pts
    - Poor property condition / disrepair / overcrowding / shared facilities with children: +15 pts
    - Council Housing Register active reference: +10 pts
    - Waiting time: +2 pts per year on waiting list (capped at +20 pts)
    """
    pts = 0
    hl = (rec.get("homeless_status") or "").lower()
    diff = (rec.get("difficulties_description") or "").lower()
    if "currently homeless" in hl or "homeless" in hl or "28 days" in hl or "letter from your landlord" in hl or "section 21" in diff or "evict" in diff or "rough sleeping" in diff:
        pts += 40
    med = (rec.get("medical_disability") or "").lower()
    if med and med not in ("no", "none", "n/a", "prefer not to say"):
        pts += 25
    cond = (rec.get("poor_condition_details") or "").lower()
    if cond and len(cond) > 10:
        pts += 15
    if (rec.get("council_register") or "").lower().startswith("yes") or rec.get("council_ref"):
        pts += 10
    if rec.get("source", "").find("Internal Transfer") > -1:
        pts += 15

    d_first = parse_any_date(rec.get("first_applied_date"))
    if d_first:
        years = max(0, (dt.date.today() - d_first).days // 365)
        pts += min(20, years * 2)

    if pts >= 65:
        band = "Band A (Urgent / High Need)"
    elif pts >= 40:
        band = "Band B (Significant Need)"
    elif pts >= 20:
        band = "Band C (Moderate Need)"
    else:
        band = "Band D (General Register)"
    return pts, band


SCHEME_ADDRESS_KEYWORDS = [
    "oak road", "12 oak road", "maple court", "cedar walk",
    "birch close", "elm terrace", "willow lodge", "pine avenue",
    "ash grove", "rowan place", "hazel street", "alder lane",
]


def address_looks_like_scheme(addr: str) -> bool:
    low = (addr or "").lower()
    return any(k in low for k in SCHEME_ADDRESS_KEYWORDS)


def _tenant_cell(val: Any) -> str:
    """Excel cells to the same text the OmniPrint CSV would hold (dates dd/mm/yyyy, no '.0' on numbers)."""
    if isinstance(val, dt.datetime):
        return val.strftime("%d/%m/%Y")
    if isinstance(val, dt.date):
        return val.strftime("%d/%m/%Y")
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return clean_str(val)


def read_tenant_export(path: Path) -> list[dict[str, str]]:
    """Read a Pyramid OmniPrint tenant export saved as .csv or .xlsx (headers in the first row with Forename/Surname)."""
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        # Not read_only: Pyramid exports can have a bad dimension tag that hides rows in read-only mode
        wb = openpyxl.load_workbook(path, data_only=True)
        try:
            ws = wb.worksheets[0]
            all_rows = list(ws.iter_rows(values_only=True))
        finally:
            wb.close()
        # Allow for a title row or two above the column headers
        h_idx = next((i for i, r in enumerate(all_rows[:15])
                      if {"Forename", "Surname"} <= {clean_str(c) for c in r}), None)
        if h_idx is None:
            raise ValueError("This isn't the Contact Data OmniPrint report (no Forename/Surname columns). The Rent Ledger tenant list won't work.")
        headers = [clean_str(h) for h in all_rows[h_idx]]
        out = []
        for r in all_rows[h_idx + 1:]:
            if not any(c not in (None, "") for c in r):
                continue
            rec = {h: _tenant_cell(v) for h, v in zip(headers, r) if h}
            for h, v in zip(headers, r):
                # Phone numbers saved as Excel numbers lose their leading 0
                if h in ("Mobile", "Phone No.", "Work Phone") and isinstance(v, (int, float)) and rec[h]:
                    rec[h] = "0" + rec[h]
            out.append(rec)
        return out
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if not {"Forename", "Surname"} <= {clean_str(h) for h in (reader.fieldnames or [])}:
            raise ValueError("This isn't the Contact Data OmniPrint report (no Forename/Surname columns). The Rent Ledger tenant list won't work.")
        return list(reader)


def load_omniprint_tenants(csv_path: Path | list[Path]) -> dict[str, Any]:
    """Index one or more Pyramid OmniPrint tenant exports by NI, email, phone and name."""
    paths = csv_path if isinstance(csv_path, (list, tuple)) else [csv_path]
    rows: list[dict[str, str]] = []
    for path in paths:
        rows.extend(read_tenant_export(Path(path)))

    by_ni: dict[str, list[dict[str, str]]] = {}
    by_email: dict[str, list[dict[str, str]]] = {}
    by_phone: dict[str, list[dict[str, str]]] = {}
    by_name: dict[str, list[dict[str, str]]] = {}

    # Sort rows so active tenancies (Cont Key not ending in X, Ten Key != EMPTY) and latest Moved In come first
    def tenant_sort_key(t: dict[str, str]):
        ck = clean_str(t.get("Cont Key"))
        tk = clean_str(t.get("Ten Key"))
        is_active = 0 if ("X" in ck or tk == "EMPTY") else 1
        d = parse_any_date(t.get("Moved In")) or dt.date(1990, 1, 1)
        return (is_active, d)

    rows.sort(key=tenant_sort_key, reverse=True)

    for t in rows:
        fn = clean_str(t.get("Forename"))
        sn = clean_str(t.get("Surname"))
        full = norm_name(fn, sn)
        first_tok = fn.split()[0] if fn.split() else ""
        short = norm_name(first_tok, sn)
        ni = norm_ni(t.get("NINO"))
        em = norm_email(t.get("Email"))
        mob = norm_phone(t.get("Mobile"))
        ph = norm_phone(t.get("Phone No."))

        if ni:
            by_ni.setdefault(ni, []).append(t)
        if em:
            by_email.setdefault(em, []).append(t)
        if mob:
            by_phone.setdefault(mob, []).append(t)
        if ph:
            by_phone.setdefault(ph, []).append(t)
        if full and len(full) > 4:
            by_name.setdefault(full, []).append(t)
        if short and len(short) > 4 and short != full:
            by_name.setdefault(short, []).append(t)

    return {
        "rows": rows,
        "by_ni": by_ni,
        "by_email": by_email,
        "by_phone": by_phone,
        "by_name": by_name,
    }


NON_DWELLING_KEYS = {"!!!!", "ALLSTOCK", "SUSPENSE", "BCC001"}


def load_pyramid_properties(xlsx_path: Path) -> list[dict[str, str]]:
    """
    Read the OmniLedger/Pyramid property grid (Property Key, Address, Postcode, Tenant Key,
    Tenant Name, ..., Housing Group, Cost Centre Description). Communal areas and system rows
    (no tenant key) are skipped. Tenant Key 'EMPTY' means the property is void.
    """
    # Not read_only: OmniLedger exports have a bad dimension tag that hides rows in read-only mode
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    headers = [clean_str(h) for h in next(it)]
    if not {"Property Key", "Tenant Key"} <= set(headers) or not {"Housing Group", "Cost Centre", "Cost Centre Description"} & set(headers):
        wb.close()
        raise ValueError(
            "This isn't the OmniLedger property grid. It needs Property Key, Address, Postcode, "
            "Tenant Key, Housing Group and Cost Centre columns (a tenancy list won't work)."
        )
    out: list[dict[str, str]] = []
    for row in it:
        d = {h: clean_str(v) for h, v in zip(headers, row)}
        key = d.get("Property Key", "")
        tenant_key = d.get("Tenant Key", "")
        if not key or not tenant_key or key in NON_DWELLING_KEYS:
            continue
        void = tenant_key.upper() == "EMPTY"
        out.append({
            "Prop Key": key,
            "Property": d.get("Address", ""),
            "Postcode": d.get("Postcode", ""),
            "Scheme": d.get("Cost Centre Description", ""),
            "Housing Group": d.get("Housing Group", ""),
            "Status": "Void" if void else "Let",
            "Tenant": "" if void else d.get("Tenant Name", ""),
        })
    wb.close()
    return out


PROPERTY_FIELDS = ["Prop Key", "Property", "Postcode", "Scheme", "Housing Group", "Status", "Tenant"]


def match_applicant_to_tenant(rec: dict[str, str], idx: dict[str, Any]) -> dict[str, str]:
    fn = rec.get("first_name", "")
    ln = rec.get("last_name", "")
    ni = norm_ni(rec.get("ni_number"))
    em = norm_email(rec.get("email"))
    ph = norm_phone(rec.get("phone"))
    full = norm_name(fn, ln)
    first_tok = fn.split()[0] if fn.split() else ""
    short = norm_name(first_tok, ln)

    matched_t = None
    match_method = ""
    shared_warning = ""

    # 1. NI Number match (highest confidence)
    if ni and ni in idx["by_ni"]:
        matched_t = idx["by_ni"][ni][0]
        match_method = "NI Number Match"

    # 2. Exact Full Name or First+Surname match
    if not matched_t and full in idx["by_name"]:
        matched_t = idx["by_name"][full][0]
        match_method = "Full Name Match"
    if not matched_t and short in idx["by_name"]:
        matched_t = idx["by_name"][short][0]
        match_method = "First + Surname Match"

    # 3. Email match (verify name compatibility; otherwise record as shared contact warning)
    if not matched_t and em and em in idx["by_email"]:
        cand = idx["by_email"][em][0]
        if names_compatible(fn, ln, cand.get("Forename", ""), cand.get("Surname", "")):
            matched_t = cand
            match_method = "Email + Name Match"
        else:
            shared_warning = f"Email matches HomeQueue tenant {cand.get('Forename','')} {cand.get('Surname','')} ({cand.get('Prop Key','')})"

    # 4. Phone match (verify name compatibility; otherwise record as shared contact warning)
    if not matched_t and ph and ph in idx["by_phone"]:
        cand = idx["by_phone"][ph][0]
        if names_compatible(fn, ln, cand.get("Forename", ""), cand.get("Surname", "")):
            matched_t = cand
            match_method = "Phone + Name Match"
        elif not shared_warning:
            shared_warning = f"Phone matches HomeQueue tenant {cand.get('Forename','')} {cand.get('Surname','')} ({cand.get('Prop Key','')})"

    if not matched_t:
        return {
            "hq_prop_key": "",
            "hq_property_address": "",
            "hq_moved_in_date": "",
            "hq_ten_key": "",
            "hq_cont_key": "",
            "tenant_match_type": "",
            "shared_contact_warning": shared_warning,
        }

    return {
        "hq_prop_key": clean_str(matched_t.get("Prop Key")),
        "hq_property_address": clean_str(matched_t.get("Address Line 1")),
        "hq_moved_in_date": fmt_iso(parse_any_date(matched_t.get("Moved In"))) or clean_str(matched_t.get("Moved In")),
        "hq_ten_key": clean_str(matched_t.get("Ten Key")),
        "hq_cont_key": clean_str(matched_t.get("Cont Key")),
        "tenant_match_type": match_method,
        "shared_contact_warning": shared_warning,
    }


def determine_status_and_housed_flag(rec: dict[str, str]) -> tuple[str, str]:
    """
    Determine (status, housed_flag) using:
    1) OmniPrint Pyramid match + Moved In date vs Application date + Cont Key ('X' = former)
    2) Combine Sheet general notes / calls & follow-ups / Offer 1-3 / Approved-Rejected
    3) Internal Transfer source or current address at an HomeQueue scheme
    """
    notes_all = " | ".join([
        rec.get("combine_sheet_decision", ""),
        rec.get("offer_1", ""),
        rec.get("offer_2", ""),
        rec.get("offer_3", ""),
        rec.get("staff_notes", ""),
        rec.get("officer_notes", ""),
    ]).lower()

    prop_key = rec.get("hq_prop_key", "")
    cont_key = rec.get("hq_cont_key", "")
    ten_key = rec.get("hq_ten_key", "")
    moved_in = parse_any_date(rec.get("hq_moved_in_date"))
    first_app = parse_any_date(rec.get("first_applied_date"))
    latest_app = parse_any_date(rec.get("latest_submission_date")) or first_app
    is_internal_src = "Internal Transfer" in rec.get("source", "")

    # Check if staff notes in Combine Sheet explicitly state HomeQueue move-in
    note_housed_hq = any(p in notes_all for p in [
        "accepted", "moved into", "moved to oak road", "(moved)",
        "12 oak road", "maple court",
    ])

    if prop_key:
        is_former = ("X" in cont_key.upper()) or (ten_key.upper() == "EMPTY")
        if is_internal_src:
            return ("Current Tenant - Transfer / Move-On", f"Current Tenant ({prop_key})")
        if moved_in and first_app:
            # If they moved in on/after applying (or within 45 days before paperwork date), they were housed from this application!
            if moved_in >= (first_app - dt.timedelta(days=45)):
                return ("Already Housed", f"Yes - Housed ({prop_key})")
            # If their latest submission is after they moved in, they are an existing/former tenant applying to move/transfer
            if is_former:
                return ("Former Tenant (Re-Applying)", f"Former Tenant ({prop_key})")
            return ("Current Tenant - Transfer / Move-On", f"Current Tenant ({prop_key})")
        else:
            if is_former and not note_housed_hq:
                return ("Former Tenant (Re-Applying)", f"Former Tenant ({prop_key})")
            return ("Already Housed", f"Yes - Housed ({prop_key})")

    # Even if not in OmniPrint by exact key, check if Combine Sheet staff notes confirm HomeQueue move-in
    if note_housed_hq:
        inferred_scheme = "12 Oak Road" if "oak road" in notes_all else ("Maple Court" if "maple court" in notes_all else ("Willow Lodge" if "willow lodge" in notes_all else ("Cedar Walk" if "cedar walk" in notes_all else "HomeQueue Property")))
        if not rec.get("hq_property_address"):
            rec["hq_property_address"] = f"Staff Note: {inferred_scheme}"
        if not rec.get("tenant_match_type"):
            rec["tenant_match_type"] = "Combine Sheet Staff Note Confirmed"
        return ("Already Housed", f"Yes - Housed ({inferred_scheme})")

    # Check if Internal Transfer tab or currently living at an HomeQueue address
    if is_internal_src or address_looks_like_scheme(rec.get("present_address", "")):
        return ("Current Tenant - Transfer / Move-On", "Current Tenant (Transfer / Move-On)")

    # Check if staff notes say already housed elsewhere / not looking
    if any(p in notes_all for p in [
        "already got housing", "already has a property", "already moved somewhere",
        "applicant found accomodation", "applicant found accommodation",
        "not looking for accommodation", "does not need housing", "moved out of area",
    ]):
        return ("Housed Elsewhere / No Longer Looking", "No - Housed Elsewhere / Closed")

    # Check if rejected or cancelled
    dec_low = rec.get("combine_sheet_decision", "").strip().lower()
    if dec_low in ("rejected", "canceled", "cancelled") or "canceled" in notes_all:
        return ("Rejected / Closed", "No - Rejected / Closed")

    # Check if viewing or offer in progress
    if any(p in notes_all for p in ["confirmed for a viewing", "viewing scheduled", "will view the"]):
        return ("Shortlisted / Viewing", "No - Active (Viewing / Offer)")

    if dec_low in ("approved", "aproved", "appoved"):
        return ("Active - Approved on Waiting List", "No - Active on Waiting List")

    return ("Active - Under Assessment", "No - Active on Waiting List")


def build_raw_records() -> list[dict[str, str]]:
    raw_list: list[dict[str, str]] = []

    # 1. Read Combine Sheet.xlsx (Master, Internal Transfer, Sheet1)
    cs_path = FOLDER_WL / "Combine Sheet.xlsx"
    wb = openpyxl.load_workbook(cs_path, read_only=True, data_only=True)

    if "Master" in wb.sheetnames:
        ws = wb["Master"]
        rows = [r for r in ws.iter_rows(values_only=True) if any(c is not None and str(c).strip() != "" for c in r)]
        for r in rows[1:]:
            r_pad = list(r) + [None] * 20
            fn = clean_str(r_pad[0])
            ln = clean_str(r_pad[1])
            if not fn and not ln:
                continue
            d_rec = parse_any_date(r_pad[7])
            d_proc = parse_any_date(r_pad[8])
            raw_list.append({
                "source": "Combine Sheet (Master)",
                "first_applied_date": fmt_iso(d_rec) or clean_str(r_pad[7]),
                "latest_submission_date": fmt_iso(d_rec) or clean_str(r_pad[7]),
                "date_processed": fmt_iso(d_proc) or clean_str(r_pad[8]),
                "title": "",
                "first_name": fn,
                "last_name": ln,
                "gender": normalise_gender(r_pad[2]),
                "phone": format_phone_uk(r_pad[3]),
                "email": clean_str(r_pad[4]),
                "ni_number": clean_str(r_pad[5]),
                "present_address": "",
                "postcode": "",
                "bedroom_need": normalise_bedroom_need(clean_str(r_pad[6])),
                "preferred_area": "",
                "current_tenancy_type": "",
                "referred_by": clean_str(r_pad[9]),
                "household_details": "",
                "homeless_status": "",
                "medical_disability": "",
                "poor_condition_details": "",
                "difficulties_description": "",
                "council_register": "",
                "council_name": "",
                "council_ref": "",
                "combine_sheet_decision": clean_str(r_pad[10]),
                "offer_1": clean_str(r_pad[11]),
                "offer_2": clean_str(r_pad[12]),
                "offer_3": clean_str(r_pad[13]),
                "scanned_pdf_file": clean_str(r_pad[14]),
                "referred_to_sea": clean_str(r_pad[15]),
                "staff_notes": clean_str(r_pad[16]),
                "officer_notes": " | ".join(filter(None, [clean_str(r_pad[17]), clean_str(r_pad[18])])),
                "wix_id_urls": "",
                "wix_benefit_urls": "",
                "wix_address_urls": "",
                "wix_extra_urls": "",
                "ethnicity": "",
                "religion": "",
                "languages": "",
            })

    for transfer_tab in ("Internal Transfer", "Sheet1"):
        if transfer_tab in wb.sheetnames:
            ws = wb[transfer_tab]
            rows = [r for r in ws.iter_rows(values_only=True) if any(c is not None and str(c).strip() != "" for c in r)]
            for r in rows[1:]:
                r_pad = list(r) + [None] * 12
                fn = clean_str(r_pad[0])
                ln = clean_str(r_pad[1])
                if not fn and not ln:
                    continue
                d_rec = parse_any_date(r_pad[7])
                cur_size = clean_str(r_pad[4])
                target_size = clean_str(r_pad[5])
                raw_list.append({
                    "source": "Combine Sheet (Internal Transfer)",
                    "first_applied_date": fmt_iso(d_rec) or clean_str(r_pad[7]),
                    "latest_submission_date": fmt_iso(d_rec) or clean_str(r_pad[7]),
                    "date_processed": "",
                    "title": "",
                    "first_name": fn,
                    "last_name": ln,
                    "gender": "",
                    "phone": format_phone_uk(r_pad[3]),
                    "email": clean_str(r_pad[6]),
                    "ni_number": "",
                    "present_address": clean_str(r_pad[2]),
                    "postcode": "",
                    "bedroom_need": normalise_bedroom_need(target_size or cur_size),
                    "preferred_area": "",
                    "current_tenancy_type": f"HomeQueue Internal Transfer (Current: {cur_size})" if cur_size else "HomeQueue Internal Transfer",
                    "referred_by": "Internal Transfer",
                    "household_details": "",
                    "homeless_status": "",
                    "medical_disability": "",
                    "poor_condition_details": "",
                    "difficulties_description": f"Transfer request: {target_size}" if target_size else "",
                    "council_register": "",
                    "council_name": "",
                    "council_ref": "",
                    "combine_sheet_decision": "Internal Transfer",
                    "offer_1": "",
                    "offer_2": "",
                    "offer_3": "",
                    "scanned_pdf_file": clean_str(r_pad[8]),
                    "referred_to_sea": "",
                    "staff_notes": clean_str(r_pad[9]),
                    "officer_notes": "",
                    "wix_id_urls": "",
                    "wix_benefit_urls": "",
                    "wix_address_urls": "",
                    "wix_extra_urls": "",
                    "ethnicity": "",
                    "religion": "",
                    "languages": "",
                })
    wb.close()

    # 2. Read Supported Exempt Accommodation\Database.xlsx
    sea_path = FOLDER_WL / "Supported Exempt Accommodation" / "Database.xlsx"
    if sea_path.exists():
        wb_sea = openpyxl.load_workbook(sea_path, read_only=True, data_only=True)
        for sh in wb_sea.sheetnames:
            ws = wb_sea[sh]
            rows = [r for r in ws.iter_rows(values_only=True) if any(c is not None and str(c).strip() != "" for c in r)]
            for r in rows[1:]:
                r_pad = list(r) + [None] * 12
                fn = clean_str(r_pad[0])
                ln = clean_str(r_pad[1])
                if not fn and not ln:
                    continue
                if sh == "1-2 Bed":
                    d_rec = parse_any_date(r_pad[5])
                    raw_list.append({
                        "source": "SEA Database (1-2 Bed)",
                        "first_applied_date": fmt_iso(d_rec) or clean_str(r_pad[5]),
                        "latest_submission_date": fmt_iso(d_rec) or clean_str(r_pad[5]),
                        "date_processed": "",
                        "title": "",
                        "first_name": fn,
                        "last_name": ln,
                        "gender": "",
                        "phone": format_phone_uk(r_pad[2]),
                        "email": clean_str(r_pad[3]),
                        "ni_number": "",
                        "present_address": "",
                        "postcode": "",
                        "bedroom_need": normalise_bedroom_need(clean_str(r_pad[4])),
                        "preferred_area": "",
                        "current_tenancy_type": "",
                        "referred_by": clean_str(r_pad[6]),
                        "household_details": "",
                        "homeless_status": "",
                        "medical_disability": "",
                        "poor_condition_details": "",
                        "difficulties_description": "",
                        "council_register": "",
                        "council_name": "",
                        "council_ref": "",
                        "combine_sheet_decision": clean_str(r_pad[7]),
                        "offer_1": clean_str(r_pad[8]),
                        "offer_2": clean_str(r_pad[9]),
                        "offer_3": clean_str(r_pad[10]),
                        "scanned_pdf_file": clean_str(r_pad[11]),
                        "referred_to_sea": "Yes (SEA Database)",
                        "staff_notes": "",
                        "officer_notes": "",
                        "wix_id_urls": "",
                        "wix_benefit_urls": "",
                        "wix_address_urls": "",
                        "wix_extra_urls": "",
                        "ethnicity": "",
                        "religion": "",
                        "languages": "",
                    })
                else:
                    d_rec = parse_any_date(r_pad[4])
                    raw_list.append({
                        "source": "SEA Database (Hostel)",
                        "first_applied_date": fmt_iso(d_rec) or clean_str(r_pad[4]),
                        "latest_submission_date": fmt_iso(d_rec) or clean_str(r_pad[4]),
                        "date_processed": "",
                        "title": "",
                        "first_name": fn,
                        "last_name": ln,
                        "gender": "",
                        "phone": format_phone_uk(r_pad[2]),
                        "email": clean_str(r_pad[3]),
                        "ni_number": "",
                        "present_address": "",
                        "postcode": "",
                        "bedroom_need": "Studio / Hostel",
                        "preferred_area": "",
                        "current_tenancy_type": "",
                        "referred_by": clean_str(r_pad[5]),
                        "household_details": "",
                        "homeless_status": "",
                        "medical_disability": "",
                        "poor_condition_details": "",
                        "difficulties_description": "",
                        "council_register": "",
                        "council_name": "",
                        "council_ref": "",
                        "combine_sheet_decision": clean_str(r_pad[6]),
                        "offer_1": "",
                        "offer_2": "",
                        "offer_3": "",
                        "scanned_pdf_file": clean_str(r_pad[7]),
                        "referred_to_sea": f"Yes ({clean_str(r_pad[9]) or 'SEA'})",
                        "staff_notes": f"Assessed by: {clean_str(r_pad[8])}" if clean_str(r_pad[8]) else "",
                        "officer_notes": "",
                        "wix_id_urls": "",
                        "wix_benefit_urls": "",
                        "wix_address_urls": "",
                        "wix_extra_urls": "",
                        "ethnicity": "",
                        "religion": "",
                        "languages": "",
                    })
        wb_sea.close()

    # 3. Read Wix Housing Application Form.csv (latest export in data/imports)
    wix_path = latest_import(WIX_PATTERN)
    if wix_path:
        with wix_path.open("r", encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                rec = wix_row_to_record(r)
                if rec:
                    raw_list.append(rec)

    return raw_list


def wix_row_to_record(r: dict[str, Any]) -> dict[str, str] | None:
    """Turn one row of the Wix "Housing Application Form" CSV into a waiting-list record."""
    fn = clean_str(r.get("First name"))
    ln = clean_str(r.get("Last name"))
    if not fn and not ln:
        return None
    # Clean keys that contain newlines in Wix header
    hh_val = ""
    cond_val = ""
    for k, v in r.items():
        if k and "everyone (including yourself)" in k:
            hh_val = clean_str(v)
        elif k and "poor condition" in k:
            cond_val = clean_str(v)

    # "No" to extra household members = a household of 1
    extra = clean_str(r.get("Do you have any additional household member who will be living with you?")).lower()
    hh_size = "1" if extra == "no" else ""

    d_sub = parse_any_date(r.get("Submission date"))
    med_yn = clean_str(r.get("Are there any medical or other reasons for wanting to move from your present accommodation?"))
    med_reason = clean_str(r.get("If yes, please state reasons"))
    disab = clean_str(r.get("Do you suffer from any disabilities? "))
    med_combined = " | ".join(filter(None, [
        med_reason,
        f"Disability: {disab}" if disab and disab.lower() not in ("no", "prefer not to say") else "",
    ])) or med_yn

    return {
        "source": "Wix Online Form",
        "first_applied_date": fmt_iso(d_sub) or clean_str(r.get("Submission date"))[:10],
        "latest_submission_date": fmt_iso(d_sub) or clean_str(r.get("Submission date"))[:10],
        "date_processed": "",
        "title": clean_str(r.get("Title")),
        "first_name": fn,
        "last_name": ln,
        "gender": normalise_gender("", r.get("Title")),
        "phone": format_phone_uk(r.get("Phone Number")),
        "email": clean_str(r.get("Email")),
        "ni_number": clean_str(r.get("National Insurance Number")),
        "present_address": clean_str(r.get("Present Address")),
        "postcode": clean_str(r.get("Postcode")).upper(),
        "bedroom_need": normalise_bedroom_need(clean_str(r.get("What kind and size of flat or house are you seeking?"))),
        "preferred_area": clean_str(r.get("What is your first preference of area?")),
        "current_tenancy_type": clean_str(r.get("If yes what type? (Council, friend's house, rented room)")) or clean_str(r.get("Do you have a tenancy?")),
        "referred_by": clean_str(r.get("Who referred you to us? ")),
        "household_details": hh_val,
        "household_size": hh_size,
        "homeless_status": clean_str(r.get("Please tick if you are going to be homeless")),
        "medical_disability": med_combined,
        "poor_condition_details": cond_val,
        "difficulties_description": " | ".join(filter(None, [
            clean_str(r.get("Please describe what kind of difficulties you are currently facing and why you need alternative housing")),
            clean_str(r.get("Please write anything you think we should be aware of:")),
        ])),
        "council_register": clean_str(r.get("Are you on any Council Housing Register?")),
        "council_name": clean_str(r.get("If yes, state which Council")),
        "council_ref": clean_str(r.get("Ref. No")),
        "combine_sheet_decision": "",
        "offer_1": "",
        "offer_2": "",
        "offer_3": "",
        "scanned_pdf_file": "",
        "referred_to_sea": "",
        "staff_notes": "",
        "officer_notes": "",
        "wix_id_urls": clean_str(r.get("Please upload your proof of ID (Passport, Driving licence)")),
        "wix_benefit_urls": clean_str(r.get("Please attach proof of Housing Benefit or Universal Credit (If Applicable)")),
        "wix_address_urls": clean_str(r.get("Please upload proof of address (Last 3 months bank statement)")),
        "wix_extra_urls": clean_str(r.get("Please upload any additional documents that could support your application.")),
        "ethnicity": clean_str(r.get("Please tick how you would describe your ethnic grouping")),
        "religion": clean_str(r.get("Please state which one you are")),
        "languages": clean_str(r.get("What languages are spoken in your household?")),
    }


def find_possible_duplicates(rows: list[dict[str, str]]) -> dict[str, str]:
    """
    Flag records that may be the same person entered twice (records are NOT merged).
    Returns {app_id: "HQ-WL-0123 (same NI number); ..."}.
    """
    groups: dict[tuple[str, str], list[dict[str, str]]] = {}
    for r in rows:
        cont = clean_str(r.get("hq_cont_key")).upper()
        if cont:
            groups.setdefault(("cont", cont), []).append(r)
        ni = re.sub(r"[^A-Z0-9]", "", clean_str(r.get("ni_number")).upper())
        if len(ni) >= 8 and ni[:2].isalpha() and ni[2:8].isdigit():
            groups.setdefault(("ni", ni[:8]), []).append(r)
        nm = norm_name(r.get("first_name", ""), r.get("last_name", ""))
        if len(nm) >= 6:
            groups.setdefault(("name", nm), []).append(r)
        ph = norm_phone(r.get("phone"))
        if ph:
            groups.setdefault(("phone", ph), []).append(r)

    reasons = {"cont": "same Pyramid tenancy", "ni": "same NI number", "name": "same name", "phone": "same phone, similar name"}
    found: dict[str, dict[str, set[str]]] = {}
    for (kind, _), grp in groups.items():
        if len(grp) < 2:
            continue
        for a in grp:
            for b in grp:
                if a is b:
                    continue
                if kind == "phone" and not names_compatible(a.get("first_name", ""), a.get("last_name", ""),
                                                            b.get("first_name", ""), b.get("last_name", "")):
                    continue  # shared household / family phone, not the same person
                found.setdefault(a["app_id"], {}).setdefault(b["app_id"], set()).add(reasons[kind])
    return {
        aid: "; ".join(f"{other} ({', '.join(sorted(rs))})" for other, rs in sorted(d.items()))
        for aid, d in found.items()
    }


def deduplicate_and_merge(raw_records: list[dict[str, str]]) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    """
    Merge duplicate applications for the same person across Combine Sheet, Internal Transfer,
    SEA Database, and Wix Online Form.
    Returns (merged_records, duplicate_audit_rows).
    """
    clusters: list[dict[str, Any]] = []
    ni_map: dict[str, int] = {}
    email_map: dict[str, int] = {}
    name_phone_map: dict[str, int] = {}
    name_map: dict[str, int] = {}

    duplicates_log: list[dict[str, str]] = []

    for rec in raw_records:
        fn = rec["first_name"]
        ln = rec["last_name"]
        ni = norm_ni(rec["ni_number"])
        em = norm_email(rec["email"])
        ph = norm_phone(rec["phone"])
        full = norm_name(fn, ln)

        cluster_idx: int | None = None
        match_reason = ""

        if ni and ni in ni_map:
            cand_idx = ni_map[ni]
            cand_rec = clusters[cand_idx]["master"]
            if names_compatible(fn, ln, cand_rec["first_name"], cand_rec["last_name"]):
                cluster_idx = cand_idx
                match_reason = f"Same NI ({ni})"

        if cluster_idx is None and em and em in email_map:
            cand_idx = email_map[em]
            cand_rec = clusters[cand_idx]["master"]
            if names_compatible(fn, ln, cand_rec["first_name"], cand_rec["last_name"]):
                cluster_idx = cand_idx
                match_reason = f"Same Email ({em})"

        if cluster_idx is None and full and ph and f"{full}|{ph}" in name_phone_map:
            cluster_idx = name_phone_map[f"{full}|{ph}"]
            match_reason = "Same Name + Phone"

        if cluster_idx is None and len(full) >= 6 and full in name_map:
            cand_idx = name_map[full]
            cand_rec = clusters[cand_idx]["master"]
            # Merge by exact full name if phone/email/NI isn't contradicting or if one is Internal Transfer
            c_ni = norm_ni(cand_rec["ni_number"])
            if not (ni and c_ni and ni != c_ni):
                cluster_idx = cand_idx
                match_reason = "Same Full Name"

        if cluster_idx is None:
            new_idx = len(clusters)
            master_copy = dict(rec)
            master_copy["submission_count"] = "1"
            clusters.append({
                "master": master_copy,
                "sources": [rec["source"]],
                "dates": [parse_any_date(rec["first_applied_date"])],
            })
            if ni:
                ni_map[ni] = new_idx
            if em:
                email_map[em] = new_idx
            if full and ph:
                name_phone_map[f"{full}|{ph}"] = new_idx
            if len(full) >= 6:
                name_map[full] = new_idx
        else:
            cl = clusters[cluster_idx]
            m = cl["master"]
            cl["sources"].append(rec["source"])
            d_new = parse_any_date(rec["first_applied_date"])
            if d_new:
                cl["dates"].append(d_new)

            m["submission_count"] = str(int(m.get("submission_count", "1")) + 1)

            # Record in duplicates audit log
            duplicates_log.append({
                "Applicant Name": f"{fn} {ln}".strip(),
                "Duplicate Source": rec["source"],
                "Submission Date": fmt_uk(rec["first_applied_date"]),
                "Merged Into Source": m["source"],
                "Match Reason": match_reason,
                "NI Number": rec["ni_number"] or m["ni_number"],
                "Phone": rec["phone"] or m["phone"],
                "Email": rec["email"] or m["email"],
                "Bedroom Need": rec["bedroom_need"],
                "Notes / Decision": rec["combine_sheet_decision"] or rec["staff_notes"] or rec["officer_notes"],
            })

            # Merge non-empty fields into master (preferring Wix for rich form fields and Combine Sheet for staff notes/decisions)
            for field in [
                "title", "gender", "phone", "email", "ni_number",
                "present_address", "postcode", "preferred_area",
                "current_tenancy_type", "referred_by", "household_details",
                "homeless_status", "medical_disability", "poor_condition_details",
                "difficulties_description", "council_register", "council_name",
                "council_ref", "date_processed", "combine_sheet_decision",
                "referred_to_sea", "offer_1", "offer_2", "offer_3",
                "scanned_pdf_file", "wix_id_urls", "wix_benefit_urls",
                "wix_address_urls", "wix_extra_urls", "ethnicity",
                "religion", "languages",
            ]:
                if not m.get(field) and rec.get(field):
                    m[field] = rec[field]
                elif field in ("staff_notes", "officer_notes") and rec.get(field) and rec[field] not in m.get(field, ""):
                    m[field] = " | ".join(filter(None, [m.get(field, ""), rec[field]]))

            if m.get("bedroom_need") in ("", "Unspecified") and rec.get("bedroom_need") not in ("", "Unspecified"):
                m["bedroom_need"] = rec["bedroom_need"]

            if ni and ni not in ni_map:
                ni_map[ni] = cluster_idx
            if em and em not in email_map:
                email_map[em] = cluster_idx

    # Finalise dates and sources on each cluster
    merged: list[dict[str, str]] = []
    for cl in clusters:
        m = cl["master"]
        valid_dates = [d for d in cl["dates"] if d is not None]
        if valid_dates:
            m["first_applied_date"] = fmt_iso(min(valid_dates))
            m["latest_submission_date"] = fmt_iso(max(valid_dates))
        uniq_sources = list(dict.fromkeys(cl["sources"]))
        if len(uniq_sources) > 1:
            has_cs = any("Combine Sheet" in s for s in uniq_sources)
            has_wix = any("Wix" in s for s in uniq_sources)
            has_tr = any("Internal Transfer" in s for s in uniq_sources)
            if has_tr:
                m["source"] = "Combine Sheet (Internal Transfer) + " + ("Wix" if has_wix else "Master")
            elif has_cs and has_wix:
                m["source"] = "Both (Combine Sheet + Wix Online)"
            else:
                m["source"] = " + ".join(uniq_sources)
        merged.append(m)

    return merged, duplicates_log


def find_unlinked_folder_pdfs(merged_records: list[dict[str, str]]) -> list[dict[str, str]]:
    """Scan data/imports subfolders for PDFs not linked in Combine Sheet."""
    linked_files = {
        clean_str(r.get("scanned_pdf_file")).lower()
        for r in merged_records
        if r.get("scanned_pdf_file")
    }
    known_names = {
        norm_name(r.get("first_name", ""), r.get("last_name", ""))
        for r in merged_records
    }

    unlinked: list[dict[str, str]] = []
    subfolders = ["App Form", "Internal Transfer", "Hostel Applicants", "Referrals"]
    for sub in subfolders:
        sub_dir = FOLDER_WL / sub
        if not sub_dir.exists():
            continue
        for p in sorted(sub_dir.glob("*.pdf")):
            if p.name.lower() in linked_files:
                continue
            stem_tokens = norm_tokens(p.stem)
            stem_norm = " ".join(stem_tokens)
            stem_rev = " ".join(reversed(stem_tokens)) if len(stem_tokens) == 2 else ""
            name_in_master = (stem_norm in known_names) or (bool(stem_rev) and stem_rev in known_names)
            unlinked.append({
                "Subfolder": sub,
                "PDF Filename": p.name,
                "Applicant Name Matched in Master?": "Yes (Matched by Name)" if name_in_master else "No - Unindexed Scanned PDF",
                "Last Modified": dt.datetime.fromtimestamp(p.stat().st_mtime).strftime("%d/%m/%Y"),
                "Relative Path": str(p.relative_to(FOLDER_WL)),
            })
    return unlinked


ACTIVE_EXPORT_STATUSES = {
    "Active - Approved on Waiting List",
    "Active - Under Assessment",
    "Shortlisted / Viewing",
    "Offered Accommodation",
}


def export_master_excel(
    records: list[dict[str, str]],
    duplicates_log: list[dict[str, str]],
    unlinked_pdfs: list[dict[str, str]] | None,
    dest_path: Path,
) -> Path:
    """
    Lean workbook for day-to-day use:
      1. Summary              - headline counts + active demand by bedroom / area / gender
    Priority bands/points are not exported: HomeQueue has no allocation policy for them yet.
      2. Active Waiting List  - 12 key columns, longest waiting first, filter buttons on
      3. Housed & Closed      - everyone no longer waiting, with HomeQueue property details
      4. Full Details         - every field for every applicant (reference only)
    The duplicates audit stays in data/duplicates_log.csv rather than the workbook.
    """
    from openpyxl.worksheet.table import Table, TableStyleInfo

    wb = openpyxl.Workbook()
    header_fill = PatternFill("solid", fgColor="1E293B")
    header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Segoe UI", size=10)
    bold_font = Font(name="Segoe UI", size=10, bold=True)
    title_font = Font(name="Segoe UI", size=14, bold=True, color="0F172A")
    section_font = Font(name="Segoe UI", size=11, bold=True, color="0F172A")
    muted_font = Font(name="Segoe UI", size=9, italic=True, color="64748B")

    status_fills = {
        "Already Housed": "DCFCE7",
        "Current Tenant - Transfer / Move-On": "DBEAFE",
        "Former Tenant (Re-Applying)": "E0E7FF",
        "Shortlisted / Viewing": "FEF3C7",
        "Offered Accommodation": "FEF3C7",
        "Active - Approved on Waiting List": "F0FDF4",
        "Housed Elsewhere / No Longer Looking": "F1F5F9",
        "Rejected / Closed": "FEE2E2",
    }
    band_fills = {"Band A": "FEE2E2", "Band B": "FEF3C7", "Band C": "DBEAFE"}

    def as_date(v: Any) -> Any:
        return parse_any_date(v)

    def short_band(b: str) -> str:
        return (b or "Band D (General Register)").split(" (")[0]

    def logged_notes(r: dict[str, str]) -> list[dict[str, Any]]:
        """Staff notes added in the app's History & Contact Log, oldest first."""
        try:
            log = json.loads(r.get("activity_log") or "[]")
        except Exception:
            return []
        return sorted((e for e in log if e.get("type") == "note"), key=lambda e: e.get("ts", ""))

    def ts_date(ts: str) -> Any:
        try:
            return dt.datetime.strptime(ts[:16], "%Y-%m-%d %H:%M")
        except (TypeError, ValueError):
            return None

    def last_contact(r: dict[str, str]) -> Any:
        notes = logged_notes(r)
        return ts_date(notes[-1]["ts"]).date() if notes and ts_date(notes[-1]["ts"]) else None

    def latest_note(r: dict[str, str]) -> str:
        notes = logged_notes(r)
        return notes[-1].get("note", "") if notes else ""

    def all_notes(r: dict[str, str]) -> str:
        return "\n".join(f"{fmt_uk(e.get('ts', '')[:10])}: {e.get('note', '')}" for e in reversed(logged_notes(r)))

    def notes_summary(r: dict[str, str]) -> str:
        bits = [r.get("combine_sheet_decision", ""), r.get("offer_1", ""), r.get("staff_notes", ""), r.get("officer_notes", "")]
        txt = " | ".join(b for b in bits if b)
        return txt if len(txt) <= 160 else txt[:157] + "..."

    dup_map = find_possible_duplicates(records)
    dup_fill = PatternFill("solid", fgColor="FFEDD5")

    def write_table(ws, columns, rows, table_name, status_col=None, band_col=None, wrap_from=None) -> None:
        headers = [c[0] for c in columns]
        ws.append(headers)
        for i, (_, width, _) in enumerate(columns, start=1):
            cell = ws.cell(row=1, column=i)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.row_dimensions[1].height = 30
        status_idx = headers.index(status_col) + 1 if status_col else None
        band_idx = headers.index(band_col) + 1 if band_col else None

        for r_idx, r in enumerate(rows, start=2):
            ws.append([fn(r) for _, _, fn in columns])
            for c_idx in range(1, len(columns) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.font = bold_font if c_idx == 1 else body_font
                cell.alignment = Alignment(vertical="top", wrap_text=bool(wrap_from and c_idx >= wrap_from))
                if isinstance(cell.value, (dt.date, dt.datetime)):
                    cell.number_format = "dd/mm/yyyy"
            if status_idx:
                colour = status_fills.get(r.get("status", ""))
                if colour:
                    ws.cell(row=r_idx, column=status_idx).fill = PatternFill("solid", fgColor=colour)
            if "Possible Duplicate Of" in headers:
                d_idx = headers.index("Possible Duplicate Of") + 1
                if ws.cell(row=r_idx, column=d_idx).value:
                    ws.cell(row=r_idx, column=d_idx).fill = dup_fill
                    ws.cell(row=r_idx, column=1).fill = dup_fill
            if band_idx:
                colour = band_fills.get(short_band(r.get("priority_band", "")))
                if colour:
                    ws.cell(row=r_idx, column=band_idx).fill = PatternFill("solid", fgColor=colour)

        last_row = max(2, len(rows) + 1)
        tbl = Table(displayName=table_name, ref=f"A1:{get_column_letter(len(columns))}{last_row}")
        tbl.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
        ws.add_table(tbl)
        ws.freeze_panes = "C2"

    active = [r for r in records if r.get("status") in ACTIVE_EXPORT_STATUSES]
    # Longest waiting first by application date; undated at the end
    active.sort(key=lambda r: (not r.get("first_applied_date"), r.get("first_applied_date") or "", r.get("app_id", "")))
    inactive = sorted((r for r in records if r.get("status") not in ACTIVE_EXPORT_STATUSES), key=lambda r: r.get("app_id", ""))

    # ---------- Sheet 1: Summary ----------
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "HomeQueue Summary"
    ws["A1"].font = title_font
    ws["A2"] = (
        f"Generated {dt.datetime.now().strftime('%d/%m/%Y %H:%M')}  |  {len(records)} unique applicants, "
        f"{len(active)} actively waiting  |  {len(duplicates_log)} duplicate submissions merged"
    )
    ws["A2"].font = muted_font

    def count_by(rows, key) -> dict[str, int]:
        out: dict[str, int] = {}
        for r in rows:
            k = key(r) or "Not recorded"
            out[k] = out.get(k, 0) + 1
        return dict(sorted(out.items(), key=lambda kv: kv[1], reverse=True))

    def write_block(start_row: int, col: int, title: str, label_hdr: str, data: dict[str, int]) -> int:
        ws.cell(row=start_row, column=col, value=title).font = section_font
        for j, h in enumerate((label_hdr, "Count")):
            c = ws.cell(row=start_row + 1, column=col + j, value=h)
            c.fill = header_fill
            c.font = header_font
        r = start_row + 2
        for label, val in data.items():
            ws.cell(row=r, column=col, value=label).font = body_font
            ws.cell(row=r, column=col + 1, value=val).font = bold_font
            r += 1
        return r + 1

    row = write_block(4, 1, "All Applicants by Status", "Status", count_by(records, lambda r: r.get("status", "")))
    row = write_block(row, 1, "Active: by Bedroom Need", "Bedroom Need", count_by(active, lambda r: r.get("bedroom_need", "")))

    row = write_block(4, 4, "Active: by Gender", "Gender", count_by(active, lambda r: r.get("gender", "")))
    row = write_block(row, 4, "Active: by Preferred Area", "Area", count_by(active, lambda r: r.get("preferred_area", "")))
    write_block(row, 4, "Active: Homelessness", "Situation",
                count_by(active, lambda r: "Homeless / at risk" if homeless_summary(r.get("homeless_status")) else "Not stated"))

    # Bedroom x Gender cross-tab (helps with single-sex hostel rooms)
    beds = list(count_by(active, lambda r: r.get("bedroom_need", "")).keys())
    genders = ["Male", "Female", "Not recorded"]
    cc = 7
    ws.cell(row=4, column=cc, value="Active: Bedroom Need x Gender").font = section_font
    for j, h in enumerate(["Bedroom Need", *genders, "Total"]):
        c = ws.cell(row=5, column=cc + j, value=h)
        c.fill = header_fill
        c.font = header_font
    for i, bed in enumerate(beds, start=6):
        ws.cell(row=i, column=cc, value=bed).font = body_font
        total = 0
        for j, g in enumerate(genders, start=1):
            n = sum(1 for r in active
                    if (r.get("bedroom_need") or "Not recorded") == bed and (r.get("gender") or "Not recorded") == g)
            total += n
            ws.cell(row=i, column=cc + j, value=n).font = body_font
        ws.cell(row=i, column=cc + len(genders) + 1, value=total).font = bold_font

    for col, w in {"A": 38, "B": 9, "C": 3, "D": 26, "E": 9, "F": 3, "G": 30, "H": 9, "I": 9, "J": 13, "K": 9}.items():
        ws.column_dimensions[col].width = w

    # ---------- Sheet 2: Active Waiting List ----------
    active_cols = [
        ("App ID", 14, lambda r: r.get("app_id", "")),
        ("Full Name", 26, lambda r: r.get("full_name", "")),
        ("Gender", 10, lambda r: r.get("gender", "")),
        ("Phone", 15, lambda r: r.get("phone", "")),
        ("Email", 28, lambda r: r.get("email", "")),
        ("Bedroom Need", 18, lambda r: r.get("bedroom_need", "")),
        ("Household", 11, lambda r: int(r["household_size"]) if (r.get("household_size") or "").isdigit() else ""),
        ("Preferred Area", 15, lambda r: r.get("preferred_area", "")),
        ("Status", 30, lambda r: r.get("status", "")),
        ("Homelessness", 24, lambda r: homeless_summary(r.get("homeless_status"))),
        ("Medical Need", 11, lambda r: "Yes" if has_medical_need(r.get("medical_disability")) else ""),
        ("First Applied", 13, lambda r: as_date(r.get("first_applied_date"))),
        ("Last Contact", 13, last_contact),
        ("Latest Note", 40, latest_note),
        ("Other Notes", 45, notes_summary),
        ("Possible Duplicate Of", 34, lambda r: dup_map.get(r.get("app_id", ""), "")),
        ("Pinned", 9, lambda r: "Yes" if r.get("pinned_at") else ""),
    ]
    write_table(wb.create_sheet("Active Waiting List"), active_cols, active, "ActiveWaitingList",
                status_col="Status", wrap_from=14)

    # ---------- Sheet 3: Housed & Closed ----------
    closed_cols = [
        ("App ID", 14, lambda r: r.get("app_id", "")),
        ("Full Name", 26, lambda r: r.get("full_name", "")),
        ("Gender", 10, lambda r: r.get("gender", "")),
        ("Status", 36, lambda r: r.get("status", "")),
        ("Assigned Prop Key", 14, lambda r: r.get("hq_prop_key", "")),
        ("Assigned Property Address", 30, lambda r: r.get("hq_property_address", "")),
        ("Moved In", 12, lambda r: as_date(r.get("hq_moved_in_date"))),
        ("First Applied", 13, lambda r: as_date(r.get("first_applied_date"))),
        ("Phone", 15, lambda r: r.get("phone", "")),
        ("How Matched / Notes", 50, lambda r: " | ".join(x for x in [r.get("tenant_match_type", ""), notes_summary(r)] if x)),
    ]
    write_table(wb.create_sheet("Housed & Closed"), closed_cols, inactive, "HousedAndClosed",
                status_col="Status", wrap_from=10)

    # ---------- Contact Log: one row per note added in the app ----------
    log_rows: list[dict[str, Any]] = []
    for r in records:
        for e in logged_notes(r):
            log_rows.append({"r": r, "e": e})
    log_rows.sort(key=lambda x: x["e"].get("ts", ""), reverse=True)
    log_cols = [
        ("Date", 12, lambda x: ts_date(x["e"].get("ts", "")).date() if ts_date(x["e"].get("ts", "")) else None),
        ("Time", 7, lambda x: x["e"].get("ts", "")[11:16]),
        ("App ID", 14, lambda x: x["r"].get("app_id", "")),
        ("Full Name", 26, lambda x: x["r"].get("full_name", "")),
        ("Status", 30, lambda x: x["r"].get("status", "")),
        ("Note", 70, lambda x: x["e"].get("note", "")),
        ("Added By", 14, lambda x: x["e"].get("by", "")),
        ("Edited", 16, lambda x: fmt_uk(x["e"].get("edited", "")[:10]) if x["e"].get("edited") else ""),
    ]
    write_table(wb.create_sheet("Contact Log"), log_cols, log_rows, "ContactLog", wrap_from=6)

    # ---------- Sheet 4: Full Details (reference) ----------
    full_cols = [
        ("App ID", 14, lambda r: r.get("app_id", "")),
        ("Full Name", 24, lambda r: r.get("full_name", "")),
        ("Title", 7, lambda r: r.get("title", "")),
        ("Gender", 9, lambda r: r.get("gender", "")),
        ("Status", 30, lambda r: r.get("status", "")),
        ("Data Source", 26, lambda r: r.get("source", "")),
        ("Submissions", 11, lambda r: int(r.get("submission_count") or 1)),
        ("Application Dates", 30, lambda r: "; ".join(
            f"{fmt_uk(d) or 'Date not recorded'} ({SUBMISSION_SOURCE_LABELS.get(s, s)})" for d, _, s in
            (x.partition("|") for x in (r.get("submission_dates") or "").split("; ") if x))),
        ("First Applied", 13, lambda r: as_date(r.get("first_applied_date"))),
        ("Latest Submission", 13, lambda r: as_date(r.get("latest_submission_date"))),
        ("Phone", 15, lambda r: r.get("phone", "")),
        ("Email", 26, lambda r: r.get("email", "")),
        ("NI Number", 13, lambda r: r.get("ni_number", "")),
        ("Present Address", 28, lambda r: r.get("present_address", "")),
        ("Postcode", 10, lambda r: r.get("postcode", "")),
        ("Bedroom Need", 18, lambda r: r.get("bedroom_need", "")),
        ("Preferred Area", 14, lambda r: r.get("preferred_area", "")),
        ("Homelessness", 28, lambda r: r.get("homeless_status", "")),
        ("Medical / Disability", 30, lambda r: r.get("medical_disability", "")),
        ("Household Size", 11, lambda r: int(r["household_size"]) if (r.get("household_size") or "").isdigit() else ""),
        ("Household Members", 28, lambda r: r.get("household_details", "")),
        ("Ethnicity", 16, lambda r: r.get("ethnicity", "")),
        ("Religion", 12, lambda r: r.get("religion", "")),
        ("Application Decision", 20, lambda r: r.get("combine_sheet_decision", "")),
        ("Referred to Supported Housing (SEA)", 18, lambda r: r.get("referred_to_sea", "")),
        ("Offer 1", 24, lambda r: r.get("offer_1", "")),
        ("Offer 2", 20, lambda r: r.get("offer_2", "")),
        ("Offer 3", 20, lambda r: r.get("offer_3", "")),
        ("General Notes", 32, lambda r: r.get("staff_notes", "")),
        ("Calls & Follow-Ups", 26, lambda r: r.get("officer_notes", "")),
        ("Assigned Prop Key", 13, lambda r: r.get("hq_prop_key", "")),
        ("Assigned Property Address", 26, lambda r: r.get("hq_property_address", "")),
        ("Moved In", 12, lambda r: as_date(r.get("hq_moved_in_date"))),
        ("How Matched to Pyramid", 22, lambda r: r.get("tenant_match_type", "")),
        ("Paper Form (PDF)", 24, lambda r: r.get("scanned_pdf_file", "")),
        ("Shares Phone or Email with a Tenant", 30, lambda r: r.get("shared_contact_warning", "")),
        ("Last Contact", 13, last_contact),
        ("Contact Log (newest first)", 60, all_notes),
        ("Possible Duplicate Of", 34, lambda r: dup_map.get(r.get("app_id", ""), "")),
        ("Previous App ID", 14, lambda r: r.get("previous_app_id", "")),
    ]
    write_table(wb.create_sheet("Full Details"), full_cols, sorted(records, key=lambda r: r.get("app_id", "")),
                "FullDetails", status_col="Status")

    dest_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest_path)
    return dest_path


def run_reconciliation() -> dict[str, Any]:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)

    # Use every Pyramid tenant export so former tenants (older, fuller exports) are still recognised
    tenant_idx = load_omniprint_tenants(sorted([*IMPORTS_DIR.glob(TENANTS_PATTERN), *IMPORTS_DIR.glob(TENANTS_XLSX_PATTERN)]))

    raw_records = build_raw_records()
    merged_records, duplicates_log = deduplicate_and_merge(raw_records)

    # Number oldest application first (HQ-WL-0001); undated paper records count as oldest
    merged_records.sort(key=lambda r: (r.get("first_applied_date") or "0000-00-00", r.get("last_name", "")))

    now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    final_records: list[dict[str, str]] = []
    for i, rec in enumerate(merged_records, start=1):
        rec["app_id"] = f"HQ-WL-{i:04d}"
        rec["full_name"] = f"{rec.get('first_name', '')} {rec.get('last_name', '')}".strip()

        t_match = match_applicant_to_tenant(rec, tenant_idx)
        rec.update(t_match)

        status, housed_flag = determine_status_and_housed_flag(rec)
        rec["status"] = status
        rec["housed_flag"] = housed_flag

        pts, band = calculate_priority_points(rec)
        rec["priority_points"] = str(pts)
        rec["priority_band"] = band
        rec["updated_at"] = now_str

        init_notes = []
        init_notes.append({
            "ts": now_str,
            "note": f"Merged into Master Waiting List ({rec['source']}, {rec['submission_count']} submission(s)). Status: {status}.",
        })
        if rec.get("hq_prop_key"):
            init_notes.append({
                "ts": now_str,
                "note": f"Matched to Pyramid tenant record ({rec['tenant_match_type']}): {rec['hq_prop_key']} — {rec['hq_property_address']} (Moved in: {fmt_uk(rec['hq_moved_in_date'])}).",
            })
        if rec.get("staff_notes") or rec.get("officer_notes") or rec.get("offer_1"):
            combined_hist = " | ".join(filter(None, [
                f"Decision: {rec['combine_sheet_decision']}" if rec.get("combine_sheet_decision") else "",
                f"Offer 1: {rec['offer_1']}" if rec.get("offer_1") else "",
                f"General notes: {rec['staff_notes']}" if rec.get("staff_notes") else "",
                f"Calls & follow-ups: {rec['officer_notes']}" if rec.get("officer_notes") else "",
            ]))
            init_notes.append({"ts": now_str, "note": f"Historical Combine Sheet record: {combined_hist}"})

        rec["activity_log"] = json.dumps(init_notes, ensure_ascii=False)
        final_records.append({k: clean_str(rec.get(k, "")) for k in CSV_FIELDS})

    # Save waiting_list.csv
    wl_csv = DATA_DIR / "waiting_list.csv"
    with wl_csv.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        writer.writeheader()
        writer.writerows(final_records)

    # Save duplicates_log.csv
    dup_csv = DATA_DIR / "duplicates_log.csv"
    if duplicates_log:
        with dup_csv.open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=list(duplicates_log[0].keys()))
            writer.writeheader()
            writer.writerows(duplicates_log)

    unlinked_pdfs = find_unlinked_folder_pdfs(final_records)

    # Export Master Excel in root of IT\Apps\Waiting List
    excel_path = APPS_WL / "HomeQueue_Master_Waiting_List_Combined.xlsx"
    export_master_excel(final_records, duplicates_log, unlinked_pdfs, excel_path)

    # Compute summary counts
    counts: dict[str, int] = {}
    for r in final_records:
        st = r["status"]
        counts[st] = counts.get(st, 0) + 1

    return {
        "raw_total": len(raw_records),
        "unique_total": len(final_records),
        "duplicates_merged": len(duplicates_log),
        "unlinked_pdfs": len(unlinked_pdfs),
        "status_counts": counts,
        "excel_path": str(excel_path),
        "csv_path": str(wl_csv),
    }


if __name__ == "__main__":
    summary = run_reconciliation()
    print(json.dumps(summary, indent=2))
