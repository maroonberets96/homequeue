"""
Waiting list confirmation email for applicants.

Opens a ready-written email in Outlook for staff to check and send (it never sends by itself):
  1. Classic Outlook with the Housing Applications mailbox -> sent from housingapplications@,
     copy saved in that mailbox's Sent Items.
  2. Classic Outlook without it -> from the user's own mailbox, Housing Applications in CC and as
     the reply-to address, so replies still reach the team.
  3. No classic Outlook -> the default mail app via a mailto: link (plain text, CC Housing Applications).
"""

from __future__ import annotations

import html
import os
import urllib.parse
import winreg
from typing import Any

SHARED_MAILBOX = "housingapplications@example.org"
SHARED_MAILBOX_NAME = "Housing Applications"

STATUS_LINES = {
    "Active - Under Assessment": "Your application has been received and you are on our housing waiting list.",
    "Active - Approved on Waiting List": "Your application has been received and you are on our housing waiting list.",
    "Shortlisted / Viewing": "Your application has been received and you are on our housing waiting list.",
    "Offered Accommodation": "Your application has been received and you are on our housing waiting list.",
}

BED_WORDS = {
    "Studio / Hostel": "a studio or hostel room",
    "1 Bed": "1 bedroom",
    "2 Bed": "2 bedrooms",
    "3 Bed": "3 bedrooms",
    "4+ Bed": "4 or more bedrooms",
}


def can_email(rec: dict[str, Any]) -> tuple[bool, str]:
    email = (rec.get("email") or "").strip()
    if "@" not in email or "." not in email.split("@")[-1]:
        return False, "This applicant has no valid email address."
    if rec.get("status") not in STATUS_LINES:
        return False, "Only applicants who are on the waiting list can be sent this email."
    return True, ""


def _nice_name(s: str) -> str:
    s = (s or "").strip()
    return s.title() if s.isupper() or s.islower() else s


def _greeting(rec: dict[str, Any]) -> str:
    title = (rec.get("title") or "").strip().rstrip(".")
    first = _nice_name(rec.get("first_name", ""))
    last = _nice_name(rec.get("last_name", ""))
    if title and last:
        return f"Dear {title} {last},"
    return f"Dear {' '.join(x for x in (first, last) if x) or 'Applicant'},"


def _looking_for(rec: dict[str, Any]) -> str:
    parts = [p.strip() for p in (rec.get("bedroom_need") or "").split(";") if p.strip() in BED_WORDS]
    if not parts:
        return ""
    beds = " or ".join(BED_WORDS[p] for p in parts)
    area = (rec.get("preferred_area") or "").strip()
    return f"{beds}, {area}" if area else beds


def build_message(rec: dict[str, Any]) -> dict[str, str]:
    ref = rec.get("app_id", "")
    looking = _looking_for(rec)
    paras = [
        _greeting(rec),
        "Thank you for applying to Oakridge Housing. " + STATUS_LINES.get(rec.get("status", ""), STATUS_LINES["Active - Under Assessment"]),
        f"Your reference number is {ref}. Please quote it whenever you contact us.",
    ]
    if looking:
        paras.append(f"We have recorded that you are looking for: {looking}.")
    paras.append(
        "If your circumstances change (address, phone number, household or housing situation), "
        "please let us know by replying to this email."
    )
    sign = ["Kind regards,", "Housing Team", "Oakridge Housing"]

    text = "\n\n".join(paras + ["\n".join(sign)])

    def p(t: str) -> str:
        t = html.escape(t)
        t = t.replace(html.escape(ref), f"<b>{html.escape(ref)}</b>", 1) if ref else t
        if looking:
            t = t.replace(html.escape(looking), f"<b>{html.escape(looking)}</b>", 1)
        return f"<p>{t}</p>"

    body_html = (
        '<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt">'
        + "".join(p(x) for x in paras)
        + "<p>" + "<br>".join(html.escape(x) for x in sign) + "</p></div>"
    )
    return {
        "to": rec.get("email", "").strip(),
        "subject": f"Your housing application – reference {ref}",
        "text": text,
        "html": body_html,
    }


def _classic_outlook_configured() -> bool:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\16.0\Outlook\Profiles") as k:
            return winreg.QueryInfoKey(k)[0] > 0
    except OSError:
        return False


def _open_mailto(msg: dict[str, str]) -> None:
    q = urllib.parse.urlencode(
        {"cc": SHARED_MAILBOX, "subject": msg["subject"], "body": msg["text"]}, quote_via=urllib.parse.quote
    )
    os.startfile(f"mailto:{urllib.parse.quote(msg['to'])}?{q}")  # type: ignore[attr-defined]


def open_email_draft(rec: dict[str, Any]) -> dict[str, Any]:
    """Open the confirmation email for staff to review. Returns {'ok', 'mode', 'from', 'message'}."""
    ok, why = can_email(rec)
    if not ok:
        return {"ok": False, "error": why}
    msg = build_message(rec)

    if _classic_outlook_configured():
        try:
            import pythoncom
            import win32com.client

            pythoncom.CoInitialize()
            try:
                try:
                    outlook = win32com.client.GetActiveObject("Outlook.Application")
                except Exception:
                    outlook = win32com.client.Dispatch("Outlook.Application")
                ns = outlook.GetNamespace("MAPI")
                shared_store = None
                for st in ns.Stores:
                    if st.DisplayName.strip().lower() == SHARED_MAILBOX_NAME.lower():
                        shared_store = st
                        break
                shared_account = None
                for acc in ns.Accounts:
                    if (acc.SmtpAddress or "").lower() == SHARED_MAILBOX:
                        shared_account = acc
                        break

                mail = outlook.CreateItem(0)
                mail.To = msg["to"]
                mail.Subject = msg["subject"]
                mail.HTMLBody = msg["html"]
                if shared_account is not None:
                    mail.SendUsingAccount = shared_account
                    mode, sender = "shared", SHARED_MAILBOX
                elif shared_store is not None:
                    mail.SentOnBehalfOfName = SHARED_MAILBOX
                    try:
                        mail.SaveSentMessageFolder = shared_store.GetDefaultFolder(5)  # Sent Items
                    except Exception:
                        pass
                    mode, sender = "shared", SHARED_MAILBOX
                else:
                    mail.CC = SHARED_MAILBOX
                    reply_to = mail.ReplyRecipients.Add(SHARED_MAILBOX)
                    reply_to.Resolve()
                    mode, sender = "own", ns.CurrentUser.Name
                mail.Display(False)
                return {"ok": True, "mode": mode, "from": sender, "to": msg["to"]}
            finally:
                pythoncom.CoUninitialize()
        except Exception:
            pass  # fall through to the default mail app

    try:
        _open_mailto(msg)
        return {"ok": True, "mode": "mailto", "from": "", "to": msg["to"]}
    except Exception as exc:
        return {"ok": False, "error": f"Could not open an email: {exc}"}
