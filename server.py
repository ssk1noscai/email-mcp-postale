#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#     "imap-tools>=1.7.0",
#     "mcp>=1.0.0",
# ]
# ///
"""
Email MCP Server for Postale.io (IMAP/SMTP)
Supports multiple mailboxes, reading, searching, replying, drafting, and managing emails.
Designed for use with Claude Desktop / Cowork.
"""

import json
import os
import re
import base64
import email
import mimetypes
import smtplib
import ssl
import logging
import tempfile
import uuid
from datetime import datetime, timedelta, date, timezone
from email import policy
from email.header import decode_header
from email.message import EmailMessage
from email.utils import formataddr, formatdate, getaddresses, make_msgid
from pathlib import Path
from typing import Optional

from imap_tools import MailBox, AND, OR, NOT
from mcp.server.fastmcp import FastMCP

# --- Setup ---
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("email-mcp")

CONFIG_PATH = os.environ.get(
    "EMAIL_MCP_CONFIG",
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")
)

def load_config():
    with open(CONFIG_PATH, "r") as f:
        return json.load(f)

TRACKING_PATH = os.environ.get(
    "EMAIL_MCP_TRACKING",
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "tracking.json")
)


def load_tracking() -> dict:
    """Load conversation tracking state."""
    if not os.path.exists(TRACKING_PATH):
        return {"conversations": {}}
    with open(TRACKING_PATH, "r") as f:
        return json.load(f)


def save_tracking(data: dict):
    """Save conversation tracking state."""
    with open(TRACKING_PATH, "w") as f:
        json.dump(data, f, ensure_ascii=False, indent=2, default=str)


mcp = FastMCP("email-mcp", instructions="""
E-Mail MCP Server — verwaltet mehrere Postale.io Postfächer.
Kann E-Mails lesen, suchen, beantworten, Drafts erstellen, löschen und zwischen Ordnern verschieben.
Alle Accounts sind in der config.json konfiguriert.

WICHTIGE REGELN:
- Beim Lesen/Auflisten werden E-Mails NIEMALS automatisch als gelesen markiert.
- Markiere eine E-Mail erst als gelesen (mark_as_read), wenn der Nutzer sie bewusst bearbeitet hat.
- Jede E-Mail hat ein "answered"-Feld. Nutze get_unanswered_emails() um offene E-Mails zu finden.
- Wenn du auf eine E-Mail antwortest (send_email mit reply_to_uid), wird das Original automatisch
  als beantwortet markiert.
- Nutze get_email_thread() um den Konversationsverlauf einer E-Mail zu sehen.
- Anhänge: list_attachments(), get_attachment(), save_all_attachments().
- Weiterleiten: forward_email() leitet eine E-Mail inkl. aller Anhänge weiter.
- send_email() und save_draft() unterstützen attachment_paths für lokale Dateianhänge.

KONVERSATIONS-TRACKING:
- track_conversation() überwacht eine E-Mail-Konversation.
- get_tracked_conversations() zeigt alle überwachten Konversationen.
- check_followups() prüft auf fällige Follow-ups.
- get_inbox_digest() gibt einen vollständigen Überblick über alle Konten.
""")

# --- Helper Functions ---

def get_account(account_name: Optional[str] = None):
    """Get account config by name or return first account."""
    config = load_config()
    if not account_name:
        return config["accounts"][0]
    for acc in config["accounts"]:
        if acc["name"].lower() == account_name.lower() or acc["email"].lower() == account_name.lower():
            return acc
    raise ValueError(f"Account '{account_name}' nicht gefunden. Verfügbar: {[a['name'] for a in config['accounts']]}")


def decode_header_value(value):
    """Decode email header values properly."""
    if value is None:
        return ""
    decoded_parts = decode_header(str(value))
    result = []
    for part, charset in decoded_parts:
        if isinstance(part, bytes):
            result.append(part.decode(charset or "utf-8", errors="replace"))
        else:
            result.append(str(part))
    return " ".join(result)


def format_email_summary(msg, include_body=False, max_body_length=500):
    """Format an email message into a readable summary."""
    result = {
        "uid": msg.uid,
        "from": msg.from_,
        "to": ", ".join(msg.to) if msg.to else "",
        "cc": ", ".join(msg.cc) if msg.cc else "",
        "subject": msg.subject or "(kein Betreff)",
        "date": msg.date.isoformat() if msg.date else "unbekannt",
        "flags": list(msg.flags),
        "seen": "\\Seen" in msg.flags,
        "answered": "\\Answered" in msg.flags,
        "size_kb": round(len(msg.text or msg.html or "") / 1024, 1),
        "has_attachments": len(msg.attachments) > 0,
        "attachments": [
            {"filename": a.filename, "content_type": a.content_type, "size_kb": round(len(a.payload) / 1024, 1)}
            for a in msg.attachments
        ] if msg.attachments else [],
    }
    if include_body:
        body = msg.text or ""
        if not body and msg.html:
            # Simple HTML stripping
            body = re.sub(r'<[^>]+>', '', msg.html)
            body = re.sub(r'\s+', ' ', body).strip()
        if len(body) > max_body_length:
            body = body[:max_body_length] + f"\n\n[... gekürzt, {len(msg.text or msg.html or '')} Zeichen gesamt]"
        result["body"] = body
    return result


def attach_local_files(msg: EmailMessage, file_paths: list[str]) -> list[dict]:
    """Attach local files to an EmailMessage. Returns list of attached file info."""
    attached = []
    for fpath in file_paths:
        fpath = fpath.strip()
        if not fpath:
            continue
        p = Path(fpath).expanduser().resolve()
        if not p.is_file():
            raise FileNotFoundError(f"Datei nicht gefunden: {fpath}")

        ctype, _ = mimetypes.guess_type(str(p))
        if ctype is None:
            ctype = "application/octet-stream"
        maintype, subtype = ctype.split("/", 1)

        with open(p, "rb") as f:
            msg.add_attachment(f.read(), maintype=maintype, subtype=subtype, filename=p.name)
        attached.append({"filename": p.name, "size_kb": round(p.stat().st_size / 1024, 1)})
    return attached


def attach_email_attachments(msg: EmailMessage, source_attachments) -> list[dict]:
    """Re-attach attachments from an imap-tools email message to an EmailMessage."""
    attached = []
    for att in source_attachments:
        ctype = att.content_type or "application/octet-stream"
        maintype, _, subtype = ctype.partition("/")
        if not subtype:
            maintype, subtype = "application", "octet-stream"

        msg.add_attachment(
            att.payload,
            maintype=maintype,
            subtype=subtype,
            filename=att.filename or "attachment",
        )
        attached.append({"filename": att.filename, "size_kb": round(len(att.payload) / 1024, 1)})
    return attached


def get_reply_headers(orig) -> tuple[str, str]:
    """Extract In-Reply-To and deduplicated References chain from an original message."""
    headers = orig.headers or {}
    orig_msg_id = (headers.get("message-id", [""])[0] or "").strip()
    references_raw = " ".join(headers.get("references", []))

    ref_ids = []
    seen = set()
    for ref in references_raw.split():
        ref = ref.strip()
        if ref and ref not in seen:
            seen.add(ref)
            ref_ids.append(ref)
    if orig_msg_id and orig_msg_id not in seen:
        ref_ids.append(orig_msg_id)

    return orig_msg_id, " ".join(ref_ids)


def build_email_message(
    acc: dict,
    to: str,
    subject: str,
    body: str,
    cc: Optional[str] = None,
    is_html: bool = False,
    in_reply_to: Optional[str] = None,
    references: Optional[str] = None,
) -> EmailMessage:
    """Build an RFC 5322-compliant EmailMessage with CRLF policy, Date, and Message-ID."""
    msg = EmailMessage(policy=policy.SMTP)
    email_addr = acc["email"].strip()
    domain = email_addr.split("@", 1)[1] if "@" in email_addr else None

    msg["From"] = formataddr((acc.get("name") or "", email_addr))
    msg["To"] = to
    msg["Subject"] = subject
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=domain)
    if cc:
        msg["Cc"] = cc
    if in_reply_to:
        msg["In-Reply-To"] = in_reply_to
    if references:
        msg["References"] = references

    if is_html:
        plain_fallback = re.sub(r"<[^>]+>", "", body)
        plain_fallback = re.sub(r"\s+", " ", plain_fallback).strip()
        msg.set_content(plain_fallback, subtype="plain", charset="utf-8")
        msg.add_alternative(body, subtype="html", charset="utf-8")
    else:
        msg.set_content(body, subtype="plain", charset="utf-8")

    return msg


def parse_recipients(to: str, cc: Optional[str] = None, bcc: Optional[str] = None) -> list[str]:
    """Parse recipient email addresses from To, Cc, and Bcc headers."""
    raw_values = [v for v in (to, cc, bcc) if v]
    return [addr.strip() for _, addr in getaddresses(raw_values) if addr and addr.strip()]


def send_via_smtp(
    acc: dict,
    msg: EmailMessage,
    to: str,
    cc: Optional[str] = None,
    bcc: Optional[str] = None,
) -> dict:
    """Send an EmailMessage via SMTP_SSL and return any refused recipients."""
    recipients = parse_recipients(to, cc, bcc)
    if not recipients:
        raise ValueError("Keine gültigen Empfänger angegeben.")

    context = ssl.create_default_context()
    with smtplib.SMTP_SSL(acc["smtp_host"], acc["smtp_port"], context=context) as server:
        server.login(acc["username"], acc["password"])
        raw_refused = server.sendmail(acc["email"], recipients, msg.as_bytes())

    refused = {}
    for addr, (code, err) in (raw_refused or {}).items():
        err_str = err.decode("utf-8", errors="replace") if isinstance(err, bytes) else str(err)
        refused[addr] = {"code": code, "error": err_str}
    return refused


def append_to_imap_folder(
    acc: dict,
    msg: EmailMessage,
    special_use_flag: str,
    fallback_names: list[str],
    msg_flags: list[str],
    fallback_to_inbox: bool = False,
) -> Optional[str]:
    """Append an EmailMessage to an IMAP folder matching a SPECIAL-USE flag or fallback name."""
    msg_bytes = msg.as_bytes()
    now_utc = datetime.now(timezone.utc)
    target_flag = special_use_flag.lower()

    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"]) as mailbox:
        folders = list(mailbox.folder.list())
        candidates = []
        seen = set()

        for f in folders:
            flags = [str(fl).lower() for fl in (f.flags or ())]
            if target_flag in flags and f.name not in seen:
                seen.add(f.name)
                candidates.append(f.name)

        for name in fallback_names:
            if name not in seen:
                seen.add(name)
                candidates.append(name)

        for folder_name in candidates:
            try:
                mailbox.folder.set(folder_name)
                mailbox.append(msg_bytes, folder_name, dt=now_utc, flag_set=msg_flags)
                return folder_name
            except Exception:
                continue

        if fallback_to_inbox:
            mailbox.append(msg_bytes, "INBOX", dt=now_utc, flag_set=msg_flags)
            return "INBOX (Fallback)"

    return None


# --- MCP Tools ---

@mcp.tool()
def list_accounts() -> str:
    """
    Zeigt alle konfigurierten E-Mail-Konten an.
    Gibt Name, E-Mail-Adresse und Server-Info zurück.
    """
    config = load_config()
    accounts = []
    for acc in config["accounts"]:
        accounts.append(f"• {acc['name']} — {acc['email']} ({acc['imap_host']})")
    return "Konfigurierte E-Mail-Konten:\n" + "\n".join(accounts)


@mcp.tool()
def list_folders(account: Optional[str] = None) -> str:
    """
    Zeigt alle Ordner/Mailboxen eines E-Mail-Kontos an.
    
    Args:
        account: Name oder E-Mail des Kontos (optional, Standard: erstes Konto)
    """
    acc = get_account(account)
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"]) as mailbox:
        folders = []
        for f in mailbox.folder.list():
            folders.append(f"• {f.name} {'(Flags: ' + ', '.join(f.flags) + ')' if f.flags else ''}")
    return f"Ordner für {acc['email']}:\n" + "\n".join(folders)


@mcp.tool()
def get_unread_emails(
    account: Optional[str] = None,
    folder: str = "INBOX",
    limit: int = 30,
    include_body: bool = False,
    max_body_length: int = 500,
) -> str:
    """
    Holt ungelesene E-Mails aus einem Postfach.
    
    Args:
        account: Name oder E-Mail des Kontos (optional, Standard: erstes Konto)
        folder: Ordner (Standard: INBOX)
        limit: Maximale Anzahl E-Mails (Standard: 30)
        include_body: Ob der E-Mail-Body mit angezeigt werden soll
        max_body_length: Maximale Länge des Body-Texts (Standard: 500 Zeichen)
    """
    acc = get_account(account)
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        messages = list(mailbox.fetch(AND(seen=False), limit=limit, reverse=True, mark_seen=False))

    if not messages:
        return f"Keine ungelesenen E-Mails in {acc['email']} / {folder}."
    
    results = []
    for msg in messages:
        results.append(format_email_summary(msg, include_body=include_body, max_body_length=max_body_length))
    
    return json.dumps({
        "account": acc["email"],
        "folder": folder,
        "unread_count": len(results),
        "emails": results
    }, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def get_recent_emails(
    account: Optional[str] = None,
    folder: str = "INBOX",
    limit: int = 20,
    days_back: int = 3,
    include_body: bool = False,
    max_body_length: int = 500,
) -> str:
    """
    Holt die neuesten E-Mails aus einem Postfach (gelesen und ungelesen).
    
    Args:
        account: Name oder E-Mail des Kontos
        folder: Ordner (Standard: INBOX)
        limit: Maximale Anzahl E-Mails (Standard: 20)
        days_back: Wie viele Tage zurückschauen (Standard: 3)
        include_body: Ob der E-Mail-Body mit angezeigt werden soll
        max_body_length: Maximale Länge des Body-Texts
    """
    acc = get_account(account)
    since_date = (datetime.now() - timedelta(days=days_back)).date()
    
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        messages = list(mailbox.fetch(AND(date_gte=since_date), limit=limit, reverse=True, mark_seen=False))

    if not messages:
        return f"Keine E-Mails in den letzten {days_back} Tagen in {acc['email']} / {folder}."
    
    results = []
    for msg in messages:
        results.append(format_email_summary(msg, include_body=include_body, max_body_length=max_body_length))
    
    return json.dumps({
        "account": acc["email"],
        "folder": folder,
        "count": len(results),
        "since": str(since_date),
        "emails": results
    }, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def read_email(
    uid: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
    mark_as_read: bool = False,
) -> str:
    """
    Liest eine einzelne E-Mail vollständig (inkl. Body und Attachments-Info).
    
    Args:
        uid: UID der E-Mail
        account: Name oder E-Mail des Kontos
        folder: Ordner
        mark_as_read: Ob die E-Mail als gelesen markiert werden soll
    """
    acc = get_account(account)
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        messages = list(mailbox.fetch(AND(uid=uid), mark_seen=mark_as_read))
    
    if not messages:
        return f"E-Mail mit UID {uid} nicht gefunden in {folder}."
    
    msg = messages[0]
    result = format_email_summary(msg, include_body=True, max_body_length=10000)
    
    # Add full headers for context
    result["reply_to"] = msg.reply_to if hasattr(msg, 'reply_to') else msg.from_
    result["message_id"] = msg.headers.get("message-id", [""])[0] if msg.headers else ""
    result["in_reply_to"] = msg.headers.get("in-reply-to", [""])[0] if msg.headers else ""
    
    return json.dumps(result, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def search_emails(
    query: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
    limit: int = 20,
    search_in: str = "all",
    include_body: bool = False,
) -> str:
    """
    Durchsucht E-Mails nach Stichwörtern.
    
    Args:
        query: Suchbegriff
        account: Name oder E-Mail des Kontos
        folder: Ordner (Standard: INBOX)
        limit: Maximale Anzahl Ergebnisse
        search_in: Wo suchen: 'subject', 'from', 'body', 'all' (Standard: all)
        include_body: Ob der Body mit angezeigt werden soll
    """
    acc = get_account(account)
    
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        if search_in == "subject":
            criteria = AND(subject=query)
        elif search_in == "from":
            criteria = AND(from_=query)
        elif search_in == "body":
            criteria = AND(body=query)
        else:  # all
            criteria = OR(subject=query, from_=query, body=query)
        
        messages = list(mailbox.fetch(criteria, limit=limit, reverse=True, mark_seen=False))

    if not messages:
        return f"Keine Ergebnisse für '{query}' in {acc['email']} / {folder}."
    
    results = [format_email_summary(msg, include_body=include_body) for msg in messages]
    
    return json.dumps({
        "account": acc["email"],
        "query": query,
        "count": len(results),
        "emails": results
    }, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def send_email(
    to: str,
    subject: str,
    body: str,
    account: Optional[str] = None,
    cc: Optional[str] = None,
    bcc: Optional[str] = None,
    reply_to_uid: Optional[str] = None,
    reply_folder: str = "INBOX",
    is_html: bool = False,
    attachment_paths: Optional[str] = None,
) -> str:
    """
    Sendet eine E-Mail über SMTP, optional mit Dateianhängen.

    Args:
        to: Empfänger (kommagetrennt für mehrere)
        subject: Betreff
        body: Nachrichtentext
        account: Name oder E-Mail des Kontos
        cc: CC-Empfänger (kommagetrennt)
        bcc: BCC-Empfänger (kommagetrennt)
        reply_to_uid: UID einer E-Mail, auf die geantwortet wird (setzt In-Reply-To Header)
        reply_folder: Ordner der Original-E-Mail (für reply_to_uid)
        is_html: Ob der Body HTML ist
        attachment_paths: Kommagetrennte Dateipfade für Anhänge (z.B. "/tmp/report.pdf, /tmp/image.png")
    """
    acc = get_account(account)

    # Handle reply threading
    in_reply_to = None
    references = None
    if reply_to_uid:
        with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=reply_folder) as mailbox:
            originals = list(mailbox.fetch(AND(uid=reply_to_uid), mark_seen=False))
            if originals:
                in_reply_to, references = get_reply_headers(originals[0])

    msg = build_email_message(
        acc,
        to=to,
        subject=subject,
        body=body,
        cc=cc,
        is_html=is_html,
        in_reply_to=in_reply_to,
        references=references,
    )

    # Attach local files
    attached = []
    if attachment_paths:
        attached = attach_local_files(msg, attachment_paths.split(","))

    # Send via SMTP
    refused = send_via_smtp(acc, msg, to, cc=cc, bcc=bcc)

    # Append sent copy to IMAP Sent folder (best-effort, never fail after SMTP succeeded)
    saved_sent = None
    try:
        saved_sent = append_to_imap_folder(
            acc,
            msg,
            "\\Sent",
            ["Sent", "INBOX.Sent", "Sent Messages", "Sent Items", "Gesendet"],
            ["\\Seen"],
            fallback_to_inbox=False,
        )
    except Exception as e:
        logger.warning(f"Could not save copy to Sent folder: {e}")

    # Mark original email as Answered + Seen (you actively replied)
    if reply_to_uid:
        try:
            with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=reply_folder) as mailbox:
                mailbox.flag(reply_to_uid, ["\\Answered", "\\Seen"], True)
        except Exception as e:
            logger.warning(f"Could not set \\Answered flag on {reply_to_uid}: {e}")

    result = {
        "status": "partial" if refused else "sent",
        "from": acc["email"],
        "to": to,
        "subject": subject,
        "cc": cc or "",
        "reply_to_uid": reply_to_uid or "",
        "message_id": msg["Message-ID"],
        "sent_folder": saved_sent or "",
        "attachments": attached,
        "timestamp": datetime.now().isoformat(),
    }
    if refused:
        result["refused_recipients"] = refused

    return json.dumps(result, ensure_ascii=False)


@mcp.tool()
def save_draft(
    to: str,
    subject: str,
    body: str,
    account: Optional[str] = None,
    cc: Optional[str] = None,
    reply_to_uid: Optional[str] = None,
    reply_folder: str = "INBOX",
    is_html: bool = False,
    attachment_paths: Optional[str] = None,
) -> str:
    """
    Speichert einen E-Mail-Entwurf im Drafts-Ordner (sichtbar in Spark), optional mit Anhängen.

    Args:
        to: Empfänger
        subject: Betreff
        body: Nachrichtentext
        account: Name oder E-Mail des Kontos
        cc: CC-Empfänger
        reply_to_uid: UID einer E-Mail, auf die geantwortet wird
        reply_folder: Ordner der Original-E-Mail
        is_html: Ob der Body HTML ist
        attachment_paths: Kommagetrennte Dateipfade für Anhänge
    """
    acc = get_account(account)

    in_reply_to = None
    references = None
    if reply_to_uid:
        with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=reply_folder) as mailbox:
            originals = list(mailbox.fetch(AND(uid=reply_to_uid), mark_seen=False))
            if originals:
                in_reply_to, references = get_reply_headers(originals[0])

    msg = build_email_message(
        acc,
        to=to,
        subject=subject,
        body=body,
        cc=cc,
        is_html=is_html,
        in_reply_to=in_reply_to,
        references=references,
    )

    # Attach local files
    attached = []
    if attachment_paths:
        attached = attach_local_files(msg, attachment_paths.split(","))

    # Save to Drafts folder via IMAP
    saved_to = append_to_imap_folder(
        acc,
        msg,
        "\\Drafts",
        ["Drafts", "INBOX.Drafts", "Draft", "Entwürfe"],
        ["\\Draft", "\\Seen"],
        fallback_to_inbox=True,
    )

    return json.dumps({
        "status": "draft_saved",
        "folder": saved_to,
        "from": acc["email"],
        "to": to,
        "subject": subject,
        "message_id": msg["Message-ID"],
        "attachments": attached,
    }, ensure_ascii=False)


@mcp.tool()
def move_email(
    uid: str,
    destination: str,
    account: Optional[str] = None,
    source_folder: str = "INBOX",
) -> str:
    """
    Verschiebt eine E-Mail in einen anderen Ordner (z.B. Trash, Archive).
    
    Args:
        uid: UID der E-Mail
        destination: Zielordner (z.B. 'Trash', 'Archive', 'Junk')
        account: Name oder E-Mail des Kontos
        source_folder: Quellordner (Standard: INBOX)
    """
    acc = get_account(account)
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=source_folder) as mailbox:
        mailbox.move(uid, destination)
    
    return json.dumps({
        "status": "moved",
        "uid": uid,
        "from_folder": source_folder,
        "to_folder": destination,
        "account": acc["email"]
    }, ensure_ascii=False)


@mcp.tool()
def delete_email(
    uid: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
) -> str:
    """
    Verschiebt eine E-Mail in den Papierkorb.
    
    Args:
        uid: UID der E-Mail
        account: Name oder E-Mail des Kontos
        folder: Quellordner
    """
    acc = get_account(account)
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        # Try common trash folder names
        trash_folders = ["Trash", "INBOX.Trash", "Deleted Messages", "Deleted", "Papierkorb"]
        moved = False
        for tf in trash_folders:
            try:
                mailbox.move(uid, tf)
                moved = True
                return json.dumps({"status": "deleted", "uid": uid, "moved_to": tf, "account": acc["email"]}, ensure_ascii=False)
            except Exception:
                continue
        
        if not moved:
            # Fallback: set Deleted flag
            mailbox.flag(uid, ["\\Deleted"], True)
            mailbox.expunge()
            return json.dumps({"status": "deleted_expunged", "uid": uid, "account": acc["email"]}, ensure_ascii=False)


@mcp.tool()
def mark_as_read(
    uids: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
) -> str:
    """
    Markiert E-Mails als gelesen.
    
    Args:
        uids: Kommagetrennte UIDs der E-Mails
        account: Name oder E-Mail des Kontos
        folder: Ordner
    """
    acc = get_account(account)
    uid_list = [u.strip() for u in uids.split(",")]
    
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        mailbox.flag(uid_list, ["\\Seen"], True)
    
    return json.dumps({
        "status": "marked_as_read",
        "uids": uid_list,
        "account": acc["email"]
    }, ensure_ascii=False)


@mcp.tool()
def mark_as_unread(
    uids: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
) -> str:
    """
    Markiert E-Mails als ungelesen.
    
    Args:
        uids: Kommagetrennte UIDs der E-Mails
        account: Name oder E-Mail des Kontos
        folder: Ordner
    """
    acc = get_account(account)
    uid_list = [u.strip() for u in uids.split(",")]
    
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        mailbox.flag(uid_list, ["\\Seen"], False)
    
    return json.dumps({
        "status": "marked_as_unread",
        "uids": uid_list,
        "account": acc["email"]
    }, ensure_ascii=False)


@mcp.tool()
def batch_delete_emails(
    uids: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
) -> str:
    """
    Löscht mehrere E-Mails auf einmal (verschiebt in Papierkorb).
    
    Args:
        uids: Kommagetrennte UIDs der E-Mails
        account: Name oder E-Mail des Kontos
        folder: Quellordner
    """
    acc = get_account(account)
    uid_list = [u.strip() for u in uids.split(",")]
    
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        trash_folders = ["Trash", "INBOX.Trash", "Deleted Messages", "Deleted", "Papierkorb"]
        for tf in trash_folders:
            try:
                mailbox.move(uid_list, tf)
                return json.dumps({
                    "status": "batch_deleted",
                    "count": len(uid_list),
                    "moved_to": tf,
                    "account": acc["email"]
                }, ensure_ascii=False)
            except Exception:
                continue
        
        # Fallback
        mailbox.flag(uid_list, ["\\Deleted"], True)
        mailbox.expunge()
        return json.dumps({
            "status": "batch_deleted_expunged",
            "count": len(uid_list),
            "account": acc["email"]
        }, ensure_ascii=False)


@mcp.tool()
def get_mailbox_stats(account: Optional[str] = None) -> str:
    """
    Zeigt Statistiken für ein Postfach: Ungelesene pro Ordner, Gesamtzahl.
    
    Args:
        account: Name oder E-Mail des Kontos
    """
    acc = get_account(account)
    stats = {"account": acc["email"], "folders": {}}
    
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"]) as mailbox:
        for f in mailbox.folder.list():
            try:
                status = mailbox.folder.status(f.name)
                stats["folders"][f.name] = {
                    "total": status.get("MESSAGES", 0),
                    "unseen": status.get("UNSEEN", 0),
                    "recent": status.get("RECENT", 0),
                }
            except Exception:
                stats["folders"][f.name] = {"error": "Zugriff nicht möglich"}
    
    return json.dumps(stats, ensure_ascii=False, indent=2)


@mcp.tool()
def get_all_unread_summary() -> str:
    """
    Holt eine Zusammenfassung aller ungelesenen E-Mails über ALLE konfigurierten Konten.
    Perfekt für den täglichen Morgen-Briefing.
    """
    config = load_config()
    summary = []
    
    for acc in config["accounts"]:
        try:
            with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"]) as mailbox:
                messages = list(mailbox.fetch(AND(seen=False), limit=50, reverse=True, mark_seen=False))
                
                account_summary = {
                    "account": acc["email"],
                    "name": acc["name"],
                    "unread_count": len(messages),
                    "emails": [format_email_summary(msg, include_body=True, max_body_length=300) for msg in messages]
                }
                summary.append(account_summary)
        except Exception as e:
            summary.append({
                "account": acc["email"],
                "name": acc["name"],
                "error": str(e)
            })
    
    return json.dumps(summary, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def get_unanswered_emails(
    account: Optional[str] = None,
    folder: str = "INBOX",
    limit: int = 30,
    days_back: int = 14,
    include_body: bool = False,
    max_body_length: int = 500,
) -> str:
    """
    Holt E-Mails, die noch NICHT beantwortet wurden (kein \\Answered-Flag).
    Perfekt um herauszufinden, welche E-Mails noch eine Antwort brauchen.

    Args:
        account: Name oder E-Mail des Kontos (optional, Standard: erstes Konto)
        folder: Ordner (Standard: INBOX)
        limit: Maximale Anzahl E-Mails (Standard: 30)
        days_back: Wie viele Tage zurückschauen (Standard: 14)
        include_body: Ob der E-Mail-Body mit angezeigt werden soll
        max_body_length: Maximale Länge des Body-Texts
    """
    acc = get_account(account)
    since_date = (datetime.now() - timedelta(days=days_back)).date()

    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        # Fetch emails that are NOT answered and within the date range
        messages = list(mailbox.fetch(
            AND(date_gte=since_date, answered=False),
            limit=limit, reverse=True, mark_seen=False
        ))

    if not messages:
        return f"Keine unbeantworteten E-Mails in den letzten {days_back} Tagen in {acc['email']} / {folder}."

    # Filter out emails sent BY this account (you don't need to reply to your own emails)
    own_email = acc["email"].lower()
    incoming = [m for m in messages if own_email not in (m.from_ or "").lower()]

    results = [format_email_summary(msg, include_body=include_body, max_body_length=max_body_length) for msg in incoming]

    return json.dumps({
        "account": acc["email"],
        "folder": folder,
        "unanswered_count": len(results),
        "days_back": days_back,
        "emails": results
    }, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def get_email_thread(
    uid: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
    include_body: bool = True,
    max_body_length: int = 2000,
) -> str:
    """
    Zeigt den gesamten Konversationsverlauf (Thread) einer E-Mail.
    Folgt In-Reply-To und References Headern, um alle zusammengehörenden E-Mails zu finden.

    Args:
        uid: UID einer E-Mail im Thread
        account: Name oder E-Mail des Kontos
        folder: Ordner (Standard: INBOX)
        include_body: Ob der Body jeder E-Mail angezeigt werden soll (Standard: ja)
        max_body_length: Maximale Länge des Body-Texts pro E-Mail
    """
    acc = get_account(account)

    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        # 1. Fetch the target email
        target_msgs = list(mailbox.fetch(AND(uid=uid), mark_seen=False))
        if not target_msgs:
            return f"E-Mail mit UID {uid} nicht gefunden in {folder}."

        target = target_msgs[0]
        target_msg_id = (target.headers.get("message-id", [""])[0] if target.headers else "").strip()
        references_raw = target.headers.get("references", [""])[0] if target.headers else ""
        in_reply_to = (target.headers.get("in-reply-to", [""])[0] if target.headers else "").strip()

        # Collect all message-IDs in this thread
        thread_msg_ids = set()
        if target_msg_id:
            thread_msg_ids.add(target_msg_id)
        if in_reply_to:
            thread_msg_ids.add(in_reply_to)
        if references_raw:
            # References header contains space-separated message-IDs
            for ref in references_raw.split():
                ref = ref.strip()
                if ref:
                    thread_msg_ids.add(ref)

        # 2. Also use subject-based matching as fallback (strip Re:/Fwd: prefixes)
        base_subject = re.sub(r'^(Re|Fwd|AW|WG|Aw|Wg):\s*', '', target.subject or '', flags=re.IGNORECASE).strip()

        # 3. Fetch all recent emails and match by message-ID or subject
        since_date = (datetime.now() - timedelta(days=60)).date()
        all_msgs = list(mailbox.fetch(AND(date_gte=since_date), mark_seen=False))

        thread_emails = []
        seen_uids = set()

        for msg in all_msgs:
            msg_id = (msg.headers.get("message-id", [""])[0] if msg.headers else "").strip()
            msg_refs = msg.headers.get("references", [""])[0] if msg.headers else ""
            msg_reply_to = (msg.headers.get("in-reply-to", [""])[0] if msg.headers else "").strip()
            msg_subject = re.sub(r'^(Re|Fwd|AW|WG|Aw|Wg):\s*', '', msg.subject or '', flags=re.IGNORECASE).strip()

            # Match by message-ID reference chain OR by base subject
            is_in_thread = False
            if msg_id and msg_id in thread_msg_ids:
                is_in_thread = True
            if msg_reply_to and msg_reply_to in thread_msg_ids:
                is_in_thread = True
            if msg_refs:
                for ref in msg_refs.split():
                    if ref.strip() in thread_msg_ids:
                        is_in_thread = True
                        break
            # Subject fallback (only if we have a meaningful subject)
            if not is_in_thread and base_subject and len(base_subject) > 5 and msg_subject == base_subject:
                is_in_thread = True

            if is_in_thread and msg.uid not in seen_uids:
                seen_uids.add(msg.uid)
                thread_emails.append(msg)
                # Expand the thread: add this message's IDs so we can find more
                if msg_id:
                    thread_msg_ids.add(msg_id)

    # Sort by date ascending (oldest first = conversation order)
    thread_emails.sort(key=lambda m: m.date or datetime.min)

    results = []
    for msg in thread_emails:
        summary = format_email_summary(msg, include_body=include_body, max_body_length=max_body_length)
        summary["is_target"] = msg.uid == uid
        results.append(summary)

    return json.dumps({
        "account": acc["email"],
        "folder": folder,
        "thread_subject": target.subject,
        "thread_length": len(results),
        "emails": results
    }, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def get_attachment(
    uid: str,
    filename: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
    save_to: Optional[str] = None,
) -> str:
    """
    Liest/speichert einen Anhang einer E-Mail. Gibt den Dateipfad zurück.
    Für Textdateien wird der Inhalt direkt zurückgegeben.

    Args:
        uid: UID der E-Mail
        filename: Name des Anhangs (exakt wie in der E-Mail angezeigt)
        account: Name oder E-Mail des Kontos
        folder: Ordner
        save_to: Optionaler Speicherpfad. Wenn leer, wird ein temp-Verzeichnis verwendet.
    """
    acc = get_account(account)
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        messages = list(mailbox.fetch(AND(uid=uid), mark_seen=False))

    if not messages:
        return f"E-Mail mit UID {uid} nicht gefunden in {folder}."

    msg = messages[0]
    target_att = None
    for att in msg.attachments:
        if att.filename == filename:
            target_att = att
            break

    if not target_att:
        available = [a.filename for a in msg.attachments]
        return json.dumps({
            "error": f"Anhang '{filename}' nicht gefunden.",
            "available_attachments": available
        }, ensure_ascii=False)

    # Determine save path
    if save_to:
        save_path = Path(save_to).expanduser().resolve()
        if save_path.is_dir():
            save_path = save_path / target_att.filename
    else:
        tmp_dir = Path(tempfile.mkdtemp(prefix="email_att_"))
        save_path = tmp_dir / target_att.filename

    save_path.parent.mkdir(parents=True, exist_ok=True)
    save_path.write_bytes(target_att.payload)

    result = {
        "status": "saved",
        "filename": target_att.filename,
        "content_type": target_att.content_type,
        "size_kb": round(len(target_att.payload) / 1024, 1),
        "saved_to": str(save_path),
    }

    # For text-based files, include content directly
    text_types = {"text/plain", "text/csv", "text/html", "text/xml", "application/json", "text/markdown"}
    text_extensions = {".txt", ".csv", ".json", ".xml", ".md", ".html", ".htm", ".log", ".yaml", ".yml", ".toml", ".ini", ".cfg"}
    if target_att.content_type in text_types or save_path.suffix.lower() in text_extensions:
        try:
            text_content = target_att.payload.decode("utf-8", errors="replace")
            if len(text_content) > 50000:
                text_content = text_content[:50000] + "\n\n[... gekürzt]"
            result["content"] = text_content
        except Exception:
            pass

    return json.dumps(result, ensure_ascii=False, indent=2)


@mcp.tool()
def list_attachments(
    uid: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
) -> str:
    """
    Zeigt alle Anhänge einer E-Mail mit Details (Name, Typ, Größe).

    Args:
        uid: UID der E-Mail
        account: Name oder E-Mail des Kontos
        folder: Ordner
    """
    acc = get_account(account)
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        messages = list(mailbox.fetch(AND(uid=uid), mark_seen=False))

    if not messages:
        return f"E-Mail mit UID {uid} nicht gefunden in {folder}."

    msg = messages[0]
    attachments = []
    for att in msg.attachments:
        attachments.append({
            "filename": att.filename,
            "content_type": att.content_type,
            "size_kb": round(len(att.payload) / 1024, 1),
        })

    return json.dumps({
        "uid": uid,
        "subject": msg.subject,
        "attachment_count": len(attachments),
        "attachments": attachments,
    }, ensure_ascii=False, indent=2)


@mcp.tool()
def save_all_attachments(
    uid: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
    save_to: Optional[str] = None,
) -> str:
    """
    Speichert ALLE Anhänge einer E-Mail auf die Festplatte.

    Args:
        uid: UID der E-Mail
        account: Name oder E-Mail des Kontos
        folder: Ordner
        save_to: Zielverzeichnis. Wenn leer, wird ein temp-Verzeichnis verwendet.
    """
    acc = get_account(account)
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        messages = list(mailbox.fetch(AND(uid=uid), mark_seen=False))

    if not messages:
        return f"E-Mail mit UID {uid} nicht gefunden in {folder}."

    msg = messages[0]
    if not msg.attachments:
        return json.dumps({"status": "no_attachments", "uid": uid}, ensure_ascii=False)

    if save_to:
        target_dir = Path(save_to).expanduser().resolve()
    else:
        target_dir = Path(tempfile.mkdtemp(prefix="email_att_"))

    target_dir.mkdir(parents=True, exist_ok=True)

    saved = []
    for att in msg.attachments:
        fpath = target_dir / (att.filename or "unnamed_attachment")
        # Handle duplicate filenames
        if fpath.exists():
            stem, suffix = fpath.stem, fpath.suffix
            counter = 1
            while fpath.exists():
                fpath = target_dir / f"{stem}_{counter}{suffix}"
                counter += 1
        fpath.write_bytes(att.payload)
        saved.append({
            "filename": att.filename,
            "saved_to": str(fpath),
            "size_kb": round(len(att.payload) / 1024, 1),
        })

    return json.dumps({
        "status": "saved",
        "uid": uid,
        "directory": str(target_dir),
        "count": len(saved),
        "files": saved,
    }, ensure_ascii=False, indent=2)


@mcp.tool()
def forward_email(
    uid: str,
    to: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
    comment: Optional[str] = None,
    cc: Optional[str] = None,
    bcc: Optional[str] = None,
    include_attachments: bool = True,
    additional_attachment_paths: Optional[str] = None,
) -> str:
    """
    Leitet eine E-Mail weiter, inklusive aller Anhänge.
    Der Originaltext wird als Zitat eingefügt.

    Args:
        uid: UID der weiterzuleitenden E-Mail
        to: Empfänger (kommagetrennt für mehrere)
        account: Name oder E-Mail des Kontos
        folder: Ordner der Original-E-Mail
        comment: Optionaler Kommentar, der über dem weitergeleiteten Text steht
        cc: CC-Empfänger (kommagetrennt)
        bcc: BCC-Empfänger (kommagetrennt)
        include_attachments: Ob die Original-Anhänge mitgesendet werden sollen (Standard: ja)
        additional_attachment_paths: Kommagetrennte Pfade für zusätzliche Anhänge
    """
    acc = get_account(account)

    # Fetch original email
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        messages = list(mailbox.fetch(AND(uid=uid), mark_seen=False))

    if not messages:
        return f"E-Mail mit UID {uid} nicht gefunden in {folder}."

    orig = messages[0]

    # Set References header for threading
    _, references = get_reply_headers(orig)

    # Build body with forwarded content
    orig_body = orig.text or ""
    if not orig_body and orig.html:
        orig_body = re.sub(r'<[^>]+>', '', orig.html)
        orig_body = re.sub(r'\s+', ' ', orig_body).strip()

    fwd_header = (
        f"---------- Weitergeleitete Nachricht ----------\n"
        f"Von: {orig.from_}\n"
        f"Datum: {orig.date}\n"
        f"Betreff: {orig.subject}\n"
        f"An: {', '.join(orig.to) if orig.to else ''}\n"
    )
    if orig.cc:
        fwd_header += f"Cc: {', '.join(orig.cc)}\n"
    fwd_header += "------------------------------------------------\n\n"

    body_parts = []
    if comment:
        body_parts.append(comment)
        body_parts.append("\n\n")
    body_parts.append(fwd_header)
    body_parts.append(orig_body)

    msg = build_email_message(
        acc,
        to=to,
        subject=f"Fwd: {orig.subject or '(kein Betreff)'}",
        body="".join(body_parts),
        cc=cc,
        is_html=False,
        references=references or None,
    )

    # Re-attach original attachments
    forwarded_attachments = []
    if include_attachments and orig.attachments:
        forwarded_attachments = attach_email_attachments(msg, orig.attachments)

    # Attach additional local files
    additional_attached = []
    if additional_attachment_paths:
        additional_attached = attach_local_files(msg, additional_attachment_paths.split(","))

    # Send via SMTP
    refused = send_via_smtp(acc, msg, to, cc=cc, bcc=bcc)

    # Append sent copy to IMAP Sent folder (best-effort, never fail after SMTP succeeded)
    saved_sent = None
    try:
        saved_sent = append_to_imap_folder(
            acc,
            msg,
            "\\Sent",
            ["Sent", "INBOX.Sent", "Sent Messages", "Sent Items", "Gesendet"],
            ["\\Seen"],
            fallback_to_inbox=False,
        )
    except Exception as e:
        logger.warning(f"Could not save forwarded copy to Sent folder: {e}")

    result = {
        "status": "partial" if refused else "forwarded",
        "from": acc["email"],
        "to": to,
        "subject": msg["Subject"],
        "cc": cc or "",
        "original_uid": uid,
        "original_from": orig.from_,
        "message_id": msg["Message-ID"],
        "sent_folder": saved_sent or "",
        "forwarded_attachments": forwarded_attachments,
        "additional_attachments": additional_attached,
        "timestamp": datetime.now().isoformat(),
    }
    if refused:
        result["refused_recipients"] = refused

    return json.dumps(result, ensure_ascii=False, indent=2)


# --- Conversation Tracking Tools ---

@mcp.tool()
def track_conversation(
    uid: str,
    account: Optional[str] = None,
    folder: str = "INBOX",
    waiting_for: Optional[str] = None,
    follow_up_days: int = 3,
    notes: Optional[str] = None,
    clickup_task_id: Optional[str] = None,
    priority: str = "normal",
) -> str:
    """
    Beginnt die Überwachung einer E-Mail-Konversation.
    Verfolgt, ob jemand antwortet, und erinnert an Follow-ups.

    Args:
        uid: UID der E-Mail, die den Thread startet/identifiziert
        account: Name oder E-Mail des Kontos
        folder: Ordner
        waiting_for: E-Mail-Adresse, von der eine Antwort erwartet wird (optional, wird automatisch ermittelt)
        follow_up_days: Nach wie vielen Tagen ohne Antwort nachfassen (Standard: 3)
        notes: Notizen zur Konversation (z.B. "Angebot gesendet, warte auf Rückmeldung")
        clickup_task_id: Verknüpfte ClickUp-Task-ID (optional)
        priority: Priorität: 'urgent', 'high', 'normal', 'low' (Standard: normal)
    """
    acc = get_account(account)

    # Fetch the email to get thread info
    with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"], initial_folder=folder) as mailbox:
        messages = list(mailbox.fetch(AND(uid=uid), mark_seen=False))

    if not messages:
        return f"E-Mail mit UID {uid} nicht gefunden in {folder}."

    msg = messages[0]
    own_email = acc["email"].lower()

    # Determine who we're waiting for
    if not waiting_for:
        if own_email in (msg.from_ or "").lower():
            # We sent this — we're waiting for the recipient to reply
            waiting_for = ", ".join(msg.to) if msg.to else ""
        else:
            # Someone sent this to us — after we reply, we'll wait for them
            waiting_for = msg.from_

    # Determine initial status
    if own_email in (msg.from_ or "").lower():
        status = "waiting_for_reply"
    else:
        status = "needs_our_reply"

    now = datetime.now()
    tracking_id = str(uuid.uuid4())[:8]

    conversation = {
        "id": tracking_id,
        "channel": "email",
        "account": acc["email"],
        "folder": folder,
        "subject": msg.subject or "(kein Betreff)",
        "contact": waiting_for,
        "contact_name": "",
        "contact_company": "",
        "contact_position": "",
        "whatsapp_jid": "",
        "thread_uid": uid,
        "last_message_uid": uid,
        "last_message_date": msg.date.isoformat() if msg.date else now.isoformat(),
        "last_message_from": msg.from_,
        "waiting_for_reply_from": waiting_for,
        "status": status,
        "follow_up_days": follow_up_days,
        "follow_up_date": (now + timedelta(days=follow_up_days)).strftime("%Y-%m-%d"),
        "clickup_task_id": clickup_task_id,
        "priority": priority,
        "category": "",
        "notes": notes or "",
        "follow_up_count": 0,
        "created_at": now.isoformat(),
        "updated_at": now.isoformat(),
    }

    tracking = load_tracking()
    tracking["conversations"][tracking_id] = conversation
    save_tracking(tracking)

    return json.dumps({
        "status": "tracking_started",
        "tracking_id": tracking_id,
        "conversation": conversation,
    }, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def untrack_conversation(
    tracking_id: str,
    reason: Optional[str] = None,
) -> str:
    """
    Beendet die Überwachung einer Konversation.

    Args:
        tracking_id: ID der getrackten Konversation
        reason: Optionaler Grund (z.B. "erledigt", "nicht mehr relevant")
    """
    tracking = load_tracking()
    if tracking_id not in tracking["conversations"]:
        return f"Konversation '{tracking_id}' nicht gefunden."

    conv = tracking["conversations"].pop(tracking_id)
    save_tracking(tracking)

    return json.dumps({
        "status": "tracking_stopped",
        "tracking_id": tracking_id,
        "subject": conv["subject"],
        "reason": reason or "manuell beendet",
    }, ensure_ascii=False)


@mcp.tool()
def get_tracked_conversations(
    status_filter: Optional[str] = None,
    account: Optional[str] = None,
) -> str:
    """
    Zeigt alle überwachten Konversationen mit ihrem aktuellen Status.

    Args:
        status_filter: Optional filtern nach Status: 'waiting_for_reply', 'needs_our_reply', 'follow_up_due', 'all' (Standard: all)
        account: Nur Konversationen dieses Accounts anzeigen
    """
    tracking = load_tracking()
    conversations = list(tracking["conversations"].values())

    if account:
        acc = get_account(account)
        conversations = [c for c in conversations if c["account"].lower() == acc["email"].lower()]

    today = datetime.now().strftime("%Y-%m-%d")

    # Enrich with follow-up status
    for conv in conversations:
        if conv["status"] == "waiting_for_reply" and conv.get("follow_up_date", "") <= today:
            conv["follow_up_due"] = True
        else:
            conv["follow_up_due"] = False

    if status_filter and status_filter != "all":
        if status_filter == "follow_up_due":
            conversations = [c for c in conversations if c.get("follow_up_due")]
        else:
            conversations = [c for c in conversations if c["status"] == status_filter]

    # Sort: follow-up due first, then by priority, then by date
    priority_order = {"urgent": 0, "high": 1, "normal": 2, "low": 3}
    conversations.sort(key=lambda c: (
        not c.get("follow_up_due", False),
        priority_order.get(c.get("priority", "normal"), 2),
        c.get("last_message_date", ""),
    ))

    return json.dumps({
        "total": len(conversations),
        "conversations": conversations,
    }, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def update_conversation(
    tracking_id: str,
    status: Optional[str] = None,
    notes: Optional[str] = None,
    clickup_task_id: Optional[str] = None,
    follow_up_days: Optional[int] = None,
    waiting_for: Optional[str] = None,
    priority: Optional[str] = None,
    last_message_uid: Optional[str] = None,
    contact_name: Optional[str] = None,
    contact_company: Optional[str] = None,
    contact_position: Optional[str] = None,
    whatsapp_jid: Optional[str] = None,
    category: Optional[str] = None,
) -> str:
    """
    Aktualisiert eine überwachte Konversation.

    Args:
        tracking_id: ID der getrackten Konversation
        status: Neuer Status: 'waiting_for_reply', 'needs_our_reply', 'follow_up_sent', 'resolved'
        notes: Aktualisierte Notizen
        clickup_task_id: ClickUp-Task-ID verknüpfen/aktualisieren
        follow_up_days: Follow-up-Zeitraum ändern (berechnet neues follow_up_date ab jetzt)
        waiting_for: Auf wen wird gewartet
        priority: Neue Priorität: 'urgent', 'high', 'normal', 'low'
        last_message_uid: UID der letzten Nachricht im Thread aktualisieren
        contact_name: Name des Kontakts
        contact_company: Unternehmen des Kontakts
        contact_position: Position/Titel des Kontakts
        whatsapp_jid: WhatsApp JID des Kontakts (zum Verknüpfen von Email + WhatsApp)
        category: Kategorie: 'investor', 'strategic-partner', 'lead-sales'
    """
    tracking = load_tracking()
    if tracking_id not in tracking["conversations"]:
        return f"Konversation '{tracking_id}' nicht gefunden."

    conv = tracking["conversations"][tracking_id]
    now = datetime.now()

    if status is not None:
        conv["status"] = status
    if notes is not None:
        conv["notes"] = notes
    if clickup_task_id is not None:
        conv["clickup_task_id"] = clickup_task_id
    if waiting_for is not None:
        conv["waiting_for_reply_from"] = waiting_for
    if priority is not None:
        conv["priority"] = priority
    if last_message_uid is not None:
        conv["last_message_uid"] = last_message_uid
    if contact_name is not None:
        conv["contact_name"] = contact_name
    if contact_company is not None:
        conv["contact_company"] = contact_company
    if contact_position is not None:
        conv["contact_position"] = contact_position
    if whatsapp_jid is not None:
        conv["whatsapp_jid"] = whatsapp_jid
    if category is not None:
        conv["category"] = category
    if follow_up_days is not None:
        conv["follow_up_days"] = follow_up_days
        conv["follow_up_date"] = (now + timedelta(days=follow_up_days)).strftime("%Y-%m-%d")

    # If status changed to follow_up_sent, bump follow-up date and count
    if status == "follow_up_sent":
        conv["follow_up_count"] = conv.get("follow_up_count", 0) + 1
        conv["follow_up_date"] = (now + timedelta(days=conv.get("follow_up_days", 3))).strftime("%Y-%m-%d")
        conv["status"] = "waiting_for_reply"  # back to waiting after sending follow-up

    # If resolved, clear follow-up date
    if status == "resolved":
        conv["follow_up_date"] = None

    conv["updated_at"] = now.isoformat()
    save_tracking(tracking)

    return json.dumps({
        "status": "updated",
        "tracking_id": tracking_id,
        "conversation": conv,
    }, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def check_followups(
    account: Optional[str] = None,
) -> str:
    """
    Prüft ALLE überwachten Konversationen gegen die Mailbox.
    Erkennt automatisch:
    - Konversationen, bei denen der Follow-up-Termin überschritten ist
    - Konversationen, bei denen eine neue Antwort eingegangen ist
    - Konversationen, die unsere Antwort brauchen
    Aktualisiert den Tracking-Status automatisch.

    Args:
        account: Nur einen bestimmten Account prüfen (optional)
    """
    tracking = load_tracking()
    conversations = list(tracking["conversations"].items())

    if account:
        acc = get_account(account)
        conversations = [(tid, c) for tid, c in conversations if c["account"].lower() == acc["email"].lower()]

    today = datetime.now().strftime("%Y-%m-%d")
    results = {
        "follow_up_due": [],
        "new_replies": [],
        "needs_our_reply": [],
        "on_track": [],
        "checked_at": datetime.now().isoformat(),
    }

    for tracking_id, conv in conversations:
        acc = get_account(conv["account"])
        own_email = acc["email"].lower()

        # Check mailbox for new messages in this thread
        try:
            with MailBox(acc["imap_host"], acc["imap_port"]).login(
                acc["username"], acc["password"], initial_folder=conv.get("folder", "INBOX")
            ) as mailbox:
                # Search for emails from/to the contact since last message
                last_date_str = conv.get("last_message_date", "")
                if last_date_str:
                    try:
                        last_date = datetime.fromisoformat(last_date_str).date() - timedelta(days=1)
                    except (ValueError, TypeError):
                        last_date = (datetime.now() - timedelta(days=14)).date()
                else:
                    last_date = (datetime.now() - timedelta(days=14)).date()

                contact = conv.get("contact", conv.get("waiting_for_reply_from", ""))
                if contact:
                    # Look for replies from the contact
                    try:
                        new_msgs = list(mailbox.fetch(
                            AND(date_gte=last_date, from_=contact.split(",")[0].strip()),
                            mark_seen=False
                        ))
                    except Exception:
                        new_msgs = []

                    # Check if any new message relates to this conversation (by subject)
                    base_subject = re.sub(
                        r'^(Re|Fwd|AW|WG|Aw|Wg):\s*', '',
                        conv["subject"], flags=re.IGNORECASE
                    ).strip().lower()

                    relevant_new = []
                    for m in new_msgs:
                        m_subject = re.sub(
                            r'^(Re|Fwd|AW|WG|Aw|Wg):\s*', '',
                            m.subject or '', flags=re.IGNORECASE
                        ).strip().lower()
                        if m_subject == base_subject and m.uid != conv.get("last_message_uid"):
                            relevant_new.append(m)

                    if relevant_new:
                        # New reply found! Update tracking
                        latest = max(relevant_new, key=lambda m: m.date or datetime.min)
                        conv["last_message_uid"] = latest.uid
                        conv["last_message_date"] = latest.date.isoformat() if latest.date else datetime.now().isoformat()
                        conv["last_message_from"] = latest.from_

                        if own_email in (latest.from_ or "").lower():
                            conv["status"] = "waiting_for_reply"
                            conv["follow_up_date"] = (datetime.now() + timedelta(days=conv.get("follow_up_days", 3))).strftime("%Y-%m-%d")
                        else:
                            conv["status"] = "needs_our_reply"

                        conv["updated_at"] = datetime.now().isoformat()
                        tracking["conversations"][tracking_id] = conv

                        results["new_replies"].append({
                            "tracking_id": tracking_id,
                            "subject": conv["subject"],
                            "from": latest.from_,
                            "date": latest.date.isoformat() if latest.date else "",
                            "new_status": conv["status"],
                            "clickup_task_id": conv.get("clickup_task_id"),
                        })
                        continue

        except Exception as e:
            logger.warning(f"Error checking mailbox for {tracking_id}: {e}")

        # No new reply — check status
        if conv["status"] == "needs_our_reply":
            results["needs_our_reply"].append({
                "tracking_id": tracking_id,
                "subject": conv["subject"],
                "contact": conv.get("contact"),
                "last_message_date": conv.get("last_message_date"),
                "priority": conv.get("priority"),
                "clickup_task_id": conv.get("clickup_task_id"),
                "notes": conv.get("notes"),
            })
        elif conv["status"] == "waiting_for_reply" and conv.get("follow_up_date", "") <= today:
            results["follow_up_due"].append({
                "tracking_id": tracking_id,
                "subject": conv["subject"],
                "contact": conv.get("waiting_for_reply_from"),
                "follow_up_date": conv.get("follow_up_date"),
                "follow_up_count": conv.get("follow_up_count", 0),
                "days_waiting": (datetime.now() - datetime.fromisoformat(conv.get("last_message_date", datetime.now().isoformat()))).days,
                "priority": conv.get("priority"),
                "clickup_task_id": conv.get("clickup_task_id"),
                "notes": conv.get("notes"),
            })
        else:
            results["on_track"].append({
                "tracking_id": tracking_id,
                "subject": conv["subject"],
                "status": conv["status"],
                "follow_up_date": conv.get("follow_up_date"),
            })

    save_tracking(tracking)

    return json.dumps(results, ensure_ascii=False, indent=2, default=str)


@mcp.tool()
def get_inbox_digest(
    account: Optional[str] = None,
    days_back: int = 3,
) -> str:
    """
    Erstellt einen vollständigen Inbox-Überblick für den täglichen Briefing.
    Kombiniert: neue ungelesene E-Mails, unbeantwortete E-Mails, getrackte Konversationen, fällige Follow-ups.
    Perfekt für den automatisierten Morgen-/Abend-Check.

    Args:
        account: Name oder E-Mail des Kontos (optional, Standard: alle Konten)
        days_back: Wie viele Tage zurückschauen für neue E-Mails (Standard: 3)
    """
    config = load_config()
    accounts = config["accounts"]

    if account:
        acc = get_account(account)
        accounts = [acc]

    digest = {
        "generated_at": datetime.now().isoformat(),
        "accounts": [],
    }

    for acc in accounts:
        account_digest = {
            "account": acc["email"],
            "name": acc["name"],
            "unread": [],
            "unanswered": [],
        }

        try:
            own_email = acc["email"].lower()
            since_date = (datetime.now() - timedelta(days=days_back)).date()

            with MailBox(acc["imap_host"], acc["imap_port"]).login(acc["username"], acc["password"]) as mailbox:
                # Unread emails
                unread = list(mailbox.fetch(AND(seen=False), limit=50, reverse=True, mark_seen=False))
                account_digest["unread_count"] = len(unread)
                for msg in unread[:20]:  # Cap detail at 20
                    account_digest["unread"].append(format_email_summary(msg, include_body=True, max_body_length=300))

                # Unanswered (received, not answered, last 14 days)
                unanswered_since = (datetime.now() - timedelta(days=14)).date()
                unanswered = list(mailbox.fetch(
                    AND(date_gte=unanswered_since, answered=False),
                    limit=30, reverse=True, mark_seen=False
                ))
                incoming_unanswered = [m for m in unanswered if own_email not in (m.from_ or "").lower()]
                account_digest["unanswered_count"] = len(incoming_unanswered)
                for msg in incoming_unanswered[:15]:
                    account_digest["unanswered"].append(format_email_summary(msg, include_body=True, max_body_length=200))

        except Exception as e:
            account_digest["error"] = str(e)

        digest["accounts"].append(account_digest)

    # Add tracked conversation status
    tracking = load_tracking()
    today = datetime.now().strftime("%Y-%m-%d")
    tracked = list(tracking["conversations"].values())

    if account:
        tracked = [c for c in tracked if c["account"].lower() == get_account(account)["email"].lower()]

    follow_up_due = [c for c in tracked if c["status"] == "waiting_for_reply" and c.get("follow_up_date", "") <= today]
    needs_reply = [c for c in tracked if c["status"] == "needs_our_reply"]
    waiting = [c for c in tracked if c["status"] == "waiting_for_reply" and c.get("follow_up_date", "") > today]

    digest["tracked_conversations"] = {
        "total": len(tracked),
        "follow_up_due": follow_up_due,
        "needs_our_reply": needs_reply,
        "waiting_on_track": waiting,
    }

    # Summary line
    total_unread = sum(a.get("unread_count", 0) for a in digest["accounts"])
    total_unanswered = sum(a.get("unanswered_count", 0) for a in digest["accounts"])
    digest["summary"] = {
        "total_unread": total_unread,
        "total_unanswered": total_unanswered,
        "tracked_total": len(tracked),
        "follow_ups_due": len(follow_up_due),
        "needs_our_reply": len(needs_reply),
        "action_required": total_unread > 0 or len(follow_up_due) > 0 or len(needs_reply) > 0,
    }

    return json.dumps(digest, ensure_ascii=False, indent=2, default=str)


# --- Run ---
if __name__ == "__main__":
    mcp.run(transport="stdio")
