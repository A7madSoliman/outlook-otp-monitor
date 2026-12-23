"""Mail fetchers in protocol order: GRAPH -> REST -> EWS -> IMAP -> POP3."""

from __future__ import annotations

import base64
import email
import imaplib
import poplib
import re
import xml.etree.ElementTree as ET
from email.header import decode_header
from typing import Any, Callable, Dict, List, Optional, Tuple

import requests

from src.extractor import strip_html

FALLBACK_ORDER = ("graph", "rest", "ews", "imap", "pop3")
MODE_LABELS = {
    "graph": "GRAPH",
    "rest": "REST",
    "ews": "EWS",
    "imap": "IMAP",
    "pop3": "POP3",
}

FetchResult = Tuple[Optional[List[Dict[str, Any]]], Optional[str]]


def decode_str(value: Optional[str]) -> str:
    """Decode RFC 2047 email header values into UTF-8 text."""
    if not value:
        return ""
    parts = decode_header(value)
    out = []
    for text, charset in parts:
        if isinstance(text, bytes):
            out.append(text.decode(charset or "utf-8", errors="replace"))
        else:
            out.append(str(text))
    return "".join(out)


def parse_email_bytes(raw_bytes: bytes, msg_id: str, folder: str) -> Dict[str, Any]:
    """Parse raw RFC 822 bytes into a normalized message dictionary."""
    msg_obj = email.message_from_bytes(raw_bytes)
    subject = decode_str(msg_obj.get("Subject", "(No Subject)"))
    plain_part, html_part = "", ""

    if msg_obj.is_multipart():
        for part in msg_obj.walk():
            ctype = part.get_content_type()
            payload = part.get_payload(decode=True)
            if not payload:
                continue
            dec = payload.decode(part.get_content_charset() or "utf-8", errors="replace")
            if ctype == "text/plain" and not plain_part:
                plain_part = dec
            elif ctype == "text/html" and not html_part:
                html_part = dec
    else:
        payload = msg_obj.get_payload(decode=True)
        if payload:
            dec = payload.decode(msg_obj.get_content_charset() or "utf-8", errors="replace")
            if msg_obj.get_content_type() == "text/html":
                html_part = dec
            else:
                plain_part = dec

    snippet = plain_part.strip() if plain_part else strip_html(html_part)
    preview = re.sub(r"\s+", " ", snippet[:280])
    return {
        "id": msg_id,
        "folder": folder,
        "subject": subject,
        "preview": preview,
        "raw_body": plain_part + "\n" + html_part,
    }


def xml_escape_attr(value: Optional[str]) -> str:
    """Escape XML attribute characters for EWS SOAP requests."""
    return (
        (value or "")
        .replace("&", "&amp;")
        .replace('"', "&quot;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def local_tag(tag: str) -> str:
    """Strip XML namespace prefix from an ElementTree tag."""
    return tag.split("}", 1)[-1] if "}" in tag else tag


def graph_fetch(acc: Dict[str, Any], limit: int = 3) -> FetchResult:
    """Fetch recent messages via Microsoft Graph v1.0 API."""
    url = (
        f"https://graph.microsoft.com/v1.0/me/messages"
        f"?$top={limit}&$select=id,subject,bodyPreview,body"
    )
    headers = {"Authorization": f"Bearer {acc['access_token']}"}
    try:
        res = requests.get(url, headers=headers, timeout=15)
        if res.status_code != 200:
            return (None, f"HTTP {res.status_code}")
        msgs = []
        for item in res.json().get("value", []):
            body_html = item.get("body", {}).get("content", "")
            preview = item.get("bodyPreview", "") or strip_html(body_html)[:280]
            msgs.append(
                {
                    "id": item["id"],
                    "folder": "Graph-API",
                    "subject": item.get("subject", "(No Subject)"),
                    "preview": re.sub(r"\s+", " ", preview).strip(),
                    "raw_body": body_html + "\n" + preview,
                }
            )
        return (msgs, None)
    except Exception as exc:
        return (None, str(exc))


def rest_fetch(acc: Dict[str, Any], limit: int = 3) -> FetchResult:
    """Fetch recent messages via Outlook REST v2.0 API."""
    base = acc.get("rest_base", "https://outlook.office.com")
    url = f"{base}/api/v2.0/me/messages?$top={limit}&$select=Id,Subject,BodyPreview,Body"
    headers = {
        "Authorization": f"Bearer {acc['access_token']}",
        "Accept": "application/json",
    }
    try:
        res = requests.get(url, headers=headers, timeout=15)
        if res.status_code != 200:
            return (None, f"HTTP {res.status_code}")
        msgs = []
        for item in res.json().get("value", []):
            body_obj = item.get("Body") or item.get("body") or {}
            body_html = body_obj.get("Content") or body_obj.get("content") or ""
            preview = (
                item.get("BodyPreview")
                or item.get("bodyPreview")
                or strip_html(body_html)[:280]
            )
            msgs.append(
                {
                    "id": item.get("Id") or item.get("id"),
                    "folder": "Outlook-REST",
                    "subject": item.get("Subject") or item.get("subject") or "(No Subject)",
                    "preview": re.sub(r"\s+", " ", preview).strip(),
                    "raw_body": body_html + "\n" + preview,
                }
            )
        return (msgs, None)
    except Exception as exc:
        return (None, str(exc))


def ews_fetch(acc: Dict[str, Any], limit: int = 3) -> FetchResult:
    """Fetch recent messages via Exchange Web Services (EWS)."""
    url = "https://outlook.office365.com/EWS/Exchange.asmx"
    headers = {
        "Authorization": f"Bearer {acc['access_token']}",
        "Content-Type": "text/xml; charset=utf-8",
    }
    msgs: List[Dict[str, Any]] = []
    try:
        for folder_id in ("inbox", "junkemail"):
            find_xml = (
                '<?xml version="1.0" encoding="utf-8"?>\n'
                '<soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"\n'
                '               xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"\n'
                '               xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">\n'
                '  <soap:Header><t:RequestServerVersion Version="Exchange2013_SP1"/></soap:Header>\n'
                "  <soap:Body>\n"
                '    <m:FindItem Traversal="Shallow">\n'
                "      <m:ItemShape><t:BaseShape>IdOnly</t:BaseShape></m:ItemShape>\n"
                f'      <m:IndexedPageItemView MaxEntriesReturned="{limit}" Offset="0" BasePoint="Beginning"/>\n'
                '      <m:SortOrder><t:FieldOrder Order="Descending">'
                '<t:FieldURI FieldURI="item:DateTimeReceived"/></t:FieldOrder></m:SortOrder>\n'
                f'      <m:ParentFolderIds><t:DistinguishedFolderId Id="{folder_id}"/></m:ParentFolderIds>\n'
                "    </m:FindItem>\n"
                "  </soap:Body>\n"
                "</soap:Envelope>"
            )
            res = requests.post(url, data=find_xml.encode("utf-8"), headers=headers, timeout=15)
            if res.status_code != 200:
                if folder_id == "inbox":
                    return (None, f"HTTP {res.status_code}")
                continue
            root = ET.fromstring(res.content)
            item_ids = [
                (el.attrib["Id"], el.attrib.get("ChangeKey", ""))
                for el in root.iter()
                if local_tag(el.tag) == "ItemId" and el.attrib.get("Id")
            ]
            if not item_ids:
                continue
            ids_xml = "".join(
                f'<t:ItemId Id="{xml_escape_attr(item_id)}"'
                + (f' ChangeKey="{xml_escape_attr(ck)}"' if ck else "")
                + "/>"
                for item_id, ck in item_ids
            )
            get_xml = (
                '<?xml version="1.0" encoding="utf-8"?>\n'
                '<soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"\n'
                '               xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"\n'
                '               xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">\n'
                '  <soap:Header><t:RequestServerVersion Version="Exchange2013_SP1"/></soap:Header>\n'
                "  <soap:Body>\n"
                "    <m:GetItem>\n"
                "      <m:ItemShape><t:BaseShape>Default</t:BaseShape><t:BodyType>Best</t:BodyType></m:ItemShape>\n"
                f"      <m:ItemIds>{ids_xml}</m:ItemIds>\n"
                "    </m:GetItem>\n"
                "  </soap:Body>\n"
                "</soap:Envelope>"
            )
            g_res = requests.post(url, data=get_xml.encode("utf-8"), headers=headers, timeout=15)
            if g_res.status_code != 200:
                continue
            for el in ET.fromstring(g_res.content).iter():
                if local_tag(el.tag) != "Message":
                    continue
                m_id, subject, body_raw = "", "(No Subject)", ""
                for child in el:
                    ct = local_tag(child.tag)
                    if ct == "ItemId":
                        m_id = child.attrib.get("Id", "")
                    elif ct == "Subject" and child.text:
                        subject = child.text
                    elif ct == "Body" and child.text:
                        body_raw = child.text
                if not m_id:
                    continue
                msgs.append(
                    {
                        "id": f"EWS:{m_id}",
                        "folder": folder_id,
                        "subject": subject,
                        "preview": re.sub(r"\s+", " ", strip_html(body_raw)[:280]),
                        "raw_body": body_raw,
                    }
                )
    except Exception as exc:
        return (None, str(exc))
    return (msgs, None)


def imap_fetch(acc: Dict[str, Any], limit: int = 3) -> FetchResult:
    """Fetch recent messages over IMAP SSL using XOAUTH2."""
    msgs: List[Dict[str, Any]] = []
    mail = None
    host = acc.get("imap_host", "outlook.office365.com")
    try:
        mail = imaplib.IMAP4_SSL(host, 993, timeout=15)
        auth_bytes = f"user={acc['email']}\x01auth=Bearer {acc['access_token']}\x01\x01".encode(
            "utf-8"
        )
        sent = [False]

        def auth_cb(_resp: bytes) -> bytes:
            if not sent[0]:
                sent[0] = True
                return auth_bytes
            return b""

        mail.authenticate("XOAUTH2", auth_cb)
        inbox_ok = False
        for folder in ("INBOX", "Junk", '"Junk Email"'):
            status, _ = mail.select(folder, readonly=True)
            if status != "OK":
                continue
            if folder == "INBOX":
                inbox_ok = True
            status, data = mail.uid("search", None, "ALL")
            if status != "OK" or not data or not data[0]:
                continue
            for uid in reversed(data[0].split()[-limit:]):
                status, msg_data = mail.uid("fetch", uid, "(RFC822)")
                if status != "OK" or not msg_data or not isinstance(msg_data[0], tuple):
                    continue
                msgs.append(
                    parse_email_bytes(
                        msg_data[0][1],
                        f"IMAP:{folder}:{uid.decode()}",
                        folder.strip('"'),
                    )
                )
        if not inbox_ok:
            return (None, "INBOX unavailable")
        return (msgs, None)
    except Exception as exc:
        return (None, str(exc))
    finally:
        if mail:
            try:
                mail.logout()
            except Exception:
                pass


def pop_fetch(acc: Dict[str, Any], limit: int = 3) -> FetchResult:
    """Fetch recent messages over POP3 SSL using XOAUTH2."""
    msgs: List[Dict[str, Any]] = []
    pop = None
    try:
        pop = poplib.POP3_SSL("outlook.office365.com", 995, timeout=15)
        auth_str = f"user={acc['email']}\x01auth=Bearer {acc['access_token']}\x01\x01"
        b64_auth = base64.b64encode(auth_str.encode("utf-8")).decode("ascii")
        pop._shortcmd("AUTH XOAUTH2")
        pop._shortcmd(b64_auth)
        _, items, _ = pop.list()
        total = len(items)
        if total == 0:
            return ([], None)
        for num in range(total, max(1, total - limit + 1) - 1, -1):
            try:
                msg_id = f"POP3:{pop.uidl(num).decode('utf-8', errors='replace')}"
            except Exception:
                msg_id = f"POP3:{num}"
            raw_bytes = b"\r\n".join(pop.retr(num)[1])
            msgs.append(parse_email_bytes(raw_bytes, msg_id, "POP3"))
        return (msgs, None)
    except Exception as exc:
        return (None, str(exc))
    finally:
        if pop:
            try:
                pop.quit()
            except Exception:
                pass


FETCHERS: Dict[str, Callable[[Dict[str, Any], int], FetchResult]] = {
    "graph": graph_fetch,
    "rest": rest_fetch,
    "ews": ews_fetch,
    "imap": imap_fetch,
    "pop3": pop_fetch,
}


def try_mode_fetch(mode: str, acc: Dict[str, Any], limit: int = 5) -> FetchResult:
    """Attempt fetching with a given protocol mode (including host fallbacks)."""
    if mode == "graph":
        return graph_fetch(acc, limit=limit)
    if mode == "rest":
        last_err: Optional[str] = "REST fetch failed"
        for base in ("https://outlook.office.com", "https://outlook.live.com"):
            acc["rest_base"] = base
            msgs, err = rest_fetch(acc, limit=limit)
            if err is None:
                return (msgs, None)
            last_err = err
        return (None, last_err)
    if mode == "ews":
        return ews_fetch(acc, limit=limit)
    if mode == "imap":
        last_err = "IMAP fetch failed"
        for host in ("outlook.office365.com", "outlook.live.com"):
            acc["imap_host"] = host
            msgs, err = imap_fetch(acc, limit=limit)
            if err is None:
                return (msgs, None)
            last_err = err
        return (None, last_err)
    if mode == "pop3":
        return pop_fetch(acc, limit=limit)
    return (None, f"Unknown mode: {mode}")
