"""Save the reports that arrive by email, through Microsoft Graph.

Signs in as an app with a certificate, so no user password is involved.
"""
import base64
import logging
import os
import re
from datetime import datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path

import config
import history
import reports

log = logging.getLogger("pipeline")
GRAPH = "https://graph.microsoft.com/v1.0"


def access_token():
    import msal  # Imported here, so that the folder step and the demo work without a mailbox
    from cryptography.hazmat.primitives.serialization import Encoding, NoEncryption, PrivateFormat, pkcs12

    missing = [name for name, value in config.SIGN_IN.items() if not value]
    if missing:
        raise RuntimeError("Missing .env settings: " + ", ".join(missing))
    s = config.SIGN_IN
    key, _, _ = pkcs12.load_key_and_certificates(Path(s["CERT_PATH"]).read_bytes(), s["CERT_PASSWORD"].encode())
    if key is None:
        raise RuntimeError("The certificate file has no private key")
    app = msal.ConfidentialClientApplication(
        s["CLIENT_ID"], authority=f"https://login.microsoftonline.com/{s['TENANT_ID']}",
        client_credential={"private_key": key.private_bytes(Encoding.PEM, PrivateFormat.PKCS8, NoEncryption()).decode(), "thumbprint": s["CERT_THUMBPRINT"]})
    result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in result:
        raise RuntimeError(result.get("error_description", "Sign-in failed"))
    return result["access_token"]


def graph_get(url, token, params=None):
    import requests

    response = requests.get(url, headers={"Authorization": f"Bearer {token}"}, params=params, timeout=60)
    response.raise_for_status()
    return response.json()


def graph_list(url, token, params):
    """Every item of a list, page by page."""
    while url:
        data = graph_get(url, token, params)
        yield from data.get("value", [])
        url, params = data.get("@odata.nextLink"), None  # The link already holds the parameters


def is_report(message):
    """The exact subject, with or without RE:, FW: or FWD: in front, and an attachment."""
    subject = re.sub(r"^(?:(?:re|fw|fwd)\s*:\s*)+", "", (message.get("subject") or "").strip(), flags=re.I)
    return subject.casefold() == config.TARGET_SUBJECT.casefold() and message.get("hasAttachments", False)


def save_attachment(message, attachment, token):
    name = attachment.get("name") or "attachment.xlsx"
    extension = Path(name).suffix.lower()
    if extension not in reports.EXCEL_TYPES or attachment.get("isInline") or history.attachment_done(attachment["id"]):
        return
    url = f"{GRAPH}/users/{config.SIGN_IN['MAILBOX_EMAIL']}/messages/{message['id']}/attachments/{attachment['id']}"
    content = base64.b64decode(graph_get(url, token)["contentBytes"])
    day = None
    try:
        headers, rows = reports.read_report(BytesIO(content))
        fingerprint = reports.data_hash(headers, rows)
        copy_of = reports.find_copy(fingerprint) or waiting_copy(fingerprint)
        if copy_of:  # The same report often comes twice, in a reply or a forward
            history.record_attachment(attachment["id"], name, f"Exact copy of {copy_of}, not saved")
            log.info("Not saved, exact copy of %s: %s", copy_of, name)
            return
        day = reports.name_by_date(headers, rows)
    except Exception:
        log.warning("%s cannot be read yet. The folder step reports why.", name)
    if day is None:
        day = f"{datetime.fromisoformat(message['receivedDateTime'].replace('Z', '+00:00')).astimezone():%d-%m-%Y}"
    config.RECEIVED_DIR.mkdir(parents=True, exist_ok=True)
    path = reports.free_path(day, extension)
    temp = path.with_suffix(".tmp")  # Another name first, so that a half-saved file is never imported
    temp.write_bytes(content)
    os.replace(temp, path)
    try:
        history.record_attachment(attachment["id"], name, f"Saved as {path.name}")
    except Exception:
        path.unlink()  # Not recorded, so the next run saves it again. Without this it would be there twice.
        raise
    log.info("Saved from email: %s as %s", name, path.name)


def waiting_copy(fingerprint):
    """The same data in a file that is in the folder but not imported yet."""
    if not config.RECEIVED_DIR.exists():
        return None
    for path in config.RECEIVED_DIR.glob("*.xls[xm]"):
        if path.name.startswith("~$") or history.file_done(path):
            continue
        try:
            if reports.data_hash(*reports.read_report(path)) == fingerprint:
                return path.name
        except Exception:
            continue
    return None


def save_reports_from_email():
    token = access_token()
    midnight = datetime.now().astimezone().replace(hour=0, minute=0, second=0, microsecond=0)
    since = (midnight - timedelta(days=config.LOOKBACK_DAYS)).astimezone(timezone.utc)
    inbox = f"{GRAPH}/users/{config.SIGN_IN['MAILBOX_EMAIL']}/mailFolders/inbox/messages"
    messages = [m for m in graph_list(inbox, token, {"$select": "id,subject,receivedDateTime,hasAttachments",
                                                     "$filter": f"receivedDateTime ge {since:%Y-%m-%dT%H:%M:%SZ}", "$top": 100}) if is_report(m)]
    log.info("Matching emails in the last %s days: %s", config.LOOKBACK_DAYS, len(messages))
    for message in sorted(messages, key=lambda m: m["receivedDateTime"]):  # Oldest first
        url = f"{GRAPH}/users/{config.SIGN_IN['MAILBOX_EMAIL']}/messages/{message['id']}/attachments"
        for attachment in graph_list(url, token, {"$select": "id,name,contentType,size,isInline", "$top": 100}):
            try:
                save_attachment(message, attachment, token)
            except Exception:
                log.exception("Attachment failed: %s", attachment.get("name"))
