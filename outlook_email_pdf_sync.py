#!/usr/bin/env python3
"""
Outlook Email PDF Sync
Pulls emails from Outlook via Microsoft Graph API, converts them to PDF,
and uploads to OneDrive and Google Drive.

Requirements:
    pip install msal requests google-auth google-auth-oauthlib google-api-python-client weasyprint

Setup:
    1. Register an app in Azure AD (portal.azure.com > App registrations)
       - Redirect URI: http://localhost:8400
       - API Permissions: Mail.Read, Files.ReadWrite (delegated)
    2. Create a Google Cloud project and enable the Drive API
       - Create OAuth 2.0 credentials (Desktop app)
       - Download client_secrets.json
    3. Copy .env.example to .env and fill in your values
"""

import os
import re
import json
import logging
import argparse
from pathlib import Path
from datetime import datetime, timezone
from typing import Optional
from html import escape as html_escape

import msal
import requests
from weasyprint import HTML

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

CONFIG_DIR = Path.home() / ".outlook_pdf_sync"
CONFIG_DIR.mkdir(exist_ok=True)

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
GRAPH_SCOPES = ["Mail.Read", "Files.ReadWrite"]


# ---------------------------------------------------------------------------
# Microsoft Graph helpers
# ---------------------------------------------------------------------------

def _build_msal_app(client_id: str, tenant_id: str) -> msal.PublicClientApplication:
    authority = f"https://login.microsoftonline.com/{tenant_id}"
    cache_path = CONFIG_DIR / "msal_token_cache.json"
    cache = msal.SerializableTokenCache()
    if cache_path.exists():
        cache.deserialize(cache_path.read_text())

    app = msal.PublicClientApplication(
        client_id, authority=authority, token_cache=cache,
    )

    def _persist():
        if cache.has_state_changed:
            cache_path.write_text(cache.serialize())

    app._persist = _persist
    return app


def get_graph_token(client_id: str, tenant_id: str) -> str:
    app = _build_msal_app(client_id, tenant_id)
    accounts = app.get_accounts()

    result = None
    if accounts:
        result = app.acquire_token_silent(GRAPH_SCOPES, account=accounts[0])

    if not result or "access_token" not in result:
        log.info("No cached token — launching interactive login …")
        result = app.acquire_token_interactive(
            GRAPH_SCOPES,
            port=8400,
            prompt="select_account",
        )

    app._persist()

    if "access_token" not in result:
        raise RuntimeError(f"Auth failed: {result.get('error_description', result)}")

    return result["access_token"]


def graph_get(token: str, url: str, params: Optional[dict] = None) -> dict:
    headers = {"Authorization": f"Bearer {token}"}
    resp = requests.get(url, headers=headers, params=params, timeout=30)
    resp.raise_for_status()
    return resp.json()


def graph_put(token: str, url: str, data: bytes, content_type: str = "application/pdf"):
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": content_type,
    }
    resp = requests.put(url, headers=headers, data=data, timeout=60)
    resp.raise_for_status()
    return resp.json()


# ---------------------------------------------------------------------------
# Google Drive helpers
# ---------------------------------------------------------------------------

def get_gdrive_service():
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from google.auth.transport.requests import Request
    from googleapiclient.discovery import build

    gdrive_scopes = ["https://www.googleapis.com/auth/drive.file"]
    creds = None
    token_path = CONFIG_DIR / "gdrive_token.json"
    secrets_path = CONFIG_DIR / "client_secrets.json"

    if token_path.exists():
        creds = Credentials.from_authorized_user_file(str(token_path), gdrive_scopes)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not secrets_path.exists():
                raise FileNotFoundError(
                    f"Place your Google OAuth client_secrets.json at {secrets_path}"
                )
            flow = InstalledAppFlow.from_client_secrets_file(str(secrets_path), gdrive_scopes)
            creds = flow.run_local_server(port=8401)

        token_path.write_text(creds.to_json())

    return build("drive", "v3", credentials=creds)


def upload_to_gdrive(service, file_path: Path, folder_id: Optional[str] = None) -> str:
    from googleapiclient.http import MediaFileUpload

    metadata = {"name": file_path.name, "mimeType": "application/pdf"}
    if folder_id:
        metadata["parents"] = [folder_id]

    media = MediaFileUpload(str(file_path), mimetype="application/pdf")
    created = service.files().create(
        body=metadata, media_body=media, fields="id,webViewLink",
    ).execute()

    return created.get("webViewLink", created["id"])


# ---------------------------------------------------------------------------
# Email → PDF
# ---------------------------------------------------------------------------

_PDF_TEMPLATE = """\
<!doctype html>
<html>
<head><meta charset="utf-8">
<style>
  body {{ font-family: Segoe UI, Arial, sans-serif; margin: 2cm; color: #222; }}
  .header {{ border-bottom: 2px solid #0078d4; padding-bottom: .6em; margin-bottom: 1em; }}
  .field {{ margin: .15em 0; font-size: .9em; }}
  .label {{ font-weight: 600; color: #555; }}
  .subject {{ font-size: 1.2em; font-weight: 700; margin: .4em 0; }}
  .body {{ margin-top: 1.2em; line-height: 1.5; }}
  .attachment {{ background: #f3f3f3; padding: .4em .7em; border-radius: 4px;
                 display: inline-block; margin: .2em .3em .2em 0; font-size: .85em; }}
</style></head>
<body>
<div class="header">
  <div class="subject">{subject}</div>
  <div class="field"><span class="label">From:</span> {sender}</div>
  <div class="field"><span class="label">To:</span> {recipients}</div>
  <div class="field"><span class="label">Date:</span> {date}</div>
</div>
{attachments_html}
<div class="body">{body}</div>
</body></html>
"""


def email_to_pdf(msg: dict, output_path: Path) -> Path:
    subject = html_escape(msg.get("subject", "(no subject)"))
    sender = html_escape(
        msg.get("from", {}).get("emailAddress", {}).get("address", "unknown")
    )
    recipients = ", ".join(
        html_escape(r["emailAddress"]["address"])
        for r in msg.get("toRecipients", [])
    )
    received = msg.get("receivedDateTime", "")
    if received:
        dt = datetime.fromisoformat(received.replace("Z", "+00:00"))
        date_str = dt.strftime("%B %d, %Y  %I:%M %p %Z")
    else:
        date_str = "unknown"

    body_content = msg.get("body", {}).get("content", "")
    body_type = msg.get("body", {}).get("contentType", "text")
    if body_type.lower() == "text":
        body_content = f"<pre>{html_escape(body_content)}</pre>"

    attachments = msg.get("attachments", [])
    if attachments:
        att_items = "".join(
            f'<span class="attachment">{html_escape(a.get("name", "file"))}</span>'
            for a in attachments
        )
        attachments_html = f'<div class="field"><span class="label">Attachments:</span> {att_items}</div>'
    else:
        attachments_html = ""

    html_str = _PDF_TEMPLATE.format(
        subject=subject,
        sender=sender,
        recipients=recipients,
        date=date_str,
        attachments_html=attachments_html,
        body=body_content,
    )

    HTML(string=html_str).write_pdf(str(output_path))
    return output_path


# ---------------------------------------------------------------------------
# Filename helper
# ---------------------------------------------------------------------------

def safe_filename(subject: str, received: str) -> str:
    clean = re.sub(r"[^\w\s-]", "", subject)
    clean = re.sub(r"[-\s]+", "_", clean).strip("_")[:60]
    if received:
        dt = datetime.fromisoformat(received.replace("Z", "+00:00"))
        date_part = dt.strftime("%Y-%m-%d")
    else:
        date_part = datetime.now().strftime("%Y-%m-%d")
    return f"{clean}_{date_part}.pdf"


# ---------------------------------------------------------------------------
# Main sync
# ---------------------------------------------------------------------------

def sync(
    client_id: str,
    tenant_id: str,
    search_query: str,
    output_dir: Path,
    onedrive_folder: str,
    gdrive_folder_id: Optional[str],
    max_emails: int,
    skip_gdrive: bool,
    skip_onedrive: bool,
):
    output_dir.mkdir(parents=True, exist_ok=True)

    # --- Authenticate Microsoft ---
    log.info("Authenticating with Microsoft …")
    token = get_graph_token(client_id, tenant_id)

    # --- Authenticate Google (if needed) ---
    gdrive_svc = None
    if not skip_gdrive:
        log.info("Authenticating with Google Drive …")
        gdrive_svc = get_gdrive_service()

    # --- Search emails ---
    log.info("Searching Outlook for: %s", search_query)
    url = f"{GRAPH_BASE}/me/messages"
    params = {
        "$search": f'"{search_query}"',
        "$top": str(max_emails),
        "$select": "id,subject,from,toRecipients,receivedDateTime,body,hasAttachments",
        "$orderby": "receivedDateTime desc",
    }
    data = graph_get(token, url, params)
    messages = data.get("value", [])
    log.info("Found %d emails", len(messages))

    if not messages:
        log.info("Nothing to process.")
        return

    processed = 0
    for msg in messages:
        subject = msg.get("subject", "(no subject)")
        received = msg.get("receivedDateTime", "")
        log.info("Processing: %s", subject[:70])

        # Fetch attachments list if present
        if msg.get("hasAttachments"):
            att_url = f"{GRAPH_BASE}/me/messages/{msg['id']}/attachments"
            att_data = graph_get(token, att_url, {"$select": "name,contentType,size"})
            msg["attachments"] = att_data.get("value", [])

        # Generate PDF locally
        filename = safe_filename(subject, received)
        local_path = output_dir / filename
        try:
            email_to_pdf(msg, local_path)
            log.info("  PDF saved locally: %s", local_path)
        except Exception as exc:
            log.error("  PDF generation failed: %s", exc)
            continue

        pdf_bytes = local_path.read_bytes()

        # Upload to OneDrive
        if not skip_onedrive:
            try:
                onedrive_path = f"{onedrive_folder}/{filename}".lstrip("/")
                upload_url = (
                    f"{GRAPH_BASE}/me/drive/root:/{onedrive_path}:/content"
                )
                result = graph_put(token, upload_url, pdf_bytes)
                log.info("  Uploaded to OneDrive: %s", result.get("webUrl", "ok"))
            except Exception as exc:
                log.error("  OneDrive upload failed: %s", exc)

        # Upload to Google Drive
        if gdrive_svc:
            try:
                link = upload_to_gdrive(gdrive_svc, local_path, gdrive_folder_id)
                log.info("  Uploaded to Google Drive: %s", link)
            except Exception as exc:
                log.error("  Google Drive upload failed: %s", exc)

        processed += 1

    log.info("Done — %d/%d emails processed.", processed, len(messages))


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def _load_env():
    env_file = Path(".env")
    if not env_file.exists():
        return
    for line in env_file.read_text().splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, val = line.partition("=")
        os.environ.setdefault(key.strip(), val.strip().strip('"').strip("'"))


def main():
    _load_env()

    parser = argparse.ArgumentParser(
        description="Outlook Email → PDF → OneDrive & Google Drive sync",
    )
    parser.add_argument(
        "--search", default="SecureMessageATT",
        help="Outlook search query (default: SecureMessageATT)",
    )
    parser.add_argument(
        "--output-dir", default="./email_pdfs",
        help="Local directory for PDFs (default: ./email_pdfs)",
    )
    parser.add_argument(
        "--onedrive-folder", default="Email PDFs",
        help='OneDrive folder path (default: "Email PDFs")',
    )
    parser.add_argument(
        "--gdrive-folder-id", default=None,
        help="Google Drive folder ID to upload into (default: root)",
    )
    parser.add_argument(
        "--max-emails", type=int, default=25,
        help="Max emails to process (default: 25)",
    )
    parser.add_argument("--skip-gdrive", action="store_true", help="Skip Google Drive upload")
    parser.add_argument("--skip-onedrive", action="store_true", help="Skip OneDrive upload")
    args = parser.parse_args()

    client_id = os.environ.get("AZURE_CLIENT_ID", "")
    tenant_id = os.environ.get("AZURE_TENANT_ID", "")
    if not client_id or not tenant_id:
        parser.error(
            "Set AZURE_CLIENT_ID and AZURE_TENANT_ID in your .env file or environment."
        )

    sync(
        client_id=client_id,
        tenant_id=tenant_id,
        search_query=args.search,
        output_dir=Path(args.output_dir),
        onedrive_folder=args.onedrive_folder,
        gdrive_folder_id=args.gdrive_folder_id,
        max_emails=args.max_emails,
        skip_gdrive=args.skip_gdrive,
        skip_onedrive=args.skip_onedrive,
    )


if __name__ == "__main__":
    main()
