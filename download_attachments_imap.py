#!/usr/bin/env python3
"""
Microsoft 365 IMAP Email Attachment Downloader (Alternative / App Password method)

Connects to Microsoft 365 via IMAP (outlook.office365.com) using credentials
(e.g., App Password or standard IMAP credentials if enabled on tenant).
Downloads email attachments matching sender and topic keyword to 'attachment_HTML'.

Supports secrets from Azure Key Vault and local .env.
"""

import os
import re
import sys
import email
import logging
import argparse
import imaplib
from datetime import datetime
from email.header import decode_header
from pathlib import Path
from typing import Optional, List, Tuple

from config import SecretManager, secrets

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("m365_imap_downloader")

IMAP_SERVER = "outlook.office365.com"
IMAP_PORT = 993


def sanitize_filename(name: str, max_length: int = 120) -> str:
    """Sanitizes a string to be safely used as a filename."""
    if not name:
        return "No_Subject"
    sanitized = re.sub(r'[\\/*?:"<>|\r\n\t]', "_", name)
    sanitized = re.sub(r"[\s_]+", "_", sanitized).strip("._ ")
    sanitized = sanitized if sanitized else "No_Subject"
    return sanitized[:max_length]


def decode_str(header_value: Optional[str]) -> str:
    """Decodes MIME encoded header strings into standard python unicode string."""
    if not header_value:
        return ""
    decoded_fragments = decode_header(header_value)
    result = []
    for fragment, encoding in decoded_fragments:
        if isinstance(fragment, bytes):
            result.append(fragment.decode(encoding or "utf-8", errors="replace"))
        else:
            result.append(str(fragment))
    return "".join(result)


def download_attachments_imap(
    user_email: str,
    password: str,
    target_sender: str,
    subject_keyword: str,
    output_dir: str,
    mailbox_folder: str = "INBOX",
    date_format: str = "%Y-%m-%d",
) -> int:
    """Connects to M365 via IMAP and downloads matching attachments."""
    out_path = Path(output_dir)
    out_path.mkdir(parents=True, exist_ok=True)

    logger.info(f"Connecting to IMAP server {IMAP_SERVER}:{IMAP_PORT}...")
    mail = imaplib.IMAP4_SSL(IMAP_SERVER, IMAP_PORT)

    try:
        mail.login(user_email, password)
        logger.info(f"Successfully logged in as {user_email}.")
    except imaplib.IMAP4.error as e:
        logger.error(f"IMAP login failed: {e}")
        print("\nNote: Modern Microsoft 365 accounts require OAuth2 (Microsoft Graph API).")
        print("If IMAP basic auth fails, use 'download_attachments.py' with Graph API / Azure App Registration.")
        return 0

    mail.select(mailbox_folder)

    # Search for emails from the sender containing the keyword in the subject
    search_criteria = f'(FROM "{target_sender}" SUBJECT "{subject_keyword}")'
    logger.info(f"Searching mailbox with criteria: {search_criteria}")
    status, messages = mail.search(None, search_criteria)

    if status != "OK" or not messages or not messages[0]:
        logger.info("No matching emails found.")
        mail.logout()
        return 0

    mail_ids = messages[0].split()
    logger.info(f"Found {len(mail_ids)} matching email(s).")

    current_date_str = datetime.now().strftime(date_format)
    downloaded_count = 0

    for mail_id in mail_ids:
        res, data = mail.fetch(mail_id, "(RFC822)")
        if res != "OK":
            continue

        raw_email = data[0][1]
        msg = email.message_from_bytes(raw_email)

        subject = decode_str(msg.get("Subject", "No Subject"))
        from_header = decode_str(msg.get("From", ""))

        logger.info(f"Processing Email ID {mail_id.decode()}:")
        logger.info(f"  - Subject: {subject}")
        logger.info(f"  - From:    {from_header}")

        # Extract attachments
        attachments_in_msg = []
        for part in msg.walk():
            content_disposition = str(part.get("Content-Disposition", ""))
            if "attachment" in content_disposition.lower() or part.get_filename():
                filename = part.get_filename()
                if filename:
                    decoded_filename = decode_str(filename)
                    payload = part.get_payload(decode=True)
                    if payload:
                        attachments_in_msg.append((decoded_filename, payload))

        if not attachments_in_msg:
            logger.info("  - No attachments found in this email.")
            continue

        sanitized_subject = sanitize_filename(subject)

        for idx, (orig_filename, payload) in enumerate(attachments_in_msg, start=1):
            _, ext = os.path.splitext(orig_filename)

            if len(attachments_in_msg) == 1:
                filename = f"{sanitized_subject}_{current_date_str}{ext}"
            else:
                filename = f"{sanitized_subject}_{current_date_str}_{idx}{ext}"

            dest_file = out_path / filename

            counter = 1
            stem = dest_file.stem
            while dest_file.exists():
                dest_file = out_path / f"{stem}_{counter}{ext}"
                counter += 1

            with open(dest_file, "wb") as f:
                f.write(payload)

            downloaded_count += 1
            logger.info(f"  -> Saved attachment: {dest_file.name} ({len(payload):,} bytes)")

    mail.close()
    mail.logout()
    logger.info(f"Finished. Total attachments downloaded: {downloaded_count}")
    return downloaded_count


def parse_args(secret_mgr: SecretManager):
    parser = argparse.ArgumentParser(description="Download attachments via IMAP (App Password).")
    parser.add_argument("--keyvault-name", default=os.getenv("AZURE_KEYVAULT_NAME"), help="Azure Key Vault name")
    parser.add_argument("--keyvault-url", default=os.getenv("AZURE_KEYVAULT_URL"), help="Azure Key Vault URL")
    parser.add_argument("--email", default=secret_mgr.get("M365_USER_EMAIL"), help="Your M365 Email address")
    parser.add_argument("--password", default=secret_mgr.get("M365_PASSWORD"), help="Your Password or App Password")
    parser.add_argument("--sender", default=secret_mgr.get("TARGET_SENDER", "xxx@xxx.com"), help="Target sender email")
    parser.add_argument("--keyword", default=secret_mgr.get("SUBJECT_KEYWORD", "HTML"), help="Subject keyword")
    parser.add_argument("--output-dir", default=secret_mgr.get("OUTPUT_DIR", "attachment_HTML"), help="Output directory")
    return parser.parse_args()


def main():
    pre_parser = argparse.ArgumentParser(add_help=False)
    pre_parser.add_argument("--keyvault-name", default=None)
    pre_parser.add_argument("--keyvault-url", default=None)
    pre_args, _ = pre_parser.parse_known_args()

    if pre_args.keyvault_name or pre_args.keyvault_url:
        active_secrets = SecretManager(
            key_vault_name=pre_args.keyvault_name,
            vault_url=pre_args.keyvault_url,
        )
    else:
        active_secrets = secrets

    args = parse_args(active_secrets)
    if not args.email or not args.password:
        logger.error("M365 email and password are required. Set them in Azure Key Vault, .env, or CLI.")
        sys.exit(1)

    download_attachments_imap(
        user_email=args.email,
        password=args.password,
        target_sender=args.sender,
        subject_keyword=args.keyword,
        output_dir=args.output_dir,
    )


if __name__ == "__main__":
    main()
