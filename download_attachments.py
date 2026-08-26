#!/usr/bin/env python3
"""
Microsoft 365 Email Attachment Downloader

Connects to Microsoft 365 via Microsoft Graph API and downloads email attachments
matching a specific sender and subject keyword (e.g. 'HTML') into a target directory.
Output filenames follow the format: <topic_of_the_mail>_<current_date>.<ext>

Configuration can be sourced from:
1. Azure Key Vault (when AZURE_KEYVAULT_NAME is configured)
2. Local .env file (for local development)
3. Command-line arguments
"""

import os
import re
import sys
import base64
import logging
import argparse
from datetime import datetime
from pathlib import Path
from typing import Optional, Dict, Any, List

import requests
from msal import ConfidentialClientApplication, PublicClientApplication, SerializableTokenCache

from config import SecretManager, secrets

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("m365_downloader")

GRAPH_API_BASE = "https://graph.microsoft.com/v1.0"
TOKEN_CACHE_FILE = ".token_cache.bin"


def sanitize_filename(name: str, max_length: int = 120) -> str:
    """
    Sanitizes a string to be safely used as a filename across Linux, Windows, and macOS.
    Removes invalid characters and trims length.
    """
    if not name:
        return "No_Subject"
    sanitized = re.sub(r'[\\/*?:"<>|\r\n\t]', "_", name)
    sanitized = re.sub(r"[\s_]+", "_", sanitized).strip("._ ")
    sanitized = sanitized if sanitized else "No_Subject"
    return sanitized[:max_length]


class MS365Client:
    """Manages authentication and Microsoft Graph API requests."""

    def __init__(
        self,
        tenant_id: str,
        client_id: str,
        client_secret: Optional[str] = None,
        user_email: Optional[str] = None,
    ):
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.client_secret = client_secret
        self.user_email = user_email
        self.authority = f"https://login.microsoftonline.com/{tenant_id}"
        self.access_token: Optional[str] = None
        self.token_cache = SerializableTokenCache()
        self._load_cache()

    def _load_cache(self):
        """Loads cached token from disk if available."""
        if os.path.exists(TOKEN_CACHE_FILE):
            try:
                with open(TOKEN_CACHE_FILE, "r") as f:
                    self.token_cache.deserialize(f.read())
            except Exception as e:
                logger.warning(f"Could not load token cache: {e}")

    def _save_cache(self):
        """Saves current token cache state to disk."""
        if self.token_cache.has_state_changed:
            try:
                with open(TOKEN_CACHE_FILE, "w") as f:
                    f.write(self.token_cache.serialize())
            except Exception as e:
                logger.warning(f"Could not save token cache: {e}")

    def authenticate(self) -> str:
        """
        Authenticates against Azure AD / Entra ID.
        Supports both:
        1. Confidential App Flow (Client Secret - for automated daemon/cron jobs)
        2. Public Client / Device Code Flow (for interactive user authentication)
        """
        if self.client_secret:
            logger.info("Authenticating using Client Secret (Application Permissions)...")
            app = ConfidentialClientApplication(
                self.client_id,
                client_credential=self.client_secret,
                authority=self.authority,
            )
            scopes = ["https://graph.microsoft.com/.default"]
            result = app.acquire_token_silent(scopes, account=None)
            if not result:
                result = app.acquire_token_for_client(scopes=scopes)

            if "access_token" in result:
                self.access_token = result["access_token"]
                logger.info("Authentication successful via Client Secret.")
                return self.access_token
            else:
                error_desc = result.get("error_description", result.get("error"))
                raise RuntimeError(f"Authentication failed: {error_desc}")

        else:
            logger.info("Authenticating using Public Client / Device Code Flow (Delegated Permissions)...")
            app = PublicClientApplication(
                self.client_id,
                authority=self.authority,
                token_cache=self.token_cache,
            )
            scopes = ["https://graph.microsoft.com/Mail.Read"]

            # Try to get token silently from cache
            accounts = app.get_accounts()
            result = None
            if accounts:
                result = app.acquire_token_silent(scopes, account=accounts[0])

            if not result or "access_token" not in result:
                # Initiate Device Flow for interactive login
                flow = app.initiate_device_flow(scopes=scopes)
                if "user_code" not in flow:
                    raise RuntimeError(f"Failed to create device flow: {flow.get('error_description', flow)}")

                print("\n" + "=" * 70)
                print("MICROSOFT 365 AUTHENTICATION REQUIRED")
                print("=" * 70)
                print(flow["message"])
                print("=" * 70 + "\n")

                result = app.acquire_token_by_device_flow(flow)

            if "access_token" in result:
                self._save_cache()
                self.access_token = result["access_token"]
                logger.info("Authentication successful via Delegated Token.")
                return self.access_token
            else:
                error_desc = result.get("error_description", result.get("error"))
                raise RuntimeError(f"Authentication failed: {error_desc}")

    @property
    def _headers(self) -> Dict[str, str]:
        return {
            "Authorization": f"Bearer {self.access_token}",
            "Content-Type": "application/json",
            "Prefer": 'outlook.body-content-type="text"',
        }

    def _get_user_endpoint(self) -> str:
        """Determines whether to query /me or /users/{user_email}."""
        if self.client_secret:
            if not self.user_email:
                raise ValueError("M365_USER_EMAIL must be provided when using Client Secret / Application mode.")
            return f"{GRAPH_API_BASE}/users/{self.user_email}"
        else:
            if self.user_email:
                return f"{GRAPH_API_BASE}/users/{self.user_email}"
            return f"{GRAPH_API_BASE}/me"

    def fetch_messages_with_attachments(self, max_messages: int = 100) -> List[Dict[str, Any]]:
        """
        Fetches recent emails with attachments from the mailbox.
        """
        base_endpoint = self._get_user_endpoint()
        messages_url = f"{base_endpoint}/messages"

        # Filter for messages having attachments, ordering by received date descending
        params = {
            "$filter": "hasAttachments eq true",
            "$select": "id,subject,from,sender,receivedDateTime,hasAttachments",
            "$orderby": "receivedDateTime desc",
            "$top": min(max_messages, 50),
        }

        all_messages = []
        url = messages_url

        while url and len(all_messages) < max_messages:
            logger.info(f"Fetching messages list (current count: {len(all_messages)})...")
            response = requests.get(url, headers=self._headers, params=params if url == messages_url else None)
            if response.status_code != 200:
                raise RuntimeError(f"Failed to fetch messages: HTTP {response.status_code} - {response.text}")

            data = response.json()
            items = data.get("value", [])
            all_messages.extend(items)

            # Follow pagination if available
            url = data.get("@odata.nextLink")

        logger.info(f"Retrieved {len(all_messages)} total messages with attachments.")
        return all_messages

    def fetch_attachments_for_message(self, message_id: str) -> List[Dict[str, Any]]:
        """
        Fetches all file attachments for a given message ID.
        """
        base_endpoint = self._get_user_endpoint()
        url = f"{base_endpoint}/messages/{message_id}/attachments"

        response = requests.get(url, headers=self._headers)
        if response.status_code != 200:
            logger.error(f"Failed to fetch attachments for message {message_id}: HTTP {response.status_code}")
            return []

        data = response.json()
        return data.get("value", [])


def download_attachments(
    client: MS365Client,
    target_sender: str,
    subject_keyword: str,
    output_dir: str,
    date_format: str = "%Y-%m-%d",
    max_messages: int = 100,
) -> int:
    """
    Filters messages by sender and subject keyword, then downloads attachments.
    Returns total count of saved files.
    """
    out_path = Path(output_dir)
    out_path.mkdir(parents=True, exist_ok=True)

    client.authenticate()
    messages = client.fetch_messages_with_attachments(max_messages=max_messages)

    target_sender_clean = target_sender.strip().lower()
    subject_keyword_clean = subject_keyword.strip().lower()

    downloaded_count = 0
    current_date_str = datetime.now().strftime(date_format)

    for msg in messages:
        # Extract sender address
        from_info = msg.get("from", {}) or msg.get("sender", {})
        sender_email = (from_info.get("emailAddress", {}).get("address") or "").strip().lower()
        subject = msg.get("subject") or "No Subject"

        # Check sender condition
        if sender_email != target_sender_clean:
            continue

        # Check subject condition (case-insensitive substring match)
        if subject_keyword_clean not in subject.lower():
            continue

        logger.info("Matching Email Found!")
        logger.info(f"  - Subject: {subject}")
        logger.info(f"  - Sender:  {sender_email}")
        logger.info(f"  - Date:    {msg.get('receivedDateTime')}")

        # Fetch attachments for this message
        attachments = client.fetch_attachments_for_message(msg["id"])
        sanitized_subject = sanitize_filename(subject)

        file_attachments = [
            att for att in attachments
            if att.get("@odata.type") == "#microsoft.graph.fileAttachment" and "contentBytes" in att
        ]

        if not file_attachments:
            logger.info("  - No downloadable file attachments found for this email.")
            continue

        for idx, att in enumerate(file_attachments, start=1):
            original_name = att.get("name", "attachment")
            _, ext = os.path.splitext(original_name)

            # Build destination filename: <topic>_<current_date>.<ext>
            # If multiple attachments exist in the same email, append index before extension
            if len(file_attachments) == 1:
                filename = f"{sanitized_subject}_{current_date_str}{ext}"
            else:
                filename = f"{sanitized_subject}_{current_date_str}_{idx}{ext}"

            dest_file = out_path / filename

            # If file already exists, avoid accidental overwriting by adding a counter
            counter = 1
            stem = dest_file.stem
            while dest_file.exists():
                dest_file = out_path / f"{stem}_{counter}{ext}"
                counter += 1

            # Decode Base64 content and save
            raw_content = base64.b64decode(att["contentBytes"])
            with open(dest_file, "wb") as f:
                f.write(raw_content)

            downloaded_count += 1
            logger.info(f"  -> Saved attachment: {dest_file.name} ({len(raw_content):,} bytes)")

    logger.info(f"Process finished. Total attachments downloaded: {downloaded_count}")
    return downloaded_count


def parse_args(secret_mgr: SecretManager):
    parser = argparse.ArgumentParser(
        description="Download attachments from Microsoft 365 matching sender and topic keyword."
    )
    parser.add_argument(
        "--keyvault-name",
        default=os.getenv("AZURE_KEYVAULT_NAME"),
        help="Azure Key Vault name (e.g. 'my-key-vault')",
    )
    parser.add_argument(
        "--keyvault-url",
        default=os.getenv("AZURE_KEYVAULT_URL"),
        help="Azure Key Vault full URL (e.g. 'https://my-key-vault.vault.azure.net/')",
    )
    parser.add_argument(
        "--sender",
        default=secret_mgr.get("TARGET_SENDER", "xxx@xxx.com"),
        help="Target sender email address (default from Key Vault, .env, or xxx@xxx.com)",
    )
    parser.add_argument(
        "--keyword",
        default=secret_mgr.get("SUBJECT_KEYWORD", "HTML"),
        help="Keyword that subject must contain (default: HTML)",
    )
    parser.add_argument(
        "--output-dir",
        default=secret_mgr.get("OUTPUT_DIR", "attachment_HTML"),
        help="Directory to save attachments (default: attachment_HTML)",
    )
    parser.add_argument(
        "--tenant-id",
        default=secret_mgr.get("AZURE_TENANT_ID"),
        help="Azure AD Tenant ID (or 'common' / 'organizations' for public app)",
    )
    parser.add_argument(
        "--client-id",
        default=secret_mgr.get("AZURE_CLIENT_ID"),
        help="Azure AD Application / Client ID",
    )
    parser.add_argument(
        "--client-secret",
        default=secret_mgr.get("AZURE_CLIENT_SECRET"),
        help="Azure AD Client Secret (optional; if omitted, device login flow is used)",
    )
    parser.add_argument(
        "--user-email",
        default=secret_mgr.get("M365_USER_EMAIL"),
        help="Target mailbox email (required if using client secret; optional for delegated flow)",
    )
    parser.add_argument(
        "--max-messages",
        type=int,
        default=int(secret_mgr.get("MAX_MESSAGES", "100")),
        help="Maximum number of recent messages with attachments to inspect (default: 100)",
    )
    return parser.parse_args()


def main():
    # Initial check if Key Vault was specified via CLI args
    pre_parser = argparse.ArgumentParser(add_help=False)
    pre_parser.add_argument("--keyvault-name", default=None)
    pre_parser.add_argument("--keyvault-url", default=None)
    pre_args, _ = pre_parser.parse_known_args()

    # If CLI provided custom key vault args, reconfigure secret manager
    if pre_args.keyvault_name or pre_args.keyvault_url:
        active_secrets = SecretManager(
            key_vault_name=pre_args.keyvault_name,
            vault_url=pre_args.keyvault_url,
        )
    else:
        active_secrets = secrets

    args = parse_args(active_secrets)

    # Validate essential Azure credentials
    tenant_id = args.tenant_id or "common"
    client_id = args.client_id

    if not client_id:
        logger.error(
            "Azure Client ID is missing. Please set AZURE_CLIENT_ID in Azure Key Vault, your .env file, or pass --client-id."
        )
        print("\nQuick Setup Guide:")
        print("1. Create an Azure App Registration in Microsoft Entra Admin Center (portal.azure.com).")
        print("2. Add 'Mail.Read' permission (Application or Delegated).")
        print("3. Add secrets to Azure Key Vault or your local .env file.")
        print("4. See README.md for complete step-by-step instructions.\n")
        sys.exit(1)

    client = MS365Client(
        tenant_id=tenant_id,
        client_id=client_id,
        client_secret=args.client_secret,
        user_email=args.user_email,
    )

    try:
        download_attachments(
            client=client,
            target_sender=args.sender,
            subject_keyword=args.keyword,
            output_dir=args.output_dir,
            max_messages=args.max_messages,
        )
    except KeyboardInterrupt:
        logger.warning("Operation cancelled by user.")
        sys.exit(130)
    except Exception as e:
        logger.exception(f"Error during execution: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
