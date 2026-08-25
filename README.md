# Microsoft 365 Email Attachment Downloader

A Python solution to connect to a **Microsoft 365 (Office 365 / Outlook)** account and download email attachments matching:
- **Sender**: specified email address (e.g. `xxx@xxx.com`)
- **Topic / Subject**: contains `HTML`
- **Output Directory**: `attachment_HTML/`
- **Output Filename Format**: `<topic_of_the_mail>_<current_date>.<ext>`

---

## 🚀 Features

- **Modern Authentication (OAuth 2.0 / MS Graph API)**: Follows Microsoft's security requirements.
- **Two Login Modes**:
  1. **Device Code Flow (Interactive)**: Zero secrets needed; login once in your browser, and authentication is cached for future unattended runs.
  2. **Client Secret (Daemon / Unattended)**: Ideal for background cron jobs or CI/CD pipelines.
- **Safe Filename Sanitization**: Strips unsafe filesystem characters (`/`, `\`, `:`, `*`, `?`, `"`, `<`, `>`, `|`) while preserving the original file extension.
- **Duplicate Protection**: Automatically handles emails with multiple attachments or duplicate file names without overwriting data.
- **Alternative IMAP Script**: Included (`download_attachments_imap.py`) for mailboxes with App Passwords / IMAP enabled.

---

## 📦 Prerequisites & Installation

### 1. Set Up Python Virtual Environment
```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

---

## ⚙️ Microsoft 365 Setup (Azure AD / Entra ID)

Microsoft 365 requires an App Registration in Azure:

1. Go to [Microsoft Entra Admin Center](https://entra.microsoft.com) or [Azure Portal](https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade).
2. Click **App registrations** ➔ **New registration**.
   - **Name**: `EmailAttachmentDownloader`
   - **Supported account types**: *Accounts in this organizational directory only* (or *Multitenant* / *Personal* if using a personal account).
   - Click **Register**.
3. Copy the **Application (client) ID** and **Directory (tenant) ID** from the overview page.
4. Add Permissions:
   - Go to **API permissions** ➔ **Add a permission** ➔ **Microsoft Graph**.
   - **For User / Interactive Flow (Default)**: Choose **Delegated permissions** ➔ check `Mail.Read`.
   - **For Background Daemon / Service**: Choose **Application permissions** ➔ check `Mail.Read` ➔ Click **Grant admin consent**.
5. (Optional, only if using Background Service): Go to **Certificates & secrets** ➔ **New client secret** ➔ copy the generated secret value.

---

## 📝 Configuration

Copy `.env.example` to `.env` and fill in your details:

```bash
cp .env.example .env
```

Edit `.env`:
```env
# Microsoft 365 Azure Settings
AZURE_TENANT_ID=your-tenant-id-or-common
AZURE_CLIENT_ID=your-client-id

# For automated background runs (Application permission):
AZURE_CLIENT_SECRET=
M365_USER_EMAIL=your_email@yourdomain.com

# Target Filter & Output Settings
TARGET_SENDER=xxx@xxx.com
SUBJECT_KEYWORD=HTML
OUTPUT_DIR=attachment_HTML
```

---

## ▶️ Running the Script

### Option 1: Using Microsoft Graph API (Recommended)

```bash
python download_attachments.py
```

- On first run in interactive mode, it will display a code and a link (`https://microsoft.com/devicelogin`). Open the link, paste the code, and log in.
- Tokens are cached locally in `.token_cache.bin`, so subsequent runs require **no prompt**.

You can also pass or override arguments directly via CLI:
```bash
python download_attachments.py \
  --sender xxx@xxx.com \
  --keyword HTML \
  --output-dir attachment_HTML
```

### Option 2: Using IMAP / App Password (Alternative)

If your Microsoft 365 account has IMAP and App Passwords enabled:
```bash
python download_attachments_imap.py \
  --email your_email@yourdomain.com \
  --password "your-app-password" \
  --sender xxx@xxx.com \
  --keyword HTML \
  --output-dir attachment_HTML
```

---

## 📁 Output Example

Given an email with:
- Sender: `xxx@xxx.com`
- Subject: `Weekly Report HTML Update`
- Attachment: `summary.pdf`

Saved file in `attachment_HTML/`:
```
attachment_HTML/Weekly_Report_HTML_Update_2026-08-25.pdf
```
