# Microsoft 365 Email Attachment Downloader

A Python solution to connect to a **Microsoft 365 (Office 365 / Outlook)** account and download email attachments matching:
- **Sender**: specified email address (e.g. `xxx@xxx.com`)
- **Topic / Subject**: contains `HTML`
- **Output Directory**: `attachment_HTML/`
- **Output Filename Format**: `<topic_of_the_mail>_<current_date>.<ext>`

---

## 🚀 Features

- **Modern Authentication (OAuth 2.0 / MS Graph API)**: Microsoft Entra ID modern authentication.
- **Dual Secret & Config Management**:
  - **Azure Key Vault**: Automatically retrieves secrets from Azure Key Vault when deployed to cloud environments (Azure VM, Container Apps, Functions, AKS).
  - **Local `.env`**: Falls back seamlessly to `.env` for zero-configuration local development.
- **Two Login Modes**:
  1. **Device Code Flow (Interactive)**: Zero secrets needed locally; log in once in your browser, and authentication is cached for future runs.
  2. **Client Secret (Daemon / Unattended)**: For background cron jobs or automated services.
- **Safe Filename Sanitization**: Strips unsafe filesystem characters (`/`, `\`, `:`, `*`, `?`, `"`, `<`, `>`, `|`) while preserving original file extensions.
- **Duplicate Protection**: Automatically appends indices to avoid overwriting files when multiple attachments exist.

---

## 📦 Installation

```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

---

## 🔐 Configuration & Secrets Management

The script supports a tiered configuration hierarchy:
1. **Command Line Arguments** (Highest precedence)
2. **Azure Key Vault** (If `AZURE_KEYVAULT_NAME` or `AZURE_KEYVAULT_URL` is set)
3. **Local `.env` file / Environment Variables** (For local development)

### Mode 1: Local Development (via `.env`)

Copy `.env.example` to `.env`:
```bash
cp .env.example .env
```

Edit `.env`:
```env
# Microsoft 365 Azure App Registration Settings
AZURE_TENANT_ID=your_tenant_id_or_common
AZURE_CLIENT_ID=your_azure_client_id

# Optional: For automated background runs (Application permission):
AZURE_CLIENT_SECRET=
M365_USER_EMAIL=your_email@yourdomain.com

# Target Filter & Output Settings
TARGET_SENDER=xxx@xxx.com
SUBJECT_KEYWORD=HTML
OUTPUT_DIR=attachment_HTML
```

### Mode 2: Cloud / Production (via Azure Key Vault)

Set the Key Vault name or URL in your environment or `.env`:
```env
AZURE_KEYVAULT_NAME=my-production-keyvault
```

The script connects using `DefaultAzureCredential` (supporting Managed Identity, Azure CLI login, or environment variables).

> **Note on Secret Names in Azure Key Vault:**  
> Key Vault secret names do not allow underscores (`_`). The script automatically maps variables:
> - `AZURE_CLIENT_ID` ➔ `AZURE-CLIENT-ID`
> - `AZURE_TENANT_ID` ➔ `AZURE-TENANT-ID`
> - `AZURE_CLIENT_SECRET` ➔ `AZURE-CLIENT-SECRET`
> - `M365_USER_EMAIL` ➔ `M365-USER-EMAIL`
> - `TARGET_SENDER` ➔ `TARGET-SENDER`
> - `SUBJECT_KEYWORD` ➔ `SUBJECT-KEYWORD`

---

## ▶️ Running the Script

### Option 1: Using Microsoft Graph API (Recommended)

```bash
# Using local .env:
python download_attachments.py

# Or pointing to Azure Key Vault directly:
python download_attachments.py --keyvault-name my-keyvault-name

# Or overriding parameters on the fly:
python download_attachments.py \
  --sender xxx@xxx.com \
  --keyword HTML \
  --output-dir attachment_HTML
```

- On the first interactive run, it displays a code and login link (`https://microsoft.com/devicelogin`).
- Tokens are cached locally in `.token_cache.bin` for subsequent silent runs.

### Option 2: Using IMAP / App Password (Alternative)

```bash
python download_attachments_imap.py \
  --email your_email@yourdomain.com \
  --password "your-app-password" \
  --sender xxx@xxx.com \
  --keyword HTML \
  --output-dir attachment_HTML
```

---

## 🧪 Running Unit Tests

```bash
python -m unittest test_download_attachments.py
```
