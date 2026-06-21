# OneDrive Excel Workflow

Downloads the latest Excel file from a SharePoint / OneDrive folder and processes it with pandas. Uses the Microsoft Graph API with OAuth2 client credentials (daemon / service-to-service flow — no user login required).

## Project Structure

```
main.py          # Entry point — orchestrates auth → discover → download → process
config.py        # All config loaded from environment variables
auth.py          # OAuth2 client credentials token lifecycle (in-memory cache)
onedrive.py      # Graph API client: drive discovery, folder listing, file download
processor.py     # Excel loader + pandas processing hooks
discover.py      # One-time helper to find your Site ID and Drive ID
requirements.txt
```

## Setup

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Register an Azure AD app

1. Go to [Azure Portal](https://portal.azure.com) → **App registrations** → **New registration**
2. Note the **Application (client) ID** and **Directory (tenant) ID**
3. Under **Certificates & secrets**, create a new client secret — copy the **value** (not the ID)
4. Under **API permissions**, add:
   - `Sites.Read.All` (Microsoft Graph, Application)
   - `Files.Read.All` (Microsoft Graph, Application)
5. Grant admin consent

### 3. Configure environment

Copy the template below to a `.env` file:

```env
# Azure AD
AZURE_TENANT_ID=your-tenant-id
AZURE_CLIENT_ID=your-client-id
AZURE_CLIENT_SECRET=your-client-secret-value

# SharePoint / OneDrive — set one of these:
SHAREPOINT_SITE_ID=contoso.sharepoint.com,abc123,def456   # auto-discovers drive
ONEDRIVE_DRIVE_ID=                                         # skip discovery if known

# Target folder (relative to drive root)
ONEDRIVE_FOLDER_PATH=General

# Optional tuning
REQUEST_TIMEOUT_SECONDS=30
MAX_RETRIES=3
```

**Don't know your Site ID or Drive ID?** Run the discovery helper first:

```bash
python discover.py
```

It lists all accessible sites and drives — copy the IDs into `.env`.

## Usage

```bash
# Basic run — picks latest Excel from configured folder
python main.py

# Override folder at runtime
python main.py --folder "Reports/Monthly"

# Read a specific sheet
python main.py --sheet "Sales"

# Save processed data to CSV
python main.py --output results.csv
```

## How It Works

1. **Auth** — `GraphAuth` requests an OAuth2 token from Azure AD. Token is cached in memory and refreshed 60 s before expiry.
2. **Drive discovery** — `OneDriveClient.resolve_drive_id()` uses `SHAREPOINT_SITE_ID` to find the default Documents library, or uses `ONEDRIVE_DRIVE_ID` directly if set.
3. **Find latest file** — Lists all items in the target folder, filters to `.xlsx / .xls / .xlsm / .xlsb`, picks the most recently modified.
4. **Download** — Fetches raw bytes via the Graph `/content` endpoint.
5. **Process** — `ExcelProcessor.load()` reads the file with pandas. Extend `process()` and `summarize()` for your own business logic.

## Extending with Custom Logic

`processor.py` has two hooks:

```python
class ExcelProcessor:
    def process(self, df: pd.DataFrame) -> pd.DataFrame:
        # Add your transformations here
        return df

    def summarize(self, df: pd.DataFrame) -> pd.DataFrame:
        # Default: per-column stats (count, min, max, mean, unique)
        ...
```

## Dependencies

| Package | Purpose |
|---|---|
| `requests` | HTTP client for Graph API calls |
| `python-dotenv` | Load `.env` file |
| `pandas` | DataFrame processing |
| `openpyxl` | Read `.xlsx`, `.xlsm`, `.xlsb` |
| `xlrd` | Read legacy `.xls` files |
