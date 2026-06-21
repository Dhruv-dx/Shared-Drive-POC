"""
OneDrive Excel Workflow
-----------------------
Picks the latest Excel file from a shared OneDrive/SharePoint folder,
downloads it, and processes it with pandas.

Usage:
    python main.py
    python main.py --folder "Reports/Monthly" --sheet "Sheet1"
    python main.py --output results.csv
"""

import argparse
import logging
import sys

from config import Config
from auth import GraphAuth
from onedrive import OneDriveClient
from processor import ExcelProcessor

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger(__name__)


def parse_args():
    parser = argparse.ArgumentParser(description="Download latest Excel from OneDrive")
    parser.add_argument(
        "--folder",
        default=Config.ONEDRIVE_FOLDER_PATH,
        help="Folder path inside OneDrive (e.g. 'Reports/Monthly')",
    )
    parser.add_argument(
        "--sheet",
        default=None,
        help="Sheet name to read (default: first sheet)",
    )
    parser.add_argument(
        "--output",
        default=None,
        help="Optional: save processed data to this CSV path",
    )
    return parser.parse_args()


def main():
    args = parse_args()

    # ── 1. Validate config ────────────────────────────────────────────────
    Config.validate()

    # ── 2. Authenticate ───────────────────────────────────────────────────
    log.info("Authenticating with Microsoft Graph...")
    auth = GraphAuth(
        tenant_id=Config.TENANT_ID,
        client_id=Config.CLIENT_ID,
        client_secret=Config.CLIENT_SECRET,
    )
    token = auth.get_access_token()
    log.info("Access token obtained successfully.")

    # ── 3. Connect to OneDrive ────────────────────────────────────────────
    client = OneDriveClient(access_token=token)

    # ── 4. Find the latest Excel file ─────────────────────────────────────
    if Config.SHARING_LINK:
        log.info("Resolving folder via sharing link...")
        items = client.list_folder_by_sharing_link(Config.SHARING_LINK)
    else:
        drive_id = client.resolve_drive_id(
            site_id=Config.SHAREPOINT_SITE_ID,
            drive_id_override=Config.DRIVE_ID,
        )
        log.info(f"Using Drive ID: {drive_id}")
        log.info(f"Scanning folder: {args.folder}")
        items = client.list_folder(drive_id=drive_id, folder_path=args.folder)

    excel_extensions = {".xlsx", ".xls", ".xlsm", ".xlsb"}
    excel_files = [
        i for i in items
        if "file" in i and any(i["name"].lower().endswith(ext) for ext in excel_extensions)
    ]

    if not excel_files:
        log.error("No Excel files found in the specified folder.")
        sys.exit(1)

    latest = max(excel_files, key=lambda f: f["lastModifiedDateTime"])
    log.info(
        f"Latest file: '{latest['name']}' "
        f"(modified: {latest['lastModifiedDateTime']})"
    )

    # ── 5. Download ───────────────────────────────────────────────────────
    log.info("Downloading file...")
    drive_id = latest["parentReference"]["driveId"]
    file_bytes = client.download_file(drive_id=drive_id, file_id=latest["id"])
    log.info(f"Downloaded {len(file_bytes):,} bytes.")

    # ── 6. Process ────────────────────────────────────────────────────────
    processor = ExcelProcessor(file_bytes=file_bytes, file_name=latest["name"])
    df = processor.load(sheet_name=args.sheet)

    log.info(f"Loaded {len(df):,} rows × {len(df.columns)} columns.")
    log.info(f"Columns: {list(df.columns)}")

    # Run your custom business logic here
    summary = processor.summarize(df)
    log.info("\n" + summary.to_string())

    # ── 7. Optional: save to CSV ──────────────────────────────────────────
    if args.output:
        df.to_csv(args.output, index=False)
        log.info(f"Saved to {args.output}")

    return df


if __name__ == "__main__":
    main()
