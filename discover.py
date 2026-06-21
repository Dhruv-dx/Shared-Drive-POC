"""
discover.py — One-time helper to find your SharePoint Site ID and Drive ID.

Run this after filling in AZURE_* credentials in your .env file.

    python discover.py

It looks up the specific SharePoint site directly (no Sites.Read.All needed),
then prints the Site ID and Drive IDs to copy into your .env file.
"""

from dotenv import load_dotenv
load_dotenv()

from config import Config
from auth import GraphAuth
from onedrive import OneDriveClient

SHAREPOINT_HOSTNAME = "altadxinc.sharepoint.com"
SHAREPOINT_SITE_PATH = "/sites/Inshape-Fiteness-Pricing"


def main():
    print("\n── Authenticating ───────────────────────────────────────────")
    auth = GraphAuth(
        tenant_id=Config.TENANT_ID,
        client_id=Config.CLIENT_ID,
        client_secret=Config.CLIENT_SECRET,
    )
    token = auth.get_access_token()
    client = OneDriveClient(access_token=token)

    print(f"\n── Looking up site: {SHAREPOINT_HOSTNAME}{SHAREPOINT_SITE_PATH}")
    site = client.get_site_by_url(
        hostname=SHAREPOINT_HOSTNAME,
        site_path=SHAREPOINT_SITE_PATH,
    )

    print(f"\n  Site: {site.get('displayName', '?')}")
    print(f"    ID     : {site['id']}")
    print(f"    webUrl : {site.get('webUrl', '?')}")

    print(f"\n── Drives in '{site.get('displayName', '?')}' ────────────────")
    try:
        drives = client.list_drives(site_id=site["id"])
        for drive in drives:
            print(f"\n  Drive: {drive.get('name', '?')}")
            print(f"    ID       : {drive['id']}")
            print(f"    driveType: {drive.get('driveType', '?')}")
    except Exception as exc:
        print(f"  (could not list drives: {exc})")

    print("\n── Root folders in each drive ───────────────────────────────")
    for drive in drives:
        drive_id = drive["id"]
        drive_name = drive.get("name", "?")
        print(f"\n  Drive '{drive_name}' ({drive_id}):")
        try:
            items = client.list_folder(drive_id=drive_id, folder_path="")
            folders = [i for i in items if "folder" in i]
            files = [i for i in items if "file" in i]
            if folders:
                print("    Folders:")
                for f in folders:
                    print(f"      📁 {f['name']}")
            if files:
                print("    Files at root:")
                for f in files:
                    print(f"      📄 {f['name']}")
            if not folders and not files:
                print("    (empty or no access)")
        except Exception as exc:
            print(f"    (could not list root: {exc})")

    print("\n── Next steps ───────────────────────────────────────────────")
    print("Add these to your .env file:")
    print(f"  SHAREPOINT_SITE_ID={site['id']}")
    if drives:
        print(f"  ONEDRIVE_DRIVE_ID={drives[0]['id']}   # adjust if needed")
    print("  ONEDRIVE_FOLDER_PATH=<folder name from the list above>")
    print("Then run:  python main.py")


if __name__ == "__main__":
    main()
