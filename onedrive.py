"""
onedrive.py — Microsoft Graph API client for OneDrive / SharePoint operations.

Covers:
- Auto-discovering Drive ID from a SharePoint site
- Listing children of a folder
- Filtering to Excel files and returning the most recently modified one
- Downloading file content as bytes
"""

import base64
import logging
import time
from typing import Optional

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

log = logging.getLogger(__name__)

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
EXCEL_EXTENSIONS = {".xlsx", ".xls", ".xlsm", ".xlsb"}


def _build_session(max_retries: int = 3, timeout: int = 30) -> requests.Session:
    """Return a requests Session with automatic retry on transient errors."""
    session = requests.Session()
    retry = Retry(
        total=max_retries,
        backoff_factor=1,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET", "POST"],
    )
    adapter = HTTPAdapter(max_retries=retry)
    session.mount("https://", adapter)
    session.request_timeout = timeout  # type: ignore[attr-defined]
    return session


class OneDriveClient:
    """
    Thin wrapper around Microsoft Graph for OneDrive / SharePoint file access.

    Parameters
    ----------
    access_token : str
        A valid Bearer token from GraphAuth.get_access_token().
    max_retries : int
        HTTP retry count for transient failures.
    timeout : int
        Per-request timeout in seconds.
    """

    def __init__(
        self,
        access_token: str,
        max_retries: int = 3,
        timeout: int = 30,
    ):
        self._token = access_token
        self._timeout = timeout
        self._session = _build_session(max_retries=max_retries, timeout=timeout)
        self._session.headers.update(
            {
                "Authorization": f"Bearer {access_token}",
                "Accept": "application/json",
            }
        )

    # ─────────────────────────────────────────────────────────────────────
    # Drive discovery
    # ─────────────────────────────────────────────────────────────────────

    def resolve_drive_id(
        self,
        site_id: Optional[str] = None,
        drive_id_override: Optional[str] = None,
    ) -> str:
        """
        Return the Drive ID to use.

        Priority:
          1. drive_id_override (if set, use it directly)
          2. Auto-discover from site_id (picks the first/default drive)
        """
        if drive_id_override:
            log.debug(f"Using provided Drive ID: {drive_id_override}")
            return drive_id_override

        if not site_id:
            raise ValueError(
                "Provide either drive_id_override or site_id to discover the drive."
            )

        return self._discover_drive_id(site_id)

    def _discover_drive_id(self, site_id: str) -> str:
        """Fetch the default drive for a SharePoint site."""
        url = f"{GRAPH_BASE}/sites/{site_id}/drives"
        log.info(f"Discovering drives for site: {site_id}")

        data = self._get_json(url)
        drives = data.get("value", [])

        if not drives:
            raise OneDriveError(f"No drives found for site ID: {site_id}")

        # Prefer the drive named "Documents" (default document library), else first
        default = next(
            (d for d in drives if d.get("name", "").lower() == "documents"),
            drives[0],
        )
        log.info(
            f"Discovered drive: '{default['name']}' → ID: {default['id']}"
        )
        return default["id"]

    def list_sites(self) -> list[dict]:
        """List all SharePoint sites your app can access (useful for discovery)."""
        url = f"{GRAPH_BASE}/sites?search=*"
        data = self._get_json(url)
        return data.get("value", [])

    def get_folder_by_sharing_link(self, sharing_url: str) -> dict:
        """
        Resolve a SharePoint/OneDrive sharing link to a driveItem.

        Works with any sharing link (personal OneDrive, SharePoint sites, etc.).
        Requires Files.Read.All application permission.

        Returns the driveItem dict which includes 'id', 'parentReference.driveId',
        and '@microsoft.graph.downloadUrl' for files.
        """
        encoded = base64.urlsafe_b64encode(sharing_url.encode()).decode().rstrip("=")
        share_id = f"u!{encoded}"
        url = f"{GRAPH_BASE}/shares/{share_id}/driveItem"
        return self._get_json(url)

    def list_folder_by_sharing_link(self, sharing_url: str) -> list[dict]:
        """
        List children of a shared folder using its sharing link.

        Returns the same item list format as list_folder().
        """
        encoded = base64.urlsafe_b64encode(sharing_url.encode()).decode().rstrip("=")
        share_id = f"u!{encoded}"
        url = (
            f"{GRAPH_BASE}/shares/{share_id}/driveItem/children"
            "?$select=id,name,lastModifiedDateTime,size,file,folder"
            "&$top=200"
        )

        items: list[dict] = []
        while url:
            data = self._get_json(url)
            items.extend(data.get("value", []))
            url = data.get("@odata.nextLink")

        log.info(f"Found {len(items)} items via sharing link.")
        return items

    def get_site_by_url(self, hostname: str, site_path: str) -> dict:
        """
        Look up a specific SharePoint site by hostname and relative path.

        Requires only Sites.Read (not Sites.Read.All).

        Parameters
        ----------
        hostname : str
            e.g. "altadxinc.sharepoint.com"
        site_path : str
            e.g. "/sites/Inshape-Fiteness-Pricing"
        """
        url = f"{GRAPH_BASE}/sites/{hostname}:{site_path}"
        return self._get_json(url)

    def list_drives(self, site_id: str) -> list[dict]:
        """List all drives in a SharePoint site."""
        url = f"{GRAPH_BASE}/sites/{site_id}/drives"
        data = self._get_json(url)
        return data.get("value", [])

    # ─────────────────────────────────────────────────────────────────────
    # Folder listing
    # ─────────────────────────────────────────────────────────────────────

    def list_folder(self, drive_id: str, folder_path: str) -> list[dict]:
        """
        Return all items in a OneDrive folder.

        Parameters
        ----------
        drive_id : str
            The drive to search.
        folder_path : str
            Path relative to drive root, e.g. "Reports/Monthly".
            Use "" or "/" for the root itself.
        """
        if folder_path.strip("/"):
            url = (
                f"{GRAPH_BASE}/drives/{drive_id}/root:/{folder_path.strip('/')}:/children"
                "?$select=id,name,lastModifiedDateTime,size,file"
                "&$top=200"
            )
        else:
            url = (
                f"{GRAPH_BASE}/drives/{drive_id}/root/children"
                "?$select=id,name,lastModifiedDateTime,size,file"
                "&$top=200"
            )

        items: list[dict] = []
        while url:
            data = self._get_json(url)
            items.extend(data.get("value", []))
            url = data.get("@odata.nextLink")  # follow pagination

        log.info(f"Found {len(items)} items in '{folder_path}'.")
        return items

    def get_latest_excel(
        self, drive_id: str, folder_path: str
    ) -> Optional[dict]:
        """
        Return the metadata dict of the most recently modified Excel file
        in the specified folder, or None if no Excel files exist.
        """
        items = self.list_folder(drive_id=drive_id, folder_path=folder_path)

        excel_files = [
            item
            for item in items
            if (
                # Only actual files (not folders)
                "file" in item
                and any(
                    item["name"].lower().endswith(ext)
                    for ext in EXCEL_EXTENSIONS
                )
            )
        ]

        if not excel_files:
            return None

        # Sort descending by lastModifiedDateTime (ISO 8601 strings sort correctly)
        excel_files.sort(key=lambda f: f["lastModifiedDateTime"], reverse=True)
        latest = excel_files[0]

        log.info(
            f"Latest Excel: '{latest['name']}' — "
            f"modified {latest['lastModifiedDateTime']} — "
            f"{latest.get('size', 0):,} bytes"
        )
        return latest

    # ─────────────────────────────────────────────────────────────────────
    # Download
    # ─────────────────────────────────────────────────────────────────────

    def download_file(self, drive_id: str, file_id: str) -> bytes:
        """
        Download a file and return its content as bytes.

        Uses the /content endpoint which returns a redirect to the actual
        download URL; requests follows it automatically.
        """
        url = f"{GRAPH_BASE}/drives/{drive_id}/items/{file_id}/content"
        log.info(f"Downloading file ID: {file_id}")

        try:
            resp = self._session.get(url, timeout=self._timeout, allow_redirects=True)
            resp.raise_for_status()
        except requests.HTTPError as exc:
            raise OneDriveError(
                f"Download failed ({exc.response.status_code}): {exc.response.text}"
            ) from exc
        except requests.RequestException as exc:
            raise OneDriveError(f"Download error: {exc}") from exc

        return resp.content

    def get_file_metadata(self, drive_id: str, file_id: str) -> dict:
        """Return full metadata for a single file item."""
        url = f"{GRAPH_BASE}/drives/{drive_id}/items/{file_id}"
        return self._get_json(url)

    # ─────────────────────────────────────────────────────────────────────
    # Internal helpers
    # ─────────────────────────────────────────────────────────────────────

    def _get_json(self, url: str) -> dict:
        try:
            resp = self._session.get(url, timeout=self._timeout)
            resp.raise_for_status()
        except requests.HTTPError as exc:
            status = exc.response.status_code if exc.response else "?"
            body = exc.response.text if exc.response else ""
            raise OneDriveError(
                f"Graph API request failed ({status}): {body}\nURL: {url}"
            ) from exc
        except requests.RequestException as exc:
            raise OneDriveError(f"Request error: {exc}\nURL: {url}") from exc

        return resp.json()


class OneDriveError(Exception):
    """Raised on any OneDrive / Graph API error."""
