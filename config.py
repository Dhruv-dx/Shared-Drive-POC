"""
config.py — All configuration loaded from environment variables.

Copy .env.example to .env, fill in your values, then run:
    pip install python-dotenv
and call load_dotenv() before importing Config, OR export the vars manually.
"""

import os
from dotenv import load_dotenv

# Load .env file if present (safe no-op if file doesn't exist)
load_dotenv()


class Config:
    # ── Azure AD / OAuth ──────────────────────────────────────────────────
    TENANT_ID: str = os.getenv("AZURE_TENANT_ID", "")
    """Your Azure AD tenant ID (GUID from Azure portal)."""

    CLIENT_ID: str = os.getenv("AZURE_CLIENT_ID", "")
    """App registration client / application ID."""

    CLIENT_SECRET: str = os.getenv("AZURE_CLIENT_SECRET", "")
    """Client secret value (NOT the secret ID)."""

    # ── SharePoint / OneDrive ─────────────────────────────────────────────
    SHARING_LINK: str = os.getenv("SHARING_LINK", "")
    """
    A SharePoint/OneDrive sharing link to a folder.
    When set, the workflow resolves files via the /shares Graph API endpoint —
    no SHAREPOINT_SITE_ID or DRIVE_ID needed.
    Example: https://altadxinc-my.sharepoint.com/:f:/g/personal/...
    """

    SHAREPOINT_SITE_ID: str = os.getenv("SHAREPOINT_SITE_ID", "")
    """
    SharePoint site ID.
    Format: {hostname},{site-collection-id},{web-id}
    Example: contoso.sharepoint.com,abc123,def456

    Find it via:
        GET https://graph.microsoft.com/v1.0/sites/{hostname}:/sites/{site-name}
    """

    DRIVE_ID: str = os.getenv("ONEDRIVE_DRIVE_ID", "")
    """
    Optional. If you already know the Drive ID, set this to skip auto-discovery.
    Leave blank to auto-discover from SHAREPOINT_SITE_ID.
    """

    ONEDRIVE_FOLDER_PATH: str = os.getenv("ONEDRIVE_FOLDER_PATH", "General")
    """
    Path to the folder containing Excel files, relative to drive root.
    Examples: 'General', 'Reports/Monthly', 'Finance/2024/Q4'
    """

    # ── Microsoft Graph API ───────────────────────────────────────────────
    GRAPH_BASE_URL: str = "https://graph.microsoft.com/v1.0"
    GRAPH_SCOPE: str = "https://graph.microsoft.com/.default"
    TOKEN_URL_TEMPLATE: str = (
        "https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
    )

    # ── Retry / timeout ───────────────────────────────────────────────────
    REQUEST_TIMEOUT: int = int(os.getenv("REQUEST_TIMEOUT_SECONDS", "30"))
    MAX_RETRIES: int = int(os.getenv("MAX_RETRIES", "3"))

    @classmethod
    def validate(cls):
        """Raise ValueError with a clear message if any required value is missing."""
        required = {
            "AZURE_TENANT_ID": cls.TENANT_ID,
            "AZURE_CLIENT_ID": cls.CLIENT_ID,
            "AZURE_CLIENT_SECRET": cls.CLIENT_SECRET,
        }
        missing = [k for k, v in required.items() if not v]
        if missing:
            raise ValueError(
                f"Missing required environment variables: {', '.join(missing)}\n"
                "Copy .env.example to .env and fill in your values."
            )
        if not cls.SHARING_LINK and not cls.SHAREPOINT_SITE_ID and not cls.DRIVE_ID:
            raise ValueError(
                "Set SHARING_LINK (SharePoint/OneDrive sharing URL), "
                "or SHAREPOINT_SITE_ID / ONEDRIVE_DRIVE_ID for direct drive access."
            )
