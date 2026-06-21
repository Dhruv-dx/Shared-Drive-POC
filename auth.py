"""
auth.py — Microsoft Graph OAuth2 authentication.

Uses the client credentials flow (service-to-service / daemon app).
Tokens are cached in memory and refreshed automatically when they expire.
"""

import logging
import time
from typing import Optional

import requests

log = logging.getLogger(__name__)


class GraphAuth:
    """
    Handles OAuth2 client credentials token lifecycle for Microsoft Graph.

    Example
    -------
    auth = GraphAuth(tenant_id=..., client_id=..., client_secret=...)
    token = auth.get_access_token()   # re-uses cached token if still valid
    headers = auth.auth_headers()
    """

    TOKEN_URL_TEMPLATE = (
        "https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
    )
    SCOPE = "https://graph.microsoft.com/.default"
    # Refresh 60 s before actual expiry to avoid races
    EXPIRY_BUFFER_SECONDS = 60

    def __init__(self, tenant_id: str, client_id: str, client_secret: str):
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.client_secret = client_secret
        self._token: Optional[str] = None
        self._token_expiry: float = 0.0

    # ─────────────────────────────────────────────────────────────────────
    # Public API
    # ─────────────────────────────────────────────────────────────────────

    def get_access_token(self) -> str:
        """Return a valid access token, fetching a new one if needed."""
        if self._is_token_valid():
            log.debug("Using cached access token.")
            return self._token  # type: ignore[return-value]
        return self._fetch_new_token()

    def auth_headers(self) -> dict:
        """Return the Authorization header dict ready to pass to requests."""
        return {"Authorization": f"Bearer {self.get_access_token()}"}

    # ─────────────────────────────────────────────────────────────────────
    # Internal helpers
    # ─────────────────────────────────────────────────────────────────────

    def _is_token_valid(self) -> bool:
        return bool(self._token) and time.time() < self._token_expiry

    def _fetch_new_token(self) -> str:
        url = self.TOKEN_URL_TEMPLATE.format(tenant_id=self.tenant_id)
        payload = {
            "grant_type": "client_credentials",
            "client_id": self.client_id,
            "client_secret": self.client_secret,
            "scope": self.SCOPE,
        }
        log.info("Requesting new access token from Azure AD...")

        try:
            resp = requests.post(url, data=payload, timeout=15)
            resp.raise_for_status()
        except requests.HTTPError as exc:
            body = exc.response.text if exc.response else "no response"
            raise AuthenticationError(
                f"Token request failed ({exc.response.status_code}): {body}"
            ) from exc
        except requests.RequestException as exc:
            raise AuthenticationError(f"Token request error: {exc}") from exc

        data = resp.json()

        if "access_token" not in data:
            raise AuthenticationError(
                f"Token response missing 'access_token'. Response: {data}"
            )

        self._token = data["access_token"]
        expires_in = int(data.get("expires_in", 3600))
        self._token_expiry = time.time() + expires_in - self.EXPIRY_BUFFER_SECONDS

        log.info(f"New token acquired. Expires in {expires_in}s.")
        return self._token  # type: ignore[return-value]


class AuthenticationError(Exception):
    """Raised when token acquisition fails."""
