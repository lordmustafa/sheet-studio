"""Optional Microsoft Graph authentication helper (Device Code Flow + Manual Token + Push Sync).

Allows users to access PRIVATE OneDrive / SharePoint Excel links and even push modified
workbooks back to OneDrive/SharePoint when they configure an Azure App Registration Client ID
(or paste a Graph access token).
"""

from __future__ import annotations

import threading
from dataclasses import dataclass
from typing import Any, Optional

import httpx

try:
    import msal
except ImportError:  # pragma: no cover
    msal = None  # type: ignore

GRAPH_SCOPES = ["Files.ReadWrite.All", "User.Read"]


@dataclass
class GraphAuthState:
    access_token: Optional[str] = None
    account_name: Optional[str] = None
    account_email: Optional[str] = None
    client_id: Optional[str] = None
    tenant_id: str = "common"
    pending_flow: Optional[dict[str, Any]] = None
    flow_status: str = "idle"  # idle | pending | authenticated | error
    flow_error: Optional[str] = None


class MicrosoftGraphManager:
    """Manages optional Microsoft Graph sign-in for private OneDrive/SharePoint workbooks."""

    def __init__(self) -> None:
        self.state = GraphAuthState()
        self._lock = threading.Lock()
        self._app: Any = None
        # Bumped on every sign-out / new flow so a stale background device flow can never
        # overwrite a newer state (e.g. complete after the user already signed out).
        self._generation = 0

    def get_status(self) -> dict[str, Any]:
        with self._lock:
            return {
                "connected": bool(self.state.access_token),
                "account_name": self.state.account_name,
                "account_email": self.state.account_email,
                "flow_status": self.state.flow_status,
                "flow_error": self.state.flow_error,
                "msal_available": msal is not None,
                "pending_device_code": (
                    {
                        "user_code": self.state.pending_flow.get("user_code"),
                        "verification_uri": self.state.pending_flow.get("verification_uri"),
                        "message": self.state.pending_flow.get("message"),
                    }
                    if self.state.pending_flow and self.state.flow_status == "pending"
                    else None
                ),
            }

    async def set_manual_token(self, token: str) -> dict[str, Any]:
        clean = token.strip()
        if clean.lower().startswith("bearer "):
            clean = clean[7:].strip()
        if not clean:
            raise ValueError("Access token cannot be empty.")

        with self._lock:
            generation = self._generation

        # Validate token against /me (non-blocking async client with a bounded timeout)
        name, email = None, None
        try:
            async with httpx.AsyncClient(timeout=httpx.Timeout(10.0, connect=5.0)) as client:
                resp = await client.get(
                    "https://graph.microsoft.com/v1.0/me",
                    headers={"Authorization": f"Bearer {clean}"},
                )
            if resp.status_code == 200:
                data = resp.json()
                name = data.get("displayName")
                email = data.get("mail") or data.get("userPrincipalName")
            elif resp.status_code == 401:
                raise ValueError("Invalid or expired Microsoft Graph access token.")
        except (httpx.HTTPError, ValueError) as exc:
            if isinstance(exc, ValueError):
                raise
            # Allow saving token even if /me probe fails due to scope restrictions / offline

        with self._lock:
            if generation != self._generation:
                raise ValueError("Sign-in state changed while validating the token. Please try again.")
            self._generation += 1
            self.state.access_token = clean
            self.state.account_name = name or "Microsoft Account"
            self.state.account_email = email
            self.state.flow_status = "authenticated"
            self.state.flow_error = None
            self.state.pending_flow = None
        return self.get_status()

    def start_device_code_flow(self, client_id: str, tenant_id: str = "common") -> dict[str, Any]:
        if msal is None:
            raise RuntimeError("msal package is not installed. Run: pip install msal")
        cid = client_id.strip()
        tid = (tenant_id or "common").strip()
        if not cid:
            raise ValueError("Azure Application (Client) ID is required.")

        authority = f"https://login.microsoftonline.com/{tid}"
        app = msal.PublicClientApplication(cid, authority=authority)
        flow = app.initiate_device_flow(scopes=GRAPH_SCOPES)
        if "user_code" not in flow:
            raise RuntimeError(flow.get("error_description") or "Could not start Microsoft device login flow.")

        with self._lock:
            self._generation += 1
            generation = self._generation
            self._app = app
            self.state.client_id = cid
            self.state.tenant_id = tid
            self.state.pending_flow = flow
            self.state.flow_status = "pending"
            self.state.flow_error = None

        # Poll in background thread so FastAPI stays responsive
        thread = threading.Thread(target=self._complete_device_flow, args=(app, flow, generation), daemon=True)
        thread.start()
        return self.get_status()

    def _complete_device_flow(self, app: Any, flow: dict[str, Any], generation: int) -> None:
        try:
            result = app.acquire_token_by_device_flow(flow)
        except Exception as exc:  # pragma: no cover - network / msal failure
            result = {"error": "device_flow_failed", "error_description": str(exc)}
        with self._lock:
            # Stale flow (user signed out or started another flow meanwhile): discard the result
            if generation != self._generation or self.state.pending_flow is not flow:
                return
        if "access_token" in result:
            claims = result.get("id_token_claims") or {}
            with self._lock:
                if generation != self._generation:
                    return
                self.state.access_token = result["access_token"]
                self.state.account_name = claims.get("name") or "Microsoft User"
                self.state.account_email = claims.get("preferred_username")
                self.state.flow_status = "authenticated"
                self.state.flow_error = None
                self.state.pending_flow = None
        else:
            with self._lock:
                if generation != self._generation:
                    return
                self.state.flow_status = "error"
                self.state.flow_error = result.get("error_description") or result.get("error") or "Sign-in failed."
                self.state.pending_flow = None

    def sign_out(self) -> dict[str, Any]:
        with self._lock:
            self._generation += 1
            # Best effort: tell msal to stop polling the pending device flow
            if self.state.pending_flow is not None:
                self.state.pending_flow["expires_at"] = 0
            self.state = GraphAuthState()
            self._app = None
        return self.get_status()

    async def push_workbook(self, drive_id: str, item_id: str, xlsx_bytes: bytes) -> dict[str, Any]:
        """Upload modified .xlsx back to OneDrive/SharePoint via Microsoft Graph."""
        token = self.state.access_token
        if not token:
            raise RuntimeError("Not signed in to Microsoft Graph.")
        url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        }
        async with httpx.AsyncClient(timeout=httpx.Timeout(90.0, connect=10.0)) as client:
            resp = await client.put(url, headers=headers, content=xlsx_bytes)
            if resp.status_code >= 400:
                raise RuntimeError(f"Microsoft Graph upload failed ({resp.status_code}): {resp.text[:250]}")
            return resp.json()
