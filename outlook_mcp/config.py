"""Explicit, non-secret application configuration."""

from dataclasses import dataclass
import json
import os
from pathlib import Path
import sys
from uuid import UUID


@dataclass(frozen=True)
class Settings:
    client_id: str
    tenant_id: str = "common"
    enable_drafts: bool = False

    def __post_init__(self) -> None:
        try:
            UUID(self.client_id)
        except (ValueError, TypeError, AttributeError):
            raise ValueError("client_id must be your Microsoft application (client) UUID.") from None
        if self.tenant_id not in {"common", "consumers", "organizations"}:
            try:
                UUID(self.tenant_id)
            except (ValueError, TypeError, AttributeError):
                raise ValueError("tenant_id must be common, consumers, organizations, or a tenant UUID.") from None
        if type(self.enable_drafts) is not bool:
            raise ValueError("enable_drafts must be JSON true or false.")

    @property
    def authority(self) -> str:
        return f"https://login.microsoftonline.com/{self.tenant_id}"

    @property
    def scopes(self) -> list[str]:
        # MSAL adds its standard OIDC/offline_access scopes itself.
        return ["https://graph.microsoft.com/Mail.ReadWrite" if self.enable_drafts
                else "https://graph.microsoft.com/Mail.Read"]

    @property
    def cache_path(self) -> Path:
        if sys.platform == "win32":
            base = Path(os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local")))
        elif sys.platform == "darwin":
            base = Path.home() / "Library" / "Application Support"
        else:
            base = Path(os.environ.get("XDG_DATA_HOME", str(Path.home() / ".local" / "share")))
        # Separate caches prevent changing account type or write mode from
        # silently reusing the other configuration's signed-in account.
        mode = "drafts" if self.enable_drafts else "read"
        return base / "outlook-mcp-starter" / self.client_id / self.tenant_id / mode / "tokens.cache"


def load_settings(path: Path) -> Settings:
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        raise ValueError("Cannot read configuration JSON. Copy config.example.json to config.json and fill in client_id.") from None
    if not isinstance(raw, dict) or set(raw) - {"client_id", "tenant_id", "enable_drafts"}:
        raise ValueError("Configuration allows only client_id, tenant_id, and enable_drafts.")
    if not all(isinstance(raw.get(key, default), str) for key, default in (("client_id", None), ("tenant_id", "common"))):
        raise ValueError("client_id and tenant_id must be strings.")
    return Settings(**raw)
