"""Microsoft public-client sign-in; tokens stay out of MCP responses."""

from threading import RLock
from typing import Any

from .config import Settings


class AuthError(RuntimeError):
    """A message suitable for a tool result without private error details."""


class MicrosoftAuth:
    def __init__(self, settings: Settings):
        self.settings = settings
        self._application: Any = None
        self._lock = RLock()

    def _app(self) -> Any:
        if self._application is not None:
            return self._application
        try:
            import msal
            from msal_extensions import PersistedTokenCache, build_encrypted_persistence

            location = self.settings.cache_path
            location.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
            # Deliberately no plaintext token-cache fallback.
            persistence = build_encrypted_persistence(str(location))
            cache = PersistedTokenCache(persistence)
            self._application = msal.PublicClientApplication(
                self.settings.client_id,
                authority=self.settings.authority,
                token_cache=cache,
                enable_pii_log=False,
            )
            return self._application
        except Exception:
            raise AuthError(
                "Cannot initialize Microsoft sign-in or encrypted token storage. "
                "Check dependencies, network access, and your OS credential store. "
                "On Linux, an unlocked Secret Service/libsecret session is required."
            ) from None

    def login(self) -> None:
        """Interactive sign-in is available only from the local CLI."""
        with self._lock:
            try:
                app = self._app()
                # Avoid an ambiguous multi-account cache and surprising account selection.
                if len(app.get_accounts()) > 1:
                    raise AuthError("Multiple accounts are cached. Run logout, then login with the intended account.")
                result = app.acquire_token_interactive(
                    scopes=self.settings.scopes,
                    prompt="select_account",
                    timeout=180,
                )
                if not result or "access_token" not in result:
                    raise AuthError("Microsoft sign-in did not complete. Check app registration, consent, and organization policy.")
                if len(app.get_accounts()) != 1:
                    raise AuthError("More than one account is cached. Run logout, then login again with only the intended account.")
            except AuthError:
                raise
            except Exception:
                raise AuthError("Microsoft sign-in failed. Check the registration and try login again locally.") from None

    def get_token(self) -> str:
        with self._lock:
            try:
                app = self._app()
                accounts = app.get_accounts()
                if len(accounts) != 1:
                    raise AuthError("Run the local login command with the intended account before calling Outlook tools.")
                result = app.acquire_token_silent(self.settings.scopes, account=accounts[0])
                if not result or not isinstance(result.get("access_token"), str) or not result["access_token"]:
                    raise AuthError("Microsoft authorization needs renewal. Run the local login command again.")
                return result["access_token"]
            except AuthError:
                raise
            except Exception:
                raise AuthError("Microsoft authorization could not be renewed. Run the local login command again.") from None

    def logout(self) -> None:
        with self._lock:
            try:
                app = self._app()
                for account in app.get_accounts():
                    app.remove_account(account)
            except AuthError:
                raise
            except Exception:
                raise AuthError("Could not clear the local Microsoft sign-in cache.") from None
