"""Tests focus on accidental privilege gain and account/token disclosure."""

import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock

from outlook_mcp.auth import AuthError, MicrosoftAuth
from outlook_mcp.config import Settings, load_settings


CLIENT_ID = "11111111-1111-1111-1111-111111111111"


class ConfigTests(unittest.TestCase):
    def test_permissions_follow_explicit_boolean(self):
        self.assertEqual(Settings(CLIENT_ID).scopes, ["https://graph.microsoft.com/Mail.Read"])
        self.assertEqual(Settings(CLIENT_ID, enable_drafts=True).scopes, ["https://graph.microsoft.com/Mail.ReadWrite"])
        with self.assertRaises(ValueError):
            Settings(CLIENT_ID, enable_drafts="false")

    def test_authority_cannot_be_redirected(self):
        with self.assertRaises(ValueError):
            Settings(CLIENT_ID, tenant_id="../attacker.example")

    def test_modes_have_separate_caches(self):
        self.assertNotEqual(Settings(CLIENT_ID).cache_path, Settings(CLIENT_ID, enable_drafts=True).cache_path)

    def test_config_rejects_unknown_options_and_missing_client(self):
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / "config.json"
            for payload in ({"client_id": CLIENT_ID, "send": True}, {}):
                path.write_text(json.dumps(payload))
                with self.assertRaises(ValueError):
                    load_settings(path)


class AuthTests(unittest.TestCase):
    def make_auth(self, accounts):
        auth = MicrosoftAuth(Settings(CLIENT_ID))
        app = Mock()
        app.get_accounts.return_value = accounts
        auth._application = app
        return auth, app

    def test_does_not_silently_choose_between_accounts(self):
        auth, app = self.make_auth([{"home_account_id": "one"}, {"home_account_id": "two"}])
        with self.assertRaises(AuthError):
            auth.get_token()
        app.acquire_token_silent.assert_not_called()

    def test_tool_calls_never_launch_interactive_login(self):
        auth, app = self.make_auth([])
        with self.assertRaises(AuthError):
            auth.get_token()
        app.acquire_token_interactive.assert_not_called()

    def test_token_refresh_error_does_not_leak_private_details(self):
        auth, app = self.make_auth([{"home_account_id": "one"}])
        app.acquire_token_silent.side_effect = RuntimeError("PRIVATE_TOKEN private@example.com")
        with self.assertRaises(AuthError) as caught:
            auth.get_token()
        self.assertNotIn("PRIVATE_TOKEN", str(caught.exception))
        self.assertNotIn("private@example.com", str(caught.exception))

    def test_silent_refresh_uses_selected_account_and_scopes(self):
        account = {"home_account_id": "one"}
        auth, app = self.make_auth([account])
        app.acquire_token_silent.return_value = {"access_token": "fake-test-token"}
        self.assertEqual(auth.get_token(), "fake-test-token")
        app.acquire_token_silent.assert_called_once_with(auth.settings.scopes, account=account)


if __name__ == "__main__":
    unittest.main()
