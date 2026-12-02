"""Small, bounded Microsoft Graph client for a local Outlook MCP server.

Every request targets a fixed Graph origin. Tokens and upstream response bodies
are deliberately excluded from public errors. Draft methods never send mail.
"""

from __future__ import annotations

import json
import re
from collections.abc import Callable
from typing import Any
from urllib.parse import quote

import httpx


GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
MAX_BODY_CHARS = 20_000
MAX_PREVIEW_CHARS = 1_000
MAX_RESPONSE_BYTES = 2 * 1024 * 1024
MAX_DRAFT_BODY_CHARS = 50_000
MAX_RECIPIENTS = 20

_LIST_FIELDS = (
    "id,subject,from,toRecipients,receivedDateTime,sentDateTime,isRead,"
    "isDraft,bodyPreview,conversationId,webLink,hasAttachments"
)
_DETAIL_FIELDS = _LIST_FIELDS + ",body,ccRecipients,replyTo"
_ID_PATTERN = re.compile(r"^[A-Za-z0-9_+=/-]+$")
_EMAIL_PATTERN = re.compile(r"^[^\s<>@,;]+@[^\s<>@,;]+\.[^\s<>@,;]+$")


class GraphError(RuntimeError):
    """A sanitized error suitable for displaying to an MCP client."""

    def __init__(
        self,
        message: str,
        *,
        status_code: int | None = None,
        uncertain_outcome: bool = False,
    ) -> None:
        super().__init__(message)
        self.status_code = status_code
        self.uncertain_outcome = uncertain_outcome


def _identifier(value: str, label: str) -> str:
    # Graph IDs are opaque. Allow normal base64/base64url characters, encode
    # slashes and equals signs, and exclude URL syntax and dot-segment traversal.
    if (
        not isinstance(value, str)
        or not value
        or len(value) > 2_048
        or not _ID_PATTERN.fullmatch(value)
    ):
        raise ValueError(f"{label} must be a nonempty Microsoft Graph identifier.")
    return quote(value, safe="")


def _limit(value: int) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or not 1 <= value <= 50:
        raise ValueError("limit must be an integer between 1 and 50.")
    return value


def _text(value: Any, *, maximum: int) -> tuple[str, bool]:
    if not isinstance(value, str):
        return "", False
    return value[:maximum], len(value) > maximum


def _recipient(value: Any) -> dict[str, str] | None:
    if not isinstance(value, dict) or not isinstance(value.get("emailAddress"), dict):
        return None
    address = value["emailAddress"]
    return {
        "name": _text(address.get("name"), maximum=500)[0],
        "address": _text(address.get("address"), maximum=320)[0],
    }


def _recipients(value: Any) -> tuple[list[dict[str, str]], bool]:
    if not isinstance(value, list):
        return [], False
    normalized = [entry for item in value[:50] if (entry := _recipient(item))]
    return normalized, len(value) > 50


def _message(value: Any) -> dict[str, Any]:
    if not isinstance(value, dict) or not isinstance(value.get("id"), str):
        raise GraphError("Microsoft Graph returned an unexpected message response.")
    result: dict[str, Any] = {}
    truncated_fields: list[str] = []
    for key, maximum in (
        ("id", 2_048),
        ("subject", 1_000),
        ("receivedDateTime", 100),
        ("sentDateTime", 100),
        ("conversationId", 2_048),
        ("webLink", 4_096),
        ("bodyPreview", MAX_PREVIEW_CHARS),
    ):
        if key in value:
            result[key], was_truncated = _text(value[key], maximum=maximum)
            if was_truncated:
                truncated_fields.append(key)
    for key in ("isRead", "isDraft", "hasAttachments"):
        if isinstance(value.get(key), bool):
            result[key] = value[key]
    if "from" in value:
        result["from"] = _recipient(value["from"])
    for key in ("toRecipients", "ccRecipients", "replyTo"):
        if key in value:
            result[key], was_truncated = _recipients(value[key])
            if was_truncated:
                truncated_fields.append(key)
    if isinstance(value.get("body"), dict):
        original_body = value["body"].get("content")
        body, was_truncated = _text(original_body, maximum=MAX_BODY_CHARS)
        content_type = value["body"].get("contentType", "unknown")
        result["body"] = {
            "contentType": content_type if content_type in ("text", "html") else "unknown",
            "content": body,
            "truncated": was_truncated,
            "original_characters": len(original_body) if isinstance(original_body, str) else 0,
        }
        if was_truncated:
            truncated_fields.append("body.content")
    result["truncated_fields"] = truncated_fields
    return result


class GraphClient:
    """Access only the signed-in account's mail; writes create drafts only."""

    def __init__(
        self,
        token_provider: Callable[[], str],
        *,
        client: httpx.Client | None = None,
        enable_drafts: bool = False,
    ) -> None:
        if not callable(token_provider):
            raise ValueError("token_provider must be callable.")
        if not isinstance(enable_drafts, bool):
            raise ValueError("enable_drafts must be a boolean.")
        self._token_provider = token_provider
        self._client = client or httpx.Client(timeout=30.0, follow_redirects=False)
        self._owns_client = client is None
        self._enable_drafts = enable_drafts

    def close(self) -> None:
        if self._owns_client:
            self._client.close()

    def _request(
        self,
        method: str,
        path: str,
        *,
        params: dict[str, str | int] | None = None,
        payload: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        # This guard also protects future methods from introducing an arbitrary
        # URL or a cross-mailbox Graph request accidentally.
        if method not in ("GET", "POST") or not path.startswith("/me/"):
            raise ValueError("Only supported signed-in mailbox requests are allowed.")
        if any(char in path for char in ("?", "#", "\\")) or "/../" in path or "/./" in path:
            raise ValueError("Invalid Microsoft Graph request path.")
        try:
            token = self._token_provider()
        except Exception:
            raise GraphError("Microsoft sign-in is required or the session could not be refreshed.") from None
        if not isinstance(token, str) or not token.strip() or any(c.isspace() for c in token):
            raise GraphError("Microsoft sign-in did not provide a valid access token.")

        headers = {
            "Authorization": f"Bearer {token}",
            "Accept": "application/json",
            "Prefer": 'IdType="ImmutableId", outlook.body-content-type="text"',
        }
        uncertain_message = (
            "Microsoft Graph did not confirm whether this draft was created. "
            "Check the Outlook Drafts folder before retrying."
        )
        try:
            with self._client.stream(
                method,
                GRAPH_BASE_URL + path,
                params=params,
                json=payload,
                headers=headers,
                timeout=30.0,
                follow_redirects=False,
            ) as response:
                status = response.status_code
                if 300 <= status < 400:
                    raise GraphError("Microsoft Graph returned a redirect; it was not followed.", status_code=status)
                if status == 401:
                    raise GraphError("Microsoft sign-in has expired or was rejected. Sign in again.", status_code=status)
                if status == 403:
                    raise GraphError(
                        "Microsoft denied access. Check the granted permissions and your organization's policies.",
                        status_code=status,
                    )
                if status == 429:
                    raise GraphError("Microsoft Graph temporarily limited requests. Try again later.", status_code=status)
                if status >= 500 and method == "POST":
                    raise GraphError(uncertain_message, status_code=status, uncertain_outcome=True)
                if not 200 <= status < 300:
                    raise GraphError(f"Microsoft Graph could not complete the request (HTTP {status}).", status_code=status)

                chunks: list[bytes] = []
                size = 0
                for chunk in response.iter_bytes(chunk_size=65_536):
                    size += len(chunk)
                    if size > MAX_RESPONSE_BYTES:
                        if method == "POST":
                            raise GraphError(uncertain_message, status_code=status, uncertain_outcome=True)
                        raise GraphError("Microsoft Graph's response was too large. Use a smaller limit or narrower search.")
                    chunks.append(chunk)
                try:
                    result = json.loads(b"".join(chunks))
                except (ValueError, UnicodeError):
                    if method == "POST":
                        raise GraphError(uncertain_message, status_code=status, uncertain_outcome=True) from None
                    raise GraphError("Microsoft Graph returned an unreadable response.") from None
                if not isinstance(result, dict):
                    if method == "POST":
                        raise GraphError(uncertain_message, status_code=status, uncertain_outcome=True)
                    raise GraphError("Microsoft Graph returned an unexpected response.")
                return result
        except httpx.HTTPError:
            if method == "POST":
                raise GraphError(uncertain_message, uncertain_outcome=True) from None
            raise GraphError("Microsoft Graph could not be reached. Check your connection and try again.") from None

    def _message_collection(self, result: dict[str, Any], limit: int, *, order: str) -> dict[str, Any]:
        messages = result.get("value")
        if not isinstance(messages, list):
            raise GraphError("Microsoft Graph returned an unexpected message list.")
        has_more = bool(result.get("@odata.nextLink")) or len(messages) > limit
        return {
            "messages": [_message(item) for item in messages[:limit]],
            "returned_count": min(len(messages), limit),
            "has_more": has_more,
            "pagination_supported": False,
            "result_limit": limit,
            "order": order,
            "scope_note": "This is a bounded result page, not a complete mailbox audit.",
        }

    def list_messages(self, folder: str = "inbox", limit: int = 20, unread_only: bool = False) -> dict[str, Any]:
        folder_id = _identifier(folder, "folder")
        limit = _limit(limit)
        if not isinstance(unread_only, bool):
            raise ValueError("unread_only must be a boolean.")
        params: dict[str, str | int] = {"$top": limit, "$select": _LIST_FIELDS}
        if unread_only:
            params["$filter"] = "isRead eq false"
            order = "server_default"
        else:
            params["$orderby"] = "receivedDateTime desc"
            order = "receivedDateTime desc"
        result = self._request("GET", f"/me/mailFolders/{folder_id}/messages", params=params)
        return self._message_collection(result, limit, order=order)

    def search_messages(self, query: str, limit: int = 20) -> dict[str, Any]:
        limit = _limit(limit)
        if (
            not isinstance(query, str)
            or not query.strip()
            or len(query) > 500
            or any(ord(char) < 32 or ord(char) == 127 for char in query)
        ):
            raise ValueError("query must contain 1 to 500 characters without control characters.")
        # The query is a Graph/KQL search expression. JSON quoting protects its
        # outer string; URL parameter encoding prevents adding OData parameters.
        params = {"$top": limit, "$select": _LIST_FIELDS, "$search": json.dumps(query.strip(), ensure_ascii=False)}
        result = self._request("GET", "/me/messages", params=params)
        return self._message_collection(result, limit, order="search_service_default")

    def get_message(self, message_id: str) -> dict[str, Any]:
        identifier = _identifier(message_id, "message_id")
        return _message(self._request("GET", f"/me/messages/{identifier}", params={"$select": _DETAIL_FIELDS}))

    def _allow_draft(self) -> None:
        if not self._enable_drafts:
            raise GraphError("Draft creation is disabled. Enable drafts and consent to Mail.ReadWrite to use this tool.")

    def _draft_result(self, result: dict[str, Any]) -> dict[str, Any]:
        try:
            message = _message(result)
            if result.get("isDraft") is not True:
                raise GraphError("Expected a draft response.")
        except GraphError:
            raise GraphError(
                "Microsoft Graph did not return a verifiable draft. Check Outlook Drafts before retrying.",
                uncertain_outcome=True,
            ) from None
        message["delivery_status"] = "draft_only"
        return message

    def create_draft(self, to: list[str], subject: str, body: str) -> dict[str, Any]:
        self._allow_draft()
        if not isinstance(to, list) or not 1 <= len(to) <= MAX_RECIPIENTS:
            raise ValueError(f"to must contain between 1 and {MAX_RECIPIENTS} email addresses.")
        if any(
            not isinstance(address, str)
            or len(address) > 320
            or not _EMAIL_PATTERN.fullmatch(address)
            or any(ord(char) < 32 or ord(char) == 127 for char in address)
            for address in to
        ):
            raise ValueError("Each recipient must be an email address without a display name or separators.")
        if not isinstance(subject, str) or len(subject) > 500 or any(ord(char) < 32 or ord(char) == 127 for char in subject):
            raise ValueError("subject must contain at most 500 characters without control characters.")
        if not isinstance(body, str) or not body.strip() or len(body) > MAX_DRAFT_BODY_CHARS or "\x00" in body:
            raise ValueError(f"body must contain 1 to {MAX_DRAFT_BODY_CHARS} characters and no null bytes.")
        payload = {
            "subject": subject,
            "body": {"contentType": "Text", "content": body},
            "toRecipients": [{"emailAddress": {"address": address}} for address in to],
        }
        return self._draft_result(self._request("POST", "/me/messages", payload=payload))

    def create_reply_draft(self, message_id: str, comment: str) -> dict[str, Any]:
        self._allow_draft()
        identifier = _identifier(message_id, "message_id")
        if not isinstance(comment, str) or not comment.strip() or len(comment) > MAX_DRAFT_BODY_CHARS or "\x00" in comment:
            raise ValueError(f"comment must contain 1 to {MAX_DRAFT_BODY_CHARS} characters and no null bytes.")
        return self._draft_result(
            self._request("POST", f"/me/messages/{identifier}/createReply", payload={"comment": comment})
        )
