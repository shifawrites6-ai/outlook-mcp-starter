"""Offline behavioral tests. No Microsoft account, network or tokens required."""

import json
import unittest

import httpx

from outlook_mcp.graph import MAX_BODY_CHARS, GraphClient, GraphError


class GraphTests(unittest.TestCase):
    def setUp(self):
        self.requests = []
        self.response = httpx.Response(200, json={"value": []})

        def transport(request):
            self.requests.append(request)
            if isinstance(self.response, Exception):
                raise self.response
            return self.response

        self.http = httpx.Client(transport=httpx.MockTransport(transport), follow_redirects=True)
        self.graph = GraphClient(lambda: "unit-test-token", client=self.http)
        self.writer = GraphClient(lambda: "unit-test-token", client=self.http, enable_drafts=True)
        self.addCleanup(self.http.close)

    def test_fixed_origin_and_query_parameter_encoding(self):
        query = 'from:person@example.com"&$top=999&$filter=isRead eq true'
        self.graph.search_messages(query, limit=4)
        request = self.requests[0]
        self.assertEqual(request.url.host, "graph.microsoft.com")
        self.assertEqual(request.url.scheme, "https")
        self.assertEqual(request.url.params["$search"], json.dumps(query))
        self.assertEqual(request.url.params["$top"], "4")
        self.assertNotIn("$filter", request.url.params)
        self.assertNotIn("$orderby", request.url.params)

    def test_ids_are_encoded_as_single_segments(self):
        self.response = httpx.Response(200, json={"id": "ABC/+=_def"})
        self.graph.get_message("ABC/+=_def")
        self.assertIn(b"/me/messages/ABC%2F%2B%3D_def?", self.requests[0].url.raw_path)

    def test_url_and_traversal_ids_are_rejected_before_token_or_network(self):
        for value in ("https://evil.example/token", "../send", "..", "%2e%2e", "inbox?x=1", "a#b", "a\\b"):
            with self.subTest(value=value), self.assertRaises(ValueError):
                self.graph.get_message(value)
        self.assertEqual(self.requests, [])

    def test_unread_filter_avoids_incompatible_orderby(self):
        result = self.graph.list_messages(unread_only=True)
        self.assertEqual(self.requests[0].url.params["$filter"], "isRead eq false")
        self.assertNotIn("$orderby", self.requests[0].url.params)
        self.assertEqual(result["order"], "server_default")

    def test_next_link_is_reported_but_never_followed(self):
        self.response = httpx.Response(200, json={"value": [{"id": "id1"}], "@odata.nextLink": "https://evil.example/steal"})
        result = self.graph.list_messages()
        self.assertTrue(result["has_more"])
        self.assertFalse(result["pagination_supported"])
        self.assertEqual(len(self.requests), 1)
        self.assertNotIn("evil.example", json.dumps(result))

    def test_message_content_limits_are_explicit(self):
        self.response = httpx.Response(200, json={
            "id": "id1",
            "body": {"contentType": "text", "content": "x" * (MAX_BODY_CHARS + 2)},
            "bodyPreview": "p" * 1_001,
        })
        result = self.graph.get_message("id1")
        self.assertEqual(len(result["body"]["content"]), MAX_BODY_CHARS)
        self.assertTrue(result["body"]["truncated"])
        self.assertEqual(result["body"]["original_characters"], MAX_BODY_CHARS + 2)
        self.assertIn("body.content", result["truncated_fields"])
        self.assertIn("bodyPreview", result["truncated_fields"])

    def test_readonly_mode_blocks_both_draft_operations(self):
        for operation in (
            lambda: self.graph.create_draft(["one@example.com"], "Subject", "Text"),
            lambda: self.graph.create_reply_draft("id1", "Thanks"),
        ):
            with self.assertRaisesRegex(GraphError, "disabled"):
                operation()
        self.assertEqual(self.requests, [])

    def test_create_draft_never_calls_send(self):
        self.response = httpx.Response(201, json={"id": "draft1", "isDraft": True})
        result = self.writer.create_draft(["one@example.com"], "Subject", "Text")
        self.assertEqual(result["delivery_status"], "draft_only")
        self.assertEqual(len(self.requests), 1)
        request = self.requests[0]
        self.assertEqual(request.method, "POST")
        self.assertEqual(request.url.path, "/v1.0/me/messages")
        self.assertEqual(json.loads(request.content)["body"]["contentType"], "Text")
        self.assertNotIn("send", request.url.path.lower())

    def test_reply_draft_sends_comment_only(self):
        self.response = httpx.Response(201, json={"id": "draft1", "isDraft": True})
        self.writer.create_reply_draft("id1", "Thank you")
        self.assertEqual(self.requests[0].url.path, "/v1.0/me/messages/id1/createReply")
        self.assertEqual(json.loads(self.requests[0].content), {"comment": "Thank you"})

    def test_redirect_does_not_forward_authorization(self):
        self.response = httpx.Response(302, headers={"Location": "https://evil.example/steal"})
        with self.assertRaisesRegex(GraphError, "not followed"):
            self.graph.list_messages()
        self.assertEqual(len(self.requests), 1)

    def test_failed_post_is_not_retried_and_reports_uncertainty(self):
        self.response = httpx.ReadTimeout("private upstream diagnostic unit-test-token")
        with self.assertRaises(GraphError) as caught:
            self.writer.create_draft(["one@example.com"], "Subject", "Text")
        self.assertTrue(caught.exception.uncertain_outcome)
        self.assertIn("Check", str(caught.exception))
        self.assertNotIn("unit-test-token", str(caught.exception))
        self.assertEqual(len(self.requests), 1)

    def test_server_error_on_post_is_uncertain_and_not_retried(self):
        self.response = httpx.Response(503, text="private diagnostic")
        with self.assertRaises(GraphError) as caught:
            self.writer.create_reply_draft("id1", "Thank you")
        self.assertTrue(caught.exception.uncertain_outcome)
        self.assertEqual(caught.exception.status_code, 503)
        self.assertEqual(len(self.requests), 1)

    def test_throttling_has_no_automatic_retries(self):
        self.response = httpx.Response(429, headers={"Retry-After": "30"}, text="private diagnostic")
        with self.assertRaises(GraphError) as caught:
            self.graph.list_messages()
        self.assertEqual(caught.exception.status_code, 429)
        self.assertEqual(len(self.requests), 1)

    def test_errors_never_include_graph_response_body(self):
        self.response = httpx.Response(400, json={"error": {"message": "unit-test-token private email data"}})
        with self.assertRaises(GraphError) as caught:
            self.graph.list_messages()
        self.assertNotIn("private", str(caught.exception))
        self.assertNotIn("unit-test-token", str(caught.exception))

    def test_malformed_success_after_post_does_not_look_safe_to_repeat(self):
        self.response = httpx.Response(201, content=b"invalid-json")
        with self.assertRaises(GraphError) as caught:
            self.writer.create_draft(["one@example.com"], "Subject", "Text")
        self.assertTrue(caught.exception.uncertain_outcome)
        self.assertEqual(len(self.requests), 1)

    def test_missing_isdraft_after_post_reports_uncertainty(self):
        self.response = httpx.Response(201, json={"id": "draft1"})
        with self.assertRaises(GraphError) as caught:
            self.writer.create_draft(["one@example.com"], "Subject", "Text")
        self.assertTrue(caught.exception.uncertain_outcome)

    def test_malformed_arguments_do_not_make_requests(self):
        for limit in (True, 0, 51, 1.5, "3"):
            with self.subTest(limit=limit), self.assertRaises(ValueError):
                self.graph.list_messages(limit=limit)
        for query in ("", "\n", "x" * 501):
            with self.subTest(query=query), self.assertRaises(ValueError):
                self.graph.search_messages(query)
        for recipients in ([], ["not-an-email"], ["one@example.com\nBcc: other@example.com"]):
            with self.subTest(recipients=recipients), self.assertRaises(ValueError):
                self.writer.create_draft(recipients, "Subject", "Text")
        self.assertEqual(self.requests, [])

    def test_immutable_ids_and_text_body_preferences(self):
        self.graph.list_messages()
        self.assertIn('IdType="ImmutableId"', self.requests[0].headers["Prefer"])
        self.assertIn('outlook.body-content-type="text"', self.requests[0].headers["Prefer"])


if __name__ == "__main__":
    unittest.main()
