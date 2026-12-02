"""Real stdio initialization and validation, with no Microsoft account access."""

import asyncio
import json
from pathlib import Path
import sys
import tempfile
import unittest

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client


class ProtocolTests(unittest.IsolatedAsyncioTestCase):
    async def exercise(self, drafts):
        with tempfile.TemporaryDirectory() as temporary:
            config = Path(temporary) / "config.json"
            config.write_text(json.dumps({
                "client_id": "11111111-1111-1111-1111-111111111111",
                "tenant_id": "common", "enable_drafts": drafts,
            }))
            params = StdioServerParameters(
                command=sys.executable,
                args=["-m", "outlook_mcp", "serve", "--config", str(config)],
                cwd=str(Path(__file__).resolve().parents[1]),
            )
            async with asyncio.timeout(20):
                async with stdio_client(params) as (read, write):
                    async with ClientSession(read, write) as session:
                        initialized = await session.initialize()
                        self.assertEqual(initialized.serverInfo.name, "Outlook MCP Starter")
                        discovered = await session.list_tools()
                        names = {tool.name for tool in discovered.tools}
                        expected = {"outlook_list_messages", "outlook_search_messages", "outlook_get_message"}
                        if drafts:
                            expected |= {"outlook_create_draft", "outlook_create_reply_draft"}
                        self.assertEqual(names, expected)
                        for tool in discovered.tools:
                            is_draft = tool.name in {"outlook_create_draft", "outlook_create_reply_draft"}
                            self.assertEqual(tool.annotations.readOnlyHint, not is_draft)
                            self.assertEqual(tool.annotations.idempotentHint, not is_draft)
                        invalid = await session.call_tool("outlook_list_messages", {"limit": 999})
                        self.assertTrue(invalid.isError)
                        if not drafts:
                            missing = await session.call_tool("outlook_create_draft", {
                                "to": ["person@example.com"], "subject": "Example", "body": "Test"
                            })
                            self.assertTrue(missing.isError)

    async def test_readonly_discovery_and_invalid_requests(self):
        await self.exercise(False)

    async def test_draft_mode_exposes_only_the_two_draft_tools(self):
        await self.exercise(True)


if __name__ == "__main__":
    unittest.main()
