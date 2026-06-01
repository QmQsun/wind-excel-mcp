"""Cowork stdio -> http proxy for wind-excel-mcp.

Claude Desktop (Cowork) spawns local MCP servers over stdio, and its child
process runs inside the MSIX sandbox — a sandboxed Excel can't reach Wind's
RTD realtime service, so RTD comes back empty there. This thin proxy speaks
stdio to Desktop and FORWARDS every call to the always-on http instance
(127.0.0.1:8082), which runs outside the sandbox (Task Scheduler) and has a
working Excel. Net effect: Cowork shares the ONE CC Excel instance — RTD works
and no second hidden Excel is spawned.

Configured in claude_desktop_config.json as:
  "wind-excel-mcp": { "command": "<python>", "args": ["<this file>"] }
"""
import asyncio
import json
import sys

from mcp.server.lowlevel import Server
from mcp.server.stdio import stdio_server
from mcp.client.streamable_http import streamablehttp_client
from mcp.client.session import ClientSession

UPSTREAM_URL = "http://127.0.0.1:8082/mcp"


async def main() -> None:
    async with streamablehttp_client(UPSTREAM_URL) as (read, write, _):
        async with ClientSession(read, write) as upstream:
            await upstream.initialize()

            server = Server("wind-excel-mcp")

            @server.list_tools()
            async def list_tools():
                # Drop outputSchema on forwarded tools: we pass through only the
                # text content blocks (not structuredContent), so advertising an
                # outputSchema downstream would fail output validation.
                tools = (await upstream.list_tools()).tools
                return [t.model_copy(update={"outputSchema": None}) for t in tools]

            @server.call_tool(validate_input=False)
            async def call_tool(name, arguments):
                # Some clients (seen from Claude Desktop) serialize the nested
                # `params` object as a JSON STRING. FastMCP coerces it; the
                # low-level server would reject it ("is not of type object").
                # validate_input=False skips the strict pre-check; here we
                # coerce a string params back to an object before forwarding.
                if isinstance(arguments, dict) and isinstance(arguments.get("params"), str):
                    try:
                        arguments = {**arguments, "params": json.loads(arguments["params"])}
                    except (ValueError, TypeError):
                        pass
                result = await upstream.call_tool(name, arguments)
                return result.content  # forward content blocks verbatim

            @server.list_prompts()
            async def list_prompts():
                return []

            @server.list_resources()
            async def list_resources():
                return []

            opts = server.create_initialization_options()
            async with stdio_server() as (r, w):
                await server.run(r, w, opts)


if __name__ == "__main__":
    asyncio.run(main())
