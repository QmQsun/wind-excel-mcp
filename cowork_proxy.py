"""Cowork stdio -> http proxy for wind-excel-mcp.

Claude Desktop (Cowork) spawns local MCP servers over stdio, and its child
process runs inside the MSIX sandbox — a sandboxed Excel can't reach Wind's
RTD realtime service, so RTD comes back empty there. This thin proxy speaks
stdio to Desktop and FORWARDS every call to the always-on http instance
(127.0.0.1:8082), which runs outside the sandbox (Task Scheduler) and has a
working Excel. Net effect: Cowork shares the ONE CC Excel instance — RTD works
and no second hidden Excel is spawned.

The Cowork (claude-ai) client sometimes serialises the single `params` argument
as a JSON STRING instead of an object; its client-side schema check then rejects
it ("... is not of type 'object'"). To tolerate that we (a) advertise `params`
as object-OR-string in the forwarded schema, and (b) json.loads a string params
before forwarding. Output schema is dropped (we pass text content only).

Configured in claude_desktop_config.json as:
  "wind-excel-mcp": { "command": "<python>", "args": ["<this file>"] }
"""
import asyncio
import json

from mcp.server.lowlevel import Server
from mcp.server.stdio import stdio_server
from mcp.client.streamable_http import streamablehttp_client
from mcp.client.session import ClientSession

UPSTREAM_URL = "http://127.0.0.1:8082/mcp"


def _relax_schema(input_schema: dict | None) -> dict | None:
    """Allow `params` to be an object OR a JSON string, keeping field hints."""
    if not input_schema:
        return input_schema
    sch = dict(input_schema)
    props = dict(sch.get("properties", {}))
    if "params" in props:
        props["params"] = {
            "anyOf": [props["params"], {"type": "string"}],
            "description": "Params object (a JSON-encoded string is also accepted).",
        }
        sch["properties"] = props
    return sch


async def main() -> None:
    async with streamablehttp_client(UPSTREAM_URL) as (read, write, _):
        async with ClientSession(read, write) as upstream:
            await upstream.initialize()

            server = Server("wind-excel-mcp")

            @server.list_tools()
            async def list_tools():
                tools = (await upstream.list_tools()).tools
                # Drop outputSchema (we forward text content only) and relax the
                # params schema so a stringified params isn't rejected client-side.
                return [
                    t.model_copy(update={
                        "outputSchema": None,
                        "inputSchema": _relax_schema(t.inputSchema),
                    })
                    for t in tools
                ]

            @server.call_tool(validate_input=False)
            async def call_tool(name, arguments):
                args = dict(arguments or {})
                p = args.get("params")
                if isinstance(p, str):
                    try:
                        args["params"] = json.loads(p)
                    except Exception:
                        pass
                result = await upstream.call_tool(name, args)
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
