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

Resilience (2026-06-12): the upstream session is opened PER REQUEST, not once
for the proxy's lifetime. A lifetime session meant (a) hard exit if 8082 was
down when Desktop spawned us, and (b) a permanently broken proxy after an
8082 restart, with no reconnect path until Desktop itself was restarted.
Per-call connect+initialize costs ~tens of ms — noise next to seconds-level
Excel calls. Calls also carry a hard timeout, and upstream CallToolResults
are forwarded WHOLE so the isError flag survives (returning only .content
made the lowlevel Server re-wrap everything as isError=False — upstream
failures arrived at Cowork marked successful).

Configured in claude_desktop_config.json as:
  "wind-excel-mcp": { "command": "<python>", "args": ["<this file>"] }
"""
import asyncio
import json
from contextlib import asynccontextmanager

import mcp.types as types
from mcp.server.lowlevel import Server
from mcp.server.stdio import stdio_server
from mcp.client.streamable_http import streamablehttp_client
from mcp.client.session import ClientSession

UPSTREAM_URL = "http://127.0.0.1:8082/mcp"

# Hard ceiling per forwarded call. Excel-side formula timeouts top out at
# 120s (WSET), but a multi-code wind_get_macro runs several =edb() calls
# sequentially — be generous, just never infinite.
CALL_TIMEOUT_S = 600

# Desktop may spawn this proxy at logon BEFORE the Task Scheduler 8082
# instance is up — retry the first list_tools for ~30s before giving up.
LIST_RETRY_DELAYS = (0, 2, 4, 8, 15)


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


@asynccontextmanager
async def upstream_session():
    """One ephemeral upstream session per request (see module docstring)."""
    async with streamablehttp_client(UPSTREAM_URL) as (read, write, _):
        async with ClientSession(read, write) as s:
            await s.initialize()
            yield s


def _error_result(msg: str) -> types.CallToolResult:
    return types.CallToolResult(
        content=[types.TextContent(type="text", text=msg)],
        isError=True,
    )


async def main() -> None:
    server = Server("wind-excel-mcp")

    @server.list_tools()
    async def list_tools():
        last_exc: Exception | None = None
        for delay in LIST_RETRY_DELAYS:
            if delay:
                await asyncio.sleep(delay)
            try:
                async with upstream_session() as upstream:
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
            except Exception as e:
                last_exc = e
        raise RuntimeError(
            f"wind-excel-mcp upstream {UPSTREAM_URL} unreachable ({last_exc!r}). "
            "Is the 'wind-excel-mcp HTTP Backend' Task Scheduler task running "
            "and the Wind terminal logged in?"
        )

    @server.call_tool(validate_input=False)
    async def call_tool(name, arguments):
        args = dict(arguments or {})
        p = args.get("params")
        if isinstance(p, str):
            try:
                args["params"] = json.loads(p)
            except Exception:
                pass
        try:
            async with upstream_session() as upstream:
                # Forward the CallToolResult itself so isError survives.
                # The timeout MUST be caught INSIDE the async-with: if it
                # propagated through the context managers, anyio would wrap
                # it into an ExceptionGroup and an outer `except
                # TimeoutError` would never match (verified on anyio 4.13).
                try:
                    return await asyncio.wait_for(
                        upstream.call_tool(name, args), CALL_TIMEOUT_S
                    )
                except TimeoutError:
                    return _error_result(
                        f"wind-excel-mcp: upstream call '{name}' exceeded "
                        f"{CALL_TIMEOUT_S}s — Excel/Wind is likely wedged. "
                        "Check the Wind terminal (logged in?) and the 8082 "
                        "instance."
                    )
        except Exception as e:
            return _error_result(
                f"wind-excel-mcp: upstream {UPSTREAM_URL} unreachable or "
                f"failed mid-call ({e!r}). Check the 'wind-excel-mcp HTTP "
                "Backend' Task Scheduler task and the Wind terminal login."
            )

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
