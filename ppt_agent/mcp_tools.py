"""Application connector for the bundled MCP stdio tools."""

import asyncio
import json
import os
from pathlib import Path
import sys


class ToolError(ValueError):
    pass


def call_tools(calls: list[tuple[str, dict]]) -> list[dict]:
    """Connect once for a batch, discover tools, then run validated calls."""
    return asyncio.run(_call_tools(calls))


async def _call_tools(calls: list[tuple[str, dict]]) -> list[dict]:
    from mcp import ClientSession, StdioServerParameters
    from mcp.client.stdio import stdio_client

    executable = Path(sys.executable)
    console = executable.with_name("python.exe")
    if executable.name.lower() == "pythonw.exe" and console.is_file():
        executable = console
    # The SDK starts stdio servers with a restricted environment. Forward network settings
    # needed by Wikimedia without passing model credentials to the tool process.
    settings = ("HTTPS_PROXY", "HTTP_PROXY", "NO_PROXY", "ALL_PROXY",
                "https_proxy", "http_proxy", "no_proxy", "all_proxy",
                "SSL_CERT_FILE", "SSL_CERT_DIR", "PYTHONPATH")
    env = {name: os.environ[name] for name in settings if name in os.environ}
    params = StdioServerParameters(command=str(executable), args=["-m", "ppt_agent.mcp_server"], env=env)
    error = None
    results = []
    try:
        async with asyncio.timeout(32), stdio_client(params) as (read, write), ClientSession(read, write) as session:
            await session.initialize()
            available = {tool.name for tool in (await session.list_tools()).tools}
            for name, arguments in calls:
                if name not in available:
                    error = f"MCP 工具不可用：{name}"
                    break
                response = await session.call_tool(name, arguments)
                payload = getattr(response, "structuredContent", None)
                message = next((item.text for item in response.content if item.type == "text"), "")
                if payload is None and not response.isError:
                    try:
                        payload = json.loads(message)
                    except ValueError:
                        pass
                if response.isError or not isinstance(payload, dict):
                    text = message
                    error = f"MCP 工具 {name} 执行失败。{text[:220]}"
                    break
                results.append(payload)
    except Exception as exc:
        raise ToolError(f"无法连接内置 MCP 工具：{exc}") from exc
    if error:
        raise ToolError(error)
    return results
