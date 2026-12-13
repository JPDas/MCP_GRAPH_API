import argparse
import asyncio
import os
from pathlib import Path

from dotenv import load_dotenv
from mcp import ClientSession
from mcp.client.streamable_http import streamable_http_client


ROOT_DIR = Path(__file__).resolve().parent.parent
load_dotenv(ROOT_DIR / ".env")


async def run_client(
    *,
    recipient: str,
    subject: str,
    body: str,
) -> None:
    server_url = os.getenv("MCP_SERVER_URL", "http://127.0.0.1:9090/mcp")
    tool_error: str | None = None
    async with streamable_http_client(server_url) as (
        read_stream,
        write_stream,
        _,
    ):
        async with ClientSession(read_stream, write_stream) as session:
            await session.initialize()
            tools = await session.list_tools()
            tool_names = [tool.name for tool in tools.tools]
            print(f"Available tools: {', '.join(tool_names)}")
            if "send_email" not in tool_names:
                raise RuntimeError("The MCP server does not expose send_email.")

            result = await session.call_tool(
                "send_email",
                arguments={
                    "to": recipient,
                    "subject": subject,
                    "body": body,
                },
            )
            if result.isError:
                tool_error = "\n".join(
                    item.text for item in result.content if hasattr(item, "text")
                )
            else:
                print("send_email result:")
                for item in result.content:
                    if hasattr(item, "text"):
                        print(item.text)
    if tool_error:
        raise RuntimeError(f"send_email failed: {tool_error}")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="List MCP tools and send one email through send_email."
    )
    parser.add_argument("--to", required=True, help="Recipient email address")
    parser.add_argument("--subject", required=True, help="Email subject")
    parser.add_argument("--body", required=True, help="Plain-text email body")
    args = parser.parse_args()
    try:
        asyncio.run(
            run_client(
                recipient=args.to,
                subject=args.subject,
                body=args.body,
            )
        )
    except RuntimeError as exc:
        parser.exit(1, f"Error: {exc}\n")


if __name__ == "__main__":
    main()
