# Microsoft Graph Mail MCP Server

The MCP server uses the repository's existing `.venv`; do not create an
environment inside this folder.

From the repository root, install its dependencies into the existing
environment with `uv`:

```powershell
uv pip install --python .venv\Scripts\python.exe -r mcp\requirements.txt
```

The MCP SDK is constrained to version 1.x because the server uses
`mcp.server.fastmcp.FastMCP`.

The server loads the repository-root `.env` file and uses `CLIENT_ID`,
`CLIENT_SECRET`, and `AUTHORITY`. It uses `SCOPE` if present and adds
`Mail.Send` if it is missing. The MCP server uses `MCP_REDIRECT_URI` if set,
otherwise it uses the repository's existing `REDIRECT_URI` value.

Register `MCP_REDIRECT_URI` as a Web redirect URI for the same Microsoft Entra
application used by `main.py`. The account must have delegated Graph
`Mail.Send` consent. The redirect URI must end in `/getAToken`. The server binds to `127.0.0.1` and does not require an
MCP API key; do not expose it through a network-facing proxy.

The root `pyproject.toml` pins MCP to a compatible 1.x release so `uv run`
will not replace it with an older release. Run the server from the repository
root using the existing environment:

```powershell
uv run .\mcp\server.py
```

Visit `http://localhost:9090/login` to sign in, then connect an MCP client to
`http://localhost:9090/mcp`. Only the `send_email` tool is exposed. The
delegated token cache is in memory and is cleared when the server stops.

## MCP client

The client lists the available tools, verifies `send_email` is present, and
then sends the explicitly supplied message:

```powershell
uv run .\mcp\client.py --to recipient@example.com --subject "Hello" --body "Hello from Graph API"
```

The client connects to the local server without an API key. It reports when
the MCP tool accepts the send request; this does not guarantee delivery.

Run the endpoint tests with:

```powershell
uv run python -m unittest discover -s mcp -p "test_*.py"
```

The tests cover the one-tool MCP surface. They do not mock Graph or send email.
Use the MCP client above for a real send.
