"""mcp-email MCP server."""
from hardmcp.server import create_mcp_server
from mcp_email.providers import create_client
from mcp_email.tools import register_all

mcp, main = create_mcp_server(
    "mcp-email",
    register_all,
    create_client,
    lambda c: c.close(),
)

if __name__ == "__main__":
    main()
