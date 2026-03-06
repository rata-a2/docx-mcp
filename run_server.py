"""Entry point for DOCX MCP Server (stdio transport)."""

import sys

# Ensure UTF-8 encoding for stdio on Windows
sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

from server import mcp

if __name__ == "__main__":
    mcp.run(transport="stdio")
