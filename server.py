"""DOCX MCP Server - Read Microsoft Word (.docx) files."""

import json

from mcp.server.fastmcp import FastMCP

from docx_parser import read_docx_text, read_docx_structured as parse_docx_structured

mcp = FastMCP(
    "DocxReader",
    instructions="Read Microsoft Word (.docx) files and return their content as text or structured data.",
)


@mcp.tool()
def read_docx(file_path: str) -> str:
    """Read a .docx file and return its full text content.

    Headings are prefixed with # markers.
    Tables are rendered in Markdown format.

    Args:
        file_path: Absolute path to the .docx file
    """
    try:
        text = read_docx_text(file_path)
        return text
    except FileNotFoundError:
        return json.dumps({"error": f"File not found: {file_path}"})
    except Exception as e:
        return json.dumps({"error": str(e), "file": file_path})


@mcp.tool()
def read_docx_structured(file_path: str) -> str:
    """Read a .docx file and return structured content as JSON.

    Returns headings (with level), paragraphs (with style), tables (as row arrays),
    embedded image list, header/footer text, and document metadata.

    Args:
        file_path: Absolute path to the .docx file
    """
    try:
        data = parse_docx_structured(file_path)
        data["file"] = file_path
        return json.dumps(data, ensure_ascii=False)
    except FileNotFoundError:
        return json.dumps({"error": f"File not found: {file_path}"})
    except Exception as e:
        return json.dumps({"error": str(e), "file": file_path})
