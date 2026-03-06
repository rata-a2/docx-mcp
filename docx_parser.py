"""DOCX file parser using python-docx library."""

import json
from pathlib import Path

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT


def _table_to_markdown(table) -> str:
    """Convert a docx table to Markdown format."""
    rows = []
    for row in table.rows:
        cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
        rows.append(cells)

    if not rows:
        return ""

    col_count = max(len(r) for r in rows)
    lines = []
    for i, row in enumerate(rows):
        padded = row + [""] * (col_count - len(row))
        lines.append("| " + " | ".join(padded) + " |")
        if i == 0:
            lines.append("| " + " | ".join(["---"] * col_count) + " |")
    return "\n".join(lines)


def _heading_level(style_name: str) -> int | None:
    """Return heading level (1-9) if the style is a heading, else None."""
    if style_name and style_name.startswith("Heading "):
        try:
            return int(style_name.split(" ")[1])
        except (IndexError, ValueError):
            return None
    return None


def _get_images(doc: Document) -> list[str]:
    """Get list of embedded image filenames."""
    images = []
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            images.append(rel.target_ref)
    return images


def _get_headers_footers(doc: Document) -> dict:
    """Extract header and footer text from all sections."""
    result = {"headers": [], "footers": []}
    for section in doc.sections:
        # Header
        header = section.header
        if header and not header.is_linked_to_previous:
            header_text = "\n".join(p.text for p in header.paragraphs if p.text.strip())
            if header_text:
                result["headers"].append(header_text)

        # Footer
        footer = section.footer
        if footer and not footer.is_linked_to_previous:
            footer_text = "\n".join(p.text for p in footer.paragraphs if p.text.strip())
            if footer_text:
                result["footers"].append(footer_text)

    return result


def read_docx_text(path: str) -> str:
    """Read a .docx file and return plain text content.

    Paragraphs are separated by blank lines.
    Tables are rendered in Markdown format.
    Headings are prefixed with # markers.
    """
    doc = Document(path)
    lines = []

    for element in doc.element.body:
        tag = element.tag.split("}")[-1] if "}" in element.tag else element.tag

        if tag == "p":
            # Find matching paragraph object
            for para in doc.paragraphs:
                if para._element is element:
                    text = para.text.strip()
                    if not text:
                        break
                    level = _heading_level(para.style.name)
                    if level:
                        lines.append("#" * level + " " + text)
                    else:
                        lines.append(text)
                    break

        elif tag == "tbl":
            # Find matching table object
            for table in doc.tables:
                if table._element is element:
                    md = _table_to_markdown(table)
                    if md:
                        lines.append(md)
                    break

    return "\n\n".join(lines)


def read_docx_structured(path: str) -> dict:
    """Read a .docx file and return structured content.

    Returns:
        dict with keys:
        - blocks: list of {type, text, level?, style?, rows?}
        - images: list of image filenames
        - headers_footers: {headers: [...], footers: [...]}
        - metadata: {paragraphs_count, tables_count, images_count}
    """
    doc = Document(path)
    blocks = []

    for element in doc.element.body:
        tag = element.tag.split("}")[-1] if "}" in element.tag else element.tag

        if tag == "p":
            for para in doc.paragraphs:
                if para._element is element:
                    text = para.text.strip()
                    if not text:
                        break
                    style_name = para.style.name if para.style else "Normal"
                    level = _heading_level(style_name)
                    if level:
                        blocks.append({
                            "type": "heading",
                            "level": level,
                            "text": text,
                        })
                    else:
                        blocks.append({
                            "type": "paragraph",
                            "style": style_name,
                            "text": text,
                        })
                    break

        elif tag == "tbl":
            for table in doc.tables:
                if table._element is element:
                    rows = []
                    for row in table.rows:
                        cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
                        rows.append(cells)
                    if rows:
                        blocks.append({
                            "type": "table",
                            "rows": rows,
                        })
                    break

    images = _get_images(doc)
    headers_footers = _get_headers_footers(doc)

    return {
        "blocks": blocks,
        "images": images,
        "headers_footers": headers_footers,
        "metadata": {
            "paragraphs_count": len(doc.paragraphs),
            "tables_count": len(doc.tables),
            "images_count": len(images),
        },
    }
