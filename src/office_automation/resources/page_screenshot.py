"""Page screenshot resource — export Word pages as PNG via PDF."""

from __future__ import annotations

import base64
import tempfile
import time
from pathlib import Path

from mcp.server.fastmcp import FastMCP

from ..documents import document_manager

# Word constant
WD_FORMAT_PDF = 17


def register(mcp: FastMCP, _workspace: str) -> None:
    @mcp.resource("screenshot://{document}/{pages}")
    def page_screenshot(document: str, pages: str) -> str:
        """Get page screenshots as base64 PNG images.

        Args:
            document: Document ID (from OpenDocument).
            pages: Page range, e.g. "3" or "2-5".
        """
        doc = document_manager.get(document)
        if not doc:
            raise ValueError(f'Document "{document}" not found. Use OpenDocument first.')

        # Parse page range
        if "-" in pages:
            parts = pages.split("-")
            from_page = int(parts[0])
            to_page = int(parts[1])
        else:
            from_page = int(pages)
            to_page = from_page

        if from_page < 1 or to_page < from_page:
            raise ValueError(f"Invalid page range: {pages}")

        # Export to temp PDF
        temp_dir = Path(tempfile.gettempdir()) / "office-automation"
        temp_dir.mkdir(parents=True, exist_ok=True)

        timestamp = int(time.time() * 1000)
        pdf_path = temp_dir / f"{document}-{timestamp}.pdf"

        try:
            # Export Word doc to PDF
            doc.SaveAs2(str(pdf_path), WD_FORMAT_PDF)

            # Convert PDF pages to PNG using pdf2image
            from pdf2image import convert_from_path

            images = convert_from_path(
                str(pdf_path),
                first_page=from_page,
                last_page=to_page,
                dpi=150,
                fmt="png",
            )

            # Encode as base64
            contents: list[str] = []
            for img in images:
                import io
                buf = io.BytesIO()
                img.save(buf, format="PNG")
                contents.append(base64.b64encode(buf.getvalue()).decode("ascii"))

            if not contents:
                raise ValueError(f"No pages generated for range {pages}")

            return ",".join(contents)

        finally:
            # Cleanup temp files
            pdf_path.unlink(missing_ok=True)
