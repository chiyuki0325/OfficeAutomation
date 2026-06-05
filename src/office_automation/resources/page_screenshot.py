"""Page screenshot resource — export Word pages as PNG via PDF."""

from __future__ import annotations

import io
import tempfile
import time
from pathlib import Path

from mcp.server.fastmcp import FastMCP

from ..documents import document_manager

# Word constant
WD_FORMAT_PDF = 17


def register(mcp: FastMCP, _workspace: str) -> None:
    @mcp.resource("screenshot://{document}/{pages}", mime_type="image/png")
    def page_screenshot(document: str, pages: str) -> bytes:
        """Get page screenshots as PNG image.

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
            from PIL import Image

            images = convert_from_path(
                str(pdf_path),
                first_page=from_page,
                last_page=to_page,
                dpi=150,
                fmt="png",
            )

            if not images:
                raise ValueError(f"No pages generated for range {pages}")

            # Single page: return directly; multiple pages: stack vertically
            if len(images) == 1:
                composite = images[0]
            else:
                widths = [img.width for img in images]
                max_width = max(widths)
                total_height = sum(img.height for img in images)
                composite = Image.new("RGB", (max_width, total_height), (255, 255, 255))
                y_offset = 0
                for img in images:
                    composite.paste(img, (0, y_offset))
                    y_offset += img.height

            buf = io.BytesIO()
            composite.save(buf, format="PNG")
            return buf.getvalue()

        finally:
            # Cleanup temp files
            pdf_path.unlink(missing_ok=True)
