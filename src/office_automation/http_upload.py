"""HTTP upload endpoint for flat workspace file uploads."""

from __future__ import annotations

import hashlib
import mimetypes
import re
from pathlib import Path

from starlette.requests import Request
from starlette.responses import JSONResponse, Response
from starlette.routing import Route


_FILENAME_SAFE_CHARS = re.compile(r"[^\w.-]+", re.UNICODE)


def _clean_filename(filename: str | None) -> str:
    """Return a filesystem-safe basename for a flat workspace."""
    raw_name = (filename or "upload.bin").replace("\\", "/").split("/")[-1]
    cleaned = _FILENAME_SAFE_CHARS.sub("_", raw_name.strip())
    cleaned = cleaned.strip("._")
    if not cleaned:
        return "upload.bin"
    return cleaned[:180]


def _available_target(workspace: str, filename: str) -> Path:
    ws = Path(workspace).resolve()
    base = Path(filename).stem
    suffix = Path(filename).suffix
    target = ws / filename
    counter = 1
    while target.exists():
        target = ws / f"{base}-{counter}{suffix}"
        counter += 1
    return target


def _mime_type(filename: str) -> str:
    mime_type, _encoding = mimetypes.guess_type(filename)
    return mime_type or "application/octet-stream"


def create_upload_route(workspace: str) -> Route:
    async def upload(request: Request) -> Response:
        if request.method != "POST":
            return JSONResponse({"error": "method not allowed"}, status_code=405)

        form = await request.form()
        upload_file = form.get("file")
        if not hasattr(upload_file, "filename") or not hasattr(upload_file, "read"):
            return JSONResponse(
                {"error": 'multipart field "file" is required'},
                status_code=400,
            )

        filename = _clean_filename(upload_file.filename)
        target = _available_target(workspace, filename)

        digest = hashlib.sha256()
        size = 0
        with target.open("wb") as output:
            while chunk := await upload_file.read(1024 * 1024):
                size += len(chunk)
                digest.update(chunk)
                output.write(chunk)

        stored_name = target.name
        return JSONResponse(
            {
                "filename": stored_name,
                "path": stored_name,
                "size": size,
                "mime_type": _mime_type(stored_name),
                "sha256": digest.hexdigest(),
                "resource_uri": f"workspace-file://{stored_name}",
            }
        )

    return Route("/upload", endpoint=upload, methods=["POST"])
