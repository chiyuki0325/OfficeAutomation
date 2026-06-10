"""OfficeAutomation MCP server entry point."""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

from mcp.server.fastmcp import FastMCP

from .tools import register_all_tools
from .resources import register_all_resources
from .documents import set_binding_mode
from .http_upload import create_upload_route


def run_http(mcp: FastMCP, workspace: str, transport: str) -> None:
    """Run selected HTTP MCP transports plus the binary upload endpoint."""
    import anyio
    import uvicorn

    async def run_async() -> None:
        if transport == "sse":
            app = mcp.sse_app()
        else:
            app = mcp.streamable_http_app()
            if transport == "all":
                app.routes.extend(mcp.sse_app().routes)

        app.routes.append(create_upload_route(workspace))

        config = uvicorn.Config(
            app,
            host=mcp.settings.host,
            port=mcp.settings.port,
            log_level=mcp.settings.log_level.lower(),
        )
        server = uvicorn.Server(config)
        await server.serve()

    anyio.run(run_async)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="office-automation",
        description="MCP server for Office automation via COM",
    )
    parser.add_argument(
        "workspace",
        help="Workspace directory (required)",
    )
    parser.add_argument(
        "-H", "--host",
        default="127.0.0.1",
        help="Listen host (default: 127.0.0.1)",
    )
    parser.add_argument(
        "-p", "--port",
        type=int,
        default=3000,
        help="Listen port (default: 3000)",
    )
    parser.add_argument(
        "--transport",
        choices=("all", "streamable-http", "sse"),
        default="all",
        help="MCP transport (default: all; exposes /mcp and /sse)",
    )
    parser.add_argument(
        "--late-binding",
        action="store_true",
        default=False,
        help="Use late binding (IDispatch) instead of early binding "
             "(gencache.EnsureDispatch). Late binding avoids makepy overhead "
             "but is slower and lacks compile-time type information.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    # Expand ~ and resolve (os.path.expanduser works on Windows)
    workspace = str(Path(os.path.expanduser(args.workspace)).resolve())

    if not Path(workspace).is_dir():
        print(f"Error: {workspace} is not a directory", file=sys.stderr)
        sys.exit(1)

    # Set COM binding mode before tools register
    set_binding_mode(early=not args.late_binding)

    print(f"Workspace: {workspace}", file=sys.stderr)
    print(f"Listen:    {args.host}:{args.port}", file=sys.stderr)
    print(f"Transport: {args.transport}", file=sys.stderr)
    if args.transport in ("all", "streamable-http"):
        print(f"Endpoint:  http://{args.host}:{args.port}/mcp", file=sys.stderr)
    if args.transport in ("all", "sse"):
        print(f"SSE:       http://{args.host}:{args.port}/sse", file=sys.stderr)
    print(f"Upload:    http://{args.host}:{args.port}/upload", file=sys.stderr)
    print(f"Binding:   {'late (IDispatch)' if args.late_binding else 'early (gencache)'}", file=sys.stderr)

    mcp = FastMCP(
        "office-automation",
        host=args.host,
        port=args.port,
        streamable_http_path="/mcp",
    )
    register_all_tools(mcp, workspace)
    register_all_resources(mcp, workspace)

    run_http(mcp, workspace, args.transport)


if __name__ == "__main__":
    main()
