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
    print(f"Binding:   {'late (IDispatch)' if args.late_binding else 'early (gencache)'}", file=sys.stderr)

    mcp = FastMCP("office-automation", host=args.host, port=args.port)
    register_all_tools(mcp, workspace)
    register_all_resources(mcp, workspace)

    mcp.run(transport="sse")


if __name__ == "__main__":
    main()
