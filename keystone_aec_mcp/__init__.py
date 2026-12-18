"""Keystone AEC MCP server: construction file tools for Claude Desktop, Cursor and other MCP clients."""
import pathlib
import sys

__version__ = "0.1.0"


def main() -> None:
    sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))   # the modules import each other by plain name
    import argparse

    import keystone_mcp
    ap = argparse.ArgumentParser(prog="keystone-aec-mcp", description="Read IFC, DXF, Excel and PDF construction files over MCP.")
    ap.add_argument("--root", required=True, help="folder whose files the tools may read")
    ap.add_argument("--out", default="", help="folder where the workflow tools may create new Excel files")
    args = ap.parse_args()
    keystone_mcp.build(args.root, args.out).run()
