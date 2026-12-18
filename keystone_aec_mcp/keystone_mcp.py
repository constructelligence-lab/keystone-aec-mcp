#!/usr/bin/env python3
"""MCP server: read IFC, DXF, Excel and PDF files from Claude Desktop, Cursor or any MCP client.

    pip install mcp openpyxl pypdf ezdxf ifcopenshell
    python3 keystone_mcp.py --root /path/to/your/project/files

These are the file tools of the Keystone AEC runtime. The client's own model does the reasoning; this server does not run
Keystone. It only reads files under --root; it writes only new Excel files, and only into --out if you give one. It runs no\ncode and uses no network.
"""
from __future__ import annotations

import argparse
import pathlib

HERE = pathlib.Path(__file__).resolve().parent
try:
    import aec_readers as readers                      # the published runtime folder
except ImportError:                                    # a development checkout
    import sys
    sys.path.insert(0, str(pathlib.Path.home() / "Downloads" / "constructbench"))
    from constructbench import files as readers

LIMIT = 200                                            # rows per reply, so one call cannot flood the client's context


class Project:
    """The files under one folder, parsed once each."""

    def __init__(self, root: str):
        self.root = pathlib.Path(root).resolve()
        self.cache: dict[tuple, dict] = {}

    def path(self, name: str) -> pathlib.Path:
        p = (self.root / name).resolve()
        if not p.is_relative_to(self.root) or not p.is_file():
            raise ValueError(f"no file {name!r} under the project folder")
        return p

    def tools(self, name: str, kind: str) -> dict:
        """aec_tools' namespace for one file of the given kind."""
        p = self.path(name)
        key = (str(p), p.stat().st_mtime_ns)
        if key not in self.cache:
            self.cache[key] = readers.read(p.name, p.read_bytes())
        d = self.cache[key]
        if d["kind"] != kind:
            raise ValueError(f"{name} is a {d['kind']} file, not {kind}")
        ns = {"FILES": {name: d}}
        exec(readers.HELPERS_SRC + "\n" + (HERE / "aec_tools.py").read_text(), ns)   # our two modules, never file content
        return ns


def capped(rows: list) -> dict:
    return {"total": len(rows), "shown": min(len(rows), LIMIT), "rows": rows[:LIMIT]}


def build(root: str, out: str = ""):
    try:
        from mcp.server.mcpserver import MCPServer as Server
    except ImportError:
        from mcp.server.fastmcp import FastMCP as Server
    proj, mcp = Project(root), Server("keystone-aec")

    @mcp.tool()
    def list_files() -> list[str]:
        """The IFC, DXF, Excel and PDF files in the project folder."""
        return sorted(str(p.relative_to(proj.root)) for p in proj.root.rglob("*")
                      if p.suffix.lower() in readers.READERS and p.is_file())[:500]

    @mcp.tool()
    def describe_file(file: str) -> str:
        """What a file holds: sheets, pages, layers and drawing units, or IFC classes and units."""
        p = proj.path(file)
        d = readers.read(p.name, p.read_bytes())
        return readers.outline(file, d).split(" Search helpers")[0]

    @mcp.tool()
    def ifc_elements(file: str, ifc_class: str = "", storey: str = "", name_starts: str = "", with_properties: bool = False) -> dict:
        """Elements of an IFC model, filtered by class (e.g. IfcDoor), storey name and name prefix. Values are in the model's units."""
        rows = proj.tools(file, "ifc")["ifc_find"](cls=ifc_class or None, storey=storey or None, name=name_starts or None)
        if not with_properties:
            rows = [{k: e[k] for k in ("guid", "class", "name", "type", "storey")} for e in rows]
        return capped(rows)

    @mcp.tool()
    def drawing_rooms(file: str, area_layer: str, name_layer: str) -> dict:
        """Rooms of a DXF drawing: closed polylines on area_layer, the text inside each as its name, area in m2."""
        rows = proj.tools(file, "dxf")["dxf_rooms"](area_layer, name_layer)
        return capped([{"index": r["index"], "name": r["name"], "area_m2": round(r["area_m2"], 3)} for r in rows])

    @mcp.tool()
    def drawing_entities(file: str, layer: str = "", entity_type: str = "") -> dict:
        """Entities of a DXF drawing (coordinates in drawing units), with their index in the file."""
        return capped(proj.tools(file, "dxf")["dxf_entities"](layer=layer or None, type=entity_type or None))

    @mcp.tool()
    def drawing_length(file: str, layer: str) -> dict:
        """Total length of the lines and polylines on one DXF layer, in metres."""
        ns = proj.tools(file, "dxf")
        return {"layer": layer, "length_m": round(ns["dxf_length_m"](layer), 3), "metres_per_drawing_unit": ns["dxf_scale"]()}

    @mcp.tool()
    def sheet_rows(file: str, sheet: str, first: int = 1, last: int = 100) -> dict:
        """Rows of an Excel sheet as cached values by column letter."""
        return proj.tools(file, "xlsx")["xlsx_rows"](sheet, first, min(last, first + LIMIT - 1))

    @mcp.tool()
    def sheet_formulas(file: str, sheet: str) -> dict:
        """Every formula cell of a sheet with its cached value."""
        return capped([{"cell": c, "formula": f, "value": v} for c, f, v in proj.tools(file, "xlsx")["xlsx_formulas"](sheet)])

    @mcp.tool()
    def search_pdf(file: str, query: str) -> dict:
        """Lines of a PDF containing the text, each with its PDF page number."""
        return capped(proj.tools(file, "pdf")["find"](query))

    @mcp.tool()
    def pdf_page(file: str, page: int) -> str:
        """The text of one PDF page (counting from 1)."""
        return proj.tools(file, "pdf")["page"](page)

    @mcp.tool()
    def check_quote(file: str, page: int, quote: str) -> bool:
        """True if the quote really appears on that PDF page. Use before citing."""
        return proj.tools(file, "pdf")["verify_quote"](page, quote)

    import workflows

    def load(name: str, kind: str) -> dict:
        return proj.tools(name, kind)["FILES"][name]

    def deliver(result: dict, excel_name: str) -> dict:
        """Cap the reply; also save a workbook when asked and the server was started with --out."""
        saved = ""
        if excel_name:
            if not out:
                saved = "not saved: start the server with --out <folder> to allow Excel files"
            else:
                folder = pathlib.Path(out).resolve()
                folder.mkdir(parents=True, exist_ok=True)
                target = folder / (pathlib.Path(excel_name).stem + ".xlsx")
                saved = "not saved: that file already exists" if target.exists() else workflows.write_xlsx(result, target)
        return dict(result, rows=result["rows"][:LIMIT], total_rows=len(result["rows"]), saved_to=saved)

    @mcp.tool()
    def rfi_log_summary(file: str, as_of: str, response_days: int, holidays: list[str] | None = None, excel_name: str = "") -> dict:
        """Open and overdue RFIs from a PDF RFI log, with page and quoted row. as_of and holidays are YYYY-MM-DD."""
        return deliver(workflows.rfi_log(load(file, "pdf"), as_of, response_days, holidays), excel_name)

    @mcp.tool()
    def submittal_register(file: str, excel_name: str = "") -> dict:
        """Submittals required by each section of a specification PDF, with page and quoted line."""
        return deliver(workflows.submittal_register(load(file, "pdf")), excel_name)

    @mcp.tool()
    def spec_revision_compare(old_file: str, new_file: str, excel_name: str = "") -> dict:
        """Numbered clauses added, removed or with changed figures between two specification PDFs, quoted from both."""
        return deliver(workflows.spec_compare(load(old_file, "pdf"), load(new_file, "pdf")), excel_name)

    @mcp.tool()
    def pay_application_check(file: str, retainage_percent: float | None = None, excel_name: str = "") -> dict:
        """Arithmetic check of a schedule of values (G702/G703 style) in Excel; each problem names its cell."""
        rate = None if retainage_percent is None else retainage_percent / 100
        return deliver(workflows.pay_app_check(load(file, "xlsx"), rate), excel_name)

    @mcp.tool()
    def pay_application_continuity(previous_file: str, current_file: str, excel_name: str = "") -> dict:
        """Last period's pay application against this one: brought-forward amounts, changed or missing lines, by cell."""
        return deliver(workflows.pay_app_continuity(load(previous_file, "xlsx"), load(current_file, "xlsx")), excel_name)

    @mcp.tool()
    def change_order_check(file: str, markup_cap_percent: float | None = None, excel_name: str = "") -> dict:
        """Change order pricing in Excel: quantity x rate, subtotal and total, overhead and profit against a cap."""
        return deliver(workflows.change_order_check(load(file, "xlsx"), markup_cap_percent), excel_name)

    @mcp.tool()
    def notice_deadlines(file: str, event_date: str, holidays: list[str] | None = None, as_of: str = "",
                         excel_name: str = "") -> dict:
        """Time limits for notices in a contract PDF, dated from event_date (YYYY-MM-DD), with the clause quoted."""
        return deliver(workflows.notice_deadlines(load(file, "pdf"), event_date, holidays, as_of), excel_name)

    @mcp.tool()
    def drawing_takeoff(file: str, area_layer: str = "", name_layer: str = "", excel_name: str = "") -> dict:
        """Lengths and block counts by layer of a DXF drawing, plus room areas when both layer names are given."""
        ns = proj.tools(file, "dxf")
        return deliver(workflows.drawing_takeoff(ns["FILES"][file], ns, area_layer, name_layer), excel_name)

    return mcp


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--root", required=True, help="folder whose files the tools may read")
    ap.add_argument("--out", default="", help="folder where the workflow tools may create new Excel files")
    args = ap.parse_args()
    build(args.root, args.out).run()
