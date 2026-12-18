"""Readers for IFC, DXF, Excel and PDF files (from ConstructBench)."""
from __future__ import annotations

import base64
import io
from typing import Any


# ── readers (harness) ─────────────────────────────────────────────────────────────────────────────────────────────


def _jsonable(v: Any) -> Any:
    if v is None or isinstance(v, (bool, int, float, str)):
        return v
    if isinstance(v, (list, tuple)):
        return [_jsonable(x) for x in v]
    if isinstance(v, dict):
        return {str(k): _jsonable(x) for k, x in v.items()}
    if hasattr(v, "isoformat"):
        return v.isoformat()
    return str(v)


def read_xlsx(data: bytes) -> dict:
    """{'kind': 'xlsx', 'sheets': [{'name', 'state' (visible/hidden), 'merged': ['A1:D1'], 'cells': {'F12':
    {'value': cached value, 'formula': '=C12*E12' or None}}}]} — both what the cell shows and how it got there."""
    import openpyxl
    f = openpyxl.load_workbook(io.BytesIO(data), data_only=False)
    v = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    sheets = []
    for ws in f.worksheets:
        wv = v[ws.title]
        cells = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                formula = c.value if isinstance(c.value, str) and c.value.startswith("=") else None
                cells[c.coordinate] = {"value": _jsonable(wv[c.coordinate].value if formula else c.value), "formula": formula}
        sheets.append({"name": ws.title, "state": ws.sheet_state, "merged": [str(r) for r in ws.merged_cells.ranges],
                       "cells": cells})
    return {"kind": "xlsx", "sheets": sheets}


def read_pdf(data: bytes) -> dict:
    """{'kind': 'pdf', 'pages': [text of page 1, …], 'layout': [the same pages with column positions kept]} — 'pages'
    is reading-order text (empty table cells vanish); 'layout' pads with spaces so columns line up, as on paper."""
    from pypdf import PdfReader
    pages = PdfReader(io.BytesIO(data)).pages
    return {"kind": "pdf", "pages": [p.extract_text() or "" for p in pages],
            "layout": [p.extract_text(extraction_mode="layout") or "" for p in pages]}


def read_dxf(data: bytes) -> dict:
    """{'kind': 'dxf', 'units': INSUNITS code (4 = mm, 6 = m, 1 = in, 2 = ft), 'layers': [...], 'entities': [...]}.
    Entities keep the drawing's own coordinates: LINE {start, end}, LWPOLYLINE {points, closed}, CIRCLE/ARC {center,
    radius}, TEXT/MTEXT {text, insert}, INSERT {block, insert, rotation, xscale, yscale, attribs}, POLYLINE {points, closed},
    DIMENSION {measurement, text}, POINT {location}, HATCH {pattern, paths}; each has 'type' and 'layer'."""
    import ezdxf
    doc = ezdxf.read(io.StringIO(data.decode("utf-8", "replace")))
    ents = []
    for e in doc.modelspace():
        t, d = e.dxftype(), {"type": e.dxftype(), "layer": e.dxf.layer}
        if t == "LINE":
            d.update(start=list(e.dxf.start)[:2], end=list(e.dxf.end)[:2])
        elif t == "LWPOLYLINE":
            d.update(points=[[p[0], p[1]] for p in e.get_points("xy")], closed=bool(e.closed))
        elif t in ("CIRCLE", "ARC"):
            d.update(center=list(e.dxf.center)[:2], radius=e.dxf.radius)
        elif t in ("TEXT", "MTEXT"):
            d.update(text=e.dxf.text if t == "TEXT" else e.plain_text(), insert=list(e.dxf.insert)[:2])
        elif t == "INSERT":
            d.update(block=e.dxf.name, insert=list(e.dxf.insert)[:2], rotation=e.dxf.rotation,
                     xscale=e.dxf.xscale, yscale=e.dxf.yscale)
            if e.attribs:                                   # door numbers, room tags: real drawings keep them here
                d["attribs"] = {a.dxf.tag: a.dxf.text for a in e.attribs}
        elif t == "POLYLINE" and (e.is_2d_polyline or e.is_3d_polyline):
            d.update(points=[[v.dxf.location.x, v.dxf.location.y] for v in e.vertices], closed=bool(e.is_closed))
        elif t == "DIMENSION":
            try:
                m = e.get_measurement()
                m = float(m) if isinstance(m, (int, float)) else None
            except Exception:                               # malformed dimension: keep its text, not a number
                m = None
            d.update(measurement=m, text=e.dxf.get("text", ""))
        elif t == "POINT":
            d.update(location=list(e.dxf.location)[:2])
        elif t == "HATCH":                                  # straight-edged boundaries only (vertices of polyline paths)
            d.update(pattern=e.dxf.pattern_name,
                     paths=[[[v[0], v[1]] for v in p.vertices] for p in e.paths if hasattr(p, "vertices")])
        else:
            continue
        ents.append(d)
    return {"kind": "dxf", "units": int(doc.header.get("$INSUNITS", 0)), "layers": sorted(l.dxf.name for l in doc.layers),
            "entities": ents}


def read_ifc(data: bytes) -> dict:
    """{'kind': 'ifc', 'schema', 'units': {'LENGTHUNIT': 'MILLIMETRE', …}, 'elements': [{'id', 'guid', 'class', 'name',
    'type' (type object name), 'storey', 'predefined', 'psets': {set: {prop: value}}}]}. Property and quantity values
    are as written in the file — in the project's units (see 'units'), not converted."""
    import tempfile
    import ifcopenshell
    import ifcopenshell.util.element as E
    with tempfile.NamedTemporaryFile(suffix=".ifc") as tmp:
        tmp.write(data); tmp.flush()
        m = ifcopenshell.open(tmp.name)
    units = {}
    for ua in m.by_type("IfcUnitAssignment"):
        for u in ua.Units:
            if u.is_a("IfcSIUnit"):
                units[u.UnitType] = (u.Prefix + "" if u.Prefix else "") + u.Name
            elif hasattr(u, "UnitType") and hasattr(u, "Name"):
                units[u.UnitType] = u.Name
    elements = []
    for el in m.by_type("IfcElement") + m.by_type("IfcSpace"):
        if el.is_a("IfcOpeningElement") or el.is_a("IfcVirtualElement"):
            continue
        container = E.get_container(el) if not el.is_a("IfcSpace") else E.get_aggregate(el)
        t = E.get_type(el)
        psets = {k: {p: _jsonable(x) for p, x in v.items() if p != "id"} for k, v in E.get_psets(el).items()}
        elements.append({"id": el.id(), "guid": el.GlobalId, "class": el.is_a(), "name": el.Name,
                         "type": t.Name if t else None, "storey": container.Name if container else None,
                         "predefined": _jsonable(getattr(el, "PredefinedType", None)), "psets": psets})
    return {"kind": "ifc", "schema": m.schema, "units": units, "elements": elements}


# Search helpers for long PDFs, defined in the sandbox beside FILES (Toolbox passes them as the program's prelude when a task
# has a PDF). They read FILES only; page numbers are 1-based PDF page numbers, as printed in the page header.
HELPERS_SRC = r"""
def _pdfs(file=None):
    names = [file] if file else [n for n, d in FILES.items() if d.get('kind') == 'pdf']
    return [(n, FILES[n]['pages']) for n in names]

def pages(file=None):
    '''Number of pages of a PDF (the only PDF, or the named one).'''
    return len(_pdfs(file)[0][1])

def page(n, file=None):
    '''Text of PDF page n (1-based).'''
    return _pdfs(file)[0][1][n - 1]

def find(query, file=None, regex=False, ignore_case=True):
    '''Every line matching the query: [{'file', 'page', 'line'}] in document order. Plain text unless regex=True.'''
    import re
    pat = re.compile(query if regex else re.escape(query), re.I if ignore_case else 0)
    return [{'file': n, 'page': i + 1, 'line': ln.strip()} for n, pg in _pdfs(file) for i, t in enumerate(pg)
            for ln in t.splitlines() if pat.search(ln)]

def toc(file=None):
    '''Headings (SECTION / ARTICLE / ADDENDUM / PART lines) with their page: [{'file', 'page', 'line'}].'''
    return find(r'^\s*(SECTION|ARTICLE|ADDENDUM|DIVISION|PART)\b', file, regex=True, ignore_case=False)
"""


READERS = {".xlsx": read_xlsx, ".pdf": read_pdf, ".dxf": read_dxf, ".ifc": read_ifc}


def read(name: str, data: bytes) -> dict:
    ext = name[name.rfind("."):].lower()
    if ext not in READERS:
        raise ValueError(f"no reader for {name}")
    return READERS[ext](data)


def load(files: list[dict]) -> dict[str, dict]:
    """A task's files -> FILES for the sandbox."""
    return {f["name"]: read(f["name"], base64.b64decode(f["data"])) for f in files or []}


def outline(name: str, d: dict) -> str:
    """One or two lines per file for the tool description: what is there, never the answer."""
    k = d.get("kind")
    if k == "xlsx":
        parts = [f"'{s['name']}'" + (" (hidden)" if s["state"] != "visible" else "") + f" {len(s['cells'])} cells"
                 for s in d["sheets"]]
        return (f"FILES[{name!r}] is an Excel workbook: {{'sheets': [{{'name', 'state', 'merged', 'cells': {{'A1': "
                f"{{'value', 'formula'}}}}}}]}} — sheets " + ", ".join(parts) + ". 'value' is the cached result Excel "
                "shows; 'formula' is the formula text, or None for a typed value.")
    if k == "pdf":
        return (f"FILES[{name!r}] is a PDF: {{'pages': [text, …], 'layout': [text with columns kept, …]}} — "
                f"{len(d['pages'])} pages, page 1 begins {d['pages'][0][:70]!r}. In 'pages' an empty table cell "
                "disappears; use 'layout' to read tables by column." + (
                    " Search helpers are defined: find(text, file=None, regex=False) -> [{'file','page','line'}], page(n, file=None), "
                    "pages(file=None), toc(file=None). Page numbers are PDF page numbers counting from 1; search first and read "
                    "only the pages you need." if len(d['pages']) > 12 else ""))
    if k == "dxf":
        from collections import Counter
        c = Counter(e["type"] for e in d["entities"])
        return (f"FILES[{name!r}] is a DXF drawing: {{'units' (INSUNITS: 4 mm, 6 m, 1 in, 2 ft), 'layers', 'entities': "
                f"[{{'type', 'layer', …}}]}} — units {d['units']}, layers {', '.join(d['layers'])}; entities "
                + ", ".join(f"{n} {t}" for t, n in sorted(c.items())) + ".")
    if k == "ifc":
        from collections import Counter
        c = Counter(e["class"] for e in d["elements"])
        return (f"FILES[{name!r}] is an IFC model ({d['schema']}): {{'units', 'elements': [{{'id', 'guid', 'class', 'name', "
                f"'type', 'storey', 'predefined', 'psets'}}]}} — units {d['units']}; " + ", ".join(
                    f"{n} {t}" for t, n in sorted(c.items())) + ". Values are in the project units.")
    return f"FILES[{name!r}]"
