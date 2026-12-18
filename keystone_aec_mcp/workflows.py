"""Ready-made construction checks over one file each, with a source (page or cell, and the quoted text) on every row.
No model is involved: each result can be checked against the file. Returns {"summary": {...}, "rows": [...], "notes": [...]}."""
from __future__ import annotations

import datetime as dt
import re

DATE = re.compile(r"\b(\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{4})\b")


def _date(s: str, day_first: bool = True) -> dt.date:
    if "-" in s:
        return dt.date.fromisoformat(s)
    a, b, y = map(int, s.split("/"))
    return dt.date(y, b, a) if day_first else dt.date(y, a, b)


def _working_days_after(d: dt.date, n: int, holidays: set) -> dt.date:
    while n > 0:
        d += dt.timedelta(days=1)
        if d.weekday() < 5 and d not in holidays:
            n -= 1
    return d


def rfi_log(pdf: dict, as_of: str, response_days: int, holidays: list | None = None, day_first: bool = True) -> dict:
    """Open and overdue RFIs from a PDF log whose rows hold an RFI number, a Sent date and, once answered, a second date."""
    status, hol = dt.date.fromisoformat(as_of), {dt.date.fromisoformat(h) for h in holidays or []}
    rows = []
    for n, text in enumerate(pdf["layout"], 1):
        for line in text.splitlines():
            m = re.match(r"\s*(RFI[\s#-]*\d+)\b", line, re.I)
            dates = DATE.findall(line)
            if not m or not dates:
                continue
            sent = _date(dates[0], day_first)
            answered = _date(dates[1], day_first) if len(dates) > 1 else None
            due = _working_days_after(sent, response_days, hol)
            rows.append({"rfi": m.group(1), "sent": sent.isoformat(), "answered": answered.isoformat() if answered else "",
                         "due": due.isoformat(), "state": "answered" if answered else "OVERDUE" if status > due else "open",
                         "page": n, "quote": " ".join(line.split())})
    answered = [r for r in rows if r["answered"]]
    spans = [(dt.date.fromisoformat(r["answered"]) - dt.date.fromisoformat(r["sent"])).days for r in answered]
    return {"summary": {"rfis": len(rows), "answered": len(answered), "open": len(rows) - len(answered),
                        "overdue": sum(r["state"] == "OVERDUE" for r in rows),
                        "mean_response_calendar_days": round(sum(spans) / len(spans), 2) if spans else None},
            "rows": rows, "notes": [f"Overdue means the log date {as_of} is after {response_days} working days from Sent.",
                                    "A row with one date is treated as unanswered."]}


def submittal_register(pdf: dict) -> dict:
    """Required submittals per specification section: the lettered or numbered items under each SUBMITTALS paragraph."""
    rows, section, inside = [], None, False
    for n, text in enumerate(pdf["pages"], 1):
        for line in text.splitlines():
            s = line.strip()
            m = re.match(r"SECTION\s+([\d ]{6,}\d)\s*[-–—]?\s*(.*)", s)
            if m:
                section, inside = (m.group(1).strip(), m.group(2).strip()), False
            elif re.match(r"(\d+\.\d+\s+)?[A-Z ]*SUBMITTALS\b", s):
                inside = True
            elif inside and re.match(r"([A-Z]|\d{1,2})\.\s+\S", s):
                rows.append({"section": section[0] if section else "", "title": section[1] if section else "",
                             "submittal": re.sub(r"^\w+\.\s+", "", s).rstrip("."), "page": n, "quote": s})
            elif inside and re.match(r"(PART\s+\d|\d+\.\d+\s)", s):
                inside = False
    return {"summary": {"sections_with_submittals": len({r["section"] for r in rows}), "items": len(rows)}, "rows": rows,
            "notes": ["Only items listed under a SUBMITTALS paragraph are included."]}


def _clauses(pdf: dict) -> dict:
    out = {}
    for n, text in enumerate(pdf["pages"], 1):
        for line in text.splitlines():
            m = re.match(r"\s*(\d{1,2}\.\d{1,2})\s+(\S.*)", line)
            if m:
                out.setdefault(m.group(1), (n, " ".join(line.split())))
    return out


def spec_compare(old: dict, new: dict) -> dict:
    """Numbered clauses added, removed, or whose money or day figures changed (first line of each clause)."""
    a, b = _clauses(old), _clauses(new)
    key = lambda c: [int(x) for x in c.split(".")]
    figures = lambda t: re.findall(r"\$\s?[\d,]+(?:\.\d+)?|\b\d+(?:\.\d+)?\s?%|\b\d+\s+(?:calendar |working )?days?\b", t)
    rows = []
    for c in sorted(set(a) | set(b), key=key):
        kind = "added" if c not in a else "removed" if c not in b else "figure changed" if figures(a[c][1]) != figures(b[c][1]) else None
        if kind:
            rows.append({"clause": c, "change": kind, "old_page": a.get(c, ("", ""))[0], "old_quote": a.get(c, ("", ""))[1],
                         "new_page": b.get(c, ("", ""))[0], "new_quote": b.get(c, ("", ""))[1]})
    return {"summary": {k: sum(r["change"] == k for r in rows) for k in ("added", "removed", "figure changed")}, "rows": rows,
            "notes": ["Compares the first line of each numbered clause; wording changes further down are not detected."]}


PAY = {"scheduled": "scheduled value", "previous": "previous", "current": "this period", "stored": "stored",
       "total": "total completed", "percent": "%", "balance": "balance", "retainage": "retainage"}


def pay_app_check(xlsx: dict, retainage_rate: float | None = None, tolerance: float = 0.01) -> dict:
    """Line arithmetic of a G702/G703-style schedule of values: totals, percent, balance, retainage, over-billing."""
    rows, checked = [], 0
    for sh in xlsx["sheets"]:
        cells = {}
        for ref, c in sh["cells"].items():
            m = re.match(r"([A-Z]+)(\d+)", ref)
            cells.setdefault(int(m.group(2)), {})[m.group(1)] = c["value"]
        head, cols = None, {}
        for r in sorted(cells):
            found = {}
            for col, v in cells[r].items():
                for name, word in PAY.items():
                    if isinstance(v, str) and word in v.lower() and name not in found:
                        found[name] = col
                        break
            if {"scheduled", "total"} <= set(found):
                head, cols = r, found
                break
        if head is None:
            continue
        for r in sorted(x for x in cells if x > head):
            get = lambda k: cells[r].get(cols.get(k)) if k in cols else None
            num = lambda k: get(k) if isinstance(get(k), (int, float)) else 0.0
            label = next((v for v in cells[r].values() if isinstance(v, str)), "")
            if not isinstance(get("scheduled"), (int, float)) or not isinstance(get("total"), (int, float)) or "total" in label.lower():
                continue
            checked += 1

            def bad(what, k, expected):
                rows.append({"sheet": sh["name"], "cell": f"{cols[k]}{r}", "line": label, "problem": what,
                             "shown": get(k), "expected": round(expected, 2)})
            total = num("previous") + num("current") + num("stored")
            if {"previous", "current"} <= set(cols) and abs(num("total") - total) > tolerance:
                bad("total is not previous + this period + stored", "total", total)
            if num("total") - num("scheduled") > tolerance:
                bad("billed more than the scheduled value", "total", num("scheduled"))
            if "balance" in cols and abs(num("balance") - (num("scheduled") - num("total"))) > tolerance:
                bad("balance is not scheduled value - total", "balance", num("scheduled") - num("total"))
            if "percent" in cols and isinstance(get("percent"), (int, float)) and num("scheduled"):
                pct, want = get("percent"), num("total") / num("scheduled")
                if abs((pct / 100 if pct > 1.5 else pct) - want) > 0.005:
                    bad("percent complete does not match", "percent", want * 100 if pct > 1.5 else want)
            if retainage_rate is not None and "retainage" in cols:
                want = num("total") * retainage_rate
                if abs(num("retainage") - want) > max(tolerance, 0.5):
                    bad(f"retainage is not {retainage_rate:.0%} of total", "retainage", want)
    return {"summary": {"lines_checked": checked, "problems": len(rows)}, "rows": rows,
            "notes": [] if checked else ["No schedule of values found: a header row needs 'Scheduled Value' and 'Total Completed'."]}


def drawing_takeoff(dxf: dict, ns: dict, area_layer: str = "", name_layer: str = "") -> dict:
    """Lengths and block counts by layer, plus room areas if the two layers are given. ns: aec_tools for the drawing."""
    ents = dxf["entities"]
    rows = []
    for layer in sorted({e["layer"] for e in ents}):
        here = [e for e in ents if e["layer"] == layer]
        length = ns["dxf_length_m"](layer)
        if length:
            rows.append({"item": "length", "layer": layer, "name": "", "quantity": round(length, 3), "unit": "m"})
        blocks: dict = {}
        for e in here:
            if e["type"] == "INSERT":
                blocks[e["block"]] = blocks.get(e["block"], 0) + 1
        rows += [{"item": "block count", "layer": layer, "name": k, "quantity": v, "unit": "nr"} for k, v in sorted(blocks.items())]
    if area_layer and name_layer:
        rows += [{"item": "room area", "layer": area_layer, "name": r["name"], "quantity": round(r["area_m2"], 3), "unit": "m2"}
                 for r in ns["dxf_rooms"](area_layer, name_layer)]
    return {"summary": {"layers": len({e["layer"] for e in ents}), "lines": len(rows)}, "rows": rows,
            "notes": ["Quantities come from the drawing's geometry and units; check the units code if a figure looks wrong."]}


def write_xlsx(result: dict, path) -> str:
    """Rows, summary and notes to a new workbook. Text from a file is stored as text, never as a formula."""
    import openpyxl
    wb = openpyxl.Workbook()

    def put(ws, values):
        ws.append(values)
        for c in ws[ws.max_row]:
            if isinstance(c.value, str):
                c.data_type = "s"
    ws = wb.active
    ws.title = "Results"
    cols = list(result["rows"][0]) if result["rows"] else ["result"]
    put(ws, cols)
    for r in result["rows"] or [{"result": "nothing found"}]:
        put(ws, [r.get(c, "") for c in cols])
    for k, c in enumerate(cols):
        ws.column_dimensions[openpyxl.utils.get_column_letter(k + 1)].width = 60 if "quote" in c else 18
    ws.freeze_panes = "A2"
    info = wb.create_sheet("Summary")
    for k, v in result["summary"].items():
        put(info, [k, v])
    for note in result["notes"]:
        put(info, ["note", note])
    wb.save(path)
    return str(path)
