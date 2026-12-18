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
# patterns for those words; a "retainage %" or "retainage rate" column is a setting, not the amount held
PAY_PATTERNS = {**{k: re.escape(w) for k, w in PAY.items()}, "retainage": r"retainage(?!.*(%|rate|override))"}


def _unsaved(*books: dict) -> list:
    """A note when formulas carry no saved result: those lines cannot be checked and must not pass silently."""
    n = sum(bool(c.get("formula")) and c.get("value") is None for b in books for sh in b["sheets"] for c in sh["cells"].values())
    return [f"NOT CHECKED: {n} formula cells have no saved result. Open the workbook in Excel, save it and run again."] if n else []


UNSAVED = object()      # a formula with no saved result: unknown, which is not the same as zero


def _table(sheet: dict, words: dict, need: set):
    """The first header row naming every column in `need`, the column of each named word, and the rows below it."""
    cells: dict = {}
    for ref, c in sheet["cells"].items():
        m = re.match(r"([A-Z]+)(\d+)", ref)
        unsaved = c.get("formula") and c.get("value") is None
        cells.setdefault(int(m.group(2)), {})[m.group(1)] = UNSAVED if unsaved else c["value"]
    order = lambda col: (len(col), col)
    # one header row first, then two or three read together: AIA G703 splits its column titles over several rows
    for depth in (1, 2, 3):
        for r in sorted(cells):
            head: dict = {}
            for x in range(r, r + depth):
                for col, v in cells.get(x, {}).items():
                    if isinstance(v, str):
                        head[col] = f"{head.get(col, '')} {v}".strip()
            cols: dict = {}
            for col in sorted(head, key=order):
                for name, word in words.items():
                    if name not in cols and re.search(word, " ".join(head[col].lower().split())):
                        cols[name] = col
                        break
            if need <= set(cols):
                return cols, [(x, cells[x]) for x in sorted(cells) if x >= r + depth]
    return None, []


def _number(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _schedule(xlsx: dict) -> dict:
    """Schedule-of-values lines by item label: {key: {"sheet", "row", "cols", "cells", "label"}}."""
    out: dict = {}
    for sh in xlsx["sheets"]:
        cols, body = _table(sh, PAY_PATTERNS, {"scheduled", "total"})
        for r, row in body:
            label = " ".join(str(v) for v in row.values() if isinstance(v, str)).strip()
            if _number(row.get(cols["scheduled"])) is None or "total" in label.lower():
                continue
            out.setdefault(label.lower() or f"row {r}", {"sheet": sh["name"], "row": r, "cols": cols, "cells": row, "label": label})
    return out


def pay_app_continuity(previous: dict, current: dict, tolerance: float = 0.01) -> dict:
    """This period's pay application against last period's: brought-forward amounts, scheduled values, missing lines."""
    old, new, rows = _schedule(previous), _schedule(current), []
    value = lambda line, k: _number(line["cells"].get(line["cols"].get(k))) or 0.0
    ref = lambda line, k: f'{line["cols"][k]}{line["row"]}' if k in line["cols"] else f'row {line["row"]}'

    def bad(line, k, problem, before, now, before_cell):
        rows.append({"sheet": line["sheet"], "cell": ref(line, k), "line": line["label"], "problem": problem,
                     "previous_application": before, "this_application": now, "previous_cell": before_cell})
    for key, line in new.items():
        if key not in old:
            bad(line, "scheduled", "line was not on the previous application", "", value(line, "scheduled"), "")
            continue
        was = old[key]
        if any(x["cells"].get(x["cols"].get(k)) is UNSAVED for x in (line, was) for k in ("previous", "current", "total")):
            continue
        if abs(value(line, "scheduled") - value(was, "scheduled")) > tolerance:
            bad(line, "scheduled", "scheduled value changed: needs an approved change order", value(was, "scheduled"),
                value(line, "scheduled"), ref(was, "scheduled"))
        if "previous" in line["cols"]:
            installed = value(was, "previous") + value(was, "current")
            # some forms carry stored materials forward, AIA G703 does not: either figure is accepted
            if min(abs(value(line, "previous") - installed), abs(value(line, "previous") - value(was, "total"))) > tolerance:
                bad(line, "previous", "brought-forward amount does not match last application", round(installed, 2),
                    value(line, "previous"), ref(was, "total"))
    for key, was in old.items():
        if key not in new:
            bad(was, "total", "line on the previous application is missing now", value(was, "total"), "", ref(was, "total"))
    return {"summary": {"lines_previous": len(old), "lines_now": len(new), "problems": len(rows)}, "rows": rows,
            "notes": ["Lines are matched by their text. previous_cell refers to the previous application's workbook.", *_unsaved(previous, current)]
            if old and new else ["No schedule of values found in one of the files.", *_unsaved(previous, current)]}


CHANGE = {"quantity": r"qty|quantity", "rate": r"rate|unit (price|cost)", "amount": r"amount|total|extension|price"}
MARKUP = re.compile(r"overhead|profit|mark[\s-]?up|\bohp\b|\bo&p\b", re.I)


def change_order_check(xlsx: dict, markup_cap_percent: float | None = None, tolerance: float = 0.01) -> dict:
    """Change order pricing: quantity x rate, the total against the lines, and markup against the contract's cap."""
    rows, lines_checked = [], 0
    for sh in xlsx["sheets"]:
        cols, body = _table(sh, CHANGE, {"amount"})
        if cols is None:
            continue
        direct, markup = 0.0, 0.0
        partial = any(row.get(cols["amount"]) is UNSAVED for _, row in body)
        for r, row in body:
            label = " ".join(str(v) for v in row.values() if isinstance(v, str)).strip()
            amount = _number(row.get(cols["amount"]))
            if amount is None:
                continue
            lines_checked += 1

            def bad(problem, expected):
                rows.append({"sheet": sh["name"], "cell": f'{cols["amount"]}{r}', "line": label, "problem": problem,
                             "shown": amount, "expected": round(expected, 2)})
            if partial and (MARKUP.search(label) or re.search(r"total", label, re.I)):
                continue
            if MARKUP.search(label):
                markup += amount
                if markup_cap_percent is not None and markup - direct * markup_cap_percent / 100 > tolerance:
                    bad(f"markup is above the {markup_cap_percent:g}% cap on direct cost", direct * markup_cap_percent / 100 - (markup - amount))
            elif re.search(r"sub[\s-]?total", label, re.I):
                if abs(amount - direct) > tolerance:
                    bad("subtotal is not the sum of the lines above", direct)
            elif re.search(r"\btotal\b", label, re.I):
                if abs(amount - direct - markup) > tolerance:
                    bad("total is not lines plus markup", direct + markup)
            else:
                q, rate = _number(row.get(cols.get("quantity"))), _number(row.get(cols.get("rate")))
                if q is not None and rate is not None and abs(amount - q * rate) > tolerance:
                    bad("amount is not quantity x rate", q * rate)
                direct += amount
    notes = ["Markup is compared with the direct cost lines above it; take the cap from your contract."]
    if not lines_checked:
        notes = ["No priced lines found: a header row needs an 'Amount' or 'Total' column."]
    return {"summary": {"lines_checked": lines_checked, "problems": len(rows)}, "rows": rows, "notes": notes + _unsaved(xlsx)}


WORDS = {w: n for n, w in enumerate("one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen".split(), 1)}
WORDS.update({"twenty": 20, "twenty-one": 21, "twenty-eight": 28, "thirty": 30, "forty-five": 45, "sixty": 60, "ninety": 90})
WITHIN = re.compile(r"\b(?:within|not later than|no later than)\s+(?:([a-z-]+)\s*\((\d+)\)|(\d+)|([a-z-]+))\s*"
                    r"(calendar |working |business )?(days?)\b", re.I)


def notice_deadlines(pdf: dict, event_date: str, holidays: list | None = None, as_of: str = "") -> dict:
    """Every notice clause with a time limit, the date it runs out for an event on event_date, and the clause quoted."""
    start, hol = dt.date.fromisoformat(event_date), {dt.date.fromisoformat(h) for h in holidays or []}
    today = dt.date.fromisoformat(as_of) if as_of else None
    clauses: list = []                      # [number, page, text], wrapped lines joined to their clause
    shape = lambda line: re.sub(r"\d+", "#", " ".join(line.split()))
    seen: dict = {}
    for text in pdf["pages"]:
        for key in {shape(x) for x in text.splitlines()}:
            seen[key] = seen.get(key, 0) + 1
    repeated = {k for k, v in seen.items() if len(pdf["pages"]) >= 4 and v > len(pdf["pages"]) / 2}
    for n, text in enumerate(pdf["pages"], 1):
        for line in text.splitlines():
            if shape(line) in repeated:
                continue
            s = " ".join(line.split())
            m = re.match(r"(\d{1,2}(?:\.\d{1,2})+)\s+\S", s)
            if m or not clauses:
                clauses.append([m.group(1) if m else "", n, s])
            elif s:
                clauses[-1][2] += " " + s
    rows = []
    for number, page, text in clauses:
        for sentence in re.split(r"(?<=[.;])\s+(?=[A-Z(])", text):
            if not re.search(r"notice|notif|claim|writing|written", sentence, re.I):
                continue
            for m in WITHIN.finditer(sentence):
                word = (m.group(4) or m.group(1) or "").lower()
                days = int(m.group(2) or m.group(3) or 0) or WORDS.get(word, 0)
                if not days:
                    continue
                kind = (m.group(5) or "").strip().lower()
                due = _working_days_after(start, days, hol) if kind in ("working", "business") else start + dt.timedelta(days=days)
                rows.append({"clause": number, "page": page, "days": days, "day_type": kind or "not stated (counted as calendar)",
                             "deadline": due.isoformat(), "state": "" if not today else "PASSED" if today > due else "open",
                             "quote": sentence.strip()})
    rows.sort(key=lambda r: r["deadline"])
    return {"summary": {"time_limits": len(rows), "earliest": rows[0]["deadline"] if rows else None}, "rows": rows,
            "notes": [f"Counted from {event_date}. A clause may run from a different event (receipt, awareness, an instruction): "
                      "read the quote.", "Not legal advice. Limits stated without the word 'within' can be missed."]}


def pay_app_check(xlsx: dict, retainage_rate: float | None = None, tolerance: float = 0.01) -> dict:
    """Line arithmetic of a G702/G703-style schedule of values: totals, percent, balance, retainage, over-billing."""
    rows, checked, excluded = [], 0, 0
    for sh in xlsx["sheets"]:
        cols, body = _table(sh, PAY_PATTERNS, {"scheduled", "total"})
        for r, row in body:
            get = lambda k: row.get(cols.get(k)) if k in cols else None
            num = lambda k: get(k) if isinstance(get(k), (int, float)) else 0.0
            label = next((v for v in row.values() if isinstance(v, str)), "")
            if not isinstance(get("scheduled"), (int, float)) or not isinstance(get("total"), (int, float)) or "total" in label.lower():
                continue
            checked += 1
            known = lambda *ks: not any(get(k) is UNSAVED for k in ks)

            def bad(what, k, expected):
                rows.append({"sheet": sh["name"], "cell": f"{cols[k]}{r}", "line": label, "problem": what,
                             "shown": get(k), "expected": round(expected, 2)})
            total = num("previous") + num("current") + num("stored")
            if {"previous", "current"} <= set(cols) and known("previous", "current", "stored") and abs(num("total") - total) > tolerance:
                bad("total is not previous + this period + stored", "total", total)
            if num("total") - num("scheduled") > tolerance:
                bad("billed more than the scheduled value", "total", num("scheduled"))
            if "balance" in cols and known("balance") and abs(num("balance") - (num("scheduled") - num("total"))) > tolerance:
                bad("balance is not scheduled value - total", "balance", num("scheduled") - num("total"))
            if "percent" in cols and isinstance(get("percent"), (int, float)) and num("scheduled"):
                pct, want = get("percent"), num("total") / num("scheduled")
                if abs((pct / 100 if pct > 1.5 else pct) - want) > 0.005:
                    bad("percent complete does not match", "percent", want * 100 if pct > 1.5 else want)
            if retainage_rate is not None and "retainage" in cols and known("retainage"):
                # contracts hold retainage on everything billed, or on completed work and not on stored materials
                want = num("total") * retainage_rate
                work = (num("total") - num("stored")) * retainage_rate
                if min(abs(num("retainage") - want), abs(num("retainage") - work)) > max(tolerance, 0.5):
                    bad(f"retainage is not {retainage_rate:.0%} of total, with or without stored materials", "retainage", want)
                elif abs(num("retainage") - want) > max(tolerance, 0.5):
                    excluded += 1
    return {"summary": {"lines_checked": checked, "problems": len(rows)}, "rows": rows,
            "notes": ([] if checked else ["No schedule of values found: a header row needs 'Scheduled Value' and 'Total Completed'."])
            + ([f"{excluded} lines hold retainage on completed work only, not on stored materials: check the contract allows it."] if excluded else [])
            + _unsaved(xlsx)}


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
