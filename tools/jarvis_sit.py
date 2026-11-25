"""Jarvis situation tool: the next monthly situation (Situacion Punimesh) from the previous one.
Numbers by code, never by the model. Works with any of Ace's layouts: columns are found by their headers.

Usage (py %USERPROFILE%\\Jarvis\\tools\\jarvis_sit.py ...):
  lines SIT.xlsx [--sheet NAME] [--ledger mapping.json]
        item lines with prev / current / progressive qty + values, totals, warnings, and "stored_wrong": every cell
        where the number Excel saved differs from the correct one (typed values, broken formulas, short SUM ranges),
        with the lek difference. --ledger also checks unit prices and progressive = sum of the billing history.
  next PREV.xlsx OUT.xlsx --nr 4 --month "Nentor 2026" --qty '{"13": ["Totali I Armatures 0.00"], "17": 18}'
        [--book BOOK.xlsx] [--book-sheet NAME] [--ledger mapping.json] [--sheet NAME]
        previous = PREV's progressive; current per row = the sum of the named book totals (needs --book) or a number
        Ace gave, rounded half-up to 1 decimal like Ace's situations; other rows 0. Every formula is rebuilt live.
        --ledger appends this situation to the billing history and checks prices + progressive = history.
  book-totals BOOK.xlsx [--sheet NAME]   the "Total ..." rows of a measurement book (recalculate first:
                                         powershell -ExecutionPolicy Bypass -File tools\\recalc.ps1 -Path BOOK.xlsx)
  book-check BOOK.xlsx [--sheet NAME] [--billed OLD1.xlsx OLD2.xlsx ...]
        measurement-book mistakes: Shuma not equal to Sip x Sasia - Negativ (typed values), rows with Sip but no
        Shuma, rows in no Total or in two, fixed numbers inside Total formulas, open items ("?"), and rows identical
        to a row of an already-billed book (possible double billing). Recalculate first.
  selftest
"""
import argparse
import json
import re
import sys
import tempfile
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter as L

HEAD = {  # normalised header text -> field
    "NJESIA": "unit", "CMIMI NJESI": "price", "SASIA E MEPARSHME": "q_prev", "SASIA AKTUALE": "q_cur",
    "SASIA PROGRESIVE": "q_prog", "VLERA E MEPARESHME": "v_prev", "VLERA E MEPARSHME": "v_prev",
    "VLERA AKTUALE": "v_cur", "VLERA PROGRESIVE": "v_prog",
}


def die(msg):
    print(json.dumps({"ok": False, "error": msg}, ensure_ascii=False))
    sys.exit(1)


def norm(v):
    s = str(v or "").upper().translate(str.maketrans("ËÇ", "EC"))
    return re.sub(r"\s+", " ", s.split("(")[0]).strip()


def num(v):
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except ValueError:
        return 0.0  # blanks, " -   "


def r1(x, places=1):
    """Round half-up like Excel's ROUND (Python's round(623.35, 1) gives 623.3)."""
    return float(Decimal(str(x)).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP))


REF = re.compile(r"\$?([A-Z]{1,2})\$?(\d+)(?::\$?[A-Z]{1,2}\$?(\d+))?")


def refs(formula, col):
    """Rows of column `col` that a formula references (ranges expanded)."""
    rows = set()
    for c, a, b in REF.findall(str(formula or "")):
        if c == col:
            rows.update(range(int(a), int(b or a) + 1))
    return rows


def load_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8")) if path else None


def is_num(v):
    return isinstance(v, (int, float)) or bool(re.fullmatch(r"\s*-?[\d.,]+\s*", str(v or "")))


def parse(ws):
    """Find the header row, the column of each field, the item rows and the three total rows."""
    for r in range(1, 30):
        texts = {norm(ws.cell(r, c).value): c for c in range(1, ws.max_column + 1)}
        if any(t.startswith("EMERTIMI") for t in texts):
            cols = {"name": next(c for t, c in texts.items() if t.startswith("EMERTIMI"))}
            for t, c in texts.items():
                for h, f in HEAD.items():
                    if t.startswith(h):
                        cols[f] = c
            break
    else:
        die("No header row with EMERTIMI found")
    missing = {"unit", "price", "q_prev", "q_cur", "q_prog", "v_prev", "v_cur", "v_prog"} - set(cols)
    if missing:
        die(f"Header columns not found: {sorted(missing)}")
    items, tot = [], {}
    for rr in range(r + 1, ws.max_row + 1):
        row_text = " ".join(norm(ws.cell(rr, c).value) for c in range(1, ws.max_column + 1))
        if "SHUMA TOTALE PA" in row_text:
            tot["net"] = rr
        elif "TVSH 20" in row_text and "net" in tot and "vat" not in tot:
            tot["vat"] = rr
        elif "SHUMA TOTALE ME" in row_text:
            tot["gross"] = rr
            break
        elif ("net" not in tot and ws.cell(rr, cols["name"]).value and ws.cell(rr, cols["unit"]).value
              and is_num(ws.cell(rr, cols["price"]).value)):  # skips the English header row
            items.append(rr)
    if not items or len(tot) != 3:
        die(f"Could not find item lines and the 3 total rows (found {sorted(tot)})")
    return cols, items, tot


def read_lines(ws, cols, items):
    out, warn = [], []
    for r in items:
        g = lambda f: ws.cell(r, cols[f]).value  # noqa: E731
        price, qp, qc = num(g("price")), num(g("q_prev")), num(g("q_cur"))
        for f in ("q_prog", "v_prev", "v_cur", "v_prog"):
            v = g(f)
            if not (isinstance(v, str) and v.startswith("=")):
                warn.append(f"row {r} {f} is a typed value ({v!r}), not a formula")
        out.append({"row": r, "name": str(g("name")).strip(), "unit": g("unit"), "price": price,
                    "prev": qp, "current": qc, "progressive": round(qp + qc, 4),
                    "v_prev": round(qp * price, 2), "v_current": round(qc * price, 2),
                    "v_progressive": round((qp + qc) * price, 2)})
    return out, warn


def totals(lines):
    t = {}
    for k in ("v_prev", "v_current", "v_progressive"):
        net = round(sum(x[k] for x in lines), 2)
        t[k] = {"net": net, "vat_20": round(net * 0.2, 2), "gross": round(net * 1.2, 2)}
    return t


def sheet(wb, name):
    if name and name not in wb.sheetnames:
        die(f"No sheet '{name}'. Sheets: {wb.sheetnames}")
    return wb[name] if name else wb.worksheets[0]


def stored_wrong(ws, wv, cols, items, tot, lines):
    """Cells where the value Excel saved differs from the correct value, plus total SUMs that skip a line."""
    out, by_row = [], {x["row"]: x for x in lines}
    want = {"q_prog": "progressive", "v_prev": "v_prev", "v_cur": "v_current", "v_prog": "v_progressive"}
    for r in items:
        for f, k in want.items():
            if wv.cell(r, cols[f]).value is None and str(ws.cell(r, cols[f]).value).startswith("="):
                continue  # formula never calculated (fresh file): recalc.ps1 first, then check
            got = num(wv.cell(r, cols[f]).value)
            if abs(got - by_row[r][k]) > 0.5:
                out.append({"cell": f"{L(cols[f])}{r}", "line": by_row[r]["name"], "stored": got,
                            "correct": by_row[r][k], "difference": round(by_row[r][k] - got, 2)})
    t = totals(lines)
    for f, k in (("v_prev", "v_prev"), ("v_cur", "v_current"), ("v_prog", "v_progressive")):
        col = L(cols[f])
        skipped = sorted(set(items) - refs(ws.cell(tot["net"], cols[f]).value, col))
        if skipped:
            out.append({"cell": f"{col}{tot['net']}", "error": f"total skips item rows {skipped}"})
        for part, row in (("net", tot["net"]), ("vat_20", tot["vat"]), ("gross", tot["gross"])):
            if wv.cell(row, cols[f]).value is None:
                continue
            got = num(wv.cell(row, cols[f]).value)
            if abs(got - t[k][part]) > 0.5:
                out.append({"cell": f"{col}{row}", "line": f"total {part}", "stored": got, "correct": t[k][part],
                            "difference": round(t[k][part] - got, 2)})
    return out


def ledger_check(ledger, lines):
    """Unit prices vs the agreed price list; progressive qty vs the sum of the billing history."""
    warn = []
    for x in lines:
        p = ledger.get("prices", {}).get(str(x["row"]))
        if p and abs(p["price"] - x["price"]) > 1e-9:
            warn.append(f"row {x['row']} {x['name']}: price {x['price']} but the agreed price is {p['price']} "
                        f"({p['source']})")
        billed = sum(h["lines"].get(str(x["row"]), {}).get("qty", 0) for h in ledger.get("history", []))
        if abs(billed - x["progressive"]) > 0.05:
            warn.append(f"row {x['row']} {x['name']}: progressive {x['progressive']} but the billing history "
                        f"sums to {round(billed, 4)}")
    return warn


def cmd_lines(a):
    ws = sheet(load_workbook(a.file), a.sheet)
    wv = load_workbook(a.file, data_only=True)[ws.title]
    cols, items, tot = parse(ws)
    lines, warn = read_lines(ws, cols, items)
    res = {"ok": True, "sheet": ws.title, "lines": lines, "totals": totals(lines), "warnings": warn,
           "stored_wrong": stored_wrong(ws, wv, cols, items, tot, lines)}
    if a.ledger:
        res["ledger_warnings"] = ledger_check(load_json(a.ledger), lines)
    print(json.dumps(res, ensure_ascii=False))


def cmd_next(a):
    src, out = Path(a.prev), Path(a.out)
    if out.exists():
        die(f"{out.name} already exists: choose another name (never overwrite a situation)")
    wb = load_workbook(src)
    ws = sheet(wb, a.sheet)
    cols, items, tot = parse(ws)
    ledger = load_json(a.ledger)
    if ledger and a.redo:  # a corrected draft replaces its own history entry
        ledger["history"] = [h for h in ledger.get("history", []) if str(h["nr"]) != str(a.nr)]
    if ledger and any(str(h["nr"]) == str(a.nr) for h in ledger.get("history", [])):
        die(f"Nr.{a.nr} is already in the billing history of {Path(a.ledger).name} (a corrected draft: add --redo)")
    book = {t["label"]: t["value"] for t in book_totals(a.book, a.book_sheet)} if a.book else {}
    qty, sources = {}, {}
    for k, v in json.loads(a.qty).items():
        if isinstance(v, list):  # book total labels, plus fixed quantities Ace approved (e.g. a correction)
            missing = [x for x in v if not isinstance(x, (int, float)) and x not in book]
            if missing:
                die(f"Book totals not found: {missing}. The book has: {list(book)}")
            src = [{"label": "Ace", "value": float(x)} if isinstance(x, (int, float)) else
                   {"label": x, "value": book[x]} for x in v]
            qty[int(k)] = r1(sum(s["value"] for s in src))
            sources[k] = src
        else:
            qty[int(k)] = r1(float(v), 4)
            sources[k] = "Ace"
    bad = sorted(set(qty) - set(items))
    if bad:
        die(f"Rows {bad} are not item lines. Item rows: {items}")
    c = {f: L(cols[f]) for f in HEAD.values() if f in cols}
    for r in items:
        prev_prog = num(ws.cell(r, cols["q_prev"]).value) + num(ws.cell(r, cols["q_cur"]).value)
        ws.cell(r, cols["q_prev"], round(prev_prog, 4))
        ws.cell(r, cols["q_cur"], qty.get(r, 0))
        ws.cell(r, cols["q_prog"], f"={c['q_prev']}{r}+{c['q_cur']}{r}")
        ws.cell(r, cols["v_prev"], f"={c['q_prev']}{r}*{c['price']}{r}")
        ws.cell(r, cols["v_cur"], f"={c['q_cur']}{r}*{c['price']}{r}")
        ws.cell(r, cols["v_prog"], f"={c['q_prog']}{r}*{c['price']}{r}")
    for f in ("v_prev", "v_cur", "v_prog"):
        col = c[f]
        ws.cell(tot["net"], cols[f], f"=SUM({col}{items[0]}:{col}{items[-1]})")
        ws.cell(tot["vat"], cols[f], f"={col}{tot['net']}*0.2")
        ws.cell(tot["gross"], cols[f], f"={col}{tot['net']}+{col}{tot['vat']}")
    for row in ws.iter_rows(max_row=items[0]):  # header texts: Nr. and month
        for cell in row:
            v = cell.value
            if isinstance(v, str) and re.fullmatch(r"\s*Nr\.\s*\d+\s*", v):
                cell.value = f"Nr.{a.nr}"
            elif isinstance(v, str) and re.search(r"gjat[eë] muajit", v, re.I):
                cell.value = re.sub(r":.*$", f": {a.month}", v)
    ws.title = re.sub(r"Nr\.\s*\d+", f"Nr.{a.nr}", ws.title) if re.search(r"Nr\.\s*\d+", ws.title) else ws.title
    out.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(out)
    except PermissionError:
        die(f"{out.name} is open in Excel. Close it and I'll try again.")
    lines, _ = read_lines(load_workbook(out)[ws.title], cols, items)
    res = {"ok": True, "file": str(out), "nr": a.nr, "month": a.month,
           "lines": [x for x in lines if x["current"]], "totals": totals(lines)}
    if book:  # totals of this book billed in no situation yet (neither directly nor as part of a grand total)
        bname = Path(a.book).name
        used = {s["label"] for v in sources.values() if isinstance(v, list) for s in v}
        used |= {s["label"] for h in (ledger or {}).get("history", []) if h.get("book") == bname
                 for x in h["lines"].values() if isinstance(x.get("sources"), list) for s in x["sources"]}
        _, c, _, tots = book_rows(a.book, a.book_sheet)
        by_label = {t["label"]: t for t in tots}
        rows_used = {by_label[u]["row"] for u in used if u in by_label}
        for t in tots:
            if t["row"] in rows_used:
                rows_used |= refs(t["formula"], L(c["sum"]))
        res["book_totals_not_billed"] = [{"label": t["label"], "value": book[t["label"]]} for t in tots
                                         if t["row"] not in rows_used]
    if ledger is not None:
        ledger.setdefault("history", []).append({
            "nr": int(a.nr), "month": a.month, "file": out.name, "book": Path(a.book).name if a.book else None,
            "lines": {k: {"qty": qty[int(k)], "sources": v} for k, v in sources.items() if qty[int(k)]}})
        Path(a.ledger).write_text(json.dumps(ledger, ensure_ascii=False, indent=1), encoding="utf-8")
        res["ledger_warnings"] = ledger_check(ledger, lines)
    print(json.dumps(res, ensure_ascii=False))


def book_totals(file, sheet_name=None):
    ws = sheet(load_workbook(file, data_only=True), sheet_name)
    hdr = next((r for r in range(1, 30) if any(norm(ws.cell(r, c).value) == "SHUMA"
                                                for c in range(1, ws.max_column + 1))), None)
    if not hdr:
        die("No header row with 'Shuma'")
    shuma = next(c for c in range(1, ws.max_column + 1) if norm(ws.cell(hdr, c).value) == "SHUMA")
    out = []
    for r in range(hdr + 1, ws.max_row + 1):
        label = next((ws.cell(r, c).value for c in range(1, shuma) if isinstance(ws.cell(r, c).value, str)
                      and ws.cell(r, c).value.strip().lower().startswith("total")), None)
        if label:
            v = ws.cell(r, shuma).value
            if v is None:
                die(f"Row {r} '{label.strip()}' has no value: recalculate the book first (tools\\recalc.ps1)")
            out.append({"row": r, "label": label.strip(), "value": round(num(v), 3),
                        "unit": ws.cell(r, shuma + 1).value})
    return out


def cmd_book_totals(a):
    print(json.dumps({"ok": True, "totals": book_totals(a.file, a.sheet)}, ensure_ascii=False))


BOOK_HEAD = {"EMERTIMET": "name", "PERSHKRIMI": "desc", "SASIA": "n", "GJATESIA": "l", "GJERESIA": "w",
             "LARTESIA": "h", "SIP": "sip", "POZITIV": "pos", "NEGATIV": "neg", "SHUMA": "sum", "NJESIA": "unit"}


def book_rows(file, sheet_name=None):
    """Columns by header, measurement rows and Total rows of a book (formulas + saved values)."""
    ws = sheet(load_workbook(file), sheet_name)
    wv = load_workbook(file, data_only=True)[ws.title]
    hdr = next((r for r in range(1, 30) if any(norm(ws.cell(r, c).value) == "SHUMA"
                                                for c in range(1, ws.max_column + 1))), None)
    if not hdr:
        die(f"No header row with 'Shuma' in {Path(file).name}")
    c = {}
    for col in range(1, ws.max_column + 1):
        t = norm(ws.cell(hdr, col).value)
        for h, f in BOOK_HEAD.items():
            if t.startswith(h) and f not in c:
                c[f] = col
    rows, tots = [], []
    for r in range(hdr + 1, ws.max_row + 1):
        label = next((ws.cell(r, x).value for x in range(1, c["sum"]) if isinstance(ws.cell(r, x).value, str)
                      and ws.cell(r, x).value.strip().lower().startswith("total")), None)
        if label:
            tots.append({"row": r, "label": label.strip(), "formula": ws.cell(r, c["sum"]).value,
                         "value": wv.cell(r, c["sum"]).value})
        elif not tots:
            rows.append({"row": r, "f": {f: ws.cell(r, x).value for f, x in c.items()},
                         "v": {f: wv.cell(r, x).value for f, x in c.items()}})
    return ws, c, rows, tots


def measured(x):
    return any(is_num(x["v"].get(f)) and num(x["v"].get(f)) for f in ("sum", "sip"))


def row_key(x):
    return (re.sub(r"\s+", " ", str(x["v"].get("desc") or "")).strip().lower(),
            *(round(num(x["v"].get(f)), 2) for f in ("n", "l", "w", "h", "sip")))


def cmd_book_check(a):
    ws, c, rows, tots = book_rows(a.file, a.sheet)
    col = L(c["sum"])
    issues, meas = [], [x for x in rows if measured(x)]
    for x in meas:
        r, v, f = x["row"], x["v"], x["f"]
        if not is_num(v["sum"]) or v["sum"] in (None, ""):
            issues.append({"row": r, "type": "no Shuma", "desc": v["desc"], "detail": "row has Sip but no Shuma"})
            continue
        typed = not str(f["sum"]).startswith("=")
        if not typed:
            continue  # ponytail: a live formula is Ace's own rule (e.g. concrete =H*G); only typed Shuma is checked
        n = num(v["n"]) if is_num(v["n"]) and num(v["n"]) else 1
        sip = num(v["sip"])
        if not str(f["sip"]).startswith("="):  # typed Sip is often rounded (0.2 for 1.25 x 0.17): use the exact one
            l, w, h = (num(v[k]) for k in ("l", "w", "h"))
            exact = [x for x in (l * h, l * w, l * w * h, 2 * (l + w) * h) if x and abs(x - sip) <= 0.05]
            sip = exact[0] if exact else sip
        expect = sip * n - abs(num(v["neg"]))
        if abs(expect - num(v["sum"])) > 0.05:
            issues.append({"row": r, "type": "Shuma wrong", "desc": v["desc"], "stored": num(v["sum"]),
                           "expected": round(expect, 3), "difference": round(expect - num(v["sum"]), 3),
                           "detail": f"Sip {round(sip, 4)} x Sasia {n} - Negativ {abs(num(v['neg']))} "
                                     f"(Shuma is typed, not a formula)"})
        else:
            issues.append({"row": r, "type": "typed Shuma", "desc": v["desc"],
                           "detail": "value is right but typed: a formula follows the dimensions"})
    for x in rows:
        if "?" in " ".join(str(x["v"].get(k) or "") for k in ("name", "desc")):
            issues.append({"row": x["row"], "type": "open item", "desc": x["v"]["desc"]})
    total_rows, meas_rows = {t["row"] for t in tots}, {x["row"] for x in meas}
    groups, tops = {}, {}
    for t in tots:
        rr = refs(t["formula"], col)
        if rr & meas_rows:
            groups[t["label"]] = rr & meas_rows
        if rr & total_rows:
            tops[t["label"]] = rr & total_rows
        consts = re.findall(r"(?<![\w.])\d+(?:\.\d+)?", REF.sub("", str(t["formula"] or "")))
        if consts:
            issues.append({"row": t["row"], "type": "fixed number in Total", "desc": t["label"],
                           "detail": f"{t['formula']}: where does {', '.join(consts)} come from?"})
        if t["value"] is None:
            issues.append({"row": t["row"], "type": "not calculated", "desc": t["label"],
                           "detail": "recalculate the book first (tools\\recalc.ps1)"})
    for x in meas:
        inside = [g for g, rr in groups.items() if x["row"] in rr]
        if not inside:
            issues.append({"row": x["row"], "type": "in no Total", "desc": x["v"]["desc"], "unit": x["v"]["unit"],
                           "detail": "not counted in any Total (fine only if billed on its own line, e.g. m3)"})
        elif len(inside) > 1:
            issues.append({"row": x["row"], "type": "in two Totals", "desc": x["v"]["desc"], "detail": inside})
    seen = {}
    for lab, rr in tops.items():
        for g in rr:
            if g in seen:
                issues.append({"row": g, "type": "group in two grand totals", "desc": f"{seen[g]} + {lab}"})
            seen[g] = lab
    for old in a.billed or []:
        _, _, orows, _ = book_rows(old)
        keys = {row_key(o): o["row"] for o in orows if measured(o)}
        for x in meas:
            if row_key(x) in keys:
                issues.append({"row": x["row"], "type": "same as a billed row", "desc": x["v"]["desc"],
                               "detail": f"identical to row {keys[row_key(x)]} of {Path(old).name}: another "
                                         f"element (name its axis) or counted twice?"})
    print(json.dumps({"ok": True, "sheet": ws.title, "rows_checked": len(meas), "issues": issues,
                      "totals": [{"label": t["label"], "value": t["value"]} for t in tots]}, ensure_ascii=False))


def cmd_selftest(_):
    import contextlib
    import io

    def run(*argv):
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            main(list(argv))
        return json.loads(buf.getvalue())

    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "nr3.xlsx"
        wb = Workbook(); ws = wb.active; ws.title = "Situacioni Nr.3"
        ws["J3"], ws["L3"] = "Punime te kryera gjate muajit : Tetor 2026", "Nr.3"
        ws.append([]); ws.append([]); ws.append([])
        ws["A7"], ws["B7"], ws["E7"], ws["F7"] = "Nr", "EMERTIMI", "NJESIA", "CMIMI NJESI\n(Leke)"
        for col, h in zip("GHIJKL", ["SASIA E\nMEPARSHME", "SASIA\nAKTUALE", "SASIA\nPROGRESIVE",
                                      "VLERA E\nMEPARESHME", "VLERA\nAKTUALE", "VLERA\nPROGRESIVE"]):
            ws[f"{col}7"] = h
        ws.append(["1", "Armature", None, None, "m²", 1300, 100, 20, "=H8+G8", "=G8*F8", "=H8*F8", "=I8*F8"])
        ws.append(["2", "Hekur", None, None, "ton", 19000, 56, None, "=H9+G9", "=G9*F9", "=H9*F9", "0"])
        ws["B10"], ws["I11"], ws["I12"] = "Shuma Totale pa T.V.SH.", "TVSH 20%", "Shuma Totale me TVSH"
        wb.save(p)
        ln = run("lines", str(p))
        assert ln["totals"]["v_progressive"]["net"] == 120 * 1300 + 56 * 19000, ln["totals"]
        assert any("row 9 v_prog" in w for w in ln["warnings"]), ln["warnings"]  # the typed 0 is reported
        out = Path(tmp) / "nr4.xlsx"
        n = run("next", str(p), str(out), "--nr", "4", "--month", "Nentor 2026", "--qty", '{"8": 30, "9": 4}')
        t = n["totals"]
        assert t["v_prev"]["net"] == 120 * 1300 + 56 * 19000 and t["v_current"]["net"] == 30 * 1300 + 4 * 19000, t
        assert t["v_progressive"]["gross"] == round((150 * 1300 + 60 * 19000) * 1.2, 2), t
        w = load_workbook(out)["Situacioni Nr.4"]
        assert w["G8"].value == 120 and w["H8"].value == 30 and w["L9"].value == "=I9*F9", w["L9"].value
        assert w["L3"].value == "Nr.4" and w["J3"].value.endswith(": Nentor 2026") and w["L10"].value == "=SUM(L8:L9)"
        try:
            run("next", str(p), str(out), "--nr", "4", "--month", "x", "--qty", "{}")
            raise AssertionError("overwrote an existing situation")
        except SystemExit:
            pass
        b = Path(tmp) / "book.xlsx"
        wb = Workbook(); ws = wb.active
        ws.append(["Nr.", "Emertimet", "Pershkrimi", "Sasia", "Gj", "Gj", "L", "Sip", "Poz", "Neg", "Shuma", "Njesia"])
        ws.append([None, "Armature druri", "Mur", 1, 10, 0, 3, 30, 0, 0, 30, "m2"])
        ws.append([None, "Total Vertikalet +5.00", None, None, None, None, None, None, None, None, 30, "m2"])
        wb.save(b)
        bt = run("book-totals", str(b))
        assert bt["totals"] == [{"row": 3, "label": "Total Vertikalet +5.00", "value": 30.0, "unit": "m2"}], bt
        # rounding like Excel, and the typed 0 shows up as money
        assert r1(623.35) == 623.4 and r1(998.245) == 998.2 and r1(1440.416) == 1440.4
        assert any(x.get("cell") == "L9" and x["difference"] == 56 * 19000 for x in ln["stored_wrong"]), ln
        # next: quantities from book labels, billing history, prices
        led = Path(tmp) / "mapping.json"
        led.write_text(json.dumps({"prices": {"8": {"price": 1300, "source": "contract"},
                                              "9": {"price": 19000, "source": "contract"}},
                                   "history": [{"nr": 3, "lines": {"8": {"qty": 120}, "9": {"qty": 56}}}]}))
        out5 = Path(tmp) / "nr4b.xlsx"
        n = run("next", str(p), str(out5), "--nr", "4", "--month", "Nentor 2026", "--book", str(b),
                "--ledger", str(led), "--qty", '{"8": ["Total Vertikalet +5.00", 1.5], "9": 4}')
        assert [x["current"] for x in n["lines"]] == [31.5, 4.0] and n["ledger_warnings"] == [], n
        assert n["book_totals_not_billed"] == [] and json.loads(led.read_text())["history"][-1]["nr"] == 4
        for bad in ('{"8": ["Total X"]}', '{"8": 1}'):  # unknown label; Nr.4 already billed
            try:
                run("next", str(p), str(Path(tmp) / "x.xlsx"), "--nr", "4", "--month", "x", "--book", str(b),
                    "--ledger", str(led), "--qty", bad)
                raise AssertionError("accepted " + bad)
            except SystemExit:
                pass
        n = run("next", str(p), str(Path(tmp) / "nr4v2.xlsx"), "--nr", "4", "--month", "Nentor 2026", "--redo",
                "--ledger", str(led), "--qty", '{"8": 30, "9": 4}')
        assert len(json.loads(led.read_text())["history"]) == 2 and n["ledger_warnings"] == [], n
        lw = run("lines", str(p), "--ledger", str(Path(tmp) / "mapping.json"))["ledger_warnings"]
        assert lw and "billing history sums to 150" in lw[0], lw  # Nr.3 file vs history that already has Nr.4
        # book-check: typed Shuma that ignores Sasia, fixed number in a Total, open item, no Total, double billing
        bk = Path(tmp) / "nr4book.xlsx"
        wb = Workbook(); ws = wb.active
        ws.append(["Nr.", "Emertimet", "Pershkrimi", "Sasia", "Gjatesia", "Gjeresia", "Lartesia", "Sip", "Pozitiv",
                   "Negativ", "Shuma", "Njesia"])
        ws.append([None, "Armature druri", "Kolona K1 (Aksi 1/A)", 1, 1, 0.5, 3, 9, 0, 0, "=H2*D2", "m2"])  # row 2
        ws.append([None, "Armature druri", "Shkalla Rampa 1", 2, 4.65, 1.25, None, 5.8, 0, 0, 5.8, "m2"])  # 3
        ws.append([None, "Armature druri", "Mur (Aksi 1-3)", 1, 10, 0, 3, 30, 0, 0, 30, "m2"])  # 4: in no Total
        ws.append([None, None, "Rampa ?", None, None, None, None, None, None, None, None, None])  # 5
        ws.append([None, "Total Vertikalet", None, None, None, None, None, None, None, None, "=SUM(K2:K3)-2", "m2"])
        wb.save(bk)
        ws["K6"] = 12.6  # pretend Excel calculated it, so the old book has a value too
        old = Path(tmp) / "oldbook.xlsx"; wb.save(old)
        ws["K2"] = 9
        ws["K6"] = 12.6
        wb.save(bk)
        ck = run("book-check", str(bk), "--billed", str(old))
        kinds = {(i["row"], i["type"]) for i in ck["issues"]}
        for want in [(3, "Shuma wrong"), (6, "fixed number in Total"), (5, "open item"), (4, "in no Total"),
                     (3, "same as a billed row"), (4, "typed Shuma")]:
            assert want in kinds, (want, ck["issues"])
        assert (2, "Shuma wrong") not in kinds and (2, "same as a billed row") in kinds, ck["issues"]
    print(json.dumps({"ok": True, "selftest": "passed"}))


def main(argv=None):
    p = argparse.ArgumentParser(description="Jarvis situation tool")
    sub = p.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("lines"); s.add_argument("file"); s.add_argument("--sheet"); s.add_argument("--ledger")
    s.set_defaults(fn=cmd_lines)
    s = sub.add_parser("next"); s.add_argument("prev"); s.add_argument("out"); s.add_argument("--nr", required=True)
    s.add_argument("--month", required=True); s.add_argument("--qty", required=True); s.add_argument("--sheet")
    s.add_argument("--book"); s.add_argument("--book-sheet"); s.add_argument("--ledger")
    s.add_argument("--redo", action="store_true", help="corrected draft: replace this Nr's history entry")
    s.set_defaults(fn=cmd_next)
    s = sub.add_parser("book-totals"); s.add_argument("file"); s.add_argument("--sheet"); s.set_defaults(fn=cmd_book_totals)
    s = sub.add_parser("book-check"); s.add_argument("file"); s.add_argument("--sheet")
    s.add_argument("--billed", nargs="*"); s.set_defaults(fn=cmd_book_check)
    sub.add_parser("selftest").set_defaults(fn=cmd_selftest)
    a = p.parse_args(argv)
    a.fn(a)


if __name__ == "__main__":
    main()
