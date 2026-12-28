#!/usr/bin/env python3
"""Rebuild the scorecard data blocks from the Excel sheets, exactly as the DASHBOARD Power BI model does.

Input  data/excel/<sheet>.json : {"name": sheet name, "values": [[...], ...]} the sheet's used range as Excel
       gives it (Office Script getValues: numbers, text, true/false; dates as Excel serial numbers).
Output data/scorecard.txt      : the text of [MH Data]        (initiatives, gates, monthly scores, executives)
       data/detailed.txt       : the text of [MH Data Source] (the 77 detailed initiatives, Detailed toggle)

The rules below copy the model one for one:
  Power Query   header row = 2nd row of INITIATIVE INPUT SHEET (headers promoted twice) and 4th row of
                Milestones Scoring Rubric (promoted four times); empty Excel cells and Excel errors are blank.
  Calculated    _Pillar Sort Order, _Health Band, Latest / Previous Month Score, Movement Band
  columns       (MoM Live Mode, Latest Movers Month, Previous Movers Month, Todays date).
  Tables        _MONTH CALENDAR and _MONTH CALENDAR SOURCE (one row per initiative per scored month column).
  Measures      MH Data and MH Data Source (same list positions, same number format 0.##########).

Usage: python3 scripts/build_data.py [--today YYYY-MM-DD] [--src data/excel] [--out data]
"""
import argparse, json, pathlib, datetime, re
from decimal import Decimal, ROUND_HALF_UP

MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
# months present in the model's month calendar; a new month is picked up by itself once its three columns exist in the sheet
X_CHIPS = '["GCE","Executive",1],["DGCE","Executive",2],["MD OER","Owner Group",3],["GCFO","Owner Group",4],["CEO OTD","Owner Group",5],["CEO MINING & OCEL","Owner Group",6]'

def blank(v):
    return v is None or (isinstance(v, str) and (v == "" or re.fullmatch(r"#(DIV/0!|N/A|VALUE!|REF!|NAME\?|NUM!|NULL!|SPILL!|CALC!|GETTING_DATA)", v) is not None))

def num(v):
    """A cell in a number column: blank, error and text that is not a number all load as blank."""
    if isinstance(v, bool): return 1.0 if v else 0.0
    if isinstance(v, (int, float)): return float(v)
    if blank(v): return None
    try: return float(str(v).strip().replace(",", ""))
    except ValueError: return None

def text(v):
    """A cell in a text column (column1..N typed as text in Power Query, en-US)."""
    if v is None or (isinstance(v, str) and blank(v) and v != ""): return None
    if isinstance(v, bool): return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        if v == int(v) and abs(v) < 1e15: return str(int(v))
        return repr(v) if len(repr(v)) <= 17 else ("%.15g" % v)
    return str(v)

def fmt(x):
    """DAX FORMAT(x, "0.##########"), blank becomes null."""
    if x is None: return "null"
    d = Decimal(repr(float(x))).quantize(Decimal("1e-10"), rounding=ROUND_HALF_UP)
    s = format(d, "f")
    if "." in s: s = s.rstrip("0")
    else: s += "."
    if s in ("-0.",): s = "0."
    return s

def esc(v):
    """The six SUBSTITUTE escape chain used in MH Data, on [column] & ""."""
    s = "" if v is None else str(v)
    return '"' + s.replace("\\", "\\\\").replace('"', '\\"').replace("\r", "").replace("\n", "\\n").replace("\t", " ").replace("<", "\\u003c") + '"'

def prog(v):
    """FORMAT(IFERROR(VALUE([Progress]), 0), "0.##########"): a blank cell stays blank (empty text), text that is not a number is 0"""
    if v is None or v == "": return ""
    n = num(v)
    return fmt(n if n is not None else 0)

def serial_to_date(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v)))
    if isinstance(v, str) and v.strip():
        for f in ("%Y-%m-%d", "%Y-%m-%dT%H:%M:%S", "%m/%d/%Y", "%d/%m/%Y"):
            try: return datetime.datetime.strptime(v.strip()[:19], f).date()
            except ValueError: pass
    return None

def table(values, header_row):
    """Rows below the header row as dicts. Header names match Power BI case-insensitively, like DAX."""
    hdr = [("" if h is None else str(h)) for h in values[header_row - 1]]
    out = []
    for r in values[header_row:]:
        r = list(r) + [None] * (len(hdr) - len(r))
        out.append({h.upper(): r[i] for i, h in enumerate(hdr) if h != ""})
    # Power BI stores each text column as a list of distinct values that ignores letter case and trailing spaces,
    # and keeps the first spelling it meets: "Delivery " and "delivery" both load as the first one seen
    for k in (out[0].keys() if out else []):
        first = {}
        for row in out:
            v = row[k]
            if isinstance(v, str) and v != "":
                v = v.rstrip(" \t\r\n\x0b\x0c")   # Power BI drops trailing spaces and line breaks from text
                row[k] = first.setdefault(v.lower(), v)
    return out

def col(row, name): return row.get(name.upper())

def months_in(rows):
    """The scored month columns the sheet has: '<MONTH> SCORES', '<Month> Actual Calc', '<Month> Expected Calc'."""
    have = set(rows[0].keys()) if rows else set()
    return [i + 1 for i, m in enumerate(MONTHS) if (m.upper() + " SCORES") in have and (m + " ACTUAL CALC").upper() in have]

def build(init_rows, gate_rows, cal_months, today, movers=None, combined=False):
    # ---- _MONTH CALENDAR: UNION of one block per month, each block in table row order
    cal = []
    for m in cal_months:
        nm = MONTHS[m - 1]
        for r in init_rows:
            cal.append({"ref": text(col(r, "Ref")), "m": m, "s": num(col(r, nm.upper() + " SCORES")),
                        "a": num(col(r, nm + " Actual Calc")), "e": num(col(r, nm + " Expected Calc")), "l": nm})
    if movers is None:
        scored = [c["m"] for c in cal if c["s"] is not None and c["s"] > 0]
        latest = max(scored) if scored else None
        prev = max([m for m in scored if latest is not None and m < latest], default=None)
        live = 0   # always the latest scored month against the scored month before it, whatever today's month is
        movers = (latest, prev, live)
    latest, prev, live = movers
    score_at = {}
    for c in cal:
        score_at.setdefault((c["ref"], c["m"]), c["s"])   # LOOKUPVALUE: first match
    refs = [text(col(r, "Ref")) or "" for r in init_rows]
    I = []
    for r in init_rows:
        ref = text(col(r, "Ref")) or ""
        if len(ref) == 0: continue
        ytd = num(col(r, "YTD Attainment /5"))
        lm = score_at.get((ref, latest)) if latest is not None else None
        pm = score_at.get((ref, prev)) if prev is not None else None
        closed = (text(col(r, "Closed")) or "").upper() == "CLOSED"
        eoy = (text(col(r, "End of Year")) or "").upper() == "YES"
        # _Health Band (the compressed sheet also leaves programme parents with sub-initiatives unbanded)
        kids = (not combined) and any(x[:5] == ref and x != ref for x in refs)
        if kids: hb = None
        elif closed: hb = "Closed"
        elif eoy: hb = "Fully Accomplished"
        elif ytd == 5: hb = "Fully Accomplished"
        elif ytd is not None and ytd >= 4: hb = "Met Expectations"
        elif ytd is not None and ytd >= 3: hb = "Below Expectations"
        elif ytd is not None and ytd >= 2: hb = "Underperformed"
        elif ytd is None: hb = None
        else: hb = "Limited Progress"
        # Movement Band
        cur, prv = (ytd, lm) if live == 1 else (lm, pm)
        if closed: mv = "Closed"
        elif not (prv is not None and prv > 0): mv = "Flat"
        else:
            dlt = round(((cur or 0) - prv) * 100) / 100 if cur is not None else -prv
            dlt = float(Decimal(repr((cur or 0) - prv)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
            mv = "Improved" if dlt > 0 else "Declined" if dlt < 0 else "Flat"
        pso = {"FE": 1, "OE": 2, "GR": 3, "PB": 4}.get(ref[:2], 99)
        row = [esc(ref), esc(text(col(r, "Name / Sub-Initiative Name"))), esc(text(col(r, "Categorisation"))),
               esc(text(col(r, "INITIATIVE STATUS"))), esc(text(col(r, "End of Year"))),
               fmt(num(col(r, "FINAL ACTUAL FOR ALL ATTAINMENT TO TOTAL (of 5)"))), fmt(num(col(r, "FINAL EXPECTED WITH R/SHP TO TOTAL (of 5)"))),
               fmt(num(col(r, "FINAL ACTUAL FOR ALL PERF. TO TOTAL (/5)"))), fmt(ytd), fmt(num(col(r, "Progress %"))),
               esc(hb), esc(mv), fmt(lm), fmt(pm), esc(text(col(r, "Column3"))), esc(text(col(r, "DIVISION"))),
               esc(text(col(r, "OBJECTIVES"))), esc(text(col(r, "Assigned owners EXECUTIVE"))), esc(text(col(r, "ASSIGNED OWNER GROUP"))),
               fmt(pso), esc(text(col(r, "Comments/ Notes3"))), esc(text(col(r, "YTD Actual Position"))),
               esc(text(col(r, "YTD Expected Position"))), esc(text(col(r, "Action Owner"))), esc(text(col(r, "Initiative Owner")))]
        if combined: row += [esc(text(col(r, "Combined Ref"))), esc(text(col(r, "Combined Programme")))]
        I.append("[" + ",".join(row) + "]")
    G = []
    for g in gate_rows:
        ref = text(col(g, "REF")) or ""
        w = num(col(g, "GATE WEIGHT"))
        if len(ref) == 0 or w is None: continue
        dd = serial_to_date(col(g, "DUE DATE"))
        order = num(col(g, "Column4"))
        if order is not None: order = float(int(order))   # Int64.Type
        G.append("[" + ",".join([esc(ref), fmt(order), esc(text(col(g, "Level"))), ('"' + dd.isoformat() + '"') if dd else "null",
                                 fmt(num(col(g, "SCORE (1-5)"))), fmt(w), esc(text(col(g, "Late Completion"))),
                                 prog(col(g, "Progress"))]) + "]")
    M = []
    for c in cal:
        if not c["ref"]: continue
        M.append("[" + ",".join([esc(c["ref"]), fmt(c["m"]), fmt(c["s"]), fmt(c["a"]), fmt(c["e"]), esc(c["l"])]) + "]")
    return I, G, M, movers

def fname(name):
    """file name for a sheet: the detailed sheets end in " -", which must not clash with the compressed ones"""
    return re.sub(r"[^A-Za-z0-9]+", "_", name.replace(" -", " detailed")).strip("_") + ".json"

def load(src, name):
    p = pathlib.Path(src) / fname(name)
    d = json.loads(p.read_text())
    if "values" in d: return d["values"]
    return [d["header"]] + d["rows"]   # as scripts/excel_sync.py saves what Power Automate sent

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--today", default="")
    ap.add_argument("--src", default="data/excel")
    ap.add_argument("--out", default="data")
    a = ap.parse_args()
    today = datetime.date.fromisoformat(a.today) if a.today else (datetime.datetime.utcnow() + datetime.timedelta(hours=1)).date()
    ini = table(load(a.src, "INITIATIVE INPUT SHEET"), 2)
    gat = table(load(a.src, "Milestones Scoring Rubric"), 4)
    ini2 = table(load(a.src, "INITIATIVE INPUT SHEET -"), 2)
    gat2 = table(load(a.src, "Milestones Scoring Rubric -"), 4)
    I, G, M, movers = build(ini, gat, months_in(ini), today)
    mh = '{"t":"' + today.isoformat() + '","I":[' + ",".join(I) + '],"G":[' + ",".join(G) + '],"M":[' + ",".join(M) + '],"X":[' + X_CHIPS + ']}'
    # the detailed sheet reads the same movers months (the measures look at the compressed month calendar)
    I2, G2, M2, _ = build(ini2, gat2, months_in(ini2), today, movers=movers, combined=True)
    sd = '{"I":[' + ",".join(I2) + '],"G":[' + ",".join(G2) + '],"M":[' + ",".join(M2) + ']}'
    out = pathlib.Path(a.out)
    for f, t in (("scorecard.txt", mh), ("detailed.txt", sd)):
        p = out / f
        if not p.exists() or p.read_text() != t:
            p.write_text(t); print("wrote", p, len(t))
        else: print("unchanged", p)

if __name__ == "__main__":
    main()
