"""Receive the scorecard workbook sheets sent by Power Automate through a GitHub repository_dispatch event.

Same protocol as the Daily Situation site (oando-smo/gce-brief); here every sheet is sent whole ("replace").

Each event carries one chunk of one sheet in client_payload:
  sheet   sheet name (must be one of SHEETS)
  mode    "replace" (the chunks are the whole sheet) or "window" (the chunks replace only the rows
          dated on or after "since"; older rows already saved are kept)
  since   ISO date, window mode only
  datecol index of the date column in header, window mode only
  run     text that is the same for every chunk of one export
  part    this chunk's number (1 to parts)
  parts   how many chunks the export has
  header  list of column names
  rows    list of rows, each a list of text or number cells

Usage:
  python3 -I scripts/excel_sync.py store      write this chunk to data/excel/_parts
  python3 -I scripts/excel_sync.py assemble   when every chunk of a run is present, build data/excel/<sheet>.json
Only the standard library is used.
"""
import json, os, re, shutil, sys
from datetime import datetime, timedelta, timezone

WAT = timezone(timedelta(hours=1))
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "data", "excel")
PARTS = os.path.join(OUT, "_parts")
SHEETS = {
    # sheet name in the workbook: file name in data/excel (scripts/build_data.py reads these)
    "INITIATIVE INPUT SHEET": "INITIATIVE_INPUT_SHEET", "Milestones Scoring Rubric": "Milestones_Scoring_Rubric",
    "INITIATIVE INPUT SHEET -": "INITIATIVE_INPUT_SHEET_detailed", "Milestones Scoring Rubric -": "Milestones_Scoring_Rubric_detailed",
}
RUN_OK = re.compile(r"^[A-Za-z0-9_.:-]{1,40}$")


def payload():
    with open(os.environ["GITHUB_EVENT_PATH"], encoding="utf-8") as f:
        ev = json.load(f)
    return ev.get("client_payload") or {}


def store():
    p = payload()
    sheet, run = p.get("sheet"), str(p.get("run", ""))
    if sheet not in SHEETS:
        sys.exit("unknown sheet: %r" % sheet)
    if not RUN_OK.match(run):
        sys.exit("bad run id")
    part, parts = int(p["part"]), int(p["parts"])
    if not (1 <= part <= parts <= 200):
        sys.exit("bad part numbers")
    mode = p.get("mode", "replace")
    if mode not in ("replace", "window"):
        sys.exit("bad mode")
    header, rows = p.get("header"), p.get("rows")
    if not isinstance(header, list) or not isinstance(rows, list):
        sys.exit("header and rows must be lists")
    meta = {"sheet": sheet, "mode": mode, "since": p.get("since", ""), "datecol": p.get("datecol", 0), "parts": parts, "header": header, "fp": str(p.get("fp", ""))[:40]}
    if parts == 1:  # one chunk holds the whole export, so build the sheet right away
        build(SHEETS[sheet], meta, rows, "one chunk")
        return
    d = os.path.join(PARTS, SHEETS[sheet], run.replace(":", "-"))
    os.makedirs(d, exist_ok=True)
    with open(os.path.join(d, "%03d.json" % part), "w", encoding="utf-8") as f:
        json.dump({"meta": meta, "rows": rows}, f, ensure_ascii=False, separators=(",", ":"))
    print("stored", sheet, run, part, "of", parts, len(rows), "rows")


def build(slug, meta, new_rows, label):
    """Write data/excel/<slug>.json from the new rows, keeping older days in window mode."""
    target = os.path.join(OUT, slug + ".json")
    old = {}
    if os.path.exists(target):
        with open(target, encoding="utf-8") as f:
            old = json.load(f)
    rows = new_rows
    if meta["mode"] == "window" and old.get("header") == meta["header"]:
        dc, since = int(meta["datecol"]), str(meta["since"])
        kept = [r for r in old.get("rows", []) if len(r) > dc and str(r[dc])[:10] and str(r[dc])[:10] < since]
        rows = kept + new_rows
    fp = meta.get("fp", "")
    if old.get("header") != meta["header"] or old.get("rows") != rows or (fp and old.get("fp") != fp):
        os.makedirs(OUT, exist_ok=True)
        out = {"sheet": meta["sheet"], "name": meta["sheet"], "header": meta["header"], "rows": rows,
               "asof": datetime.now(WAT).isoformat(timespec="minutes") if old.get("rows") != rows or not old.get("asof") else old["asof"]}
        if fp:
            out["fp"] = fp  # fingerprint the Office Script gave this export; it skips the sheet while this matches
        with open(target, "w", encoding="utf-8") as f:
            json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
        print("built", meta["sheet"], len(rows), "rows from", label)
    else:
        print("no change in", meta["sheet"])


def load_run(sdir, run):
    """The chunks saved for one export: {part number: chunk}."""
    out = {}
    for fn in os.listdir(os.path.join(sdir, run)):
        if fn.endswith(".json"):
            try:
                with open(os.path.join(sdir, run, fn), encoding="utf-8") as f:
                    out[int(fn[:3])] = json.load(f)
            except (ValueError, OSError):
                pass
    return out


def same_shape(a, b):
    ma, mb = a["meta"], b["meta"]
    return all(ma.get(k) == mb.get(k) for k in ("parts", "header", "mode", "since", "datecol"))


def assemble():
    """Build each sheet from its newest export.

    Power Automate sometimes fails to deliver one or two chunks of an export, which used to leave the sheet
    stuck on an older copy. Now, if the newest export is missing a chunk, the gap is filled from earlier exports
    of the same shape, but only from exports whose shared chunks are identical to the newest one (so the sheet
    has not changed between them). An edit therefore shows as soon as two exports between them cover every chunk.
    """
    if not os.path.isdir(PARTS):
        return
    now = datetime.now(WAT)
    for slug in sorted(os.listdir(PARTS)):
        sdir = os.path.join(PARTS, slug)
        runs = sorted(r for r in os.listdir(sdir) if os.path.isdir(os.path.join(sdir, r)))
        loaded = [(r, load_run(sdir, r)) for r in runs]
        loaded = [(r, c) for r, c in loaded if c]
        if not loaded:
            shutil.rmtree(sdir)
            continue
        newest_run, newest = loaded[-1]
        first = next(iter(newest.values()))
        n = first["meta"]["parts"]
        have = dict(newest)
        used = [newest_run]
        for run, chunks in reversed(loaded[:-1]):
            if len(have) == n:
                break
            c0 = next(iter(chunks.values()))
            if not same_shape(c0, first):
                continue
            shared = set(chunks) & set(have)
            if any(chunks[k]["rows"] != have[k]["rows"] for k in shared):
                break  # the sheet changed between these exports; older ones cannot fill the gap
            for k, c in chunks.items():
                have.setdefault(k, c)
            used.append(run)
        if len(have) == n and sorted(have) == list(range(1, n + 1)):
            rows = [r for k in range(1, n + 1) for r in have[k]["rows"]]
            build(slug, first["meta"], rows, "run " + " + ".join(used))
            shutil.rmtree(sdir)  # this export and any older ones are finished
            continue
        # still incomplete: keep it for the next export, but drop exports older than six hours
        for run in runs:
            try:
                age = (now.replace(tzinfo=None) - datetime.strptime(run[:12], "%Y%m%d%H%M")).total_seconds()
            except ValueError:
                age = 0
            if run != newest_run and age > 6 * 3600:
                shutil.rmtree(os.path.join(sdir, run), ignore_errors=True)
        print("waiting for", slug, "chunks", sorted(set(range(1, n + 1)) - set(have)), "of", n)
    if os.path.isdir(PARTS) and not os.listdir(PARTS):
        shutil.rmtree(PARTS)


def fps():
    """data/excel/_fp.json: {sheet: fingerprint} of every sheet received in full. Power Automate reads it and the
    Office Script sends only sheets whose fingerprint differs (changed, or last delivery incomplete)."""
    out = {}
    for sheet, slug in SHEETS.items():
        try:
            with open(os.path.join(OUT, slug + ".json"), encoding="utf-8") as f:
                fp = json.load(f).get("fp")
        except (OSError, ValueError):
            fp = None
        if fp:
            out[sheet] = fp
    target = os.path.join(OUT, "_fp.json")
    text = json.dumps(out, ensure_ascii=False, sort_keys=True)
    try:
        same = open(target, encoding="utf-8").read() == text
    except OSError:
        same = False
    if not same:
        with open(target, "w", encoding="utf-8") as f:
            f.write(text)
    fp_feed(text, same)


def fp_feed(text, same):
    """data/excel/_fp.xml: the same fingerprints as a one item RSS feed. Power Automate reads it with the standard
    RSS connector ("List all RSS feed items"), since its HTTP action is premium. The item summary is the JSON text."""
    import email.utils, hashlib
    from xml.sax.saxutils import escape
    target = os.path.join(OUT, "_fp.xml")
    try:
        if ("<description>" + escape(text) + "</description></item>") in open(target, encoding="utf-8").read():
            return
    except OSError:
        pass
    h = hashlib.sha1(text.encode("utf-8")).hexdigest()[:16]
    now = email.utils.formatdate(usegmt=True)
    xml = ('<?xml version="1.0" encoding="utf-8"?>\n<rss version="2.0"><channel><title>Scorecard fingerprints</title>'
           '<link>https://oando-smo.github.io/oando-scorecard/</link><description>Sheets GitHub holds in full</description>'
           '<item><title>fp ' + h + '</title><link>https://oando-smo.github.io/oando-scorecard/</link><guid isPermaLink="false">'
           + h + '</guid><pubDate>' + now + '</pubDate><description>' + escape(text) + '</description></item></channel></rss>\n')
    with open(target, "w", encoding="utf-8") as f:
        f.write(xml)


if __name__ == "__main__":
    {"store": store, "assemble": assemble, "fps": fps}[sys.argv[1]]()
