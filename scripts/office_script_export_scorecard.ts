// Office Script "Export scorecard for site".
// Run it from Power Automate (Excel Online (Business) > Run script) on Re-Oando_2026_Scorecard_Engine_modified.xlsx.
// It returns one text value: a JSON list of chunks. Each chunk becomes one GitHub repository_dispatch event
// (event type excel-sheet) on oando-smo/oando-scorecard, and scripts/excel_sync.py on GitHub puts the chunks
// back together into data/excel/<sheet>.json. scripts/build_data.py then rebuilds the scorecard figures exactly
// as the DASHBOARD Power BI model does.
//
// The four sheets the Power BI model reads are sent whole, from cell A1 down to the last used cell, with
// numbers, dates (as Excel date numbers) and text exactly as Excel holds them. Rows below the header rows
// that are completely empty are left out.
//
// received: the text of data/excel/_fp.json from GitHub ({sheet: fingerprint} of what GitHub holds in full).
// A sheet is sent only when its fingerprint differs, so an unchanged workbook sends nothing, and a sheet whose
// last delivery was incomplete is sent again. Pass "{}" (or an empty text) to send every sheet.

const MAX_CHARS = 38000; // keeps every GitHub event under its size limit
const SHEETS: string[][] = [
  // [sheet name, number of rows at the top that are always kept (title rows and the header row)]
  ["INITIATIVE INPUT SHEET", "2"],
  ["Milestones Scoring Rubric", "4"],
  ["INITIATIVE INPUT SHEET -", "2"],
  ["Milestones Scoring Rubric -", "4"]
];

// short fingerprint of a text (cyrb53, two 32 bit halves)
function fingerprint(str: string): string {
  let h1 = 0xdeadbeef, h2 = 0x41c6ce57;
  for (let i = 0; i < str.length; i++) {
    const ch = str.charCodeAt(i);
    h1 = Math.imul(h1 ^ ch, 2654435761);
    h2 = Math.imul(h2 ^ ch, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return (h2 >>> 0).toString(16).padStart(8, "0") + (h1 >>> 0).toString(16).padStart(8, "0");
}

function main(workbook: ExcelScript.Workbook, received: string): string {
  let have: { [sheet: string]: string } = {};
  try {
    const parsed: object = JSON.parse(received || "{}") as object;
    if (parsed && typeof parsed === "object") {
      have = parsed as { [sheet: string]: string };
    }
  } catch (e) {
    have = {};
  }
  // Lagos time is UTC+1
  const lagosNow = new Date(Date.now() + 3600000);
  const run = lagosNow.toISOString().replace(/[-:T]/g, "").substring(0, 12) + Math.floor(Math.random() * 1296).toString(36);
  const out: object[] = [];

  for (const spec of SHEETS) {
    const name = spec[0], keepTop = parseInt(spec[1], 10);
    const ws = workbook.getWorksheet(name);
    if (!ws) {
      continue;
    }
    const used = ws.getUsedRange(true);
    if (!used) {
      continue;
    }
    // from A1, like Power BI's Excel connector, so the header row keeps its position
    const lastRow = used.getRowIndex() + used.getRowCount();
    const lastCol = used.getColumnIndex() + used.getColumnCount();
    const values = ws.getRangeByIndexes(0, 0, lastRow, lastCol).getValues();
    if (values.length < keepTop) {
      continue;
    }
    const rows: (string | number | null)[][] = [];
    for (let r = 0; r < values.length; r++) {
      const row: (string | number | null)[] = [];
      let filled = false;
      for (let c = 0; c < lastCol; c++) {
        const v = values[r][c];
        let cell: string | number | null = null;
        if (typeof v === "number") {
          cell = v;
        } else if (typeof v === "boolean") {
          cell = v ? "TRUE" : "FALSE";
        } else if (v !== null && v !== undefined && String(v) !== "") {
          cell = String(v);
        }
        if (cell !== null) {
          filled = true;
        }
        row.push(cell);
      }
      // trailing empty cells are dropped to keep the events small; GitHub pads them back
      while (row.length > 0 && row[row.length - 1] === null) {
        row.pop();
      }
      if (r >= keepTop && !filled) {
        continue;
      }
      rows.push(row);
    }
    const header = rows.slice(0, 1)[0] || [];
    const body = rows.slice(1);

    // skip a sheet GitHub already holds exactly as it is now
    const fp = fingerprint(JSON.stringify([name, header, body]));
    if (have[name] === fp) {
      continue;
    }

    // split into chunks that stay under MAX_CHARS
    const chunks: (string | number | null)[][][] = [];
    let cur: (string | number | null)[][] = [];
    let size = 0;
    for (const row of body) {
      const len = JSON.stringify(row).length + 1;
      if (cur.length > 0 && size + len > MAX_CHARS) {
        chunks.push(cur);
        cur = [];
        size = 0;
      }
      cur.push(row);
      size += len;
    }
    chunks.push(cur);
    for (let i = 0; i < chunks.length; i++) {
      out.push({
        sheet: name,
        mode: "replace",
        since: "",
        datecol: 0,
        run: run,
        part: i + 1,
        parts: chunks.length,
        header: header,
        fp: fp,
        rows: chunks[i]
      });
    }
  }
  return JSON.stringify(out);
}
