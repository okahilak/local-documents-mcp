// Built-in, read-only XLSX reader, used when ExcelJS cannot read a workbook.
//
// ExcelJS finds package parts by fixed names (xl/workbook.xml, xl/worksheets/sheetN.xml,
// xl/drawings/drawingN.xml, ...) and some valid workbooks make it throw ("Cannot read
// properties of undefined") or silently load without their sheets. This reader follows the
// package relationships instead (the same code the editor uses, see ooxml/package.js) and
// reads only what the read tools need: sheets, cell values, formulas, merged ranges,
// tables, defined names and document properties. Charts, drawings, comments and
// styles other than number formats are never parsed, so problems there cannot break it.
//
// Cell values use the same JavaScript types as ExcelJS (string, number, boolean, Date,
// { error }) so both engines format identically.

import * as X from "./ooxml/xml.js";
import { translateFormula } from "./ooxml/formula.js";
import { Package, loadWorkbook, parseCellRef, parseRangeRef, readRels, resolveTarget, sheetTables } from "./ooxml/package.js";

const CORE_PROPS_REL = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
// Built-in number formats that display dates/times (including the East Asian locale ones).
const BUILTIN_DATE_FORMATS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58]);

const cellKey = (r, c) => r * 16384 + c;
const children = (xml, el) => (el && !el.selfClosing ? X.scanChildren(xml, el.openEnd, el.closeStart) : []);
const child = (xml, el, local) => children(xml, el).find((k) => k.local === local);
const attrsOf = (xml, el) => {
  const a = X.parseAttrs(xml, el);
  return (name) => {
    const v = X.getAttr(a, name);
    // XML attribute-value normalization: literal line breaks and tabs become spaces
    // (character references such as &#10; are kept).
    return v === undefined ? undefined : X.decodeEntities(v.replace(/\r\n|[\r\n\t]/g, " "));
  };
};

// XML end-of-line handling: a literal CR LF or lone CR in the document means LF, as every
// conforming parser (and Excel) reads it. Only a character reference (&#13;) is a real CR.
const normalizeNewlines = (s) => s.replace(/\r\n?/g, "\n");
const decodeText = (s) => X.decodeEntities(normalizeNewlines(s));

/** Text content of an element: entities decoded, CDATA kept, nested tags dropped. */
function innerText(xml, el) {
  if (!el || el.selfClosing) return "";
  const raw = xml.slice(el.openEnd, el.closeStart);
  if (!raw.includes("<")) return decodeText(raw);
  return raw.replace(/<!\[CDATA\[([\s\S]*?)\]\]>|<!--[\s\S]*?-->|<[^>]*>|([^<]+)/g, (m, cdata, text) => (cdata !== undefined ? normalizeNewlines(cdata) : text ? decodeText(text) : ""));
}

/** Plain text of a shared-string item or inline string: <t>, or rich-text runs <r><t>; phonetic runs skipped. */
function richText(xml, el) {
  let out = "";
  for (const k of children(xml, el)) {
    if (k.local === "t") out += innerText(xml, k);
    else if (k.local === "r") out += innerText(xml, child(xml, k, "t"));
  }
  return X.decodeXstring(out);
}

/** True if a number format code displays a date or time. */
export function isDateFormat(code) {
  if (!code) return false;
  const section = String(code).split(";")[0];
  const stripped = section
    .replace(/"[^"]*"/g, "") // literal text
    .replace(/\\./g, "") // escaped characters
    .replace(/[_*]./g, "") // padding / fill characters
    .replace(/\[(?![hms]+\])[^\]]*\]/gi, ""); // [Red], [$-405], [<100] but not elapsed time [h]
  return /[dmyhs]/i.test(stripped) && !/^general$/i.test(stripped.trim());
}

/** True if number format `id` displays dates/times; `custom` maps custom format ids to their codes. */
export function numFmtIsDate(id, custom) {
  return custom.has(id) ? isDateFormat(custom.get(id)) : BUILTIN_DATE_FORMATS.has(id);
}

/** Custom number formats of a styles part: Map(numFmtId -> formatCode). */
export function customNumFmts(xml, styleSheetKids) {
  const custom = new Map();
  for (const f of children(xml, styleSheetKids.find((k) => k.local === "numFmts"))) {
    if (f.local !== "numFmt") continue;
    const a = attrsOf(xml, f);
    custom.set(parseInt(a("numFmtId"), 10), a("formatCode"));
  }
  return custom;
}

/** Excel serial number → Date (UTC), the same conversion ExcelJS uses. */
export function serialToDate(serial, date1904) {
  return new Date(Math.round((serial + (date1904 ? 1462 : 0) - 25569) * 86400000));
}

function loadSharedStrings(pkg, wb) {
  if (!wb.sstPath || !pkg.has(wb.sstPath)) return [];
  const xml = pkg.text(wb.sstPath);
  return children(xml, X.rootElement(xml))
    .filter((e) => e.local === "si")
    .map((si) => richText(xml, si));
}

/** Per cell-style index: does it display numbers as dates? */
function loadDateStyles(pkg, wb) {
  if (!wb.stylesPath || !pkg.has(wb.stylesPath)) return [];
  const xml = pkg.text(wb.stylesPath);
  const kids = children(xml, X.rootElement(xml));
  const custom = customNumFmts(xml, kids);
  return children(xml, kids.find((k) => k.local === "cellXfs"))
    .filter((x) => x.local === "xf")
    .map((xf) => numFmtIsDate(parseInt(attrsOf(xml, xf)("numFmtId") || "0", 10), custom));
}

function loadDefinedNames(pkg, wb) {
  const xml = pkg.text(wb.path);
  const root = X.rootElement(xml);
  const el = children(xml, root).find((k) => k.local === "definedNames");
  const out = children(xml, el)
    .filter((d) => d.local === "definedName")
    .map((d) => {
      const a = attrsOf(xml, d);
      const local = a("localSheetId");
      return { name: a("name"), refers_to: [innerText(xml, d)], sheet: local !== undefined ? wb.sheets[parseInt(local, 10)]?.name : undefined };
    });
  return out.length ? out : undefined;
}

function loadCoreProperties(pkg) {
  const rel = readRels(pkg, "").rels.find((r) => r.type === CORE_PROPS_REL && !r.external);
  const p = rel ? resolveTarget("", rel.target) : null;
  if (!p || !pkg.has(p)) return {};
  const xml = pkg.text(p);
  const get = (local) => {
    const m = new RegExp(`<(?:[\\w.-]+:)?${local}\\b[^>]*?(?<!/)>([\\s\\S]*?)</(?:[\\w.-]+:)?${local}>`).exec(xml);
    return m ? decodeText(m[1]).trim() || undefined : undefined;
  };
  const date = (s) => {
    const d = s ? new Date(s) : null;
    return d && !Number.isNaN(d.getTime()) ? d.toISOString() : undefined;
  };
  return { creator: get("creator"), last_modified_by: get("lastModifiedBy"), created: date(get("created")), modified: date(get("modified")) };
}

class SheetReader {
  constructor(pkg, wb, sheet, ctx) {
    this.pkg = pkg;
    this.wb = wb;
    this.sheet = sheet;
    this.ctx = ctx;
    this.name = sheet.name;
    this.state = sheet.state;
    this.parsed = null;
  }

  parse() {
    if (this.parsed) return this.parsed;
    const { pkg, sheet, ctx } = this;
    const rows = new Map(); // row number -> Map(col -> cell)
    const merges = [];
    let maxRow = 0;
    let dimension;
    if (pkg.has(sheet.path)) {
      const xml = pkg.text(sheet.path);
      const root = X.rootElement(xml);
      if (root.local !== "worksheet") throw new Error(`Part ${sheet.path} is not a worksheet.`);
      const kids = children(xml, root);
      const dim = kids.find((k) => k.local === "dimension");
      dimension = dim ? attrsOf(xml, dim)("ref") : undefined;
      for (const m of children(xml, kids.find((k) => k.local === "mergeCells"))) {
        const ref = m.local === "mergeCell" ? attrsOf(xml, m)("ref") : null;
        if (!ref) continue;
        try {
          merges.push(parseRangeRef(ref));
        } catch {}
      }
      const shared = new Map(); // si -> { text, row, col }
      let rowNum = 0;
      for (const rowEl of children(xml, kids.find((k) => k.local === "sheetData"))) {
        if (rowEl.local !== "row") continue;
        const r = parseInt(attrsOf(xml, rowEl)("r"), 10);
        rowNum = Number.isInteger(r) && r > 0 ? r : rowNum + 1;
        maxRow = Math.max(maxRow, rowNum);
        let colNum = 0;
        let cells = null;
        for (const c of children(xml, rowEl)) {
          if (c.local !== "c") continue;
          const a = attrsOf(xml, c);
          const ref = a("r");
          let pos = null;
          if (ref) {
            try {
              pos = parseCellRef(ref);
            } catch {}
          }
          colNum = pos ? pos.col : colNum + 1;
          const cell = readCell(xml, c, a, ctx, shared, rowNum, colNum);
          if (!cell) continue;
          if (!cells) rows.set(rowNum, (cells = new Map()));
          cells.set(colNum, cell);
        }
      }
    }
    let maxCol = 0;
    for (const cells of rows.values()) for (const c of cells.keys()) maxCol = Math.max(maxCol, c);
    // Cells inside a merged range other than its top-left one are hidden, as in Excel.
    // Only cells present in the file can be hidden, so visit those rather than whole ranges.
    const slaves = new Set();
    for (const m of merges) {
      const visit = (r) => {
        const cells = rows.get(r);
        if (!cells) return;
        for (const c of cells.keys()) if (c >= m.c1 && c <= m.c2 && !(r === m.r1 && c === m.c1)) slaves.add(cellKey(r, c));
      };
      if (m.r2 - m.r1 < rows.size) for (let r = m.r1; r <= m.r2; r++) visit(r);
      else for (const r of rows.keys()) if (r >= m.r1 && r <= m.r2) visit(r);
    }
    let tables;
    try {
      tables = sheetTables(this.pkg, sheet).map((t) => t.name);
    } catch {
      tables = [];
    }
    this.parsed = { rows, merges, slaves, maxRow, maxCol, dimension, tables };
    return this.parsed;
  }

  isMergedSlave(r, c) {
    return this.parse().slaves.has(cellKey(r, c));
  }

  /** { value, number?, formula? } or null for an empty cell. */
  rawCell(r, c) {
    return this.parse().rows.get(r)?.get(c) ?? null;
  }

  info() {
    const p = this.parse();
    return { rows: p.maxRow, cols: p.maxCol, dimensions: p.dimension, rowsWithData: p.rows.size, merges: p.merges.length, tables: p.tables };
  }

  /** Visit non-empty cells in row-major order, skipping merged-range slaves. */
  eachCell(fn) {
    const p = this.parse();
    for (const r of [...p.rows.keys()].sort((a, b) => a - b)) {
      const cells = p.rows.get(r);
      for (const c of [...cells.keys()].sort((a, b) => a - b)) if (!this.isMergedSlave(r, c)) fn(r, c, cells.get(c));
    }
  }
}

/** Decode one <c>; returns null if it holds neither a value nor a formula (style-only cells). */
function readCell(xml, el, a, ctx, shared, row, col) {
  if (el.selfClosing) return null;
  let v = null;
  let is = null;
  let f = null;
  for (const k of children(xml, el)) {
    if (k.local === "v") v = k;
    else if (k.local === "is") is = k;
    else if (k.local === "f") f = k;
  }
  let formula;
  if (f) {
    const fa = attrsOf(xml, f);
    const text = innerText(xml, f).trim();
    const type = fa("t");
    if (type === "shared") {
      const si = fa("si");
      if (text) {
        shared.set(si, { text, row, col });
        formula = text;
      } else {
        const master = shared.get(si);
        formula = master ? translateFormula(master.text, row - master.row, col - master.col) : undefined;
      }
    } else if (type !== "dataTable" && text) formula = text;
  }

  const t = a("t") || "n";
  let value = null;
  let number;
  if (t === "inlineStr") value = is ? richText(xml, is) : v ? X.decodeXstring(innerText(xml, v)) : null;
  else if (v) {
    const s = innerText(xml, v);
    if (t === "s") value = ctx.sst[parseInt(s, 10)] ?? "";
    else if (t === "str") value = X.decodeXstring(s);
    else if (t === "b") value = s.trim() === "1" || s.trim().toLowerCase() === "true";
    else if (t === "e") value = { error: s.trim() };
    else if (t === "d") {
      const d = new Date(s.trim());
      value = Number.isNaN(d.getTime()) ? s : d;
    } else if (s.trim() !== "") {
      number = Number(s);
      if (!Number.isFinite(number)) value = s;
      else value = ctx.dateStyles[parseInt(a("s") || "0", 10)] ? serialToDate(number, ctx.date1904) : number;
    }
  }
  if (value === null && formula === undefined) return null;
  return number === undefined ? { value, formula } : { value, number, formula };
}

/**
 * Read a workbook package (a Buffer) into the read-only model the read tools use:
 * { sheets: SheetReader[] (worksheets only, in workbook order), definedNames, props }.
 */
export function readWorkbook(buf) {
  const pkg = new Package(buf);
  const wb = loadWorkbook(pkg);
  const ctx = { sst: loadSharedStrings(pkg, wb), dateStyles: loadDateStyles(pkg, wb), date1904: wb.date1904 };
  let definedNames;
  try {
    definedNames = loadDefinedNames(pkg, wb);
  } catch {}
  let props = {};
  try {
    props = loadCoreProperties(pkg);
  } catch {}
  return {
    sheets: wb.sheets.filter((s) => s.isWorksheet && s.path).map((s) => new SheetReader(pkg, wb, s, ctx)),
    definedNames,
    props,
  };
}

/** Number of worksheets the workbook declares (and whose parts exist), or null if it cannot be determined. */
export function countWorksheets(buf) {
  try {
    const pkg = new Package(buf);
    return loadWorkbook(pkg).sheets.filter((s) => s.isWorksheet && s.path && pkg.has(s.path)).length;
  } catch {
    return null;
  }
}
