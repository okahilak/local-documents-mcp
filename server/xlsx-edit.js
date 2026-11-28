// Transactional, surgical XLSX/XLSM editing.
//
// The workbook is treated as a ZIP/OOXML package:
//   - Only the XML parts an edit needs are modified (the edited worksheets, and when
//     required workbook.xml, sharedStrings.xml, calcChain.xml, workbook.xml.rels and
//     [Content_Types].xml). Inside those parts only the affected elements are rewritten.
//   - Every other ZIP entry is copied as raw bytes (see ooxml/zip.js).
//   - ExcelJS is never used to save; it is only used to read the result back as a check
//     (or, for workbooks ExcelJS cannot read, the built-in reader in xlsx-reader.js).
//
// Safety: all edits are validated before anything is written; the result is written to a
// temp file, re-read and validated, then atomically renamed into place. Writes are
// serialized per file (in-process queue + lock file), and replacing an existing file is a
// compare-and-swap against the bytes that were read.

import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { readZip, readEntry } from "./ooxml/zip.js";
import * as X from "./ooxml/xml.js";
import { normalizeFormula, translateFormula, numToCol } from "./ooxml/formula.js";
import {
  NS_MAIN,
  NS_REL,
  NS_PKG_REL,
  REL,
  Package,
  inRange,
  loadWorkbook,
  parseCellRef,
  parseRangeRef,
  readRels,
  partDir,
  sheetTables,
} from "./ooxml/package.js";
import { countWorksheets, customNumFmts, numFmtIsDate, readWorkbook } from "./xlsx-reader.js";
import { resolveAllowedFile, resolveAllowedOutput, assertOutputStillAllowed, samePath, PathError } from "./paths.js";

const EDIT_EXT = [".xlsx", ".xlsm"];
const MAX_EDITS = 10_000;
const CT_WORKSHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const WORKBOOK_AFTER_CALCPR = ["oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"];

// ---------- small helpers ----------

const sha256 = (buf) => crypto.createHash("sha256").update(buf).digest("hex");

// ---------- workbook model ----------

function findSheet(wb, name) {
  const s = String(name ?? "");
  let sh = wb.sheets.find((x) => x.name === s) || wb.sheets.find((x) => x.name.toLowerCase() === s.toLowerCase());
  if (!sh && /^\d+$/.test(s)) sh = wb.sheets[parseInt(s, 10) - 1];
  if (!sh) throw new Error(`Sheet "${s}" not found. Available sheets: ${wb.sheets.map((x) => JSON.stringify(x.name)).join(", ")}`);
  if (!sh.isWorksheet || !sh.path) throw new Error(`Sheet "${sh.name}" is not a worksheet (chart sheets and dialog sheets cannot be edited).`);
  return sh;
}

export function validateSheetName(name, existing) {
  if (typeof name !== "string") throw new Error("Sheet name must be a string.");
  if (name.length < 1 || name.length > 31) throw new Error("Sheet names must be 1–31 characters long.");
  if (/[:\\/?*[\]]/.test(name)) throw new Error("Sheet names cannot contain : \\ / ? * [ or ].");
  if (/[\x00-\x1F]/.test(name)) throw new Error("Sheet names cannot contain control characters.");
  if (name.startsWith("'") || name.endsWith("'")) throw new Error("Sheet names cannot start or end with an apostrophe.");
  if (name.trim().toLowerCase() === "history") throw new Error('"History" is a reserved sheet name in Excel.');
  if (existing.some((n) => n.toLowerCase() === name.toLowerCase())) throw new Error(`A sheet named "${name}" already exists (sheet names are case-insensitive).`);
}

// ---------- add sheet ----------

function addSheet(pkg, wb, name) {
  validateSheetName(name, wb.sheets.map((s) => s.name));
  // Part name
  const firstWs = wb.sheets.find((s) => s.isWorksheet && s.path);
  const dir = firstWs ? partDir(firstWs.path) : `${partDir(wb.path) ? partDir(wb.path) + "/" : ""}worksheets`;
  let n = wb.sheets.length + 1;
  while (pkg.has(`${dir}/sheet${n}.xml`)) n++;
  const partName = `${dir}/sheet${n}.xml`;

  // Relationship
  const relsXml = pkg.has(wb.rels.path) ? pkg.text(wb.rels.path) : null;
  const usedIds = new Set(wb.rels.rels.map((r) => r.id));
  let k = wb.rels.rels.length + 1;
  while (usedIds.has(`rId${k}`)) k++;
  const rId = `rId${k}`;
  const target = path.posix.relative(partDir(wb.path), partName);
  if (relsXml) {
    const root = X.rootElement(relsXml);
    const el = X.withPrefix(root.name, "Relationship");
    const ins = `<${el} Id="${rId}" Type="${REL.worksheet}" Target="${X.escapeAttr(target)}"/>`;
    const at = root.selfClosing ? null : root.closeStart;
    pkg.set(wb.rels.path, at === null ? relsXml.slice(0, root.start) + `<${root.name}${relsXml.slice(root.start + root.name.length + 1, root.openEnd - 2)}>${ins}</${root.name}>` + relsXml.slice(root.end) : relsXml.slice(0, at) + ins + relsXml.slice(at));
  } else {
    pkg.add(wb.rels.path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PKG_REL}"><Relationship Id="${rId}" Type="${REL.worksheet}" Target="${X.escapeAttr(target)}"/></Relationships>`);
  }
  wb.rels.rels.push({ id: rId, type: REL.worksheet, target });

  // Content type override
  const ctXml = pkg.text("[Content_Types].xml");
  const ctRoot = X.rootElement(ctXml);
  const ov = `<${X.withPrefix(ctRoot.name, "Override")} PartName="/${X.escapeAttr(partName)}" ContentType="${CT_WORKSHEET}"/>`;
  pkg.set("[Content_Types].xml", ctXml.slice(0, ctRoot.closeStart) + ov + ctXml.slice(ctRoot.closeStart));

  // <sheet> entry in workbook.xml
  const xml = pkg.text(wb.path);
  const wbRoot = X.rootElement(xml);
  const sheetsEl = X.scanChildren(xml, wbRoot.openEnd, wbRoot.closeStart).find((e) => e.local === "sheets");
  const ids = wb.sheets.map((s) => parseInt(s.sheetId, 10)).filter(Number.isFinite);
  const sheetId = (ids.length ? Math.max(...ids) : 0) + 1;
  let rPrefix = X.prefixFor(xml, wbRoot, NS_REL);
  let nsDecl = "";
  if (rPrefix === null || rPrefix === "") {
    rPrefix = "r";
    nsDecl = ` xmlns:r="${NS_REL}"`;
  }
  const sheetEl = `<${X.withPrefix(sheetsEl.name, "sheet")} name="${X.escapeAttr(name)}" sheetId="${sheetId}" ${rPrefix}:id="${rId}"${nsDecl}/>`;
  pkg.set(wb.path, xml.slice(0, sheetsEl.closeStart) + sheetEl + xml.slice(sheetsEl.closeStart));

  // Minimal worksheet part
  pkg.add(
    partName,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`
  );
  const sheet = { index: wb.sheets.length, name, sheetId: String(sheetId), rel: { id: rId, type: REL.worksheet }, isWorksheet: true, path: partName, added: true };
  wb.sheets.push(sheet);
  return sheet;
}

// ---------- cell styles (number formats for dates) ----------

// Excel's built-in date formats. They follow the reader's regional settings
// (e.g. 28.11.2026 in Czech, 11/28/2026 in US English), as when a date is typed into Excel.
const NUMFMT_SHORT_DATE = 14;
const NUMFMT_SHORT_DATE_TIME = 22;

/**
 * Gives date cells a date format when their style has none, the way Excel does when a
 * date is typed into a General cell. A cell's style (font, fill, borders, alignment) is
 * kept: its <xf> is copied with only the number format changed, reusing an identical
 * existing <xf> if there is one. New <xf> elements are appended to cellXfs on finalize().
 */
class CellStyles {
  constructor(pkg, stylesPath) {
    this.pkg = pkg;
    this.path = stylesPath;
    this.loaded = false;
    this.pending = []; // texts of new <xf> elements
    this.byKey = new Map(); // "style|numFmtId" -> style index
    this.converted = 0;
  }
  load() {
    if (this.loaded) return;
    const xml = this.pkg.text(this.path);
    const root = X.rootElement(xml);
    const kids = root.selfClosing ? [] : X.scanChildren(xml, root.openEnd, root.closeStart);
    this.custom = customNumFmts(xml, kids);
    this.cellXfs = kids.find((k) => k.local === "cellXfs");
    this.xfs = this.cellXfs && !this.cellXfs.selfClosing ? X.scanChildren(xml, this.cellXfs.openEnd, this.cellXfs.closeStart).filter((e) => e.local === "xf") : [];
    this.xfTexts = this.xfs.map((e) => xml.slice(e.start, e.end));
    this.loaded = true;
  }
  /** Style index (string) for a date cell whose current style index is `s`. */
  dateStyle(s, withTime) {
    this.load();
    if (!this.cellXfs || this.cellXfs.selfClosing || !this.xfs.length) return s; // nothing to copy from
    const i = /^\d+$/.test(s ?? "") && +s < this.xfs.length ? +s : 0;
    const xml = this.pkg.text(this.path);
    const xf = this.xfs[i];
    const fmt = parseInt(X.getAttr(X.parseAttrs(xml, xf), "numFmtId") || "0", 10);
    if (numFmtIsDate(fmt, this.custom)) return s; // already shows a date or time
    const want = withTime ? NUMFMT_SHORT_DATE_TIME : NUMFMT_SHORT_DATE;
    const key = `${i}|${want}`;
    if (!this.byKey.has(key)) {
      let attrs = X.setAttr(X.parseAttrs(xml, xf), "numFmtId", String(want));
      attrs = X.setAttr(attrs, "applyNumberFormat", "1");
      const text = X.startTag(xf.name, attrs, xf.selfClosing) + (xf.selfClosing ? "" : xml.slice(xf.openEnd, xf.end));
      let index = this.xfTexts.indexOf(text);
      if (index < 0) {
        index = this.pending.indexOf(text);
        if (index >= 0) index += this.xfs.length;
        else {
          this.pending.push(text);
          index = this.xfs.length + this.pending.length - 1;
        }
      }
      this.byKey.set(key, String(index));
    }
    this.converted++;
    return this.byKey.get(key);
  }
  finalize() {
    if (!this.pending.length) return false;
    const xml = this.pkg.text(this.path);
    const el = this.cellXfs;
    let attrs = X.parseAttrs(xml, el);
    attrs = X.setAttr(attrs, "count", String(this.xfs.length + this.pending.length));
    const body = xml.slice(el.openEnd, el.closeStart) + this.pending.join("");
    this.pkg.set(this.path, xml.slice(0, el.start) + X.startTag(el.name, attrs) + body + xml.slice(el.closeStart));
    return true;
  }
}

// ---------- shared strings ----------

class SharedStrings {
  constructor(pkg, sstPath) {
    this.pkg = pkg;
    this.path = sstPath;
    this.loaded = false;
    this.pending = [];
    this.refs = 0;
  }
  load() {
    if (this.loaded) return;
    const xml = this.pkg.text(this.path);
    const root = X.rootElement(xml);
    const items = root.selfClosing ? [] : X.scanChildren(xml, root.openEnd, root.closeStart).filter((e) => e.local === "si");
    this.count = items.length;
    this.index = new Map();
    items.forEach((si, i) => {
      if (si.selfClosing) return;
      const kids = X.scanChildren(xml, si.openEnd, si.closeStart);
      if (kids.length === 1 && kids[0].local === "t") {
        const t = kids[0];
        const inner = t.selfClosing ? "" : xml.slice(t.openEnd, t.closeStart);
        if (!inner.includes("<")) {
          const key = X.decodeEntities(inner);
          if (!this.index.has(key)) this.index.set(key, i);
        }
      }
    });
    this.loaded = true;
  }
  indexOf(str) {
    this.load();
    const key = X.encodeXstring(str);
    this.refs++;
    if (this.index.has(key)) return { index: this.index.get(key), added: false };
    const index = this.count + this.pending.length;
    this.pending.push(key);
    this.index.set(key, index);
    return { index, added: true };
  }
  /** Append new <si> items and bump counts — only if something was added. */
  finalize() {
    if (!this.pending.length) return false;
    const xml = this.pkg.text(this.path);
    const root = X.rootElement(xml);
    const si = X.withPrefix(root.name, "si");
    const t = X.withPrefix(root.name, "t");
    const items = this.pending
      .map((s) => `<${si}><${t}${/^\s|\s$/.test(s) ? ' xml:space="preserve"' : ""}>${X.escapeText(s)}</${t}></${si}>`)
      .join("");
    const attrs = X.parseAttrs(xml, root);
    const bump = (name, by) => {
      const v = X.getAttr(attrs, name);
      if (v !== undefined && /^\d+$/.test(v)) X.setAttr(attrs, name, String(parseInt(v, 10) + by));
    };
    bump("count", this.refs);
    bump("uniqueCount", this.pending.length);
    const open = X.startTag(root.name, attrs);
    const body = root.selfClosing ? "" : xml.slice(root.openEnd, root.closeStart);
    this.pkg.set(this.path, xml.slice(0, root.start) + open + body + items + `</${root.name}>` + xml.slice(root.end));
    return true;
  }
}

// ---------- worksheet editing ----------

function excelSerial(dateStr, date1904) {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?$/.exec(dateStr);
  if (!m) throw new Error(`Invalid date ${JSON.stringify(dateStr)}; use "YYYY-MM-DD" or "YYYY-MM-DDTHH:MM[:SS]".`);
  const ms = Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), 0) + Math.round(parseFloat(m[6] || "0") * 1000);
  const d = new Date(ms);
  if (d.getUTCFullYear() !== +m[1] || d.getUTCMonth() !== +m[2] - 1 || d.getUTCDate() !== +m[3]) throw new Error(`Invalid date ${JSON.stringify(dateStr)}.`);
  let serial = (ms - Date.UTC(1899, 11, 30)) / 86400000;
  if (date1904) serial -= 1462;
  if (serial < (date1904 ? 0 : 1)) throw new Error(`Date ${dateStr} is before Excel's first date.`);
  return serial;
}

function numberText(n) {
  if (!Number.isFinite(n)) throw new Error("Numbers must be finite.");
  if (Object.is(n, -0)) return "0";
  return String(n);
}

/** Collect <f> info for all formula cells in sheetData (only called when needed). */
function scanFormulaCells(xml, rows) {
  const out = [];
  for (const row of rows) {
    if (row.selfClosing) continue;
    for (const c of X.scanChildren(xml, row.openEnd, row.closeStart)) {
      if (c.local !== "c" || c.selfClosing) continue;
      const f = X.scanChildren(xml, c.openEnd, c.closeStart).find((k) => k.local === "f");
      if (!f) continue;
      const cref = X.getAttr(X.parseAttrs(xml, c), "r");
      if (!cref) continue;
      const fa = X.parseAttrs(xml, f);
      out.push({ cell: parseCellRef(cref), cellEl: c, f, attrs: fa, text: f.selfClosing ? "" : xml.slice(f.openEnd, f.closeStart) });
    }
  }
  return out;
}

function tableColumnEls(xml) {
  const root = X.rootElement(xml);
  const tcs = X.scanChildren(xml, root.openEnd, root.closeStart).find((k) => k.local === "tableColumns");
  if (!tcs || tcs.selfClosing) return [];
  return X.scanChildren(xml, tcs.openEnd, tcs.closeStart)
    .filter((k) => k.local === "tableColumn")
    .map((el) => {
      const attrs = X.parseAttrs(xml, el);
      return { el, attrs, name: X.decodeXstring(X.decodeEntities(X.getAttr(attrs, "name") || "")) };
    });
}

/** Escape a column name for use inside a structured reference ([Col]): ' [ ] # are prefixed with '. */
const escapeStructured = (s) => s.replace(/['[\]#]/g, "'$&");
const escapeRegExp = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/** Every formula text in the workbook that could contain a structured reference. */
function workbookFormulaTexts(pkg, wb) {
  const parts = [wb.path];
  for (const s of wb.sheets) {
    if (!s.isWorksheet || !s.path || !pkg.has(s.path)) continue;
    parts.push(s.path);
    for (const t of sheetTables(pkg, s)) parts.push(t.path);
  }
  const re = /<(?:[\w.-]+:)?(f|definedName|calculatedColumnFormula|totalsRowFormula)\b[^>]*?(?<!\/)>([\s\S]*?)<\/(?:[\w.-]+:)?\1>/g;
  const out = [];
  for (const p of parts) for (const m of pkg.text(p).matchAll(re)) out.push(X.decodeEntities(m[2]));
  return out.concat(wb.batchFormulas || []); // formulas written by this same batch
}

/**
 * Header cell edits rename the table column: Excel keeps the header text both in the cell
 * and in the table part's <tableColumn name>, and the two must match.
 */
function renameTableColumns(pkg, wb, sheet, table, edits) {
  if (table.tableType && table.tableType !== "worksheet") throw new Error(`Table "${table.name}" is linked to an external query; renaming its columns is not supported.`);
  let xml = pkg.text(table.path);
  const cols = tableColumnEls(xml);
  if (cols.length !== table.range.c2 - table.range.c1 + 1) throw new Error(`Table "${table.name}" has ${cols.length} column definitions for range of ${table.range.c2 - table.range.c1 + 1} columns; renaming its columns is not supported.`);
  const names = cols.map((c) => c.name);
  const renames = [];
  for (const e of edits) {
    const where = `${sheet.name}!${e.pos.ref} (header of table "${table.name}")`;
    if (e.kind !== "string") throw new Error(`${where} must be text; table column names cannot be numbers, dates, booleans, formulas or empty.`);
    if (!e.value.trim()) throw new Error(`${where} cannot be blank; every table column needs a name.`);
    if (e.value.length > 255) throw new Error(`${where}: table column names are limited to 255 characters.`);
    const i = e.pos.col - table.range.c1;
    if (names[i] === e.value) continue;
    renames.push({ i, from: names[i], to: e.value });
    names[i] = e.value;
  }
  const seen = new Map();
  names.forEach((n) => {
    const k = n.toLowerCase();
    if (seen.has(k)) throw new Error(`Table "${table.name}" would have two columns named "${n}" (column names must be unique, ignoring case).`);
    seen.set(k, true);
  });
  if (!renames.length) return [];

  // Formulas that refer to a renamed column by name would break; Excel rewrites them on
  // rename, this tool does not, so refuse instead.
  const formulas = workbookFormulaTexts(pkg, wb);
  for (const r of renames) {
    const ref = new RegExp(`[[@]\\s*${escapeRegExp(escapeStructured(r.from))}\\s*\\]`, "i");
    const hit = formulas.find((f) => ref.test(f));
    if (hit) throw new Error(`Column "${r.from}" of table "${table.name}" is used by name in a formula (${hit.length > 80 ? hit.slice(0, 77) + "..." : hit}); renaming it is not supported because those formulas would break. Rename it in Excel instead, which updates the formulas.`);
  }

  for (const r of [...renames].sort((a, b) => b.i - a.i)) {
    const c = cols[r.i];
    const enc = X.encodeXstring(r.to).replace(/[\n\r]/g, (ch) => (ch === "\n" ? "_x000a_" : "_x000d_"));
    xml = xml.slice(0, c.el.start) + X.startTag(c.el.name, X.setAttr([...c.attrs], "name", X.escapeAttr(enc)), c.el.selfClosing) + xml.slice(c.el.openEnd);
  }
  X.assertWellFormed(xml, table.path);
  pkg.set(table.path, xml);
  return renames.map((r) => `Renamed column "${r.from}" of table "${table.name}" to "${r.to}" (table definition ${table.path} updated to match the header cell).`);
}

/**
 * Apply cell edits to one worksheet part. Returns notes and cells whose formulas were
 * removed (for calcChain cleanup).
 */
function editWorksheet(pkg, wb, sheet, cellEdits, sst, styles) {
  let xml = pkg.text(sheet.path);
  const root = X.rootElement(xml);
  if (root.local !== "worksheet") throw new Error(`Part ${sheet.path} is not a worksheet.`);
  if (X.prefixFor(xml, root, NS_MAIN) === null) throw new Error(`Sheet "${sheet.name}" uses an unsupported namespace (Strict Open XML?).`);
  const kids = X.scanChildren(xml, root.openEnd, root.closeStart);
  const sd = kids.find((k) => k.local === "sheetData");
  if (!sd) throw new Error(`Sheet "${sheet.name}" has no <sheetData>.`);
  const notes = [];

  // --- Guard rails: merged cells, array/data-table formulas, table headers.
  const merges = [];
  const mc = kids.find((k) => k.local === "mergeCells");
  if (mc && !mc.selfClosing) {
    for (const m of X.scanChildren(xml, mc.openEnd, mc.closeStart)) {
      const ref = X.getAttr(X.parseAttrs(xml, m), "ref");
      if (ref) merges.push({ ref, ...parseRangeRef(ref) });
    }
  }
  const tables = sheetTables(pkg, sheet);
  let rows = sd.selfClosing ? [] : X.scanChildren(xml, sd.openEnd, sd.closeStart).filter((e) => e.local === "row");

  // Rows without an explicit r are positioned implicitly; make them explicit first so
  // inserting rows cannot shift them.
  if (rows.some((r) => X.getAttr(X.parseAttrs(xml, r), "r") === undefined)) {
    let prev = 0;
    let out = xml.slice(0, sd.openEnd);
    let pos = sd.openEnd;
    for (const r of rows) {
      const a = X.parseAttrs(xml, r);
      const rr = X.getAttr(a, "r");
      const num = rr === undefined ? prev + 1 : parseInt(rr, 10);
      prev = num;
      out += xml.slice(pos, r.start);
      out += rr === undefined ? X.startTag(r.name, [{ name: "r", value: String(num), quote: '"' }, ...a], r.selfClosing) : xml.slice(r.start, r.openEnd);
      pos = r.openEnd;
    }
    xml = out + xml.slice(pos);
    return editWorksheetAgain();
  }
  function editWorksheetAgain() {
    pkg.set(sheet.path, xml);
    return editWorksheet(pkg, wb, sheet, cellEdits, sst);
  }

  const formulaCells = scanFormulaCells(xml, rows);
  const blockers = formulaCells
    .filter((fc) => ["array", "dataTable"].includes(X.getAttr(fc.attrs, "t")) && X.getAttr(fc.attrs, "ref"))
    .map((fc) => ({ kind: X.getAttr(fc.attrs, "t") === "array" ? "an array formula" : "a data table", ref: X.getAttr(fc.attrs, "ref"), ...parseRangeRef(X.getAttr(fc.attrs, "ref")) }));
  const formulaAt = new Map(formulaCells.map((fc) => [fc.cell.ref, fc]));

  const headerEdits = new Map(); // table -> edits of its header cells
  for (const e of cellEdits) {
    const { row, col, ref } = e.pos;
    const m = merges.find((g) => inRange(g, row, col) && !(g.r1 === row && g.c1 === col));
    if (m) throw new Error(`${sheet.name}!${ref} is inside merged range ${m.ref}; edit its top-left cell ${numToCol(m.c1)}${m.r1} instead.`);
    const b = blockers.find((g) => inRange(g, row, col));
    if (b) throw new Error(`${sheet.name}!${ref} is part of ${b.kind} (${b.ref}); editing it is not supported.`);
    const t = tables.find((tb) => tb.headerRows > 0 && row >= tb.range.r1 && row < tb.range.r1 + tb.headerRows && col >= tb.range.c1 && col <= tb.range.c2);
    if (t) {
      if (t.headerRows !== 1) throw new Error(`${sheet.name}!${ref} is a header cell of table "${t.name}", which has ${t.headerRows} header rows; renaming its columns is not supported.`);
      if (!headerEdits.has(t)) headerEdits.set(t, []);
      headerEdits.get(t).push(e);
    }
  }
  for (const [t, edits] of headerEdits) notes.push(...renameTableColumns(pkg, wb, sheet, t, edits));

  // --- Shared formulas whose master is being replaced: promote the first remaining
  // dependent to master (with translated formula and a fresh ref).
  const targetRefs = new Set(cellEdits.map((e) => e.pos.ref));
  const fRewrites = new Map(); // cellRef -> new <f> element text
  for (const e of cellEdits) {
    const fc = formulaAt.get(e.pos.ref);
    if (!fc || X.getAttr(fc.attrs, "t") !== "shared" || !X.getAttr(fc.attrs, "ref") || !fc.text) continue;
    const si = X.getAttr(fc.attrs, "si");
    const deps = formulaCells
      .filter((d) => d !== fc && X.getAttr(d.attrs, "t") === "shared" && X.getAttr(d.attrs, "si") === si && !d.text && !targetRefs.has(d.cell.ref))
      .sort((a, b) => a.cell.row - b.cell.row || a.cell.col - b.cell.col);
    if (!deps.length) continue;
    const nm = deps[0];
    const bbox = deps.reduce((g, d) => ({ r1: Math.min(g.r1, d.cell.row), c1: Math.min(g.c1, d.cell.col), r2: Math.max(g.r2, d.cell.row), c2: Math.max(g.c2, d.cell.col) }), { r1: Infinity, c1: Infinity, r2: 0, c2: 0 });
    const formula = translateFormula(X.decodeEntities(fc.text), nm.cell.row - fc.cell.row, nm.cell.col - fc.cell.col);
    let attrs = X.setAttr([...nm.attrs], "ref", `${numToCol(bbox.c1)}${bbox.r1}:${numToCol(bbox.c2)}${bbox.r2}`);
    fRewrites.set(nm.cell.ref, `${X.startTag(nm.f.name, attrs)}${X.escapeText(formula)}</${nm.f.name}>`);
    notes.push(`${sheet.name}!${nm.cell.ref} became the master of shared formula ${si} (was ${e.pos.ref}).`);
  }

  // --- Column / row default styles for new cells.
  const colStyles = [];
  const colsEl = kids.find((k) => k.local === "cols");
  if (colsEl && !colsEl.selfClosing) {
    for (const c of X.scanChildren(xml, colsEl.openEnd, colsEl.closeStart)) {
      const a = X.parseAttrs(xml, c);
      const s = X.getAttr(a, "style");
      if (s && s !== "0") colStyles.push({ min: +X.getAttr(a, "min"), max: +X.getAttr(a, "max"), style: s });
    }
  }
  const colStyle = (col) => colStyles.find((c) => col >= c.min && col <= c.max)?.style;

  const byRow = new Map();
  for (const e of cellEdits) {
    if (!byRow.has(e.pos.row)) byRow.set(e.pos.row, new Map());
    byRow.get(e.pos.row).set(e.pos.col, e);
  }
  for (const ref of fRewrites.keys()) {
    const p = parseCellRef(ref);
    if (!byRow.has(p.row)) byRow.set(p.row, new Map());
  }
  const formulasRemoved = [];
  const cName = X.withPrefix(sd.name, "c");
  const ctxFor = (r) => ({ cName, sheet, wb, sst, styles, formulaAt, fRewrites, formulasRemoved, rowStyle: r });

  // --- Rebuild sheetData: untouched rows are copied verbatim.
  const rowNum = (r) => parseInt(X.getAttr(X.parseAttrs(xml, r), "r"), 10);
  const targetRows = [...byRow.keys()].sort((a, b) => a - b);
  let body = "";
  let pos = sd.selfClosing ? null : sd.openEnd;
  let ti = 0;
  const rowName = X.withPrefix(sd.name, "row");
  for (const r of rows) {
    const n = rowNum(r);
    while (ti < targetRows.length && targetRows[ti] < n) {
      const tr = targetRows[ti++];
      body += newRow(tr);
    }
    body += xml.slice(pos, r.start);
    if (ti < targetRows.length && targetRows[ti] === n) {
      ti++;
      body += rewriteRow(r, n);
    } else body += xml.slice(r.start, r.end);
    pos = r.end;
  }
  const tail = sd.selfClosing ? "" : xml.slice(pos, sd.closeStart);
  let trailing = "";
  while (ti < targetRows.length) trailing += newRow(targetRows[ti++]);

  function newRow(n) {
    const cells = [...byRow.get(n).entries()].sort((a, b) => a[0] - b[0]);
    const inner = cells.map(([col, e]) => buildCell(null, e, ctxFor(null), colStyle(col))).join("");
    return inner ? `<${rowName} r="${n}">${inner}</${rowName}>` : "";
  }

  function rewriteRow(r, n) {
    const edits = byRow.get(n);
    let attrs = X.parseAttrs(xml, r);
    const rowS = /^(1|true)$/.test(X.getAttr(attrs, "customFormat") || "") ? X.getAttr(attrs, "s") : undefined;
    const children = r.selfClosing ? [] : X.scanChildren(xml, r.openEnd, r.closeStart);
    // Explicit cell positions (add r to cells that rely on implicit positions).
    let prevCol = 0;
    const cells = children.map((c) => {
      if (c.local !== "c") return { el: c };
      const a = X.parseAttrs(xml, c);
      const cr = X.getAttr(a, "r");
      const col = cr ? parseCellRef(cr).col : prevCol + 1;
      prevCol = col;
      return { el: c, col, attrs: a, implicit: !cr };
    });
    const anyImplicit = cells.some((c) => c.implicit);
    const pending = [...edits.entries()].filter(([col]) => !cells.some((c) => c.col === col)).sort((a, b) => a[0] - b[0]);
    const maxNew = pending.length ? pending[pending.length - 1][0] : 0;
    const minNew = pending.length ? pending[0][0] : 0;
    // "spans" is an optional hint; drop it if new cells fall outside it.
    const spans = X.getAttr(attrs, "spans");
    if (spans && pending.length) {
      const ranges = spans.split(/\s+/).map((s) => s.split(":").map(Number));
      if (!ranges.some(([a, b]) => minNew >= a && maxNew <= b)) attrs = X.removeAttrs(attrs, ["spans"]);
    }
    let out = X.startTag(r.name, attrs);
    let p = r.selfClosing ? null : r.openEnd;
    let pi = 0;
    const emitNew = () => {
      const [col, e] = pending[pi++];
      return buildCell(null, e, ctxFor(rowS), rowS ?? colStyle(col));
    };
    for (const c of cells) {
      if (c.col === undefined) {
        // non-cell child (extLst): flush remaining new cells before it
        while (pi < pending.length) out += emitNew();
        out += xml.slice(p, c.el.end);
        p = c.el.end;
        continue;
      }
      while (pi < pending.length && pending[pi][0] < c.col) out += emitNew();
      out += xml.slice(p, c.el.start);
      const ref = `${numToCol(c.col)}${n}`;
      const e = edits.get(c.col);
      if (e) out += buildCell({ xml, el: c.el, attrs: c.implicit ? [{ name: "r", value: ref, quote: '"' }, ...c.attrs] : c.attrs }, e, ctxFor(rowS));
      else if (fRewrites.has(ref)) out += rewriteF(c, ref);
      else if (anyImplicit && c.implicit) out += X.startTag(c.el.name, [{ name: "r", value: ref, quote: '"' }, ...c.attrs], c.el.selfClosing) + xml.slice(c.el.openEnd, c.el.end);
      else out += xml.slice(c.el.start, c.el.end);
      p = c.el.end;
    }
    while (pi < pending.length) out += emitNew();
    out += r.selfClosing ? "" : xml.slice(p, r.closeStart);
    return out + `</${r.name}>`;
  }

  function rewriteF(c, ref) {
    const f = X.scanChildren(xml, c.el.openEnd, c.el.closeStart).find((k) => k.local === "f");
    return xml.slice(c.el.start, f.start) + fRewrites.get(ref) + xml.slice(f.end, c.el.end);
  }

  const newSheetData = sd.selfClosing
    ? `<${sd.name}>${body}${trailing}</${sd.name}>`
    : xml.slice(sd.start, sd.openEnd) + body + tail + trailing + `</${sd.name}>`;
  let result = xml.slice(0, sd.start) + newSheetData + xml.slice(sd.end);

  // --- <dimension ref>: grow to include written cells (optional element).
  const dim = kids.find((k) => k.local === "dimension");
  const written = cellEdits.filter((e) => e.kind !== "clear");
  if (dim && written.length && dim.end <= sd.start) {
    const a = X.parseAttrs(xml, dim);
    const cur = X.getAttr(a, "ref");
    let g = { r1: Infinity, c1: Infinity, r2: 0, c2: 0 };
    try {
      if (cur) g = parseRangeRef(cur);
    } catch {}
    const empty = cur === "A1" && rows.length === 0;
    if (empty) g = { r1: Infinity, c1: Infinity, r2: 0, c2: 0 };
    for (const e of written) g = { r1: Math.min(g.r1, e.pos.row), c1: Math.min(g.c1, e.pos.col), r2: Math.max(g.r2, e.pos.row), c2: Math.max(g.c2, e.pos.col) };
    const ref = g.r1 === g.r2 && g.c1 === g.c2 ? `${numToCol(g.c1)}${g.r1}` : `${numToCol(g.c1)}${g.r1}:${numToCol(g.c2)}${g.r2}`;
    if (ref !== cur) result = xml.slice(0, dim.start) + X.startTag(dim.name, X.setAttr(a, "ref", ref), dim.selfClosing) + xml.slice(dim.openEnd, sd.start) + newSheetData + xml.slice(sd.end);
  }
  X.assertWellFormed(result, sheet.path);
  pkg.set(sheet.path, result);
  return { notes, formulasRemoved };
}

/**
 * Build the XML for one cell. `existing` = { xml, el, attrs } or null for a new cell.
 * Keeps r, s and unknown attributes/children (e.g. extLst); drops t/cm/vm, which describe
 * the old value.
 */
function buildCell(existing, edit, ctx, inheritedStyle) {
  const { cName, wb, sst, formulaAt, formulasRemoved } = ctx;
  let attrs = existing ? [...existing.attrs] : [{ name: "r", value: edit.pos.ref, quote: '"' }];
  if (!existing && inheritedStyle && inheritedStyle !== "0") attrs.push({ name: "s", value: inheritedStyle, quote: '"' });
  attrs = X.removeAttrs(attrs, ["t", "cm", "vm"]);
  const name = existing ? existing.el.name : cName;
  let extra = "";
  if (existing && !existing.el.selfClosing) {
    for (const k of X.scanChildren(existing.xml, existing.el.openEnd, existing.el.closeStart)) {
      if (!["f", "v", "is"].includes(k.local)) extra += existing.xml.slice(k.start, k.end);
    }
  }
  const child = (local) => X.withPrefix(name, local);
  const hadFormula = formulaAt.has(edit.pos.ref);
  let inner = "";
  switch (edit.kind) {
    case "number":
      inner = `<${child("v")}>${numberText(edit.value)}</${child("v")}>`;
      break;
    case "date": {
      inner = `<${child("v")}>${numberText(excelSerial(edit.value, wb.date1904))}</${child("v")}>`;
      if (ctx.styles) {
        const current = X.getAttr(attrs, "s");
        const s = ctx.styles.dateStyle(current, /[T ]/.test(edit.value));
        if (s !== current) attrs = s === "0" ? X.removeAttrs(attrs, ["s"]) : X.setAttr(attrs, "s", s, "r");
      }
      break;
    }
    case "boolean":
      attrs = placeT(attrs, "b");
      inner = `<${child("v")}>${edit.value ? 1 : 0}</${child("v")}>`;
      break;
    case "string": {
      if (sst) {
        const { index } = sst.indexOf(edit.value);
        attrs = placeT(attrs, "s");
        inner = `<${child("v")}>${index}</${child("v")}>`;
      } else {
        attrs = placeT(attrs, "inlineStr");
        const enc = X.encodeXstring(edit.value);
        inner = `<${child("is")}><${child("t")}${/^\s|\s$/.test(enc) ? ' xml:space="preserve"' : ""}>${X.escapeText(enc)}</${child("t")}></${child("is")}>`;
      }
      break;
    }
    case "formula":
      inner = `<${child("f")}>${X.escapeText(edit.value)}</${child("f")}>`;
      break;
    case "clear":
      inner = "";
      break;
  }
  if (hadFormula && edit.kind !== "formula") formulasRemoved.push(edit.pos.ref);
  if (edit.kind === "clear" && !extra && attrs.every((a) => a.name === "r")) return ""; // nothing left to keep
  const body = inner + extra;
  return body ? `${X.startTag(name, attrs)}${body}</${name}>` : X.startTag(name, attrs, true);
}

/** Insert t after s (or r), matching Excel's attribute order. */
function placeT(attrs, t) {
  const a = X.removeAttrs(attrs, ["t"]);
  const after = a.findIndex((x) => x.name === "s") >= 0 ? "s" : "r";
  return X.setAttr(a, "t", t, after);
}

// ---------- calcChain & calcPr ----------

function pruneCalcChain(pkg, wb, removals) {
  if (!wb.calcChainPath || !removals.length || !pkg.has(wb.calcChainPath)) return 0;
  const drop = new Set(removals.map((r) => `${r.sheetId}|${r.ref}`));
  const xml = pkg.text(wb.calcChainPath);
  const root = X.rootElement(xml);
  const entries = root.selfClosing ? [] : X.scanChildren(xml, root.openEnd, root.closeStart).filter((e) => e.local === "c");
  let effI = null;
  let lastKeptI = null;
  let removed = 0;
  let out = xml.slice(0, root.openEnd);
  let pos = root.openEnd;
  for (const e of entries) {
    const a = X.parseAttrs(xml, e);
    const i = X.getAttr(a, "i");
    if (i !== undefined) effI = i;
    const ref = parseCellRef(X.getAttr(a, "r")).ref;
    if (drop.has(`${effI}|${ref}`)) {
      removed++;
      pos = e.end;
      continue;
    }
    out += xml.slice(pos, e.start);
    // The sheet id is inherited from the previous entry; make it explicit if the entry it
    // inherited from was removed.
    if (i === undefined && effI !== lastKeptI) out += X.startTag(e.name, [...a, { name: "i", value: effI, quote: '"' }], e.selfClosing) + xml.slice(e.openEnd, e.end);
    else out += xml.slice(e.start, e.end);
    lastKeptI = effI;
    pos = e.end;
  }
  if (!removed) return 0;
  if (removed === entries.length) {
    // An empty calcChain is invalid: remove the part, its relationship and content type.
    pkg.remove(wb.calcChainPath);
    const fresh = readRels(pkg, wb.path); // re-read: add_sheet may have changed this part
    const rel = fresh.rels.find((r) => r.type === REL.calcChain)?.el;
    const relsXml = pkg.text(wb.rels.path);
    if (rel) pkg.set(wb.rels.path, relsXml.slice(0, rel.start) + relsXml.slice(rel.end));
    const ct = pkg.text("[Content_Types].xml");
    const ctRoot = X.rootElement(ct);
    const ov = X.scanChildren(ct, ctRoot.openEnd, ctRoot.closeStart).find(
      (k) => k.local === "Override" && (X.getAttr(X.parseAttrs(ct, k), "PartName") || "").toLowerCase() === "/" + wb.calcChainPath.toLowerCase()
    );
    if (ov) pkg.set("[Content_Types].xml", ct.slice(0, ov.start) + ct.slice(ov.end));
    return removed;
  }
  pkg.set(wb.calcChainPath, out + xml.slice(pos));
  return removed;
}

function ensureFullCalcOnLoad(pkg, wb) {
  const xml = pkg.text(wb.path);
  const root = X.rootElement(xml);
  const kids = X.scanChildren(xml, root.openEnd, root.closeStart);
  const calcPr = kids.find((k) => k.local === "calcPr");
  if (calcPr) {
    const a = X.parseAttrs(xml, calcPr);
    if (/^(1|true)$/.test(X.getAttr(a, "fullCalcOnLoad") || "")) return false;
    pkg.set(wb.path, xml.slice(0, calcPr.start) + X.startTag(calcPr.name, X.setAttr(a, "fullCalcOnLoad", "1"), calcPr.selfClosing) + xml.slice(calcPr.openEnd));
    return true;
  }
  const before = kids.find((k) => WORKBOOK_AFTER_CALCPR.includes(k.local));
  const at = before ? before.start : root.closeStart;
  pkg.set(wb.path, xml.slice(0, at) + `<${X.withPrefix(root.name, "calcPr")} fullCalcOnLoad="1"/>` + xml.slice(at));
  return true;
}

// ---------- edit validation ----------

function normalizeEdits(edits) {
  if (!Array.isArray(edits) || edits.length === 0) throw new Error("edits must be a non-empty array.");
  if (edits.length > MAX_EDITS) throw new Error(`Too many edits (${edits.length}); the limit is ${MAX_EDITS} per call.`);
  const adds = [];
  const cells = [];
  edits.forEach((e, i) => {
    const where = `edits[${i}]`;
    if (!e || typeof e !== "object" || Array.isArray(e)) throw new Error(`${where} must be an object.`);
    if ("add_sheet" in e) {
      if (Object.keys(e).some((k) => k !== "add_sheet")) throw new Error(`${where}: add_sheet cannot be combined with other fields.`);
      adds.push(e.add_sheet);
      return;
    }
    const keys = ["value", "formula", "clear"].filter((k) => k in e && e[k] !== undefined);
    if (keys.length !== 1) throw new Error(`${where} must have exactly one of "value", "formula" or "clear" (plus "sheet" and "cell").`);
    if (typeof e.sheet !== "string" || !e.sheet) throw new Error(`${where}: "sheet" is required.`);
    const pos = parseCellRef(e.cell);
    let kind;
    let value;
    if (keys[0] === "clear") {
      if (e.clear !== true) throw new Error(`${where}: "clear" must be true.`);
      kind = "clear";
    } else if (keys[0] === "formula") {
      kind = "formula";
      value = normalizeFormula(e.formula);
    } else {
      const v = e.value;
      if (v === null) kind = "clear";
      else if (typeof v === "number") {
        if (!Number.isFinite(v)) throw new Error(`${where}: numbers must be finite.`);
        kind = "number";
        value = v;
      } else if (typeof v === "boolean") {
        kind = "boolean";
        value = v;
      } else if (typeof v === "string") {
        if (v.length > 32767) throw new Error(`${where}: text is longer than Excel's 32767-character cell limit.`);
        X.encodeXstring(v); // validates surrogates
        kind = "string";
        value = v;
      } else if (v && typeof v === "object" && typeof v.date === "string" && Object.keys(v).length === 1) {
        excelSerial(v.date, false); // validate format early
        kind = "date";
        value = v.date;
      } else throw new Error(`${where}: unsupported value ${JSON.stringify(v)}. Use a number, string, boolean, null or {"date": "YYYY-MM-DD"}.`);
    }
    cells.push({ index: i, sheet: e.sheet, pos, kind, value });
  });
  return { adds, cells };
}

// ---------- the transaction ----------

/** Apply edits to a package buffer in memory. Returns { buffer, report }. */
export function applyEdits(srcBuf, edits) {
  const { adds, cells } = normalizeEdits(edits);
  const pkg = new Package(srcBuf);
  const wb = loadWorkbook(pkg);
  const notes = [];

  const addedSheets = adds.map((name) => addSheet(pkg, wb, name).name);
  wb.batchFormulas = cells.filter((c) => c.kind === "formula").map((c) => c.value);

  // Group cell edits per sheet; later edits to the same cell win.
  const perSheet = new Map();
  for (const c of cells) {
    const sheet = findSheet(wb, c.sheet);
    c.sheetName = sheet.name;
    if (!perSheet.has(sheet)) perSheet.set(sheet, new Map());
    perSheet.get(sheet).set(c.pos.ref, c);
  }
  const sst = wb.sstPath && pkg.has(wb.sstPath) ? new SharedStrings(pkg, wb.sstPath) : null;
  const styles = wb.stylesPath && pkg.has(wb.stylesPath) ? new CellStyles(pkg, wb.stylesPath) : null;
  const removals = [];
  for (const [sheet, map] of perSheet) {
    const res = editWorksheet(pkg, wb, sheet, [...map.values()], sst, styles);
    notes.push(...res.notes);
    for (const ref of res.formulasRemoved) removals.push({ sheetId: sheet.sheetId, ref });
  }
  const sstChanged = sst ? sst.finalize() : false;
  if (sstChanged) notes.push(`Added ${sst.pending.length} new shared string(s).`);
  if (styles?.converted) {
    styles.finalize();
    notes.push(`Gave ${styles.converted} date cell(s) Excel's short date format, since their format did not show dates (the rest of their formatting is kept).`);
  } else if (!styles && cells.some((c) => c.kind === "date")) {
    notes.push("This workbook has no styles part, so date cells are stored as Excel date numbers without a date format.");
  }
  const pruned = pruneCalcChain(pkg, wb, removals);
  if (pruned) notes.push(`Removed ${pruned} stale calculation-chain entr${pruned === 1 ? "y" : "ies"} for cells that no longer contain formulas.`);
  if (cells.length) ensureFullCalcOnLoad(pkg, wb);

  // Well-formedness of every modified/added XML part.
  for (const name of [...pkg.changed].map((k) => pkg.byName.get(k)?.name).filter(Boolean).concat(pkg.additions.map((a) => a.name))) {
    if (/\.(xml|rels)$/i.test(name) && !pkg.deleted.has(name.toLowerCase())) X.assertWellFormed(pkg.text(name), name);
  }
  const buffer = pkg.build();
  return {
    buffer,
    cells,
    addedSheets,
    notes,
    modified: pkg.modifiedPartNames(),
    added: pkg.additions.map((a) => a.name),
    removed: [...pkg.deleted].map((k) => pkg.byName.get(k)?.name || k),
    untouched: pkg.zip.entries.filter((e) => !pkg.changed.has(e.name.toLowerCase()) && !pkg.deleted.has(e.name.toLowerCase())).length,
    totalParts: pkg.zip.entries.length,
  };
}

/** Independent checks on the bytes about to be committed. */
async function validateOutput(outBuf, srcBuf, result) {
  // 1. Our own reader: structure + CRC of every re-encoded part.
  const out = readZip(outBuf);
  const src = readZip(srcBuf);
  const outBy = new Map(out.entries.map((e) => [e.name.toLowerCase(), e]));
  const touched = new Set([...result.modified, ...result.added, ...result.removed].map((n) => n.toLowerCase()));
  for (const e of out.entries) if (touched.has(e.name.toLowerCase())) readEntry(e);
  // 2. Every untouched entry must be byte-identical (raw local record + data).
  for (const e of src.entries) {
    const k = e.name.toLowerCase();
    if (touched.has(k)) continue;
    const o = outBy.get(k);
    if (!o || !o.raw.equals(e.raw)) throw new Error(`Internal check failed: untouched part ${e.name} changed.`);
  }
  // 3. An independent ZIP implementation with CRC checks on all entries.
  const jz = await JSZip.loadAsync(outBuf, { checkCRC32: true });
  await Promise.all(Object.values(jz.files).filter((f) => !f.dir).map((f) => f.async("uint8array")));
  // 4. Semantic read-back of every edited cell. ExcelJS is preferred because it is an
  //    independent reader. If it cannot read this kind of workbook at all (it fails on the
  //    source as well, or misses worksheets), the built-in reader checks the cells instead.
  const excel = await readWithExcelJS(outBuf);
  if (excel.book) {
    checkCells(result, (sheetName, ref) => {
      const ws = excel.book.worksheets.find((w) => w.name.toLowerCase() === sheetName.toLowerCase());
      return ws ? fromExcelJS(ws.getCell(ref).value) : undefined;
    });
    return null;
  }
  const source = await readWithExcelJS(srcBuf);
  if (source.book) throw new Error(`Validation failed: the edited workbook could not be read back (${excel.problem}). Nothing was written.`);
  const book = readWorkbook(outBuf);
  checkCells(result, (sheetName, ref) => {
    const ws = book.sheets.find((w) => w.name.toLowerCase() === sheetName.toLowerCase());
    if (!ws) return undefined;
    const { row, col } = parseCellRef(ref);
    const raw = ws.rawCell(row, col);
    return raw ? { value: raw.value, number: raw.number, formula: raw.formula } : { value: null };
  });
  return `ExcelJS cannot read this workbook (${excel.problem}), so the edited cells were read back with the built-in reader instead (ZIP and XML checks passed).`;
}

/** { book } if ExcelJS reads every worksheet of `buf`, else { problem }. */
async function readWithExcelJS(buf) {
  try {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);
    const expected = countWorksheets(buf);
    if (expected !== null && wb.worksheets.length < expected) return { problem: `it found ${wb.worksheets.length} of the ${expected} worksheets` };
    return { book: wb };
  } catch (err) {
    return { problem: err?.message || String(err) };
  }
}

/** An ExcelJS cell value in the shape the built-in reader uses: { value, number?, formula? }. */
function fromExcelJS(v) {
  if (v && typeof v === "object" && !(v instanceof Date)) {
    if (typeof v.formula === "string") return { value: v.result ?? null, formula: v.formula.replace(/^=/, "") };
    if (Array.isArray(v.richText)) return { value: v.richText.map((r) => r.text).join("") };
  }
  return { value: v ?? null };
}

/** Compare every edited cell with what a reader returns for it; `lookup` gives undefined for a missing sheet. */
function checkCells(result, lookup) {
  for (const c of result.cells) {
    const got = lookup(c.sheetName, c.pos.ref);
    if (got === undefined) throw new Error(`Validation failed: sheet ${c.sheetName} missing after edit.`);
    const v = got.value;
    const ok =
      c.kind === "clear"
        ? (v === null || v === undefined || v === "") && !got.formula
        : c.kind === "formula"
          ? got.formula === c.value
          : got.formula
            ? false
            : c.kind === "string"
              ? v === c.value
              : c.kind === "boolean"
                ? v === c.value
                : c.kind === "number"
                  ? v === c.value || (v instanceof Date && (got.number === undefined || got.number === c.value))
                  : c.kind === "date"
                    ? v instanceof Date || typeof v === "number"
                    : false;
    if (!ok) throw new Error(`Validation failed: ${c.sheetName}!${c.pos.ref} reads back as ${JSON.stringify(got.formula ? { formula: got.formula } : v)} after the edit. Nothing was written.`);
  }
}

// ---------- locking ----------

const inProcessLocks = new Map();
const LOCK_STALE_MS = 60_000;

function lockKey(p) {
  return process.platform === "win32" || process.platform === "darwin" ? p.toLowerCase() : p;
}

async function acquireInProcess(key) {
  const prev = inProcessLocks.get(key) || Promise.resolve();
  let release;
  const mine = new Promise((r) => (release = r));
  const tail = prev.then(() => mine);
  inProcessLocks.set(key, tail);
  await prev;
  return () => {
    release();
    if (inProcessLocks.get(key) === tail) inProcessLocks.delete(key);
  };
}

function pidAlive(pid) {
  try {
    process.kill(pid, 0);
    return true;
  } catch (e) {
    return e.code === "EPERM";
  }
}

/** Cross-process lock file next to the target; skipped if the folder is not writable. */
async function acquireLockFile(file) {
  const lockPath = path.join(path.dirname(file), `.~localdocs-lock.${path.basename(file)}`);
  const timeout = Number(process.env.LOCAL_DOCUMENTS_LOCK_TIMEOUT_MS || 15_000);
  const started = Date.now();
  const me = JSON.stringify({ pid: process.pid, host: os.hostname(), time: Date.now() });
  for (;;) {
    try {
      fs.writeFileSync(lockPath, me, { flag: "wx" });
      return () => {
        try {
          if (fs.readFileSync(lockPath, "utf8") === me) fs.unlinkSync(lockPath);
        } catch {}
      };
    } catch (err) {
      if (["EACCES", "EPERM", "EROFS"].includes(err.code)) return () => {};
      if (err.code !== "EEXIST") throw err;
    }
    let stale = false;
    try {
      const info = JSON.parse(fs.readFileSync(lockPath, "utf8"));
      stale = Date.now() - info.time > LOCK_STALE_MS || (info.host === os.hostname() && !pidAlive(info.pid));
    } catch {
      stale = true;
    }
    if (stale) {
      try {
        fs.unlinkSync(lockPath);
      } catch {}
      continue;
    }
    if (Date.now() - started > timeout) throw new Error(`${path.basename(file)} is being edited by another process (lock file ${lockPath}). Try again shortly.`);
    await new Promise((r) => setTimeout(r, 100));
  }
}

async function withFileLocks(files, fn) {
  const keys = [...new Set(files.map(lockKey))].sort();
  const releases = [];
  try {
    for (const k of keys) {
      releases.push(await acquireInProcess(k));
      releases.push(await acquireLockFile(files.find((f) => lockKey(f) === k)));
    }
    return await fn();
  } finally {
    for (const r of releases.reverse()) r();
  }
}

// ---------- output planning & commit ----------

function defaultOutputName(source) {
  const dir = path.dirname(source);
  const ext = path.extname(source);
  const stem = path.basename(source, ext);
  for (let i = 1; i < 1000; i++) {
    const name = `${stem} (edited${i === 1 ? "" : " " + i})${ext}`;
    if (!fs.existsSync(path.join(dir, name))) return name;
  }
  throw new Error("Could not find a free output file name; pass output_path explicitly.");
}

function planOutput(source, outputPath, overwrite) {
  const ext = path.extname(source.realPath).toLowerCase();
  const baseDir = path.dirname(source.realPath);
  if (outputPath === undefined || outputPath === null || outputPath === "") {
    if (overwrite) return { target: source.realPath, overwritesSource: true, replacesExisting: true };
    const out = resolveAllowedOutput(defaultOutputName(source.realPath), { extensions: [ext], baseDir, overwrite: false });
    return { target: out.path, overwritesSource: false, replacesExisting: false, isDefault: true };
  }
  const out = resolveAllowedOutput(outputPath, { extensions: [ext], baseDir, overwrite: Boolean(overwrite) });
  return { target: out.path, overwritesSource: samePath(out.path, source.realPath), replacesExisting: out.exists };
}

// ---------- files open in Excel ----------

/**
 * Excel's owner ("lock") file for a workbook open in Excel: "~$" + the file name, or for
 * long names "~$" + the name without its first two characters (as Word does).
 */
export function excelOwnerFile(target) {
  const dir = path.dirname(target);
  const name = path.basename(target);
  for (const candidate of new Set([`~$${name}`, `~$${name.slice(2)}`])) {
    const p = path.join(dir, candidate);
    try {
      if (fs.statSync(p).isFile()) return p;
    } catch {}
  }
  return null;
}

function cannotReplace(target, code, detail) {
  const owner = excelOwnerFile(target);
  const why =
    code === "EBUSY" || owner || process.platform === "win32"
      ? `it is open in Excel${owner ? ` (Excel's lock file ${path.basename(owner)} is next to it)` : ""} or another program, or it is read-only`
      : "it is read-only or locked by another program";
  return new Error(
    `Cannot save over ${path.basename(target)}: ${why}. Close the workbook in Excel and try again, or save the changes to a new file instead (leave out overwrite). Nothing was written.${detail ? ` (${detail})` : ""}`
  );
}

/**
 * Fail before doing any work if `target` cannot be replaced. On Windows, Excel keeps an
 * open workbook locked against writing, so opening it for writing fails here exactly as
 * the final rename would.
 */
function assertReplaceable(target) {
  let fd;
  try {
    fd = fs.openSync(target, "r+");
  } catch (err) {
    if (["EBUSY", "EPERM", "EACCES"].includes(err.code)) throw cannotReplace(target, err.code, err.code);
    if (err.code !== "ENOENT") throw err;
  } finally {
    if (fd !== undefined) fs.closeSync(fd);
  }
}

/** macOS does not lock open files: replacing works, but Excel still shows (and may save) its old copy. */
function openInExcelNote(target) {
  const owner = excelOwnerFile(target);
  return owner
    ? `Note: Excel's lock file ${path.basename(owner)} is next to the workbook, so it may be open in Excel. If it is, close it there without saving and open it again to see these changes; saving it in Excel would overwrite them.`
    : null;
}

/** Write the new package to a temp file in the destination folder. */
function commit(buffer, plan) {
  const dir = path.dirname(plan.target);
  const tmp = path.join(dir, `.~${path.basename(plan.target)}.${process.pid}.${crypto.randomBytes(4).toString("hex")}.tmp`);
  const fd = fs.openSync(tmp, "wx");
  try {
    fs.writeSync(fd, buffer);
    fs.fsyncSync(fd);
  } finally {
    fs.closeSync(fd);
  }
  return tmp;
}

function finalize(tmp, plan, expectedHash) {
  try {
    assertOutputStillAllowed(plan.target);
    if (plan.replacesExisting) {
      // Compare-and-swap: refuse if the file changed since we read it.
      let current;
      try {
        current = sha256(fs.readFileSync(plan.target));
      } catch (e) {
        throw new Error(`${plan.target} disappeared while editing; nothing was written.`);
      }
      if (current !== expectedHash) throw new Error(`${plan.target} was changed by someone else while editing; nothing was written. Re-run the edit.`);
      try {
        fs.chmodSync(tmp, fs.statSync(plan.target).mode & 0o7777);
      } catch {}
      fs.renameSync(tmp, plan.target);
    } else {
      // Create without clobbering: a hard link fails if the target exists.
      try {
        fs.linkSync(tmp, plan.target);
        fs.unlinkSync(tmp);
      } catch (e) {
        if (e.code === "EEXIST") throw Object.assign(new Error(`Output file appeared while writing: ${plan.target}`), { code: "LD_EXISTS" });
        if (fs.existsSync(plan.target)) throw Object.assign(new Error(`Output file appeared while writing: ${plan.target}`), { code: "LD_EXISTS" });
        fs.renameSync(tmp, plan.target); // file systems without hard links
      }
    }
  } catch (err) {
    try {
      fs.unlinkSync(tmp);
    } catch {}
    if (err?.code === "EBUSY" || err?.code === "EPERM" || err?.code === "EACCES") throw cannotReplace(plan.target, err.code, err.message);
    throw err;
  }
}

function describe(result, plan, source, ...extraNotes) {
  const lines = [];
  const bySheet = new Map();
  for (const c of result.cells) bySheet.set(c.sheetName, (bySheet.get(c.sheetName) || 0) + 1);
  if (result.addedSheets.length) lines.push(`Added sheet(s): ${result.addedSheets.map((s) => JSON.stringify(s)).join(", ")}.`);
  if (result.cells.length) lines.push(`Applied ${result.cells.length} cell edit(s): ${[...bySheet].map(([s, n]) => `${n} on "${s}"`).join(", ")}.`);
  lines.push(plan.overwritesSource ? `Saved over the source file: ${plan.target}` : `Saved to new file: ${plan.target}`);
  if (!plan.overwritesSource) lines.push(`The source file was not modified: ${source.realPath}`);
  lines.push(`Package parts: ${result.untouched} of ${result.totalParts} copied byte-for-byte; modified: ${result.modified.join(", ") || "none"}${result.added.length ? `; added: ${result.added.join(", ")}` : ""}${result.removed.length ? `; removed: ${result.removed.join(", ")}` : ""}.`);
  lines.push(...result.notes);
  if (result.cells.length) lines.push("Formulas are not recalculated by this tool; the workbook is flagged so Excel recalculates everything when it is opened (cached values of other formulas may be stale until then).");
  lines.push(...extraNotes.filter(Boolean));
  return lines.join("\n");
}

export async function xlsxEdit(inputPath, edits, { outputPath, overwrite = false } = {}) {
  normalizeEdits(edits); // fail fast on malformed input
  const source = resolveAllowedFile(inputPath, EDIT_EXT);
  let plan = planOutput(source, outputPath, overwrite);
  if (plan.replacesExisting) assertReplaceable(plan.target); // e.g. open in Excel on Windows: fail before any work
  return withFileLocks([source.realPath, ...(samePath(plan.target, source.realPath) ? [] : [plan.target])], async () => {
    for (let attempt = 0; ; attempt++) {
      const srcBuf = fs.readFileSync(source.realPath);
      const srcHash = sha256(srcBuf);
      const expectedHash = plan.replacesExisting ? (plan.overwritesSource ? srcHash : sha256(fs.readFileSync(plan.target))) : null;
      const result = applyEdits(srcBuf, edits);
      const tmp = commit(result.buffer, plan);
      let note;
      try {
        note = await validateOutput(fs.readFileSync(tmp), srcBuf, result); // validate what is on disk
      } catch (err) {
        try {
          fs.unlinkSync(tmp);
        } catch {}
        throw err;
      }
      try {
        finalize(tmp, plan, expectedHash);
      } catch (err) {
        if (err.code === "LD_EXISTS" && plan.isDefault && attempt < 3) {
          plan = planOutput(source, undefined, false);
          continue;
        }
        throw err;
      }
      return describe(result, plan, source, note, plan.replacesExisting ? openInExcelNote(plan.target) : null);
    }
  });
}
