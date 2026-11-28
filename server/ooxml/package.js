// Read-side access to an OOXML spreadsheet package, shared by the editor (xlsx-edit.js)
// and the built-in reader (xlsx-reader.js): the ZIP entries, relationships, the workbook's
// sheet list and table parts. Parts are located through relationships, never by fixed
// names, so workbooks with unusual part names work.

import path from "node:path";
import { readZip, readEntry, writeZip } from "./zip.js";
import * as X from "./xml.js";
import { colToNum, numToCol } from "./formula.js";

export const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
export const REL = {
  officeDocument: NS_REL + "/officeDocument",
  worksheet: NS_REL + "/worksheet",
  sharedStrings: NS_REL + "/sharedStrings",
  calcChain: NS_REL + "/calcChain",
  table: NS_REL + "/table",
  styles: NS_REL + "/styles",
};
export function parseCellRef(ref, what = "cell") {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(String(ref ?? "").trim());
  if (!m) throw new Error(`Invalid ${what} reference ${JSON.stringify(ref)}; use A1 style like "G3".`);
  const col = colToNum(m[1]);
  const row = parseInt(m[2], 10);
  if (col < 1 || col > 16384 || row < 1 || row > 1048576) throw new Error(`${what} ${ref} is outside Excel's sheet limits.`);
  return { row, col, ref: `${numToCol(col)}${row}` };
}

export function parseRangeRef(ref) {
  const [a, b] = String(ref).split(":");
  const p = parseCellRef(a, "range");
  const q = b ? parseCellRef(b, "range") : p;
  return { r1: Math.min(p.row, q.row), c1: Math.min(p.col, q.col), r2: Math.max(p.row, q.row), c2: Math.max(p.col, q.col) };
}

export const inRange = (g, row, col) => row >= g.r1 && row <= g.r2 && col >= g.c1 && col <= g.c2;

export function partDir(partName) {
  return partName.includes("/") ? partName.slice(0, partName.lastIndexOf("/")) : "";
}

export function relsPathFor(partName) {
  const dir = partDir(partName);
  const base = partName.slice(dir ? dir.length + 1 : 0);
  return `${dir ? dir + "/" : ""}_rels/${base}.rels`;
}

export function resolveTarget(fromPart, target) {
  let t = target;
  try {
    t = decodeURI(target);
  } catch {}
  if (t.startsWith("/")) return path.posix.normalize(t.slice(1));
  return path.posix.normalize(path.posix.join(partDir(fromPart), t));
}

// ---------- package access ----------

export class Package {
  constructor(buf) {
    this.zip = readZip(buf);
    this.byName = new Map(this.zip.entries.map((e) => [e.name.toLowerCase(), e]));
    this.texts = new Map(); // lower name -> current text (only parts we read)
    this.changed = new Set(); // lower names modified
    this.deleted = new Set();
    this.additions = []; // { name, text }
  }
  has(name) {
    const k = name.toLowerCase();
    return (this.byName.has(k) && !this.deleted.has(k)) || this.additions.some((a) => a.name.toLowerCase() === k);
  }
  text(name) {
    const k = name.toLowerCase();
    if (this.texts.has(k)) return this.texts.get(k);
    const e = this.byName.get(k);
    if (!e) throw new Error(`Package part not found: ${name}`);
    const raw = readEntry(e);
    if ((raw[0] === 0xff && raw[1] === 0xfe) || (raw[0] === 0xfe && raw[1] === 0xff)) throw new Error(`Part ${name} is UTF-16 encoded, which is not supported for editing.`);
    const s = raw.toString("utf8");
    this.texts.set(k, s);
    return s;
  }
  set(name, text) {
    const k = name.toLowerCase();
    const added = this.additions.find((a) => a.name.toLowerCase() === k);
    if (added) added.text = text;
    else this.changed.add(k);
    this.texts.set(k, text);
  }
  add(name, text) {
    if (this.has(name)) throw new Error(`Part already exists: ${name}`);
    this.additions.push({ name, text });
    this.texts.set(name.toLowerCase(), text);
  }
  remove(name) {
    this.deleted.add(name.toLowerCase());
  }
  build() {
    const changes = new Map();
    for (const k of this.changed) changes.set(k, Buffer.from(this.texts.get(k), "utf8"));
    for (const k of this.deleted) changes.set(k, null);
    return writeZip(this.zip, changes, this.additions.map((a) => ({ name: a.name, data: Buffer.from(a.text, "utf8") })));
  }
  modifiedPartNames() {
    return [...this.changed].filter((k) => !this.deleted.has(k)).map((k) => this.byName.get(k).name);
  }
}

export function readRels(pkg, partName) {
  const rp = relsPathFor(partName);
  if (!pkg.has(rp)) return { path: rp, rels: [] };
  const xml = pkg.text(rp);
  const root = X.rootElement(xml);
  const rels = X.scanChildren(xml, root.openEnd, root.closeStart)
    .filter((e) => e.local === "Relationship")
    .map((e) => {
      const a = X.parseAttrs(xml, e);
      return { el: e, id: X.decodeEntities(X.getAttr(a, "Id") || ""), type: X.getAttr(a, "Type"), target: X.decodeEntities(X.getAttr(a, "Target") || ""), external: X.getAttr(a, "TargetMode") === "External" };
    });
  return { path: rp, rels };
}

// ---------- workbook model ----------

export function loadWorkbook(pkg) {
  const pkgRels = readRels(pkg, "").rels; // package-level _rels/.rels
  const office = pkgRels.find((r) => r.type === REL.officeDocument || r.type?.endsWith("/officeDocument"));
  if (!office) throw new Error("Not a spreadsheet package: no officeDocument relationship.");
  if (office.type.startsWith("http://purl.oclc.org/ooxml/")) throw new Error("Strict Open XML workbooks are not supported (save the file as a normal Excel Workbook first).");
  const wbPath = resolveTarget("", office.target);
  const xml = pkg.text(wbPath);
  const wbRoot = X.rootElement(xml);
  if (wbRoot.local !== "workbook") throw new Error("The main document part is not a workbook.");
  if (X.prefixFor(xml, wbRoot, NS_MAIN) === null) throw new Error("Unsupported workbook namespace (only Transitional SpreadsheetML is supported).");
  const kids = X.scanChildren(xml, wbRoot.openEnd, wbRoot.closeStart);
  const sheetsEl = kids.find((k) => k.local === "sheets");
  if (!sheetsEl) throw new Error("Workbook has no <sheets> element.");
  const wbRels = readRels(pkg, wbPath);
  const relById = new Map(wbRels.rels.map((r) => [r.id, r]));
  const sheets = X.scanChildren(xml, sheetsEl.openEnd, sheetsEl.closeStart)
    .filter((e) => e.local === "sheet")
    .map((e, index) => {
      const a = X.parseAttrs(xml, e);
      const rid = a.find((x) => x.name === "r:id" || /:id$/.test(x.name))?.value;
      const rel = relById.get(X.decodeEntities(rid || ""));
      return {
        index,
        name: X.decodeEntities(X.getAttr(a, "name") || ""),
        sheetId: X.getAttr(a, "sheetId"),
        state: X.getAttr(a, "state") || "visible",
        rel,
        isWorksheet: rel?.type === REL.worksheet,
        path: rel && !rel.external ? resolveTarget(wbPath, rel.target) : null,
      };
    });
  const workbookPr = kids.find((k) => k.local === "workbookPr");
  const date1904 = workbookPr ? /^(1|true)$/.test(X.getAttr(X.parseAttrs(xml, workbookPr), "date1904") || "") : false;
  const sstRel = wbRels.rels.find((r) => r.type === REL.sharedStrings);
  const calcRel = wbRels.rels.find((r) => r.type === REL.calcChain);
  const stylesRel = wbRels.rels.find((r) => r.type === REL.styles);
  return {
    path: wbPath,
    rels: wbRels,
    sheets,
    date1904,
    sstPath: sstRel ? resolveTarget(wbPath, sstRel.target) : null,
    calcChainPath: calcRel ? resolveTarget(wbPath, calcRel.target) : null,
    calcChainRel: calcRel,
    stylesPath: stylesRel && !stylesRel.external ? resolveTarget(wbPath, stylesRel.target) : null,
  };
}

export function sheetTables(pkg, sheet) {
  const { rels } = readRels(pkg, sheet.path);
  const out = [];
  for (const r of rels.filter((x) => x.type === REL.table && !x.external)) {
    const p = resolveTarget(sheet.path, r.target);
    if (!pkg.has(p)) continue;
    const xml = pkg.text(p);
    const root = X.rootElement(xml);
    const a = X.parseAttrs(xml, root);
    const ref = X.getAttr(a, "ref");
    if (!ref) continue;
    const hdr = X.getAttr(a, "headerRowCount");
    out.push({
      path: p,
      name: X.decodeEntities(X.getAttr(a, "displayName") || X.getAttr(a, "name") || p),
      range: parseRangeRef(ref),
      headerRows: hdr === undefined ? 1 : parseInt(hdr, 10),
      tableType: X.getAttr(a, "tableType"),
    });
  }
  return out;
}
