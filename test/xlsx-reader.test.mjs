// Tests for the built-in XLSX reader (server/xlsx-reader.js), the fallback for workbooks
// ExcelJS cannot read. The main check is parity: a workbook ExcelJS reads is altered in
// ways that break ExcelJS but not Excel, and the read tools must return the same output
// for the altered copies (read by the fallback) as for the original (read by ExcelJS).
// SERVER_ENTRY env var can point at an unpacked bundle's server/index.js.
import { test, before } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { buildRichWorkbook } from "./make-ooxml-fixture.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
const serverDir = path.dirname(path.resolve(process.env.SERVER_ENTRY || path.join(here, "..", "server", "index.js")));
const load = (name) => import(pathToFileURL(path.join(serverDir, name)).href);
const { setAllowedDirectories } = await load("paths.js");
const { xlsxInfo, xlsxReadRange, xlsxSearch } = await load("xlsx.js");
const { readWorkbook, isDateFormat } = await load("xlsx-reader.js");
const { xlsxEdit } = await load("xlsx-edit.js");

const dir = path.join(here, "fixtures", "reader");
const at = (name) => path.join(dir, name);
const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships";

// ---------- ways to break ExcelJS without breaking the workbook for Excel ----------

/** A worksheet whose drawing relationship points to a part ExcelJS cannot find: it throws "reading 'anchors'". */
async function withUnresolvableDrawing(buf, sheetPart) {
  const zip = await JSZip.loadAsync(buf);
  const relsPart = sheetPart.replace(/([^/]+)$/, "_rels/$1.rels");
  const rels = zip.file(relsPart) ? await zip.file(relsPart).async("string") : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PKG}"></Relationships>`;
  zip.file(relsPart, rels.replace("</Relationships>", `<Relationship Id="rIdX9" Type="${NS_R}/drawing" Target="../drawings/drawing9.xml"/></Relationships>`));
  const xml = await zip.file(sheetPart).async("string");
  zip.file(sheetPart, xml.replace(/(<pageMargins[^>]*\/>(?:<pageSetup[^>]*\/>)?)/, `$1<drawing r:id="rIdX9"/>`));
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

/**
 * Worksheet relationships with absolute targets ("/xl/tables/table1.xml"), as written by
 * openpyxl-based tools. Valid OPC, but ExcelJS looks tables up by "../tables/table1.xml"
 * and throws "Cannot read properties of undefined (reading 'name')". This is the failure
 * seen with real workbooks.
 */
async function withAbsoluteTargets(buf) {
  const zip = await JSZip.loadAsync(buf);
  for (const name of Object.keys(zip.files).filter((n) => /^xl\/worksheets\/_rels\/[^/]+\.rels$/.test(n))) {
    const xml = await zip.file(name).async("string");
    zip.file(name, xml.replace(/Target="\.\.\/([^"]+)"/g, 'Target="/xl/$1"'));
  }
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

/** Worksheet parts named other than sheetN.xml (valid OPC; ExcelJS then loads no sheets). */
async function withRenamedSheetParts(buf) {
  const zip = await JSZip.loadAsync(buf);
  const renames = Object.keys(zip.files)
    .map((n) => /^xl\/worksheets\/(sheet\d+)\.xml$/.exec(n))
    .filter(Boolean)
    .map((m) => [m[1], `List ${m[1].slice(5)}`]); // "sheet1" -> "List 1" (a space, URL-encoded in targets)
  for (const [from, to] of renames) {
    const move = async (a, b) => {
      if (!zip.file(a)) return;
      zip.file(b, await zip.file(a).async("nodebuffer"));
      zip.remove(a);
    };
    await move(`xl/worksheets/${from}.xml`, `xl/worksheets/${to}.xml`);
    await move(`xl/worksheets/_rels/${from}.xml.rels`, `xl/worksheets/_rels/${to}.xml.rels`);
  }
  for (const part of ["xl/_rels/workbook.xml.rels", "[Content_Types].xml"]) {
    let s = await zip.file(part).async("string");
    for (const [from, to] of renames) s = s.replaceAll(`worksheets/${from}.xml"`, `worksheets/${encodeURI(to)}.xml"`);
    zip.file(part, s);
  }
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

/** Build a minimal package from raw parts. `sheets`: [{ name, xml, state? }]. */
async function makePackage({ sheets, sst, styles, workbookPr = "", definedNames = "", prefix = "" }) {
  const p = prefix ? `${prefix}:` : "";
  const xmlns = prefix ? `xmlns:${prefix}="${NS_MAIN}"` : `xmlns="${NS_MAIN}"`;
  const zip = new JSZip();
  const overrides = [
    ['/xl/workbook.xml', "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"],
    ...sheets.map((s, i) => [`/xl/worksheets/sheet${i + 1}.xml`, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"]),
    ...(sst ? [["/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"]] : []),
    ...(styles ? [["/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"]] : []),
  ];
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides.map(([n, t]) => `<Override PartName="${n}" ContentType="${t}"/>`).join("")}</Types>`
  );
  zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${NS_PKG}"><Relationship Id="rId1" Type="${NS_R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  const rels = sheets.map((s, i) => `<Relationship Id="rId${i + 1}" Type="${NS_R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`);
  if (sst) rels.push(`<Relationship Id="rIdS" Type="${NS_R}/sharedStrings" Target="sharedStrings.xml"/>`);
  if (styles) rels.push(`<Relationship Id="rIdY" Type="${NS_R}/styles" Target="styles.xml"/>`);
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${NS_PKG}">${rels.join("")}</Relationships>`);
  zip.file(
    "xl/workbook.xml",
    `<?xml version="1.0" encoding="UTF-8"?><${p}workbook ${xmlns} xmlns:r="${NS_R}">${workbookPr}<${p}sheets>${sheets
      .map((s, i) => `<${p}sheet name="${s.name}" sheetId="${i + 1}"${s.state ? ` state="${s.state}"` : ""} r:id="rId${i + 1}"/>`)
      .join("")}</${p}sheets>${definedNames}</${p}workbook>`
  );
  sheets.forEach((s, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, `<?xml version="1.0" encoding="UTF-8"?><${p}worksheet ${xmlns} xmlns:r="${NS_R}">${s.xml}</${p}worksheet>`));
  if (sst) zip.file("xl/sharedStrings.xml", `<?xml version="1.0" encoding="UTF-8"?><${p}sst ${xmlns}>${sst}</${p}sst>`);
  if (styles) zip.file("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8"?><${p}styleSheet ${xmlns}>${styles}</${p}styleSheet>`);
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

async function excelJsLoad(buf) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  return wb;
}

before(async () => {
  fs.rmSync(dir, { recursive: true, force: true });
  fs.mkdirSync(dir, { recursive: true });
  setAllowedDirectories([dir]);
  const rich = await buildRichWorkbook();
  fs.writeFileSync(at("rich.xlsx"), rich);
  fs.writeFileSync(at("rich-drawing.xlsx"), await withUnresolvableDrawing(rich, "xl/worksheets/sheet2.xml"));
  fs.writeFileSync(at("rich-renamed.xlsx"), await withRenamedSheetParts(rich));
  fs.writeFileSync(at("rich-absolute.xlsx"), await withAbsoluteTargets(rich));
});

// ---------- the fixtures really defeat ExcelJS ----------

test("fixtures: ExcelJS throws on absolute targets and the unresolvable drawing, and loads no sheets from renamed parts", async () => {
  await assert.rejects(excelJsLoad(fs.readFileSync(at("rich-absolute.xlsx"))), /Cannot read properties of undefined \(reading 'name'\)/);
  await assert.rejects(excelJsLoad(fs.readFileSync(at("rich-drawing.xlsx"))), /Cannot read properties of undefined \(reading 'anchors'\)/);
  assert.equal((await excelJsLoad(fs.readFileSync(at("rich-renamed.xlsx")))).worksheets.length, 0);
  assert.equal((await excelJsLoad(fs.readFileSync(at("rich.xlsx")))).worksheets.length, 4);
});

// ---------- parity with ExcelJS ----------

/** Drop the parts of a tool's output that legitimately differ between the copies. */
const normalize = (s) =>
  s
    .replace(/rich(-drawing|-renamed|-absolute)?\.xlsx/g, "rich.xlsx")
    .split("\n")
    .filter((l) => !/built-in reader/.test(l))
    .join("\n");

for (const variant of ["rich-absolute.xlsx", "rich-drawing.xlsx", "rich-renamed.xlsx"]) {
  test(`parity: ${variant} reads exactly like the original`, async () => {
    const info = JSON.parse(await xlsxInfo(at(variant)));
    const orig = JSON.parse(await xlsxInfo(at("rich.xlsx")));
    assert.match(info.reader, /ExcelJS could not read this workbook \(.+\), so it was read with the built-in reader\./);
    assert.equal(orig.reader, undefined);
    for (const k of ["path", "file_size_bytes", "reader"]) delete info[k], delete orig[k];
    assert.deepEqual(info, orig);

    for (const s of orig.sheets) {
      for (const [range, formulas] of [[undefined, true], ["A1:N10", true], ["B:D", false], ["2:3", false], ["G1", false], ["H1", false]]) {
        const a = await xlsxReadRange(at(variant), s.name, range, formulas);
        const b = await xlsxReadRange(at("rich.xlsx"), s.name, range, formulas);
        assert.match(a, /built-in reader/);
        assert.equal(normalize(a), normalize(b), `${s.name} ${range}`);
      }
    }
    for (const [q, opts] of [["a", {}], ["North", { wholeCell: true }], ["B2", { includeFormulas: true }], ["merged", { sheet: "Sheet1" }], ["2026", {}], ["1", { maxResults: 3 }]]) {
      assert.equal(normalize(await xlsxSearch(at(variant), q, opts)), normalize(await xlsxSearch(at("rich.xlsx"), q, opts)), q);
    }
  });
}

test("reading a range does not change the used range reported afterwards", async () => {
  const before = JSON.parse(await xlsxInfo(at("rich.xlsx"))).sheets;
  await xlsxReadRange(at("rich.xlsx"), "Summary", "A1:Z200");
  await xlsxReadRange(at("rich.xlsx"), "Sheet1", "A1:Z200");
  assert.deepEqual(JSON.parse(await xlsxInfo(at("rich.xlsx"))).sheets, before);
});

// ---------- cell types and formats the built-in reader handles ----------

test("reader: value types, rich text, escapes, dates and number formats", async () => {
  const sst =
    `<si><t>plain</t></si>` +
    `<si><r><rPr><b/></rPr><t>Rich </t></r><r><t xml:space="preserve">text</t></r><rPh sb="0" eb="1"><t>PHONETIC</t></rPh></si>` +
    `<si><t>line_x000D__x000A_break &amp; &lt;tag&gt; _x005F_x0041_</t></si>` +
    `<si><t><![CDATA[cdata <kept>]]></t></si>`;
  const styles =
    `<numFmts count="4"><numFmt numFmtId="164" formatCode="[$-405]d\\.\\ mmmm\\ yyyy"/><numFmt numFmtId="165" formatCode="#,##0.00\\ &quot;Kč&quot;"/><numFmt numFmtId="166" formatCode="[h]:mm"/><numFmt numFmtId="167" formatCode="[Red]0.0;\\-0.0"/></numFmts>` +
    `<cellXfs count="6"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="166"/><xf numFmtId="167"/></cellXfs>`;
  const cells = [
    `<c r="A1" t="s"><v>0</v></c>`,
    `<c r="B1" t="s"><v>1</v></c>`,
    `<c r="C1" t="s"><v>2</v></c>`,
    `<c r="D1" t="s"><v>3</v></c>`,
    `<c r="E1" t="inlineStr"><is><t>inline</t></is></c>`,
    `<c r="F1" t="inlineStr"><is><t>Výška\r\n(cm)\rx&#13;&#10;y</t></is></c>`,
    `<c r="A2"><v>42</v></c>`,
    `<c r="B2"><v>0.1</v></c>`,
    `<c r="C2" t="b"><v>1</v></c>`,
    `<c r="D2" t="e"><v>#N/A</v></c>`,
    `<c r="E2" t="d"><v>2026-03-01T00:00:00Z</v></c>`,
    `<c r="A3" s="1"><v>46082</v></c>`, // 2026-03-01, built-in date format 14
    `<c r="B3" s="2"><v>46082.5</v></c>`, // custom Czech long date, with time
    `<c r="C3" s="3"><v>1234.5</v></c>`, // currency: not a date, although "Kč" and \\ are present
    `<c r="D3" s="4"><v>1.25</v></c>`, // elapsed time [h]:mm is a date/time
    `<c r="E3" s="5"><v>-3</v></c>`, // [Red] is not a date
    `<c r="A4"><f>A2*2</f><v>84</v></c>`,
    `<c r="B4" t="str"><f>"x"&amp;"y"</f><v>xy</v></c>`,
    `<c r="C4"><f>SUM(A1:A3)</f></c>`, // formula without a cached value
    `<c r="D4" s="1"/>`, // style only: not a value
  ];
  const buf = await makePackage({ sheets: [{ name: "Typy", xml: `<sheetData><row r="1">${cells.slice(0, 6).join("")}</row><row r="2">${cells.slice(6, 11).join("")}</row><row r="3">${cells.slice(11, 16).join("")}</row><row r="4">${cells.slice(16).join("")}</row></sheetData>` }], sst, styles, prefix: "x" });
  const book = readWorkbook(buf);
  const ws = book.sheets[0];
  const v = (r, c) => ws.rawCell(r, c)?.value;
  assert.equal(v(1, 1), "plain");
  assert.equal(v(1, 2), "Rich text");
  assert.equal(v(1, 3), "line\r\nbreak & <tag> _x0041_");
  assert.equal(v(1, 4), "cdata <kept>");
  assert.equal(v(1, 5), "inline");
  assert.equal(v(1, 6), "Výška\n(cm)\nx\r\ny", "literal line breaks read as LF, as by any XML parser; &#13; stays a CR");
  assert.equal(v(2, 1), 42);
  assert.equal(v(2, 2), 0.1);
  assert.equal(v(2, 3), true);
  assert.deepEqual(v(2, 4), { error: "#N/A" });
  assert.equal(v(2, 5).toISOString(), "2026-03-01T00:00:00.000Z");
  assert.equal(v(3, 1).toISOString(), "2026-03-01T00:00:00.000Z");
  assert.equal(ws.rawCell(3, 1).number, 46082);
  assert.equal(v(3, 2).toISOString(), "2026-03-01T12:00:00.000Z");
  assert.equal(v(3, 3), 1234.5);
  assert.ok(v(3, 4) instanceof Date);
  assert.equal(v(3, 5), -3);
  assert.deepEqual(ws.rawCell(4, 1), { value: 84, number: 84, formula: "A2*2" });
  assert.deepEqual(ws.rawCell(4, 2), { value: "xy", formula: '"x"&"y"' });
  assert.deepEqual(ws.rawCell(4, 3), { value: null, formula: "SUM(A1:A3)" });
  assert.equal(ws.rawCell(4, 4), null);
  assert.deepEqual({ ...ws.info(), tables: undefined }, { rows: 4, cols: 6, dimensions: undefined, rowsWithData: 4, merges: 0, tables: undefined });
});

test("reader: date formats are recognised the way Excel displays them", () => {
  for (const f of ["d.m.yyyy", "yyyy-mm-dd", "[$-405]d\\.\\ mmmm\\ yyyy", "[h]:mm:ss", "h:mm AM/PM", "mmm-yy", "dd/mm/yyyy hh:mm"]) assert.ok(isDateFormat(f), f);
  for (const f of ["General", "0.00", '#,##0.00\\ "Kč"', '0" m"', "[Red]0.0;\\-0.0", "0.00_);(0.00)", '"Day "0', "#,##0 [$€-1]", ""]) assert.ok(!isDateFormat(f), f);
});

test("reader: 1904 dates, shared formulas, merged cells, implicit positions, hidden sheets and defined names", async () => {
  const sheet1 =
    `<dimension ref="A1:C4"/><sheetData>` +
    `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*10</f><v>10</v></c><c r="C1" s="1"><v>0</v></c></row>` +
    `<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>20</v></c><c r="C2"><v>merged-away</v></c></row>` +
    `<row><c><v>3</v></c><c><f t="shared" si="0"/><v>30</v></c></row>` + // row 3, cells A3/B3 without r
    `<row r="4"><c r="A4"><f t="array" ref="A4:A5">A1:A2*2</f><v>2</v></c></row>` +
    `</sheetData><mergeCells count="1"><mergeCell ref="B2:C2"/></mergeCells>`;
  const buf = await makePackage({
    sheets: [{ name: "Data", xml: sheet1 }, { name: "Skryté", xml: "<sheetData/>", state: "hidden" }],
    styles: `<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs>`,
    workbookPr: `<workbookPr date1904="1"/>`,
    definedNames: `<definedNames><definedName name="Celkem">Data!$B$1:$B$3</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$C$4</definedName></definedNames>`,
  });
  const book = readWorkbook(buf);
  const [ws, hidden] = book.sheets;
  assert.equal(ws.rawCell(1, 3).value.toISOString(), "1904-01-01T00:00:00.000Z");
  assert.deepEqual([1, 2, 3].map((r) => ws.rawCell(r, 2).formula), ["A1*10", "A2*10", "A3*10"]);
  assert.equal(ws.rawCell(3, 1).value, 3);
  assert.equal(ws.rawCell(4, 1).formula, "A1:A2*2");
  assert.ok(ws.isMergedSlave(2, 3) && !ws.isMergedSlave(2, 2));
  const seen = [];
  ws.eachCell((r, c) => seen.push(`${r},${c}`));
  assert.deepEqual(seen, ["1,1", "1,2", "1,3", "2,1", "2,2", "3,1", "3,2", "4,1"]);
  assert.deepEqual(ws.info(), { rows: 4, cols: 3, dimensions: "A1:C4", rowsWithData: 4, merges: 1, tables: [] });
  assert.equal(hidden.state, "hidden");
  assert.deepEqual(hidden.info(), { rows: 0, cols: 0, dimensions: undefined, rowsWithData: 0, merges: 0, tables: [] });
  assert.deepEqual(book.definedNames, [
    { name: "Celkem", refers_to: ["Data!$B$1:$B$3"], sheet: undefined },
    { name: "_xlnm.Print_Area", refers_to: ["Data!$A$1:$C$4"], sheet: "Data" },
  ]);
});

test("reader: a file neither reader can open gives one clear error", async () => {
  fs.writeFileSync(at("not-a-zip.xlsx"), "this is not a workbook");
  await assert.rejects(xlsxInfo(at("not-a-zip.xlsx")), /Could not read workbook: .+; the built-in reader also failed: /);
});

// ---------- xlsx_edit on workbooks ExcelJS cannot read ----------

for (const variant of ["rich-absolute.xlsx", "rich-drawing.xlsx", "rich-renamed.xlsx"]) {
  test(`edit: ${variant} is edited, checked with the built-in reader, and reads back`, async () => {
    const out = variant.replace(".xlsx", "-out.xlsx");
    const msg = await xlsxEdit(at(variant), [
      { sheet: "Summary", cell: "B2", value: "Hodnocení" },
      { sheet: "Summary", cell: "C2", value: 4.5 },
      { sheet: "Sheet1", cell: "F2", formula: "=B2*2" },
      { sheet: "Sheet1", cell: "A3", clear: true },
      { sheet: "Sheet1", cell: "E3", value: { date: "2026-11-28" } }, // E2:E6 have a date format
      { sheet: "Summary", cell: "E2", value: true },
    ], { outputPath: out });
    assert.match(msg, /ExcelJS cannot read this workbook \(.+\), so the edited cells were read back with the built-in reader instead/);
    assert.match(await xlsxReadRange(at(out), "Summary", "A1:E2"), /\n2\t\tHodnocení\t4\.5\t\tTRUE$/);
    assert.match(await xlsxReadRange(at(out), "Sheet1", "E3"), /\n3\t2026-11-28$/);
    assert.match(await xlsxReadRange(at(out), "Sheet1", "F2", true), /F2: =B2\*2/);
    assert.match(await xlsxReadRange(at(out), "Sheet1", "A3"), /\n3\t$/);
  });
}

test("edit: workbooks ExcelJS reads are still checked with ExcelJS", async () => {
  const msg = await xlsxEdit(at("rich.xlsx"), [{ sheet: "Summary", cell: "B2", value: "x" }], { outputPath: "rich-out.xlsx" });
  assert.doesNotMatch(msg, /built-in reader/);
});
