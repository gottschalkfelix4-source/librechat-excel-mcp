import { test } from "node:test";
import { randomBytes } from "node:crypto";
import assert from "node:assert/strict";
import { readdir, readFile } from "node:fs/promises";
import { join } from "node:path";
import ExcelJS from "exceljs";
import { fixture, run } from "./fixture.mjs";

const uri = "ui://excel/editor.html";
const mimeType = "text/html;profile=mcp-app";

test("Große Mappen bleiben unter dem App-Budget, Base64-Abschnitte sind vollständig", async (t) => {
  const f = await fixture({ downloadOrigin: undefined });
  t.after(() => f.close());
  const call = (name, args) => run(f.client, name, args);
  const rows = () => Array.from({ length: 96 }, () => [randomBytes(13000).toString("base64")]);
  const { workbookId } = await call("create_workbook", {
    name: "Daten",
    sheets: [{ name: "A", rows: rows() }],
  });
  const { revision } = await call("add_sheet", { workbookId, name: "B", rows: rows() });
  const page = await call("read_sheet", { workbookId });
  assert.ok(page.rowLimit < 96 && page.rowLimit > 0);
  const rest = await call("read_sheet", { workbookId, rowOffset: page.rowLimit });
  assert.equal(page.cells.length + rest.cells.length, 96);
  assert.equal(rest.cells[0].address, "A" + (page.rowLimit + 1));
  const first = await call("export_xlsx_base64", { workbookId });
  assert.equal(first.downloadUrl, undefined);
  assert.ok(first.nextOffset);
  const second = await call("export_xlsx_base64", { workbookId, revision, offset: first.nextOffset });
  assert.equal(second.nextOffset, undefined);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(Buffer.concat([first, second].map((p) => Buffer.from(p.base64, "base64"))));
  assert.equal(wb.getWorksheet("A").getCell("A96").value, rest.cells.at(-1).value);
});

test("Streamable HTTP, Editor-Ressource und Sichtbarkeit", async (t) => {
  const f = await fixture();
  t.after(() => f.close());
  assert.equal((await fetch(f.url + "/health")).status, 200);
  assert.equal((await fetch(f.url + "/mcp")).status, 405);
  assert.equal(
    (await fetch(f.url + "/mcp", { method: "POST", headers: { Origin: "https://other.invalid" } })).status,
    403,
  );
  const { tools } = await f.client.listTools();
  assert.equal(tools.length, 9);
  for (const name of ["create_workbook", "open_workbook"])
    assert.deepEqual(tools.find((t) => t.name === name)._meta, { ui: { resourceUri: uri } });
  for (const name of ["read_sheet", "save_cells", "export_xlsx_base64"])
    assert.deepEqual(tools.find((t) => t.name === name)._meta, {
      ui: { resourceUri: uri, visibility: ["app"] },
    });
  const { resources } = await f.client.listResources();
  assert.equal(resources[0].mimeType, mimeType);
  const {
    contents: [content],
  } = await f.client.readResource({ uri });
  assert.equal(content.uri, uri);
  assert.equal(content.mimeType, mimeType);
  assert.deepEqual(content._meta.ui.csp.connectDomains, ["https://download.example.org"]);
  assert.ok(Buffer.byteLength(content.text) < 900000);
  assert.doesNotMatch(content.text, /<script[^>]+src=|<link[^>]+stylesheet/i);
  assert.deepEqual(await readdir(new URL("../dist/ui", import.meta.url)), ["editor.html"]);
});

test("XLSX-Rundreise, Seiten, Formeln, Stile, Blattänderungen, Download", async (t) => {
  const f = await fixture();
  t.after(() => f.close());
  const call = (name, args) => run(f.client, name, args);
  const data = await call("create_workbook", {
    name: "Übersicht.xlsx",
    sheets: [
      {
        name: "Preise",
        columns: [{ header: "Artikel", width: 24 }, "Menge", "Preis", "Summe"],
        rows: [
          ["Tee", 2, 4.5, { formula: "=B2*C2" }],
          ["=KeinCode", false, null],
        ],
        formulas: { D4: "SUM(D2:D3)" },
      },
      { name: "Archiv", rows: Array.from({ length: 410 }, (_, i) => [i + 1]) },
    ],
  });
  const { workbookId } = data;
  assert.equal(data.sheets.length, 2);
  assert.equal(data.sheets[0].freezeFirstRow, true);
  assert.equal(data.name, "Übersicht");
  const listing = await call("list_workbooks", {});
  assert.deepEqual(listing.workbooks, [{ name: "Übersicht", workbookId }]);
  const open = await call("open_workbook", { workbookId });
  assert.equal(open.rowLimit, 20);
  assert.equal(open.cells.find((c) => c.address === "D2").formula, "B2*C2");
  assert.equal(open.cells.find((c) => c.address === "A3").value, "=KeinCode");
  assert.equal(open.cells.find((c) => c.address === "B3").value, false);
  assert.equal(open.widths[0], 24);
  const p = await call("read_sheet", { workbookId, sheet: "Archiv", rowOffset: 200 });
  assert.equal(p.rowLimit, 200);
  assert.equal(p.cells.length, 200);
  assert.equal(p.cells[0].value, 201);
  const change = await call("write_cells", {
    workbookId,
    sheet: "Preise",
    revision: p.revision,
    cells: [
      { address: "a2", value: "Kaffee", style: { bold: true, background: "#ffeedd" } },
      { address: "C2", style: { numberFormat: "0.00" } },
      { address: "B3", value: null },
    ],
    columnWidths: [{ column: 2, width: 19 }],
  });
  const saved = await call("save_cells", {
    workbookId,
    revision: change.revision,
    sheet: "Preise",
    cells: [{ address: "B2", value: 4 }],
    minRows: 25,
    minColumns: 10,
  });
  const reloaded = await call("read_sheet", { workbookId });
  assert.equal(reloaded.sheets[0].rowCount, 25);
  assert.equal(reloaded.sheets[0].columnCount, 10);
  assert.equal(reloaded.revision, saved.revision);
  const added = await call("add_sheet", {
    workbookId,
    name: "Weitere",
    revision: saved.revision,
    rows: [[12]],
  });
  assert.equal(added.sheets.length, 3);
  const deleted = await call("delete_sheet", { workbookId, sheet: "Archiv", revision: added.revision });
  assert.deepEqual(
    deleted.sheets.map((s) => s.name),
    ["Preise", "Weitere"],
  );
  const file = await call("export_xlsx_base64", { workbookId, revision: deleted.revision });
  assert.equal(file.filename, "Übersicht.xlsx");
  const bytes = Buffer.from(file.base64, "base64");
  const [user] = await readdir(f.dir);
  const dir = join(f.dir, user);
  const files = await readdir(dir);
  assert.equal(files.length, 1);
  assert.deepEqual(await readFile(join(dir, files[0])), bytes);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes);
  const ws = wb.getWorksheet("Preise");
  assert.equal(ws.getCell("A1").font.bold, true);
  assert.equal(ws.getCell("A1").fill.fgColor.argb, "FF176547");
  assert.equal(ws.getCell("A2").value, "Kaffee");
  assert.equal(ws.getCell("A2").font.bold, true);
  assert.equal(ws.getCell("A2").fill.fgColor.argb, "FFFFEEDD");
  assert.equal(ws.getCell("B2").value, 4);
  assert.equal(ws.getCell("C2").numFmt, "0.00");
  assert.equal(ws.getCell("D4").formula, "SUM(D2:D3)");
  assert.equal(ws.getCell("B3").value, null);
  assert.equal(ws.getColumn(2).width, 19);
  assert.equal(ws.views[0].ySplit, 1);
  assert.equal(wb.getWorksheet("Weitere").getCell("A1").value, 12);
  const link = f.url + new URL(file.downloadUrl).pathname;
  const download = await fetch(link);
  assert.equal(download.status, 200);
  assert.match(download.headers.get("content-disposition"), /%C3%9Cbersicht.xlsx/);
  assert.deepEqual(Buffer.from(await download.arrayBuffer()), bytes);
  assert.equal((await fetch(link)).status, 404);
});

test("Konflikte, Isolation, ungültige Daten und Pfade", async (t) => {
  const f = await fixture();
  t.after(() => f.close());
  const call = (name, args) => run(f.client, name, args);
  const { workbookId, revision } = await call("create_workbook", { name: "Daten" });
  const other = await f.as("test-b");
  const anonymous = await f.as("");
  await assert.rejects(run(anonymous, "list_workbooks", {}), /Benutzer-ID/);
  assert.equal((await run(other, "list_workbooks", {})).total, 0);
  await assert.rejects(run(other, "open_workbook", { workbookId }), /nicht gefunden/);
  await assert.rejects(call("open_workbook", { workbookId: "../../etc/passwd" }));
  await assert.rejects(call("create_workbook", { name: "../mappe" }));
  await assert.rejects(call("add_sheet", { workbookId, name: "Tabelle1" }));
  await assert.rejects(call("delete_sheet", { workbookId, sheet: "Tabelle1" }));
  const args = { workbookId, revision, sheet: "Tabelle1" };
  for (const cell of [
    { address: "XFE2", value: 1 },
    { address: "A1", formula: "WEBSERVICE(A2)" },
    { address: "A0", value: 1 },
    { address: "A1", value: 1, formula: "2+2" },
    { address: "A1", formula: "cmd|'abc'!A0" },
  ])
    await assert.rejects(call("write_cells", { ...args, cells: [cell] }));
  const old = await call("export_xlsx_base64", { workbookId });
  const saves = await Promise.allSettled(
    [1, 2].map((value) => call("save_cells", { ...args, cells: [{ address: "A1", value }] })),
  );
  assert.equal(saves.filter((s) => s.status === "fulfilled").length, 1);
  assert.match(saves.find((s) => s.status === "rejected").reason.message, /Versionskonflikt/);
  assert.equal((await fetch(f.url + new URL(old.downloadUrl).pathname)).status, 404);
  assert.equal((await call("read_sheet", { workbookId })).cells.length, 1);
});
