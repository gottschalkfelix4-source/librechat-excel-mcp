import { test, expect } from "@playwright/test";
import { build } from "vite";
import ExcelJS from "exceljs";
import { fixture, run } from "./fixture.mjs";

test("MCP App über SDK-Bridge im Sandbox-Iframe", async ({ page }, testInfo) => {
  const f = await fixture();
  try {
    const input = {
      name: "Bestellliste",
      sheets: [
        {
          name: "Einkauf",
          columns: ["Artikel", "Menge", "Einzelpreis", "Gesamt"],
          rows: [
            ["Kaffee", 2, 12.5, { formula: "B2*C2" }],
            ["Tee", 3, 6, { formula: "B3*C3" }],
            ["Kakao", 5, 7.5, { formula: "B4*C4" }],
          ],
        },
        { name: "Archiv", rows: Array.from({ length: 205 }, (_, i) => [i + 1]) },
      ],
    };
    const result = await f.client.callTool({ name: "create_workbook", arguments: input });
    const { workbookId } = result.structuredContent;
    const {
      contents: [{ text: html }],
    } = await f.client.readResource({ uri: "ui://excel/editor.html" });
    const host = await build({
      configFile: false,
      logLevel: "error",
      build: { write: false, lib: { entry: "tests/host.mjs", name: "TestHost", formats: ["iife"] } },
    });
    const errors = [];
    let download;
    page.on("pageerror", (e) => errors.push(e.message));
    page.on("console", (m) => {
      if (m.type() === "error") console.error(m.text());
    });
    await page.exposeFunction("serverCall", (params) => f.client.callTool(params));
    await page.exposeFunction("openDownload", async (url) => {
      const link = new URL(url);
      expect(link.origin).toBe("https://download.example.org");
      const response = await fetch(f.url + link.pathname);
      download = new ExcelJS.Workbook();
      await download.xlsx.load(Buffer.from(await response.arrayBuffer()));
      return {};
    });
    await page.route(f.url + "/host", (route) =>
      route.fulfill({
        contentType: "text/html",
        body: '<!doctype html><style>body{margin:0}iframe{border:0;width:100%;height:650px}</style><iframe sandbox="allow-scripts allow-forms"></iframe>',
      }),
    );
    await page.goto(f.url + "/host");
    await page.setViewportSize({ width: 840, height: 600 });
    await page.addScriptTag({ content: host[0].output[0].code });
    await page.evaluate((args) => window.mount(...args), [html, input, result]);
    const frame = page.frameLocator("iframe");
    const cell = (name) => frame.getByRole("gridcell", { name, exact: true });
    const button = (name) => frame.getByRole("button", { name, exact: true });
    await expect(cell("A2")).toHaveText("Kaffee");
    await frame.locator("main").screenshot({ path: testInfo.outputPath("light.png") });
    await cell("A2").click();
    await page.keyboard.press("ArrowRight");
    await page.keyboard.press("9");
    await page.keyboard.press("Enter");
    await expect(cell("B2")).toHaveText("9");
    await expect(cell("B3")).toHaveAttribute("aria-selected", "true");
    await cell("A3").dblclick();
    await frame.getByLabel("Zelle A3").fill("Grüner Tee");
    await page.keyboard.press("Tab");
    await cell("D4").click();
    await frame.getByLabel("Formelleiste").fill("=SUM(C2:C4)");
    await button("Fett").click();
    await button("Zeile").click();
    await button("Spalte").click();
    await expect(frame.getByRole("tab", { name: "Archiv" })).toBeDisabled();
    await button("Speichern").click();
    await expect(button("Als .xlsx herunterladen")).toBeEnabled();
    const data = await run(f.client, "read_sheet", { workbookId });
    expect(data.sheets[0]).toMatchObject({ rowCount: 25, columnCount: 9 });
    expect(data.cells.find((c) => c.address === "D4")).toMatchObject({
      formula: "SUM(C2:C4)",
      style: { bold: true },
    });
    await frame.getByRole("tab", { name: "Archiv" }).click();
    await button("Nächste Seite").click();
    await expect(cell("A201")).toHaveText("201");
    await button("Vorherige Seite").click();
    await expect(cell("A1")).toHaveText("1");
    await button("Neues Blatt").click();
    await frame.getByLabel("Neues Tabellenblatt").fill("Januar");
    await button("Anlegen").click();
    await expect(frame.getByRole("tab", { name: "Januar" })).toHaveAttribute("aria-selected", "true");
    await button("Blatt löschen").click();
    await button("Löschen").click();
    await expect(cell("A3")).toHaveText("Grüner Tee");
    await page.emulateMedia({ colorScheme: "dark" });
    await page.setViewportSize({ width: 375, height: 660 });
    await frame.locator("main").screenshot({ path: testInfo.outputPath("dark.png") });
    await button("Als .xlsx herunterladen").click();
    await expect(frame.getByRole("alert")).toContainText("Download angefordert");
    expect(download.getWorksheet("Einkauf").getCell("B2").value).toBe(9);
    expect(errors).toEqual([]);
  } finally {
    await f.close();
  }
});
