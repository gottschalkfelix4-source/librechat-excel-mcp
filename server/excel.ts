import ExcelJS from "exceljs";
import { MAX_SHEETS, type BookInfo, type Cell, type Page, type Style } from "../shared/grid.js";
import { type Input, type SheetSpec, UserError } from "./schema.js";

const argb = (hex: string) => "FF" + hex.replace("#", "").toUpperCase();
const rgb = (color?: Partial<ExcelJS.Color>) => (color?.argb ? "#" + color.argb.slice(-6) : undefined);

export function getSheet(book: ExcelJS.Workbook, name?: string) {
  const ws = name ? book.getWorksheet(name) : book.worksheets[0];
  if (!ws) throw new UserError("Tabellenblatt nicht gefunden. Bitte neu öffnen.");
  return ws;
}

function apply(ws: ExcelJS.Worksheet, change: Cell) {
  const cell = ws.getCell(change.address);
  if (change.formula !== undefined) cell.value = { formula: change.formula.replace(/^=/, "").trim() };
  else if (change.value !== undefined) cell.value = change.value;
  const s = change.style;
  if (!s) return;
  // ExcelJS may share style objects between cells after deserialization.
  cell.style = { ...cell.style };
  const font = { ...cell.font };
  if (s.bold !== undefined) font.bold = s.bold;
  if (s.italic !== undefined) font.italic = s.italic;
  if (s.color) font.color = { argb: argb(s.color) };
  cell.font = font;
  if (s.background) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: argb(s.background) } };
  if (s.numberFormat) cell.numFmt = s.numberFormat;
  if (s.align) cell.alignment = { ...cell.alignment, horizontal: s.align };
}

function freeze(ws: ExcelJS.Worksheet, enabled: boolean) {
  ws.views = enabled ? [{ state: "frozen", ySplit: 1, topLeftCell: "A2" }] : [];
}

export function addSheet(book: ExcelJS.Workbook, spec: SheetSpec) {
  if (book.worksheets.length >= MAX_SHEETS) throw new UserError("Maximal 32 Blätter pro Mappe.");
  if (book.worksheets.some((s) => s.name.toLowerCase() === spec.name.toLowerCase()))
    throw new UserError("Dieser Blattname existiert bereits.");
  const ws = book.addWorksheet(spec.name);
  const headers = !!spec.columns?.length;
  spec.columns?.forEach((col, i) => {
    const header = typeof col === "string" ? col : col.header;
    ws.getColumn(i + 1).width =
      (typeof col === "object" && col.width) || Math.min(42, Math.max(16, header.length + 4));
    apply(ws, {
      address: ws.getCell(1, i + 1).address,
      value: header,
      style: { bold: true, color: "FFFFFF", background: spec.headerColor ?? "176547" },
    });
  });
  if (headers) ws.getRow(1).height = 21;
  freeze(ws, spec.freezeFirstRow ?? headers);
  spec.rows?.forEach((row, i) => {
    const target = ws.getRow(i + (headers ? 2 : 1));
    row.forEach((v, j) => {
      if (v !== null && typeof v === "object")
        apply(ws, { address: target.getCell(j + 1).address, formula: v.formula });
      else if (v !== null) target.getCell(j + 1).value = v;
    });
  });
  for (const [address, formula] of Object.entries(spec.formulas ?? {})) apply(ws, { address, formula });
  spec.cells?.forEach((cell) => apply(ws, cell));
}

export function writeCells(book: ExcelJS.Workbook, input: Input<"write_cells">) {
  const ws = getSheet(book, input.sheet);
  input.cells.forEach((change) => apply(ws, change));
  if (input.freezeFirstRow !== undefined) freeze(ws, input.freezeFirstRow);
  input.columnWidths?.forEach(({ column, width }) => {
    ws.getColumn(column).width = width;
  });
  // An explicit height/width makes even an empty appended row/column survive XLSX serialization.
  if (input.minRows && input.minRows > ws.rowCount) ws.getRow(input.minRows).height = 16;
  if (input.minColumns && input.minColumns > (ws.columns?.length ?? 0))
    ws.getColumn(input.minColumns).width = 16;
}

export function removeSheet(book: ExcelJS.Workbook, name: string) {
  if (book.worksheets.length === 1) throw new UserError("Das letzte Blatt kann nicht gelöscht werden.");
  book.removeWorksheet(getSheet(book, name).id);
}

export function describe(
  book: ExcelJS.Workbook,
  workbookId: string,
  name: string,
  revision: string,
): BookInfo {
  return {
    workbookId,
    name,
    revision,
    sheets: book.worksheets.map((ws) => ({
      name: ws.name,
      rowCount: ws.rowCount,
      columnCount: Math.max(ws.columnCount, ws.columns?.length ?? 0),
      freezeFirstRow: !!ws.views?.some((v) => v.state === "frozen" && v.ySplit === 1),
    })),
  };
}

function serialize(cell: ExcelJS.Cell): Cell {
  const { address, value, font, fill, alignment, numFmt } = cell;
  const style: Style = {};
  if (font?.bold) style.bold = true;
  if (font?.italic) style.italic = true;
  const color = rgb(font?.color);
  if (color) style.color = color;
  if (fill?.type === "pattern" && fill.pattern === "solid") style.background = rgb(fill.fgColor);
  const align = alignment?.horizontal;
  if (align === "left" || align === "right" || align === "center") style.align = align;
  if (numFmt && numFmt !== "General") style.numberFormat = numFmt;
  const data: Cell = { address };
  if (Object.keys(style).length) data.style = style;
  if (cell.formula) data.formula = cell.formula;
  else if (value instanceof Date) data.value = value.toISOString();
  else if (value && typeof value === "object") data.value = cell.text;
  else data.value = value ?? null;
  return data;
}

export function page(book: ExcelJS.Workbook, info: BookInfo, input: Input<"read_sheet">): Page {
  const ws = getSheet(book, input.sheet);
  const cols = info.sheets.find((s) => s.name === ws.name)!.columnCount;
  const widths = Array.from({ length: cols }, (_, i) => ws.columns?.[i]?.width ?? 16);
  const cells: Cell[] = [];
  const { rowOffset } = input;
  let rowLimit = input.rowLimit;
  // open_workbook also sends escaped JSON to the model. Leave room for both
  // representations inside LibreChat's 4 MiB bridge response budget.
  let budget = 1_200_000;
  for (let r = rowOffset + 1; r <= Math.min(rowOffset + rowLimit, ws.rowCount); r++) {
    const row = ws.findRow(r);
    if (!row) continue;
    const line: Cell[] = [];
    for (let c = 1; c <= row.cellCount; c++) {
      const cell = row.findCell(c);
      if (cell && (cell.value !== null || Object.keys(cell.style).length)) line.push(serialize(cell));
    }
    budget -= Buffer.byteLength(JSON.stringify(line));
    if (budget < 0) {
      if (r === rowOffset + 1) throw new UserError("Zeile zu groß für die App.");
      rowLimit = r - rowOffset - 1;
      break;
    }
    cells.push(...line);
  }
  return { ...info, sheet: ws.name, rowOffset, rowLimit, widths, cells };
}

export function checkSize(book: ExcelJS.Workbook) {
  let count = 0,
    chars = 0;
  for (const sheet of book.worksheets) {
    for (let i = 1; i <= sheet.rowCount; i++) {
      const row = sheet.findRow(i);
      if (!row) continue;
      let rowBytes = 0;
      for (let c = 1; c <= row.cellCount; c++) {
        const cell = row.findCell(c);
        if (!cell) continue;
        count++;
        const content = cell.formula ?? cell.text;
        chars += content.length;
        rowBytes += Buffer.byteLength(JSON.stringify(content));
      }
      if (rowBytes > 900_000) throw new UserError("Zu viele Daten in einer Zeile für den App-Editor.");
    }
  }
  if (count > 250000 || chars > 8_000_000)
    throw new UserError("Grenze von 250.000 Zellen oder 8 Millionen Zeichen überschritten.");
}
