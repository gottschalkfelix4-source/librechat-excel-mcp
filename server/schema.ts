import { z } from "zod";
import { MAX_COLUMNS, MAX_ROWS, MAX_SHEETS, PAGE_SIZE, position } from "../shared/grid.js";

export class UserError extends Error {}

const validText = (value: string) =>
  !/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/u.test(value) && value.isWellFormed();
const text = z.string().max(32767).refine(validText, "Ungültiger Zelltext.");
const value = z.union([text, z.number(), z.boolean(), z.null()]);
const formula = z
  .string()
  .trim()
  .min(1)
  .max(8192)
  .refine((s) => {
    // Restrict external workbooks, DDE and functions that can access external systems.
    const body = s.replace(/^=/, "").trim();
    return (
      body.length > 0 &&
      validText(s) &&
      !/[|\[\]\\]/.test(s) &&
      !/\b(?:WEBSERVICE|HYPERLINK|RTD|CALL|REGISTER\.ID|EXEC|IMAGE|STOCKHISTORY|PY|SQL\.REQUEST|IMPORTXML)\s*\(/i.test(
        s,
      )
    );
  }, "Ungültige oder externe Formel. Nur interne Excel-Formeln verwenden.");
const address = z
  .string()
  .trim()
  .toUpperCase()
  .refine((a) => position(a) !== null, "Zelladresse außerhalb A1 bis IV100000.");
const color = z.string().regex(/^#?[0-9a-f]{6}$/i);
const width = z.number().min(3).max(100);
const style = z.strictObject({
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  background: color.optional(),
  color: color.optional(),
  numberFormat: z.string().min(1).max(128).refine(validText).optional(),
  align: z.enum(["left", "center", "right"]).optional(),
});
const cell = z
  .strictObject({
    address,
    value: value.optional(),
    formula: formula.optional(),
    style: style.optional(),
  })
  .refine(
    (c) =>
      (c.value !== undefined || c.formula !== undefined || !!c.style) &&
      !(c.value !== undefined && c.formula !== undefined),
    "Wert oder Formel angeben, bei Bedarf mit Stil.",
  );
const sheetName = z
  .string()
  .trim()
  .min(1)
  .max(31)
  .refine(
    (n) => validText(n) && !/[\\/?*\[\]:\x00-\x1F]|^'|'$/.test(n) && n.toLowerCase() !== "history",
    "Ungültiger Blattname.",
  );
const header = z.string().max(255).refine(validText);
const sheet = z.strictObject({
  name: sheetName,
  columns: z
    .array(z.union([header, z.strictObject({ header, width: width.optional() })]))
    .max(MAX_COLUMNS)
    .optional(),
  rows: z
    .array(z.array(z.union([value, z.strictObject({ formula })])).max(MAX_COLUMNS))
    .max(MAX_ROWS - 1)
    .optional(),
  formulas: z.record(address, formula).optional(),
  cells: z.array(cell).max(10000).optional(),
  freezeFirstRow: z.boolean().optional(),
  headerColor: color.optional(),
});
const workbookId = z.uuidv4();
const revision = z.string().regex(/^[a-f0-9]{64}$/);
const base = {
  workbookId,
  revision: revision.optional().describe("Version der letzten Leseoperation als Schreibschutz."),
};
const paging = {
  workbookId,
  sheet: sheetName.optional(),
  rowOffset: z
    .int()
    .min(0)
    .max(MAX_ROWS - 1)
    .default(0),
  rowLimit: z.int().min(1).max(500).default(PAGE_SIZE),
};
const write = {
  ...base,
  sheet: sheetName,
  cells: z
    .array(cell)
    .max(5000)
    .describe(
      "A1-Adressen. value:null löscht, formula enthält eine englische Excel-Formel. Strings bleiben Text.",
    ),
  columnWidths: z
    .array(z.strictObject({ column: z.int().min(1).max(MAX_COLUMNS), width }))
    .max(MAX_COLUMNS)
    .optional(),
  freezeFirstRow: z.boolean().optional(),
  minRows: z.int().min(1).max(MAX_ROWS).optional(),
  minColumns: z.int().min(1).max(MAX_COLUMNS).optional(),
};

export const schemas = {
  create_workbook: z.strictObject({
    name: z
      .string()
      .trim()
      .min(1)
      .max(80)
      .refine(
        (n) =>
          validText(n) &&
          !/[<>:"/\\|?*\x00-\x1F]|[. ]$/.test(n) &&
          !/^(?:con|prn|aux|nul|com\d|lpt\d)(?:\.|$)/i.test(n),
        "Ungültiger Dateiname.",
      ),
    sheets: z.array(sheet).min(1).max(MAX_SHEETS).optional(),
  }),
  open_workbook: z.strictObject({ ...paging, rowLimit: paging.rowLimit.default(20) }),
  write_cells: z.strictObject(write),
  add_sheet: z.strictObject({ ...base, ...sheet.shape }),
  delete_sheet: z.strictObject({ ...base, sheet: sheetName }),
  list_workbooks: z.strictObject({
    offset: z.int().nonnegative().default(0),
    limit: z.int().min(1).max(200).default(50),
  }),
  read_sheet: z.strictObject(paging),
  save_cells: z.strictObject({ ...write, revision }),
  export_xlsx_base64: z.strictObject({ ...base, offset: z.int().nonnegative().default(0) }),
};

export type Input<K extends keyof typeof schemas> = z.output<(typeof schemas)[K]>;
export type SheetSpec = z.output<typeof sheet>;
