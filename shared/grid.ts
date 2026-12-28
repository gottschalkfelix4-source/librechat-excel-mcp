export const MAX_ROWS = 100_000;
export const MAX_COLUMNS = 256;
export const PAGE_SIZE = 200;
export const MAX_SHEETS = 32;

export function columnName(index: number) {
  let name = "";
  while (index > 0) {
    index--;
    name = String.fromCharCode(65 + (index % 26)) + name;
    index = Math.floor(index / 26);
  }
  return name;
}

export function position(address: string) {
  const match = /^([A-Z]{1,3})([1-9]\d{0,5})$/.exec(address);
  if (!match) return null;
  let col = 0;
  for (const letter of match[1]) col = col * 26 + letter.charCodeAt(0) - 64;
  const row = Number(match[2]);
  return col <= MAX_COLUMNS && row <= MAX_ROWS ? { col, row } : null;
}

export type Value = string | number | boolean | null;
export interface Style {
  bold?: boolean;
  italic?: boolean;
  background?: string;
  color?: string;
  numberFormat?: string;
  align?: "left" | "center" | "right";
}
export interface Cell {
  address: string;
  value?: Value;
  formula?: string;
  style?: Style;
}
export interface SheetInfo {
  name: string;
  rowCount: number;
  columnCount: number;
  freezeFirstRow: boolean;
}
export interface BookInfo {
  workbookId: string;
  name: string;
  revision: string;
  sheets: SheetInfo[];
}
export interface Page extends BookInfo {
  sheet: string;
  rowOffset: number;
  rowLimit: number;
  widths: number[];
  cells: Cell[];
}
export interface ExportFile {
  filename: string;
  base64: string;
  downloadUrl?: string;
  nextOffset?: number;
  revision: string;
}
