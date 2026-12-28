import { App } from "@modelcontextprotocol/ext-apps/app-with-deps";
import type { Cell, ExportFile, Page } from "../shared/grid.js";

export const app = new App({ name: "Excel-Editor", version: "1.0.0" }, {});

type Result = { isError?: boolean; structuredContent?: unknown; content?: { type: string; text?: string }[] };
export function unpack<T>(result: Result): T {
  const text = result.content?.find((item) => item.type === "text")?.text;
  if (result.isError)
    throw new Error(text || "Aktion abgelehnt. Gegebenenfalls App schließen und neu öffnen.");
  if (result.structuredContent) return result.structuredContent as T;
  if (text) return JSON.parse(text) as T;
  throw new Error("Keine Daten vom Server erhalten.");
}

export async function call<T>(name: string, args: Record<string, unknown>): Promise<T> {
  if (JSON.stringify(args).length > 16384)
    throw new Error(
      "Zu viele Änderungen für die LibreChat-Freigabe. Bitte in kleineren Schritten speichern.",
    );
  return unpack<T>(await app.callServerTool({ name, arguments: args }, { timeout: 120000 }));
}

export function asInput(cell?: Cell) {
  if (cell?.formula) return "=" + cell.formula;
  const value = cell?.value;
  if (typeof value === "string" && (/^['=]/.test(value) || typeof parseValue(value) !== "string"))
    return "'" + value;
  return String(value ?? "");
}

function parseValue(text: string) {
  if (text === "") return null;
  if (/^(true|false)$/i.test(text)) return text.toLowerCase() === "true";
  if (/^-?(?:0|[1-9]\d*)(?:[.,]\d+)?$/.test(text) && text.replace(/\D/g, "").length <= 15)
    return Number(text.replace(",", "."));
  return text;
}

export function changedCell(address: string, raw: string): Cell {
  if (raw.startsWith("=")) return { address, formula: raw.slice(1) };
  return { address, value: raw.startsWith("'") ? raw.slice(1) : parseValue(raw) };
}

export async function download({ workbookId, revision }: Page): Promise<string> {
  const args = { workbookId, revision };
  let file = await call<ExportFile>("export_xlsx_base64", args);
  if (file.downloadUrl && app.getHostCapabilities()?.openLinks) {
    const response = await app.openLink({ url: file.downloadUrl });
    if (response.isError)
      throw new Error("Download-Link blockiert. DOWNLOAD_ORIGIN und die Sandbox-Konfiguration prüfen.");
    return "Download angefordert. Falls nötig, Pop-ups für LibreChat zulassen.";
  }
  if (app.getHostVersion()?.name.toLowerCase() === "librechat")
    throw new Error(
      "LibreChat sperrt Iframe-Downloads. Bitte DOWNLOAD_ORIGIN und die Proxy-Route einrichten.",
    );
  const parts: BlobPart[] = [];
  for (;;) {
    parts.push(Uint8Array.from(atob(file.base64), (c) => c.charCodeAt(0)));
    if (file.nextOffset === undefined) break;
    file = await call<ExportFile>("export_xlsx_base64", { ...args, offset: file.nextOffset });
  }
  const link = document.createElement("a");
  link.href = URL.createObjectURL(
    new Blob(parts, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
  );
  link.download = file.filename;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(link.href), 60000);
  return "Download angefordert.";
}
