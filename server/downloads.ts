import { randomBytes } from "node:crypto";
import { type Store } from "./store.js";
import type { Input } from "./schema.js";
import { UserError } from "./schema.js";
import type { ExportFile } from "../shared/grid.js";

type Ticket = { store: Store; id: string; revision: string; expires: number };
const chunkSize = 2 * 1024 * 1024;

export class Downloads {
  private tickets = new Map<string, Ticket>();
  readonly origin?: string;

  constructor(origin?: string) {
    if (!origin) return;
    const url = new URL(origin);
    const local = ["127.0.0.1", "localhost", "[::1]"].includes(url.hostname);
    if (
      (url.protocol !== "https:" && !(local && url.protocol === "http:")) ||
      url.username ||
      url.password ||
      url.pathname !== "/" ||
      url.search ||
      url.hash
    )
      throw new Error("DOWNLOAD_ORIGIN muss eine HTTPS-Origin ohne Pfad sein.");
    this.origin = url.origin;
  }

  async export(
    store: Store,
    { workbookId, revision, offset }: Input<"export_xlsx_base64">,
  ): Promise<ExportFile> {
    const data = await store.bytes(workbookId, revision);
    if (offset >= data.bytes.length || (offset && !revision))
      throw new UserError("Ungültige Exportposition oder fehlende Revision.");
    const end = Math.min(offset + chunkSize, data.bytes.length);
    const result: ExportFile = {
      filename: data.file.name + ".xlsx",
      revision: data.revision,
      base64: data.bytes.subarray(offset, end).toString("base64"),
    };
    if (end < data.bytes.length) result.nextOffset = end;
    if (this.origin && offset === 0) {
      const now = Date.now();
      for (const [key, val] of this.tickets) if (val.expires <= now) this.tickets.delete(key);
      if (this.tickets.size >= 512) throw new UserError("Zu viele offene Downloads.");
      const token = randomBytes(32).toString("base64url");
      this.tickets.set(token, { store, id: workbookId, revision: data.revision, expires: now + 90_000 });
      result.downloadUrl = this.origin + "/excel-download/" + token;
    }
    return result;
  }

  async redeem(token: string) {
    const ticket = this.tickets.get(token);
    this.tickets.delete(token);
    if (!ticket || ticket.expires <= Date.now()) return null;
    return ticket.store.bytes(ticket.id, ticket.revision);
  }
}
