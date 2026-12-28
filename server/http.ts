import { createServer, type IncomingMessage } from "node:http";
import { readFile } from "node:fs/promises";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import { Downloads } from "./downloads.js";
import { createMcp } from "./mcp.js";
import { exclusive, prepare, Store } from "./store.js";

export interface Options {
  dir: string;
  downloadOrigin?: string;
  requireUser?: boolean;
}

const maxBody = 2 * 1024 * 1024;
async function parseBody(req: IncomingMessage) {
  const buffers: Buffer[] = [];
  let size = 0;
  for await (const chunk of req.iterator({ destroyOnReturn: false })) {
    size += chunk.length;
    if (size > maxBody) throw new RangeError();
    buffers.push(chunk);
  }
  return JSON.parse(Buffer.concat(buffers).toString("utf8"));
}

export async function makeServer({ dir, downloadOrigin, requireUser }: Options) {
  await prepare(dir);
  const html = await readFile(new URL("../ui/editor.html", import.meta.url), "utf8");
  if (Buffer.byteLength(html) >= 900_000) throw new Error("Editor überschreitet das Größenlimit.");
  const downloads = new Downloads(downloadOrigin);
  const http = createServer({ requestTimeout: 30_000, headersTimeout: 15_000 }, async (req, res) => {
    res.setHeader("Cache-Control", "private, no-store");
    res.setHeader("X-Content-Type-Options", "nosniff");
    const fail = (status: number) => {
      res.writeHead(status).end();
    };
    try {
      if (req.url === "/health" && req.method === "GET") {
        res.writeHead(200, { "Content-Type": "application/json" }).end('{"status":"ok"}');
        return;
      }
      const download = /^\/excel-download\/([A-Za-z0-9_-]{43})$/.exec(req.url ?? "");
      if (download && req.method === "GET") {
        const data = await exclusive(() => downloads.redeem(download[1])).catch(() => null);
        if (!data) return fail(404);
        const filename = encodeURIComponent(data.file.name + ".xlsx").replace(
          /['()*]/g,
          (c) => "%" + c.charCodeAt(0).toString(16),
        );
        res
          .writeHead(200, {
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "Content-Disposition": "attachment; filename=\"workbook.xlsx\"; filename*=UTF-8''" + filename,
            "Content-Length": data.bytes.length,
            "Referrer-Policy": "no-referrer",
          })
          .end(data.bytes);
        return;
      }
      if (req.url !== "/mcp") return fail(404);
      // The MCP endpoint is for LibreChat's backend only. No browser CORS or public proxy.
      if (req.headers.origin !== undefined) return fail(403);
      if (req.method !== "POST") {
        res.setHeader("Allow", "POST");
        return fail(405);
      }
      if (Number(req.headers["content-length"]) > maxBody) return fail(413);
      if (req.headers["content-type"]?.split(";")[0].trim().toLowerCase() !== "application/json")
        return fail(415);
      let body: unknown;
      try {
        body = await parseBody(req);
      } catch (error) {
        return fail(error instanceof RangeError ? 413 : 400);
      }
      const header = req.headers["x-user-id"];
      const user = typeof header === "string" && /^[A-Za-z0-9._@-]{1,128}$/.test(header) ? header : undefined;
      // Anonymous startup discovery may list tools but cannot read user files in multi-user mode.
      const server = createMcp(
        new Store(dir, user),
        html,
        downloads,
        !user && (!!requireUser || header !== undefined),
      );
      const transport = new StreamableHTTPServerTransport({
        sessionIdGenerator: undefined,
        enableJsonResponse: true,
      });
      res.once("close", () => {
        void server.close().catch(() => {});
      });
      await server.connect(transport);
      await transport.handleRequest(req, res, body);
    } catch (error) {
      console.error("HTTP request failed", error instanceof Error ? error.name : "Error");
      if (!res.headersSent) fail(500);
      else res.end();
    }
  });
  http.maxConnections = 128;
  return http;
}
