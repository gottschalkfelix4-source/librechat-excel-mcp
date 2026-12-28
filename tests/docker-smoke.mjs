// Run from /app via stdin inside the final image, with an anonymous workbook volume.
import assert from "node:assert/strict";
import { once } from "node:events";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import { makeServer } from "./dist/server/http.js";

assert.notEqual(process.getuid(), 0);
assert.equal(process.versions.node.split(".")[0], "22");
const url = "http://127.0.0.1:3300";
let workbookId;
for (let cycle = 0; cycle < 2; cycle++) {
  const server = await makeServer({ dir: process.env.DATA_DIR, requireUser: true });
  server.listen(3300);
  await once(server, "listening");
  assert.equal((await fetch(url + "/health")).status, 200);
  const client = new Client({ name: "smoke", version: "1.0.0" });
  await client.connect(
    new StreamableHTTPClientTransport(new URL(url + "/mcp"), {
      requestInit: { headers: { "X-User-ID": "smoke" } },
    }),
  );
  if (!cycle) {
    const created = await client.callTool({
      name: "create_workbook",
      arguments: { name: "Smoke", sheets: [{ name: "Data", rows: [[42]] }] },
    });
    workbookId = created.structuredContent.workbookId;
  }
  const read = await client.callTool({ name: "read_sheet", arguments: { workbookId } });
  assert.equal(read.structuredContent.cells[0].value, 42);
  await client.close();
  await new Promise((resolve) => server.close(resolve));
}
console.log("Non-root Node 22, health, MCP, volume write and reopen OK");
