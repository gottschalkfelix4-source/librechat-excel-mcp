import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve, dirname } from "node:path";
import { once } from "node:events";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import { makeServer } from "../dist/server/http.js";

export async function connect(url, user = "test-a") {
  const client = new Client({ name: "integration", version: "1.0.0" });
  await client.connect(
    new StreamableHTTPClientTransport(new URL(url + "/mcp"), {
      requestInit: { headers: user ? { "X-User-ID": user } : {} },
    }),
  );
  return client;
}

export async function fixture(options = {}) {
  const root = resolve(tmpdir());
  const dir = await mkdtemp(join(root, "excel-mcp-test-"));
  const server = await makeServer({
    dir,
    downloadOrigin: "https://download.example.org",
    requireUser: true,
    ...options,
  });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  const url = "http://127.0.0.1:" + server.address().port;
  const client = await connect(url);
  const clients = [client];
  return {
    dir,
    url,
    client,
    async as(user) {
      const other = await connect(url, user);
      clients.push(other);
      return other;
    },
    async close() {
      await Promise.all(clients.map((c) => c.close()));
      await new Promise((resolve) => {
        server.close(resolve);
        server.closeAllConnections();
      });
      if (dirname(resolve(dir)) === root && dir.startsWith(join(root, "excel-mcp-test-")))
        await rm(dir, { recursive: true, force: true });
    },
  };
}

export async function run(client, name, args) {
  const result = await client.callTool({ name, arguments: args });
  if (result.isError) throw new Error(result.content[0].text);
  return result.structuredContent;
}
