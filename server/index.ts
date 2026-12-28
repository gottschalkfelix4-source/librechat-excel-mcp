import { makeServer } from "./http.js";

const server = await makeServer({
  dir: process.env.DATA_DIR || "/data/workbooks",
  downloadOrigin: process.env.DOWNLOAD_ORIGIN,
  requireUser: process.env.REQUIRE_USER_ID === "true",
});
server.listen(3300, "0.0.0.0", () => console.log("Excel MCP listening on :3300/mcp"));

for (const signal of ["SIGINT", "SIGTERM"]) {
  process.once(signal, () => {
    server.close(() => console.log("Excel MCP stopped"));
    setTimeout(() => server.closeAllConnections(), 25_000).unref();
  });
}
