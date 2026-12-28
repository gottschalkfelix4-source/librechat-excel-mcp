import { AppBridge, PostMessageTransport } from "@modelcontextprotocol/ext-apps/app-bridge";

window.mount = async (html, input, result) => {
  const iframe = document.querySelector("iframe");
  const bridge = new AppBridge(
    null,
    { name: "LibreChat", version: "1.0.0" },
    { serverTools: {}, openLinks: {} },
  );
  bridge.oncalltool = async (params) => {
    if (JSON.stringify(params.arguments).length > 16384) return { isError: true, content: [] };
    return window.serverCall(params);
  };
  bridge.onopenlink = async ({ url }) => window.openDownload(url);
  bridge.oninitialized = async () => {
    await bridge.sendToolInput({ arguments: input });
    await bridge.sendToolResult(result);
  };
  await bridge.connect(new PostMessageTransport(iframe.contentWindow, iframe.contentWindow));
  const csp =
    "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; connect-src 'none'; form-action 'none'";
  iframe.srcdoc = html.replace(
    "<head>",
    '<head><meta http-equiv="Content-Security-Policy" content="' + csp + '">',
  );
};
