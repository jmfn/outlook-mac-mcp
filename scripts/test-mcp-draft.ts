import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";

const transport = new StdioClientTransport({
  command: "/opt/homebrew/bin/bun",
  args: ["run", "/Users/jmfn/code/outlook-mac-mcp/index.ts"],
});

const client = new Client({ name: "draft-test", version: "1.0.0" });

await client.connect(transport);

const result = await client.callTool({
  name: "outlook_mail",
  arguments: {
    operation: "draft",
    to: "jim.frantzen@gmail.com",
    subject: "MCP draft test (SDK client)",
    isHtml: true,
    body: "<html><body><p style=\"font-family:Arial,sans-serif\">Draft from <strong>stdio MCP client</strong> — safe to discard.</p></body></html>",
  },
});

console.log(JSON.stringify(result, null, 2));
await client.close();
