import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import { toWorkbookJson, Workbook } from "@vectojs/numera-core";
import { mkdir, rm, writeFile } from "node:fs/promises";
import { resolve } from "node:path";

const base = resolve(process.cwd(), ".tmp");
const root = resolve(base, `stdio-${process.pid}-${crypto.randomUUID()}`);
await mkdir(root, { recursive: true });

const transport = new StdioClientTransport({
  command: "bun",
  args: ["dist/cli.js", "--root", root],
  cwd: process.cwd(),
  stderr: "pipe",
});
const client = new Client({ name: "stdio-smoke", version: "1.0.0" });

try {
  const workbook = new Workbook({ name: "Sheet1", rows: 20, cols: 20 });
  await writeFile(resolve(root, "book.json"), toWorkbookJson(workbook));
  await client.connect(transport);
  const tools = await client.listTools();
  const names = tools.tools.map((tool) => tool.name);
  const expected = [
    "numera_inspect_workbook",
    "numera_read_range",
    "numera_write_cells",
  ];
  if (JSON.stringify(names) !== JSON.stringify(expected))
    throw new Error(`Unexpected MCP tools: ${JSON.stringify(names)}`);
  const result = await client.callTool({
    name: "numera_inspect_workbook",
    arguments: { path: "book.json" },
  });
  if (result.isError) throw new Error("stdio inspect tool returned an error");
} finally {
  await client.close().catch(() => undefined);
  await rm(root, { recursive: true, force: true });
}
