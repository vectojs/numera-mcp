import { afterEach, describe, expect, it } from "bun:test";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { toWorkbookJson, Workbook } from "@vectojs/numera-core";
import { mkdir, rm, writeFile } from "node:fs/promises";
import { resolve } from "node:path";

import { NumeraWorkspace } from "../src/NumeraWorkspace";
import { createNumeraServer } from "../src/server";

const roots: string[] = [];

afterEach(async () => {
  await Promise.all(
    roots.splice(0).map((path) => rm(path, { recursive: true, force: true })),
  );
});

describe("Numera MCP server", () => {
  it("advertises and executes the root-confined workbook tools", async () => {
    const root = resolve(
      process.cwd(),
      "../../../tmp/data/numera-mcp-tests",
      crypto.randomUUID(),
    );
    roots.push(root);
    await mkdir(root, { recursive: true });
    const workbook = new Workbook({ name: "Sheet1", rows: 20, cols: 20 });
    workbook.activeSheet.model.setCell(0, 0, "42");
    await writeFile(resolve(root, "book.json"), toWorkbookJson(workbook));

    const server = createNumeraServer(await NumeraWorkspace.create(root));
    const client = new Client({ name: "numera-mcp-test", version: "1.0.0" });
    const [clientTransport, serverTransport] =
      InMemoryTransport.createLinkedPair();
    await Promise.all([
      server.connect(serverTransport),
      client.connect(clientTransport),
    ]);
    try {
      const tools = await client.listTools();
      expect(tools.tools.map((tool) => tool.name)).toEqual([
        "numera_inspect_workbook",
        "numera_read_range",
        "numera_write_cells",
      ]);
      const result = await client.callTool({
        name: "numera_inspect_workbook",
        arguments: { path: "book.json" },
      });
      expect(result.isError).not.toBe(true);
      const text = result.content[0];
      if (text.type !== "text") throw new Error("Expected text tool result");
      expect(JSON.parse(text.text)).toMatchObject({
        format: "json",
        activeSheet: "Sheet1",
      });
      const inspection = JSON.parse(text.text) as { sha256: string };
      const writeResult = await client.callTool({
        name: "numera_write_cells",
        arguments: {
          input_path: "book.json",
          output_path: "updated.json",
          expected_input_sha256: inspection.sha256,
          sheet: "Sheet1",
          writes: [{ address: "B2", type: "number", value: 7 }],
        },
      });
      expect(writeResult.isError).not.toBe(true);
      const readResult = await client.callTool({
        name: "numera_read_range",
        arguments: { path: "updated.json", sheet: "Sheet1", range: "B2" },
      });
      const readText = readResult.content[0];
      if (readText.type !== "text")
        throw new Error("Expected text tool result");
      expect(JSON.parse(readText.text)).toMatchObject({
        cells: [{ address: "B2", raw: "7", display: "7" }],
      });
    } finally {
      await client.close();
      await server.close();
    }
  });

  it("returns stable safe diagnostics instead of host paths or stacks", async () => {
    const root = resolve(
      process.cwd(),
      "../../../tmp/data/numera-mcp-tests",
      crypto.randomUUID(),
    );
    roots.push(root);
    await mkdir(root, { recursive: true });
    const server = createNumeraServer(await NumeraWorkspace.create(root));
    const client = new Client({ name: "numera-mcp-test", version: "1.0.0" });
    const [clientTransport, serverTransport] =
      InMemoryTransport.createLinkedPair();
    await Promise.all([
      server.connect(serverTransport),
      client.connect(clientTransport),
    ]);
    try {
      const result = await client.callTool({
        name: "numera_inspect_workbook",
        arguments: { path: "missing.json" },
      });
      expect(result.isError).toBe(true);
      const text = result.content[0];
      if (text.type !== "text") throw new Error("Expected text tool result");
      expect(JSON.parse(text.text)).toEqual({
        code: "INPUT_NOT_FOUND",
        message: "Input not found: missing.json",
      });
      expect(text.text).not.toContain(root);
    } finally {
      await client.close();
      await server.close();
    }
  });
});
