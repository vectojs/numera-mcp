import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import * as z from "zod/v4";

import { NumeraError } from "./NumeraError";
import { NumeraWorkspace } from "./NumeraWorkspace";

const writeSchema = z.discriminatedUnion("type", [
  z.object({ address: z.string(), type: z.literal("blank") }),
  z.object({ address: z.string(), type: z.literal("text"), value: z.string() }),
  z.object({
    address: z.string(),
    type: z.literal("number"),
    value: z.number(),
  }),
  z.object({
    address: z.string(),
    type: z.literal("boolean"),
    value: z.boolean(),
  }),
  z.object({
    address: z.string(),
    type: z.literal("formula"),
    value: z.string(),
  }),
]);

export function createNumeraServer(workspace: NumeraWorkspace): McpServer {
  const server = new McpServer({ name: "numera-mcp", version: "0.1.0" });

  server.registerTool(
    "numera_inspect_workbook",
    {
      title: "Inspect Numera workbook",
      description:
        "Inspect a root-relative Numera JSON, CSV, or XLSX workbook and return its SHA-256 and sheet metadata.",
      inputSchema: { path: z.string() },
      annotations: {
        readOnlyHint: true,
        destructiveHint: false,
        idempotentHint: true,
        openWorldHint: false,
      },
    },
    async ({ path }) => toolResult(() => workspace.inspect(path)),
  );

  server.registerTool(
    "numera_read_range",
    {
      title: "Read Numera range",
      description:
        "Read raw and displayed cell values from a bounded A1 range in a root-relative workbook.",
      inputSchema: {
        path: z.string(),
        sheet: z.string(),
        range: z.string(),
      },
      annotations: {
        readOnlyHint: true,
        destructiveHint: false,
        idempotentHint: true,
        openWorldHint: false,
      },
    },
    async ({ path, sheet, range }) =>
      toolResult(() => workspace.readRange(path, sheet, range)),
  );

  server.registerTool(
    "numera_write_cells",
    {
      title: "Write Numera cells",
      description:
        "Apply a validated typed cell batch to a new output workbook. Requires the current input SHA-256 and never overwrites either file.",
      inputSchema: {
        input_path: z.string(),
        output_path: z.string(),
        expected_input_sha256: z.string().regex(/^[a-fA-F0-9]{64}$/),
        sheet: z.string(),
        writes: z.array(writeSchema).min(1).max(1_000),
      },
      annotations: {
        readOnlyHint: false,
        destructiveHint: false,
        idempotentHint: false,
        openWorldHint: false,
      },
    },
    async (arguments_) =>
      toolResult(() =>
        workspace.writeCells({
          inputPath: arguments_.input_path,
          outputPath: arguments_.output_path,
          expectedInputSha256: arguments_.expected_input_sha256,
          sheet: arguments_.sheet,
          writes: arguments_.writes,
        }),
      ),
  );

  return server;
}

async function toolResult<T>(operation: () => Promise<T>) {
  try {
    const value = await operation();
    return {
      content: [{ type: "text" as const, text: JSON.stringify(value) }],
    };
  } catch (error) {
    const diagnostic =
      error instanceof NumeraError
        ? { code: error.code, message: error.message }
        : { code: "UNEXPECTED", message: "Unexpected workbook failure" };
    return {
      isError: true,
      content: [{ type: "text" as const, text: JSON.stringify(diagnostic) }],
    };
  }
}
