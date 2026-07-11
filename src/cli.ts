#!/usr/bin/env bun

import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";

import { parseRoot } from "./cliArguments";
import { NumeraError } from "./NumeraError";
import { NumeraWorkspace } from "./NumeraWorkspace";
import { createNumeraServer } from "./server";

async function main(): Promise<void> {
  const workspace = await NumeraWorkspace.create(
    parseRoot(process.argv.slice(2)),
  );
  const transport = new StdioServerTransport();
  await createNumeraServer(workspace).connect(transport);
  // Node may otherwise consider a pipe-backed stdin unreferenced after the
  // asynchronous transport setup resolves and exit before initialization.
  process.stdin.resume();
  (process.stdin as NodeJS.ReadStream & { ref?: () => void }).ref?.();
}

void main().catch((error: unknown) => {
  const diagnostic =
    error instanceof NumeraError
      ? `${error.code}: ${error.message}`
      : `UNEXPECTED: ${String(error)}`;
  process.stderr.write(`${diagnostic}\n`);
  process.exitCode = 1;
});
