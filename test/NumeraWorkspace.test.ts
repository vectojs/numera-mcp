import { afterEach, describe, expect, it } from "bun:test";
import { toWorkbookJson, Workbook } from "@vectojs/numera-core";
import { encodeXlsx } from "@vectojs/numera-xlsx";
import {
  mkdir,
  readFile,
  rm,
  symlink,
  truncate,
  writeFile,
} from "node:fs/promises";
import { resolve } from "node:path";

import { NumeraWorkspace } from "../src/NumeraWorkspace";

const testBase = resolve(process.cwd(), "../../../tmp/data/numera-mcp-tests");
const ownedPaths: string[] = [];

afterEach(async () => {
  await Promise.all(
    ownedPaths
      .splice(0)
      .map((path) => rm(path, { recursive: true, force: true })),
  );
});

describe("NumeraWorkspace", () => {
  it("inspects and reads bounded raw/display values", async () => {
    const root = await createRoot();
    await writeWorkbook(root, "budget.numera.json");
    const workspace = await NumeraWorkspace.create(root);

    const inspection = await workspace.inspect("budget.numera.json");
    expect(inspection.format).toBe("json");
    expect(inspection.sha256).toMatch(/^[a-f0-9]{64}$/);
    expect(inspection.sheets[0]).toMatchObject({
      name: "Budget",
      populatedCells: 2,
      usedRange: { r1: 0, c1: 0, r2: 0, c2: 1 },
    });

    const result = await workspace.readRange(
      "budget.numera.json",
      "Budget",
      "A1:B1",
    );
    expect(result.cells).toEqual([
      { address: "A1", raw: "5", display: "5" },
      { address: "B1", raw: "=A1*2", display: "10" },
    ]);
  });

  it("writes a typed batch to a new same-format workbook", async () => {
    const root = await createRoot();
    await writeWorkbook(root, "input.numera.json");
    const workspace = await NumeraWorkspace.create(root);
    const sha256 = (await workspace.inspect("input.numera.json")).sha256;
    const original = await readFile(resolve(root, "input.numera.json"));

    const result = await workspace.writeCells({
      inputPath: "input.numera.json",
      outputPath: "output.numera.json",
      expectedInputSha256: sha256,
      sheet: "Budget",
      writes: [
        { address: "C3", type: "number", value: 12.5 },
        { address: "D3", type: "formula", value: "C3*2" },
        { address: "E3", type: "boolean", value: true },
        { address: "A1", type: "blank" },
      ],
    });

    expect(result.writtenCells).toBe(4);
    expect(result.outputSha256).toMatch(/^[a-f0-9]{64}$/);
    const output = await workspace.readRange(
      "output.numera.json",
      "Budget",
      "A1:E3",
    );
    expect(output.cells.find((cell) => cell.address === "A1")?.raw).toBe("");
    expect(output.cells.find((cell) => cell.address === "C3")?.raw).toBe(
      "12.5",
    );
    expect(output.cells.find((cell) => cell.address === "D3")?.raw).toBe(
      "=C3*2",
    );
    expect(output.cells.find((cell) => cell.address === "E3")?.raw).toBe(
      "TRUE",
    );
    expect(await readFile(resolve(root, "input.numera.json"))).toEqual(
      original,
    );
  });

  it("loads CSV and XLSX through the shared published codecs", async () => {
    const root = await createRoot();
    await writeFile(resolve(root, "table.csv"), "name,total\nNumera,7\n");
    const workbook = new Workbook({ name: "Book", rows: 20, cols: 20 });
    workbook.activeSheet.model.setCell(0, 0, "xlsx");
    await writeFile(resolve(root, "book.xlsx"), await encodeXlsx(workbook));
    const workspace = await NumeraWorkspace.create(root);

    const csvInspection = await workspace.inspect("table.csv");
    expect(csvInspection).toMatchObject({
      format: "csv",
    });
    expect(
      await workspace.readRange(
        "table.csv",
        csvInspection.activeSheet,
        "A1:B2",
      ),
    ).toMatchObject({
      cells: [
        { address: "A1", raw: "name" },
        { address: "B1", raw: "total" },
        { address: "A2", raw: "Numera" },
        { address: "B2", raw: "7" },
      ],
    });
    expect(await workspace.inspect("book.xlsx")).toMatchObject({
      format: "xlsx",
      activeSheet: "Book",
    });
  });

  it("rejects stale hashes, duplicate addresses, and existing outputs without writing", async () => {
    const root = await createRoot();
    await writeWorkbook(root, "input.json");
    await writeFile(resolve(root, "existing.json"), "preserve");
    const workspace = await NumeraWorkspace.create(root);
    const sha256 = (await workspace.inspect("input.json")).sha256;

    await expect(
      workspace.writeCells({
        inputPath: "input.json",
        outputPath: "stale.json",
        expectedInputSha256: "0".repeat(64),
        sheet: "Budget",
        writes: [{ address: "A1", type: "text", value: "no" }],
      }),
    ).rejects.toMatchObject({ code: "STALE_INPUT" });
    expect(await Bun.file(resolve(root, "stale.json")).exists()).toBe(false);

    await expect(
      workspace.writeCells({
        inputPath: "input.json",
        outputPath: "duplicate.json",
        expectedInputSha256: sha256,
        sheet: "Budget",
        writes: [
          { address: "A1", type: "text", value: "one" },
          { address: "a1", type: "text", value: "two" },
        ],
      }),
    ).rejects.toMatchObject({ code: "INVALID_ARGUMENT" });
    expect(await Bun.file(resolve(root, "duplicate.json")).exists()).toBe(
      false,
    );

    await expect(
      workspace.writeCells({
        inputPath: "input.json",
        outputPath: "existing.json",
        expectedInputSha256: sha256,
        sheet: "Budget",
        writes: [{ address: "A1", type: "text", value: "no" }],
      }),
    ).rejects.toMatchObject({ code: "OUTPUT_EXISTS" });
    expect(await readFile(resolve(root, "existing.json"), "utf8")).toBe(
      "preserve",
    );
  });

  it("rejects traversal and input/output symlink escapes", async () => {
    const root = await createRoot();
    const outside = await createRoot();
    await writeWorkbook(outside, "outside.json");
    await symlink(
      resolve(outside, "outside.json"),
      resolve(root, "escape.json"),
    );
    await symlink(outside, resolve(root, "escape-dir"));
    const workspace = await NumeraWorkspace.create(root);

    await expect(workspace.inspect("../outside.json")).rejects.toMatchObject({
      code: "PATH_OUTSIDE_ROOT",
    });
    await expect(workspace.inspect("escape.json")).rejects.toMatchObject({
      code: "PATH_OUTSIDE_ROOT",
    });
    await writeWorkbook(root, "input.json");
    const sha256 = (await workspace.inspect("input.json")).sha256;
    await expect(
      workspace.writeCells({
        inputPath: "input.json",
        outputPath: "escape-dir/output.json",
        expectedInputSha256: sha256,
        sheet: "Budget",
        writes: [{ address: "A1", type: "text", value: "no" }],
      }),
    ).rejects.toMatchObject({ code: "PATH_OUTSIDE_ROOT" });
  });

  it("enforces the range and batch resource caps", async () => {
    const root = await createRoot();
    await writeWorkbook(root, "large.json", 200, 200);
    const workspace = await NumeraWorkspace.create(root);

    await expect(
      workspace.readRange("large.json", "Budget", "A1:CV101"),
    ).rejects.toMatchObject({ code: "RESOURCE_LIMIT" });
    const inspection = await workspace.inspect("large.json");

    await expect(
      workspace.writeCells({
        inputPath: "large.json",
        outputPath: "cell-text-limit.json",
        expectedInputSha256: inspection.sha256,
        sheet: "Budget",
        writes: [{ address: "A1", type: "text", value: "x".repeat(32_768) }],
      }),
    ).rejects.toMatchObject({ code: "RESOURCE_LIMIT" });
    await expect(
      workspace.writeCells({
        inputPath: "large.json",
        outputPath: "address-limit.json",
        expectedInputSha256: inspection.sha256,
        sheet: "Budget",
        writes: [{ address: "XFE1", type: "blank" }],
      }),
    ).rejects.toMatchObject({ code: "RESOURCE_LIMIT" });
    await expect(
      workspace.writeCells({
        inputPath: "large.json",
        outputPath: "too-many.json",
        expectedInputSha256: inspection.sha256,
        sheet: "Budget",
        writes: Array.from({ length: 1_001 }, (_, index) => ({
          address: `A${index + 1}`,
          type: "blank" as const,
        })),
      }),
    ).rejects.toMatchObject({ code: "RESOURCE_LIMIT" });

    await writeFile(resolve(root, "oversized.json"), "");
    await truncate(resolve(root, "oversized.json"), 50 * 1024 * 1024 + 1);
    await expect(workspace.inspect("oversized.json")).rejects.toMatchObject({
      code: "RESOURCE_LIMIT",
    });
  });

  it("allows only one concurrent publisher for a new output path", async () => {
    const root = await createRoot();
    await writeWorkbook(root, "input.json");
    const workspace = await NumeraWorkspace.create(root);
    const sha256 = (await workspace.inspect("input.json")).sha256;
    const operation = () =>
      workspace.writeCells({
        inputPath: "input.json",
        outputPath: "output.json",
        expectedInputSha256: sha256,
        sheet: "Budget",
        writes: [{ address: "A1", type: "text" as const, value: "winner" }],
      });

    const results = await Promise.allSettled([operation(), operation()]);
    expect(
      results.filter((result) => result.status === "fulfilled"),
    ).toHaveLength(1);
    const rejection = results.find((result) => result.status === "rejected");
    expect(rejection).toMatchObject({
      status: "rejected",
      reason: { code: "OUTPUT_EXISTS" },
    });
  });
});

async function createRoot(): Promise<string> {
  const path = resolve(testBase, crypto.randomUUID());
  ownedPaths.push(path);
  await mkdir(path, { recursive: true });
  return path;
}

async function writeWorkbook(
  root: string,
  name: string,
  rows = 20,
  cols = 20,
): Promise<void> {
  const workbook = new Workbook({ name: "Budget", rows, cols });
  workbook.activeSheet.model.setCell(0, 0, "5");
  workbook.activeSheet.model.setCell(0, 1, "=A1*2");
  await writeFile(resolve(root, name), toWorkbookJson(workbook));
}
