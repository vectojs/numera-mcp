import { toA1, type Workbook } from "@vectojs/numera-core";
import { createHash, randomUUID } from "node:crypto";
import {
  link,
  lstat,
  open,
  realpath,
  rm,
  stat,
  writeFile,
} from "node:fs/promises";
import { basename, dirname, isAbsolute, relative, resolve } from "node:path";

import { parseCellAddress, parseCellRange } from "./a1";
import { NumeraError } from "./NumeraError";
import {
  decodeWorkbook,
  detectWorkbookFormat,
  encodeWorkbook,
  type WorkbookFormat,
} from "./workbookCodec";

const MAX_READ_CELLS = 10_000;
const MAX_WRITES = 1_000;
const MAX_INPUT_BYTES = 50 * 1024 * 1024;
const MAX_CELL_TEXT_LENGTH = 32_767;

export type CellWrite =
  | { address: string; type: "blank" }
  | { address: string; type: "text"; value: string }
  | { address: string; type: "number"; value: number }
  | { address: string; type: "boolean"; value: boolean }
  | { address: string; type: "formula"; value: string };

interface LoadedWorkbook {
  format: WorkbookFormat;
  sha256: string;
  workbook: Workbook;
}

/**
 * Owns the filesystem security boundary and all workbook I/O for MCP tools.
 * The adapter layer never receives an unchecked host path.
 */
export class NumeraWorkspace {
  private constructor(readonly root: string) {}

  static async create(root: string): Promise<NumeraWorkspace> {
    if (!isAbsolute(root))
      throw new NumeraError("INVALID_ARGUMENT", "--root must be absolute");
    const canonical = await realpath(root).catch(() => {
      throw new NumeraError(
        "INVALID_ARGUMENT",
        "--root must be an existing directory",
      );
    });
    const metadata = await stat(canonical);
    if (!metadata.isDirectory())
      throw new NumeraError("INVALID_ARGUMENT", "--root must be a directory");
    return new NumeraWorkspace(canonical);
  }

  async inspect(path: string) {
    const loaded = await this.load(path);
    return {
      path,
      format: loaded.format,
      sha256: loaded.sha256,
      activeSheet: loaded.workbook.activeSheet.name,
      sheets: loaded.workbook.sheets.map((sheet) => ({
        name: sheet.name,
        rows: sheet.model.rows,
        cols: sheet.model.cols,
        populatedCells: sheet.model.cellCount,
        usedRange: sheet.model.getUsedRange(),
      })),
    };
  }

  async readRange(path: string, sheetName: string, sourceRange: string) {
    const loaded = await this.load(path);
    const sheet = findSheet(loaded.workbook, sheetName).model;
    const range = parseCellRange(sourceRange);
    if (range.r2 >= sheet.rows || range.c2 >= sheet.cols)
      throw new NumeraError(
        "RANGE_OUT_OF_BOUNDS",
        `Range is outside sheet bounds: ${sourceRange}`,
      );
    const cellCount = (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1);
    if (cellCount > MAX_READ_CELLS)
      throw new NumeraError(
        "RESOURCE_LIMIT",
        `Range exceeds ${MAX_READ_CELLS} cells`,
      );
    const cells = [];
    for (let row = range.r1; row <= range.r2; row++) {
      for (let col = range.c1; col <= range.c2; col++) {
        cells.push({
          address: toA1({ row, col }),
          raw: sheet.getRaw(row, col),
          display: sheet.getDisplay(row, col),
        });
      }
    }
    return {
      path,
      sha256: loaded.sha256,
      sheet: sheetName,
      range: sourceRange.toUpperCase(),
      cells,
    };
  }

  async writeCells(options: {
    inputPath: string;
    outputPath: string;
    expectedInputSha256: string;
    sheet: string;
    writes: CellWrite[];
  }) {
    validateWriteCount(options.writes);
    const input = await this.resolveExisting(options.inputPath);
    const outputCandidate = this.validateRelative(options.outputPath);
    if (input === outputCandidate)
      throw new NumeraError(
        "OUTPUT_EQUALS_INPUT",
        "Output path must differ from input path",
      );
    const output = await this.resolveNew(options.outputPath);
    const inputFormat = detectWorkbookFormat(input);
    const outputFormat = detectWorkbookFormat(output);
    if (inputFormat !== outputFormat)
      throw new NumeraError(
        "FORMAT_MISMATCH",
        "Input and output workbook formats must match",
      );
    const bytes = await readBounded(input);
    const sha256 = hash(bytes);
    if (sha256 !== options.expectedInputSha256.toLowerCase())
      throw new NumeraError(
        "STALE_INPUT",
        "Input SHA-256 does not match expected_input_sha256",
      );
    const workbook = await decodeWorkbook(bytes, inputFormat);
    const sheet = findSheet(workbook, options.sheet).model;
    const normalized = normalizeWrites(options.writes);
    for (const write of normalized) {
      expandSheetToCell(sheet, write.row, write.col);
      sheet.setCell(write.row, write.col, write.raw);
    }
    const outputBytes = await encodeWorkbook(workbook, outputFormat);
    await writeNewAtomically(output, outputBytes);
    return {
      inputPath: options.inputPath,
      outputPath: options.outputPath,
      inputSha256: sha256,
      outputSha256: hash(outputBytes),
      sheet: options.sheet,
      writtenCells: normalized.length,
    };
  }

  private async load(path: string): Promise<LoadedWorkbook> {
    const resolved = await this.resolveExisting(path);
    const format = detectWorkbookFormat(resolved);
    const bytes = await readBounded(resolved);
    return {
      format,
      sha256: hash(bytes),
      workbook: await decodeWorkbook(bytes, format),
    };
  }

  private validateRelative(path: string): string {
    if (path.includes("\0") || path === "" || isAbsolute(path))
      throw new NumeraError(
        "PATH_OUTSIDE_ROOT",
        `Invalid relative path: ${path}`,
      );
    const candidate = resolve(this.root, path);
    if (!isWithin(this.root, candidate))
      throw new NumeraError("PATH_OUTSIDE_ROOT", `Path escapes root: ${path}`);
    return candidate;
  }

  private async resolveExisting(path: string): Promise<string> {
    const candidate = this.validateRelative(path);
    let canonical: string;
    try {
      canonical = await realpath(candidate);
    } catch {
      throw new NumeraError("INPUT_NOT_FOUND", `Input not found: ${path}`);
    }
    if (!isWithin(this.root, canonical))
      throw new NumeraError("PATH_OUTSIDE_ROOT", `Path escapes root: ${path}`);
    const metadata = await stat(canonical);
    if (!metadata.isFile())
      throw new NumeraError("INPUT_NOT_FOUND", `Input is not a file: ${path}`);
    return canonical;
  }

  private async resolveNew(path: string): Promise<string> {
    const candidate = this.validateRelative(path);
    const canonicalParent = await realpath(dirname(candidate)).catch(() => {
      throw new NumeraError(
        "PATH_OUTSIDE_ROOT",
        `Output parent does not exist: ${path}`,
      );
    });
    if (!isWithin(this.root, canonicalParent))
      throw new NumeraError("PATH_OUTSIDE_ROOT", `Path escapes root: ${path}`);
    const resolved = resolve(canonicalParent, basename(candidate));
    try {
      await lstat(resolved);
      throw new NumeraError("OUTPUT_EXISTS", `Output already exists: ${path}`);
    } catch (error) {
      if (error instanceof NumeraError) throw error;
      if ((error as NodeJS.ErrnoException).code !== "ENOENT")
        throw new NumeraError(
          "INVALID_ARGUMENT",
          `Cannot inspect output path: ${path}`,
        );
    }
    return resolved;
  }
}

function isWithin(root: string, candidate: string): boolean {
  const path = relative(root, candidate);
  return path === "" || (!path.startsWith("..") && !isAbsolute(path));
}

function hash(bytes: Uint8Array): string {
  return createHash("sha256").update(bytes).digest("hex");
}

async function readBounded(path: string): Promise<Uint8Array> {
  const handle = await open(path, "r");
  try {
    const metadata = await handle.stat();
    if (metadata.size > MAX_INPUT_BYTES)
      throw new NumeraError(
        "RESOURCE_LIMIT",
        `Workbook exceeds ${MAX_INPUT_BYTES} bytes`,
      );
    return new Uint8Array(await handle.readFile());
  } finally {
    await handle.close();
  }
}

function findSheet(workbook: Workbook, name: string) {
  const sheet = workbook.sheets.find((candidate) => candidate.name === name);
  if (!sheet)
    throw new NumeraError("SHEET_NOT_FOUND", `Sheet not found: ${name}`);
  return sheet;
}

function validateWriteCount(writes: CellWrite[]): void {
  if (writes.length < 1 || writes.length > MAX_WRITES)
    throw new NumeraError(
      "RESOURCE_LIMIT",
      `writes must contain between 1 and ${MAX_WRITES} cells`,
    );
}

function normalizeWrites(writes: CellWrite[]) {
  const seen = new Set<string>();
  return writes.map((write) => {
    const cell = parseCellAddress(write.address);
    const key = `${cell.row}:${cell.col}`;
    if (seen.has(key))
      throw new NumeraError(
        "INVALID_ARGUMENT",
        `Duplicate write address: ${write.address}`,
      );
    seen.add(key);
    let raw: string;
    if (write.type === "blank") raw = "";
    else if (write.type === "boolean") raw = write.value ? "TRUE" : "FALSE";
    else if (write.type === "number") {
      if (!Number.isFinite(write.value))
        throw new NumeraError(
          "INVALID_ARGUMENT",
          `Number must be finite: ${write.address}`,
        );
      raw = String(write.value);
    } else if (write.type === "formula")
      raw = write.value.startsWith("=") ? write.value : `=${write.value}`;
    else raw = write.value;
    if (raw.length > MAX_CELL_TEXT_LENGTH)
      throw new NumeraError(
        "RESOURCE_LIMIT",
        `Cell content exceeds ${MAX_CELL_TEXT_LENGTH} characters: ${write.address}`,
      );
    return { ...cell, raw };
  });
}

function expandSheetToCell(
  sheet: Workbook["activeSheet"]["model"],
  row: number,
  col: number,
): void {
  if (row < sheet.rows && col < sheet.cols) return;
  const snapshot = sheet.toSnapshot();
  sheet.restoreSnapshot({
    ...snapshot,
    rows: Math.max(sheet.rows, row + 1),
    cols: Math.max(sheet.cols, col + 1),
  });
}

async function writeNewAtomically(
  outputPath: string,
  content: Uint8Array,
): Promise<void> {
  const temporaryPath = `${outputPath}.numera-${randomUUID()}.tmp`;
  try {
    await writeFile(temporaryPath, content, { flag: "wx" });
    // A hard link publishes the complete temp file without POSIX rename's
    // overwrite behavior, preserving the no-clobber guarantee under races.
    await link(temporaryPath, outputPath).catch((error: unknown) => {
      const code = (error as NodeJS.ErrnoException).code;
      if (code === "EEXIST")
        throw new NumeraError("OUTPUT_EXISTS", "Output already exists");
      throw error;
    });
  } finally {
    await rm(temporaryPath, { force: true });
  }
}
