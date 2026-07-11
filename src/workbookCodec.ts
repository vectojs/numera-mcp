import {
  fromCsv,
  parseWorkbookJson,
  toCsv,
  toWorkbookJson,
  type Rect,
  Workbook,
} from "@vectojs/numera-core";
import { decodeXlsx, encodeXlsx } from "@vectojs/numera-xlsx";

import { NumeraError } from "./NumeraError";

export type WorkbookFormat = "csv" | "json" | "xlsx";

export function detectWorkbookFormat(path: string): WorkbookFormat {
  const normalized = path.toLowerCase();
  if (normalized.endsWith(".xlsx")) return "xlsx";
  if (normalized.endsWith(".csv")) return "csv";
  if (normalized.endsWith(".numera.json") || normalized.endsWith(".json"))
    return "json";
  throw new NumeraError(
    "FORMAT_UNSUPPORTED",
    `Unsupported workbook format: ${path}`,
  );
}

export async function decodeWorkbook(
  bytes: Uint8Array,
  format: WorkbookFormat,
): Promise<Workbook> {
  if (format === "xlsx") return decodeXlsx(bytes);
  const source = new TextDecoder().decode(bytes);
  if (format === "json") return parseWorkbookJson(source);
  const workbook = new Workbook();
  const sheet = workbook.activeSheet.model;
  for (const write of fromCsv(
    source,
    { row: 0, col: 0 },
    { rows: sheet.rows, cols: sheet.cols },
  ))
    sheet.setCell(write.row, write.col, write.raw);
  return workbook;
}

export async function encodeWorkbook(
  workbook: Workbook,
  format: WorkbookFormat,
): Promise<Uint8Array> {
  if (format === "xlsx") return encodeXlsx(workbook);
  if (format === "json")
    return new TextEncoder().encode(toWorkbookJson(workbook));
  const sheet = workbook.activeSheet.model;
  const used = sheet.getUsedRange();
  const range: Rect = used ?? { r1: 0, c1: 0, r2: 0, c2: 0 };
  return new TextEncoder().encode(toCsv(sheet, range));
}
