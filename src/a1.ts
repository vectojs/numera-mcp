import { parseA1, parseRange, type Rect } from "@vectojs/numera-core";

import { NumeraError } from "./NumeraError";

const MAX_WORKSHEET_ROWS = 1_048_576;
const MAX_WORKSHEET_COLUMNS = 16_384;

export function parseCellAddress(source: string): { row: number; col: number } {
  const cell = parseA1(source.toUpperCase());
  if (!cell)
    throw new NumeraError(
      "INVALID_ARGUMENT",
      `Invalid cell address: ${source}`,
    );
  if (cell.row >= MAX_WORKSHEET_ROWS || cell.col >= MAX_WORKSHEET_COLUMNS)
    throw new NumeraError(
      "RESOURCE_LIMIT",
      `Cell exceeds worksheet limits: ${source}`,
    );
  return cell;
}

export function parseCellRange(source: string): Rect {
  const normalized = source.toUpperCase();
  const range = normalized.includes(":")
    ? parseRange(normalized)
    : (() => {
        const cell = parseA1(normalized);
        return cell
          ? { r1: cell.row, c1: cell.col, r2: cell.row, c2: cell.col }
          : null;
      })();
  if (!range)
    throw new NumeraError("INVALID_ARGUMENT", `Invalid range: ${source}`);
  return range;
}
