export type NumeraErrorCode =
  | "INVALID_ARGUMENT"
  | "PATH_OUTSIDE_ROOT"
  | "INPUT_NOT_FOUND"
  | "OUTPUT_EXISTS"
  | "OUTPUT_EQUALS_INPUT"
  | "FORMAT_UNSUPPORTED"
  | "FORMAT_MISMATCH"
  | "STALE_INPUT"
  | "SHEET_NOT_FOUND"
  | "RANGE_OUT_OF_BOUNDS"
  | "RESOURCE_LIMIT";

/** Stable diagnostic safe to return to an MCP caller. */
export class NumeraError extends Error {
  constructor(
    readonly code: NumeraErrorCode,
    message: string,
  ) {
    super(message);
    this.name = "NumeraError";
  }
}
