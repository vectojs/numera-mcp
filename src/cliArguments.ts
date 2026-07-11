import { NumeraError } from "./NumeraError";

export function parseRoot(arguments_: string[]): string {
  if (arguments_.length !== 2 || arguments_[0] !== "--root" || !arguments_[1])
    throw new NumeraError(
      "INVALID_ARGUMENT",
      "Usage: numera-mcp --root <absolute-directory>",
    );
  return arguments_[1];
}
