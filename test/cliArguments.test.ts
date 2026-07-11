import { describe, expect, it } from "bun:test";

import { parseRoot } from "../src/cliArguments";

describe("parseRoot", () => {
  it("accepts exactly one --root option", () => {
    expect(parseRoot(["--root", "/workbooks"])).toBe("/workbooks");
  });

  it("rejects missing and unknown options", () => {
    expect(() => parseRoot([])).toThrow("Usage: numera-mcp");
    expect(() => parseRoot(["--listen", "8080"])).toThrow("Usage: numera-mcp");
  });
});
