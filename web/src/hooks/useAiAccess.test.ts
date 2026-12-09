import { describe, expect, it } from "vitest";
// Not a public export: the hosted relay's own check, so the tools stay accepted after SDK upgrades.
import { validateRuntimeTools } from "../../node_modules/@freeappstore/sdk/dist/runtime-protocol.js";
import { sheetTools } from "./useAiAccess";
import type { SpreadsheetState } from "./useSpreadsheet";

describe("sheetTools", () => {
  it("fit the hosted runtime's tool contract", () => {
    const defs = sheetTools({} as SpreadsheetState["ai"]).map(({ handler: _, ...def }) => def);
    expect(validateRuntimeTools(defs)).toBe(true);
  });
});
