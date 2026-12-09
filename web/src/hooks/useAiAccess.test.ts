import { describe, expect, it } from "vitest";
// Not a public export: the hosted relay's own check, so the tools stay accepted after SDK upgrades.
import { validateRuntimeTools } from "../../node_modules/@freeappstore/sdk/dist/runtime-protocol.js";
import { remoteSheetTools, sheetTools } from "./useAiAccess";
import type { SpreadsheetState } from "./useSpreadsheet";

describe("sheetTools", () => {
  it("fit the hosted runtime's tool contract", () => {
    const defs = sheetTools({} as SpreadsheetState["ai"]).map(({ handler: _, ...def }) => def);
    expect(validateRuntimeTools(defs)).toBe(true);
  });
});

describe("remoteSheetTools", () => {
  const ctx = { signal: new AbortController().signal, deadline: Date.now() + 10_000 };

  it("return a tool's error as a result, since the relay hides thrown errors", async () => {
    const ai = { readRange: () => { throw new Error('"ZZZ9" is not a valid range.'); } } as unknown as SpreadsheetState["ai"];
    const read = remoteSheetTools(ai).find((t) => t.name === "read_range")!;
    expect(await read.handler({ range: "ZZZ9" }, ctx)).toEqual({ error: '"ZZZ9" is not a valid range.' });
  });

  it("say a result is too large instead of failing on the relay's 12 KB limit", async () => {
    const ai = { readRange: () => ({ values: [["x".repeat(20_000)]] }) } as unknown as SpreadsheetState["ai"];
    const read = remoteSheetTools(ai).find((t) => t.name === "read_range")!;
    expect(await read.handler({ range: "A1" }, ctx)).toEqual({ error: expect.stringMatching(/smaller range/) });
  });
});
