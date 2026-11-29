import { describe, it, expect } from "vitest";
import { buildClip, clipFromHtml, clipHtml, parseClipboardTable, pasteInto, readPaste, tableToTsv } from "../lib/clipboard";
import type { CellFormat } from "../types";

const sheet = {
  cells: { A1: "keep", B1: "old", C3: "there" },
  formats: { B1: { bold: true } as CellFormat, C3: { align: "right" as const } },
  colCount: 4,
  rowCount: 4,
};

describe("tableToTsv / parseClipboardTable", () => {
  it("round-trips a grid, including a quoted tab", () => {
    const rows = [["a", "b\tc"], ["", "d"]];
    expect(parseClipboardTable(tableToTsv(rows) + "\n")).toEqual(rows);
  });

  it("treats lines without tabs as one column", () => {
    expect(parseClipboardTable("one\ntwo\n")).toEqual([["one"], ["two"]]);
  });

  it("returns nothing for an empty clipboard", () => {
    expect(parseClipboardTable("")).toEqual([]);
    expect(parseClipboardTable("\n")).toEqual([]);
  });
});

describe("rich clip", () => {
  it("keeps formulas and formats across html", () => {
    const clip = buildClip(
      "copy",
      { minC: 0, maxC: 1, minR: 0, maxR: 1 },
      (c, r) => (c === 0 && r === 0 ? "=B1" : ""),
      () => "5",
      (c, r) => (c === 1 && r === 1 ? { italic: true } : undefined),
    );
    const back = clipFromHtml(clipHtml(clip));
    expect(back?.values).toEqual([["=B1", ""], ["", ""]]);
    expect(back?.formats[1]?.[1]).toEqual({ italic: true });
    expect(back?.plain).toBe("5\t5\n5\t5");
    expect(clipFromHtml("<div>nope</div>")).toBeNull();
  });
});

describe("readPaste", () => {
  it("uses the rich payload when this app wrote it", () => {
    const clip = buildClip("copy", { minC: 0, maxC: 0, minR: 0, maxR: 0 }, () => "=A1", () => "1", () => undefined);
    expect(readPaste(clipHtml(clip), clip.plain, null).values).toEqual([["=A1"]]);
  });

  it("parses foreign text, even when it matches the last copy and the foreign app sent html", () => {
    const clip = buildClip("copy", { minC: 0, maxC: 0, minR: 0, maxR: 0 }, () => "x", () => "x", () => undefined);
    expect(readPaste("", "x\ty\nz\tw", null).values).toEqual([["x", "y"], ["z", "w"]]);
    expect(readPaste("<table><td>x</td></table>", clip.plain, clip).clip).toBeNull();
    expect(readPaste("", clip.plain, clip).values).toEqual([["x"]]);
  });
});

describe("pasteInto", () => {
  it("writes a range at the origin and clears blanks", () => {
    const next = pasteInto(sheet, { col: 1, row: 1 }, {
      type: "copy",
      sources: [],
      values: [["new", ""], ["", "end"]],
      formats: null,
    });
    expect(next.cells.B2).toBe("new");
    expect(next.cells.C2).toBeUndefined();
    expect(next.cells.B3).toBeUndefined();
    expect(next.cells.C3).toBe("end");
    expect(next.cells.A1).toBe("keep");
    expect(next.formats.B1).toEqual({ bold: true });
    expect(next.formats.C3).toEqual({ align: "right" });
    expect(next.rowCount).toBe(4);
  });

  it("grows the sheet and applies formatting from an internal copy", () => {
    const next = pasteInto(sheet, { col: 4, row: 4 }, {
      type: "copy",
      sources: ["A1"],
      values: [["=A1"]],
      formats: [[{ bold: true, align: "center" }]],
    });
    expect(next.cells.E5).toBe("=A1");
    expect(next.formats.E5).toEqual({ bold: true, align: "center" });
    expect(next.colCount).toBe(5);
    expect(next.rowCount).toBe(5);
  });

  it("clears cut sources, including their formatting", () => {
    const next = pasteInto(sheet, { col: 2, row: 0 }, {
      type: "cut",
      sources: ["B1"],
      values: [["moved"]],
      formats: [[{ bold: true }]],
    });
    expect(next.cells.B1).toBeUndefined();
    expect(next.formats.B1).toBeUndefined();
    expect(next.cells.C1).toBe("moved");
    expect(next.formats.C1).toEqual({ bold: true });
  });

  it("leaves an external paste's destination formatting alone", () => {
    const next = pasteInto(sheet, { col: 1, row: 0 }, {
      type: "copy",
      sources: [],
      values: [["12"]],
      formats: null,
    });
    expect(next.cells.B1).toBe("12");
    expect(next.formats.B1).toEqual({ bold: true });
  });
});
