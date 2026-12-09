import { describe, it, expect } from "vitest";
import { autoWrapRowHeights, measureText, spillBox, wrappedLineCount, wrappedRowHeight } from "../lib/text-layout";

const px = (s: string) => s.length * 10;

describe("wrappedLineCount", () => {
  it("keeps a short line on one row", () => {
    expect(wrappedLineCount("hello", 50, px)).toBe(1);
  });

  it("breaks on spaces", () => {
    expect(wrappedLineCount("hello world wide", 50, px)).toBe(3);
  });

  it("breaks a word that is wider than the cell", () => {
    expect(wrappedLineCount("abcdefghij", 50, px)).toBe(2);
  });

  it("counts explicit newlines", () => {
    expect(wrappedLineCount("ab\n\ncd", 100, px)).toBe(3);
  });
});

describe("wrappedRowHeight", () => {
  it("stays at the default height for one line", () => {
    expect(wrappedRowHeight("hi", 100, px, 28)).toBe(28);
  });

  it("grows for a second line", () => {
    expect(wrappedRowHeight("hello world", 50, px, 28)).toBeGreaterThan(28);
  });

  it("fits the larger line boxes from the text-size preference", () => {
    expect(wrappedRowHeight("hello world", 60, px, 49, 31.5)).toBe(75);
  });
});

describe("measureText", () => {
  it("scales text widths for the saved appearance preference", () => {
    expect(measureText("abcdefghij", false, false, 1.75)).toBe(126);
  });
});

describe("autoWrapRowHeights", () => {
  it("uses the tallest wrapped cell in the row and ignores other fits", () => {
    const heights = autoWrapRowHeights({
      formats: {
        A1: { textFit: "wrap" },
        B1: { textFit: "wrap" },
        C1: { textFit: "overflow" },
        A2: { textFit: "clip" },
      },
      textOf: (id) => (id === "B1" ? "hello world wide" : id === "A1" ? "hi" : "nope"),
      posOf: (id) => ({ col: id.charCodeAt(0) - 65, row: Number(id.slice(1)) - 1 }),
      colWidth: () => 50,
      measure: (text) => text.length * 10,
      minHeight: 28,
    });
    expect(heights[0]).toBeGreaterThan(28);
    expect(heights[1]).toBeUndefined();
  });
});

describe("spillBox", () => {
  const colWidth = () => 100;
  // columns: occupied, empty, empty, occupied
  const isEmpty = (c: number) => c === 1 || c === 2;

  it("returns null when the text fits", () => {
    expect(spillBox({
      align: "left", col: 0, colCount: 4, cellWidth: 100, textWidth: 40,
      colWidth, isEmpty,
    })).toBeNull();
  });

  it("runs right across empty cells and stops before an occupied one", () => {
    const room = spillBox({
      align: "left", col: 0, colCount: 4, cellWidth: 100, textWidth: 150,
      colWidth, isEmpty: (c) => c !== 0 && c !== 3,
    });
    expect(room).toEqual({ left: 0, width: 160 });

    const blocked = spillBox({
      align: "left", col: 0, colCount: 4, cellWidth: 100, textWidth: 400,
      colWidth, isEmpty: (c) => c !== 0 && c !== 3,
    });
    expect(blocked).toEqual({ left: 0, width: 299 });
  });

  it("does not spill when the next cell has a value", () => {
    expect(spillBox({
      align: "left", col: 0, colCount: 4, cellWidth: 100, textWidth: 250,
      colWidth, isEmpty: () => false,
    })).toBeNull();
  });

  it("runs left for right-aligned text", () => {
    const box = spillBox({
      align: "right", col: 3, colCount: 4, cellWidth: 100, textWidth: 180,
      colWidth, isEmpty: (c) => c === 1 || c === 2,
    });
    expect(box?.left).toBeLessThan(0);
    expect(box!.left + box!.width).toBe(100);
    expect(box!.width).toBeLessThan(300);
  });

  it("centers across empty cells on both sides", () => {
    const box = spillBox({
      align: "center", col: 1, colCount: 3, cellWidth: 100, textWidth: 240,
      colWidth, isEmpty: (c) => c !== 1,
    });
    expect(box).not.toBeNull();
    expect(box!.left).toBeLessThan(0);
    expect(box!.left + box!.width).toBeGreaterThan(100);
  });
});
