import type { CellFormat } from "../types";

/** Horizontal padding inside a cell, in px. Matches the grid's text inset. */
export const TEXT_PAD_X = 4;
/** Vertical padding used when text wraps, in px. */
export const TEXT_PAD_Y = 4;
/** Line box for wrapped text, in px. 13px type (0.8125rem) sits inside this. */
export const TEXT_LINE_PX = 18;

const FONT_PX = 13;

let measureCtx: CanvasRenderingContext2D | null = null;

/** Width of `text` in the grid's cell font. Uses a canvas in the browser. */
export function measureText(text: string, bold: boolean, italic: boolean, scale = 1): number {
  if (text.length === 0) return 0;
  if (typeof document !== "undefined") {
    if (!measureCtx) measureCtx = document.createElement("canvas").getContext("2d");
    if (measureCtx) {
      measureCtx.font = `${italic ? "italic " : ""}${bold ? "700 " : "400 "}${FONT_PX * scale}px Manrope, system-ui, sans-serif`;
      return Math.ceil(measureCtx.measureText(text).width);
    }
  }
  return Math.ceil(text.length * (bold ? 7.8 : 7.2) * scale);
}

/**
 * How many lines `text` takes when wrapped to `maxWidth`.
 * Breaks on spaces, then on characters when a single word is wider than the cell.
 * Newlines in `text` start a new line.
 */
export function wrappedLineCount(text: string, maxWidth: number, measure: (line: string) => number): number {
  if (text === "") return 1;
  let count = 0;
  for (const para of text.split("\n")) {
    count += para === "" ? 1 : linesInParagraph(para, Math.max(1, maxWidth), measure);
  }
  return count;
}

function linesInParagraph(para: string, maxWidth: number, measure: (line: string) => number): number {
  let lines = 1;
  let current = "";

  const breakWord = (word: string) => {
    let piece = "";
    for (const ch of word) {
      const next = piece + ch;
      if (piece !== "" && measure(next) > maxWidth) {
        lines += 1;
        piece = ch;
      } else {
        piece = next;
      }
    }
    current = piece;
  };

  for (const word of para.split(" ")) {
    if (measure(word) > maxWidth) {
      if (current) lines += 1;
      current = "";
      breakWord(word);
      continue;
    }
    const next = current ? `${current} ${word}` : word;
    if (current === "" || measure(next) <= maxWidth) current = next;
    else {
      lines += 1;
      current = word;
    }
  }
  return lines;
}

/** Row height that fits wrapped `text`, never shorter than `minHeight`. */
export function wrappedRowHeight(text: string, colWidth: number, measure: (line: string) => number, minHeight: number, lineHeight = TEXT_LINE_PX): number {
  const lines = wrappedLineCount(text, Math.max(1, colWidth - TEXT_PAD_X * 2), measure);
  if (lines <= 1) return minHeight;
  // +4 keeps the last line off the cell border when the real font is a hair wider than the measure.
  return Math.max(minHeight, lines * lineHeight + TEXT_PAD_Y * 2 + 4);
}

/** Tallest wrapped cell in each row. Rows with no wrapped text are absent. */
export function autoWrapRowHeights(args: {
  formats: Record<string, CellFormat>;
  textOf: (id: string) => string;
  posOf: (id: string) => { col: number; row: number } | null;
  colWidth: (col: number) => number;
  measure: (text: string, bold: boolean, italic: boolean) => number;
  minHeight: number;
  lineHeight?: number;
}): Record<number, number> {
  const heights: Record<number, number> = {};
  for (const [id, fmt] of Object.entries(args.formats)) {
    if (fmt.textFit !== "wrap") continue;
    const pos = args.posOf(id);
    if (!pos) continue;
    const text = args.textOf(id);
    if (!text) continue;
    const h = wrappedRowHeight(
      text,
      args.colWidth(pos.col),
      (line) => args.measure(line, !!fmt.bold, !!fmt.italic),
      args.minHeight,
      args.lineHeight,
    );
    if (h > (heights[pos.row] ?? 0)) heights[pos.row] = h;
  }
  return heights;
}

export interface SpillBox {
  left: number;
  width: number;
}

/**
 * Box for text that does not fit `cellWidth` and may draw across empty neighbors.
 * `left` is relative to the cell's left edge (negative when text runs to the left).
 * Returns null when the text fits, or when every neighboring cell in the way is occupied.
 */
export function spillBox(args: {
  align: "left" | "center" | "right";
  col: number;
  colCount: number;
  cellWidth: number;
  textWidth: number;
  colWidth: (col: number) => number;
  isEmpty: (col: number) => boolean;
}): SpillBox | null {
  const needed = Math.ceil(args.textWidth) + TEXT_PAD_X * 2 + 2;
  if (args.textWidth <= 0 || needed <= args.cellWidth) return null;

  const room = (dir: -1 | 1): { extra: number; blocked: boolean } => {
    let extra = 0;
    for (let c = args.col + dir; c >= 0 && c < args.colCount; c += dir) {
      if (!args.isEmpty(c)) return { extra, blocked: true };
      extra += args.colWidth(c);
    }
    return { extra, blocked: false };
  };

  const cap = (extra: number, blocked: boolean) => {
    const limit = args.cellWidth + extra - (blocked ? 1 : 0);
    return Math.min(needed, Math.max(args.cellWidth, limit));
  };

  if (args.align === "right") {
    const { extra, blocked } = room(-1);
    if (extra <= 0) return null;
    const width = cap(extra, blocked);
    return { left: args.cellWidth - width, width };
  }

  if (args.align === "center") {
    const before = room(-1);
    const after = room(1);
    if (before.extra <= 0 && after.extra <= 0) return null;
    const availLeft = Math.max(0, before.extra - (before.blocked ? 1 : 0));
    const availRight = Math.max(0, after.extra - (after.blocked ? 1 : 0));
    const avail = availLeft + args.cellWidth + availRight;
    const width = Math.min(needed, avail);
    let left = (args.cellWidth - width) / 2;
    const minLeft = -availLeft;
    const maxLeft = args.cellWidth + availRight - width;
    if (left < minLeft) left = minLeft;
    if (left > maxLeft) left = maxLeft;
    return { left, width };
  }

  const { extra, blocked } = room(1);
  if (extra <= 0) return null;
  return { left: 0, width: cap(extra, blocked) };
}
