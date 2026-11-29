import type { CellFormat } from "../types";
import { cellId } from "./cell-refs";
import { parseCsvLine } from "./csv";

/** A range copied inside this app. `plain` is the tab-separated text other apps see. */
export interface CellClip {
  id: string;
  type: "copy" | "cut";
  plain: string;
  sources: string[];
  values: string[][];
  formats: (CellFormat | null)[][];
}

const MARK = "data-fs-clip";

function tsvField(value: string): string {
  if (/[\t\n\r"]/.test(value)) return `"${value.replace(/"/g, '""')}"`;
  return value;
}

export function tableToTsv(rows: string[][]): string {
  return rows.map((row) => row.map(tsvField).join("\t")).join("\n");
}

/** Spreadsheet clipboard text: tab-separated rows, or one cell per line when there are no tabs. */
export function parseClipboardTable(text: string): string[][] {
  const normalized = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  const body = normalized.endsWith("\n") ? normalized.slice(0, -1) : normalized;
  if (body === "") return [];
  const lines = body.split("\n");
  if (!body.includes("\t")) return lines.map((line) => [line]);
  return lines.map((line) => parseCsvLine(line, "\t"));
}

export function buildClip(
  type: "copy" | "cut",
  bounds: { minC: number; maxC: number; minR: number; maxR: number },
  rawOf: (col: number, row: number) => string,
  displayOf: (col: number, row: number) => string,
  formatOf: (col: number, row: number) => CellFormat | undefined,
): CellClip {
  const values: string[][] = [];
  const formats: (CellFormat | null)[][] = [];
  const display: string[][] = [];
  const sources: string[] = [];
  for (let r = bounds.minR; r <= bounds.maxR; r++) {
    const valueRow: string[] = [];
    const formatRow: (CellFormat | null)[] = [];
    const displayRow: string[] = [];
    for (let c = bounds.minC; c <= bounds.maxC; c++) {
      sources.push(cellId(c, r));
      valueRow.push(rawOf(c, r));
      displayRow.push(displayOf(c, r));
      const fmt = formatOf(c, r);
      formatRow.push(fmt ? { ...fmt } : null);
    }
    values.push(valueRow);
    formats.push(formatRow);
    display.push(displayRow);
  }
  return { id: crypto.randomUUID(), type, plain: tableToTsv(display), sources, values, formats };
}

export function clipHtml(clip: CellClip): string {
  return `<div ${MARK}="${encodeURIComponent(JSON.stringify(clip))}"></div>`;
}

function isStringGrid(value: unknown): value is string[][] {
  return Array.isArray(value) && value.every((row) => Array.isArray(row) && row.every((cell) => typeof cell === "string"));
}

export function clipFromHtml(html: string): CellClip | null {
  const match = html.match(/data-fs-clip="([^"]*)"/);
  if (!match?.[1]) return null;
  try {
    const parsed = JSON.parse(decodeURIComponent(match[1])) as Partial<CellClip>;
    if (parsed.type !== "copy" && parsed.type !== "cut") return null;
    if (typeof parsed.id !== "string" || typeof parsed.plain !== "string") return null;
    if (!isStringGrid(parsed.values)) return null;
    if (!Array.isArray(parsed.sources) || parsed.sources.some((id) => typeof id !== "string")) return null;
    if (!Array.isArray(parsed.formats)) return null;
    return parsed as CellClip;
  } catch {
    return null;
  }
}

/** Prefer the rich payload this app wrote. Otherwise parse whatever text is on the clipboard. */
export function readPaste(html: string, plain: string, last: CellClip | null): { clip: CellClip | null; values: string[][] } {
  const fromHtml = clipFromHtml(html);
  if (fromHtml) return { clip: fromHtml, values: fromHtml.values };
  // Same-page fallback for a browser that drops text/html. Foreign HTML means the text came from somewhere else.
  if (!html && last && plain === last.plain) return { clip: last, values: last.values };
  return { clip: null, values: parseClipboardTable(plain) };
}

export function pasteInto(
  sheet: { cells: Record<string, string>; formats: Record<string, CellFormat>; colCount: number; rowCount: number },
  origin: { col: number; row: number },
  source: { type: "copy" | "cut"; sources: string[]; values: string[][]; formats: (CellFormat | null)[][] | null },
): { cells: Record<string, string>; formats: Record<string, CellFormat>; colCount: number; rowCount: number } {
  if (source.values.length === 0 || source.values.every((row) => row.length === 0)) return sheet;
  const cells = { ...sheet.cells };
  const formats = { ...sheet.formats };
  if (source.type === "cut") {
    for (const id of source.sources) {
      delete cells[id];
      delete formats[id];
    }
  }
  let maxC = sheet.colCount - 1;
  let maxR = sheet.rowCount - 1;
  for (let r = 0; r < source.values.length; r++) {
    const row = source.values[r] ?? [];
    for (let c = 0; c < row.length; c++) {
      const id = cellId(origin.col + c, origin.row + r);
      const val = row[c] ?? "";
      if (val) cells[id] = val;
      else delete cells[id];
      if (source.formats) {
        const fmt = source.formats[r]?.[c];
        if (fmt) formats[id] = { ...fmt };
        else delete formats[id];
      }
      maxC = Math.max(maxC, origin.col + c);
      maxR = Math.max(maxR, origin.row + r);
    }
  }
  return {
    cells,
    formats,
    colCount: Math.max(sheet.colCount, maxC + 1),
    rowCount: Math.max(sheet.rowCount, maxR + 1),
  };
}
