import { useCallback } from "react";
import { colLabel, cellId, parseCellRef } from "../lib/cell-refs";
import { measureText, spillBox, TEXT_LINE_PX, TEXT_PAD_Y, type SpillBox } from "../lib/text-layout";
import type { CellFormat, TextFit } from "../types";
import type { SpreadsheetState } from "../hooks/useSpreadsheet";

const isError = (val: string) => val.startsWith("#");

function cellLabel(
  s: SpreadsheetState,
  col: number,
  row: number,
  colWidth: number,
  display: string,
  fmt: CellFormat | undefined,
  bold: boolean,
  italic: boolean,
): { align: "left" | "center" | "right"; textFit: TextFit; text: string; spill: SpillBox | null } {
  const isNum = !isNaN(parseFloat(display)) && display !== "" && !isError(display);
  const align = fmt?.align ?? (isNum ? "right" : "left");
  const textFit: TextFit = fmt?.textFit === "overflow" || fmt?.textFit === "wrap" ? fmt.textFit : "clip";
  const text = s.formatDisplay(display, fmt?.numFmt);
  const spill = textFit === "overflow" && text
    ? spillBox({
        align,
        col,
        colCount: s.sheet.colCount,
        cellWidth: colWidth,
        textWidth: measureText(text, bold, italic),
        colWidth: s.getColWidth,
        isEmpty: (c) => (s.displayValues[cellId(c, row)] ?? "") === "",
      })
    : null;
  return { align, textFit, text, spill };
}

function CellText({
  text, align, textFit, spill, bold, italic, error, color, rowHeight,
}: {
  text: string;
  align: "left" | "center" | "right";
  textFit: TextFit;
  spill: SpillBox | null;
  bold: boolean;
  italic: boolean;
  error: boolean;
  color: string;
  rowHeight: number;
}) {
  if (!text) return null;
  const fontWeight = bold ? 700 : error ? 600 : 400;
  const fontStyle = italic ? "italic" as const : undefined;
  if (textFit === "wrap") {
    return (
      <div style={{
        padding: `${TEXT_PAD_Y}px 4px`,
        height: "100%",
        fontSize: "0.8125rem",
        lineHeight: `${TEXT_LINE_PX}px`,
        whiteSpace: "pre-wrap",
        overflowWrap: "break-word",
        overflow: "hidden",
        color, textAlign: align, fontWeight, fontStyle,
      }}>{text}</div>
    );
  }
  if (textFit === "overflow") {
    // A nowrap line wider than its box keeps the start in Chromium even with
    // text-align: right. A flex line aligns the glyphs and clips the other end.
    const justify = align === "right" ? "flex-end" : align === "center" ? "center" : "flex-start";
    return (
      <div style={{
        position: spill ? "absolute" : "relative",
        top: 0,
        left: spill ? spill.left : 0,
        width: spill ? spill.width : "100%",
        height: rowHeight,
        display: "flex",
        alignItems: "center",
        justifyContent: justify,
        overflow: "hidden",
        padding: "0 4px",
        fontSize: "0.8125rem",
        color, fontWeight, fontStyle,
      }}>
        <span style={{ whiteSpace: "nowrap" }}>{text}</span>
      </div>
    );
  }
  return (
    <div style={{
      padding: "0 4px",
      fontSize: "0.8125rem",
      lineHeight: `${rowHeight}px`,
      overflow: "hidden",
      textOverflow: "ellipsis",
      whiteSpace: "nowrap",
      color, textAlign: align, fontWeight, fontStyle,
    }}>{text}</div>
  );
}

export function Grid({ s }: { s: SpreadsheetState }) {
  const totalW = s.HEADER_WIDTH + Array.from({ length: s.sheet.colCount }, (_, c) => s.getColWidth(c)).reduce((a, b) => a + b, 0);
  const totalH = s.totalHeight;
  const findSet = new Set(s.findMatches);
  const currentMatch = s.findMatches[s.findIndex];

  // Auto-fill drag handle
  const startAutoFill = useCallback((e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const gridEl = s.gridRef.current;
    if (!gridEl) return;
    const rect = gridEl.getBoundingClientRect();

    const onMove = (ev: MouseEvent) => {
      const x = ev.clientX - rect.left + gridEl.scrollLeft;
      const y = ev.clientY - rect.top + gridEl.scrollTop;
      if (y < s.ROW_HEIGHT || x < s.HEADER_WIDTH) return;
      const r = s.rowAtY(y);
      let cx = s.HEADER_WIDTH;
      let c = 0;
      for (; c < s.sheet.colCount; c++) {
        cx += s.getColWidth(c);
        if (x < cx) break;
      }
      const targetId = cellId(Math.min(c, s.sheet.colCount - 1), Math.min(r, s.sheet.rowCount - 1));
      s.setAutoFillTarget(targetId);
    };
    const onUp = () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
      // Read target from closure-fresh state via DOM attribute fallback
      const tgt = (gridEl as HTMLDivElement & { _autoFillTarget?: string })._autoFillTarget;
      if (tgt) s.performAutoFill(tgt);
      s.setAutoFillTarget(null);
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  }, [s]);

  // Determine auto-fill anchor cell (bottom-right of current selection / cell)
  const anchorCell = s.selectionRange
    ? cellId(s.selectionRange.maxC, s.selectionRange.maxR)
    : s.selectedCell;
  const anchor = parseCellRef(anchorCell);

  // Auto-fill preview range (cells from selection edge to target)
  const fillPreview = new Set<string>();
  if (s.autoFillTarget) {
    const tgt = parseCellRef(s.autoFillTarget);
    const src = s.selectionRange ?? (anchor ? { minC: anchor.col, maxC: anchor.col, minR: anchor.row, maxR: anchor.row } : null);
    if (tgt && src) {
      if (tgt.row > src.maxR && tgt.col >= src.minC && tgt.col <= src.maxC) {
        for (let r = src.maxR + 1; r <= tgt.row; r++)
          for (let c = src.minC; c <= src.maxC; c++)
            fillPreview.add(cellId(c, r));
      } else if (tgt.row < src.minR && tgt.col >= src.minC && tgt.col <= src.maxC) {
        for (let r = tgt.row; r < src.minR; r++)
          for (let c = src.minC; c <= src.maxC; c++)
            fillPreview.add(cellId(c, r));
      } else if (tgt.col > src.maxC && tgt.row >= src.minR && tgt.row <= src.maxR) {
        for (let c = src.maxC + 1; c <= tgt.col; c++)
          for (let r = src.minR; r <= src.maxR; r++)
            fillPreview.add(cellId(c, r));
      } else if (tgt.col < src.minC && tgt.row >= src.minR && tgt.row <= src.maxR) {
        for (let c = tgt.col; c < src.minC; c++)
          for (let r = src.minR; r <= src.maxR; r++)
            fillPreview.add(cellId(c, r));
      }
    }
  }

  // Stash target on grid element for the mouseup handler closure
  if (s.gridRef.current) {
    (s.gridRef.current as HTMLDivElement & { _autoFillTarget?: string | null })._autoFillTarget = s.autoFillTarget;
  }

  return (
    <div
      ref={s.gridRef}
      tabIndex={0}
      onKeyDown={s.handleGridKeyDown}
      onScroll={s.handleGridScroll}
      onClick={() => s.setContextMenu(null)}
      onContextMenu={(e) => e.preventDefault()}
      style={{ flex: 1, overflow: "auto", outline: "none", position: "relative" }}
    >
      <div style={{ width: totalW, height: totalH, position: "relative", minWidth: "100%" }}>
        {/* Column headers -- sticky */}
        <div style={{ position: "sticky", top: 0, zIndex: 10, display: "flex", height: s.ROW_HEIGHT }}>
          <div style={{
            position: "sticky", left: 0, zIndex: 3, width: s.HEADER_WIDTH, flexShrink: 0,
            background: "var(--color-panel)",
            borderBottom: "2px solid var(--color-line)",
            borderRight: "1px solid var(--color-line)",
          }} />
          {Array.from({ length: s.sheet.colCount }, (_, c) => {
            const colSel = s.selectionRange
              ? c >= s.selectionRange.minC && c <= s.selectionRange.maxC
              : parseCellRef(s.selectedCell)?.col === c;
            const w = s.getColWidth(c);
            return (
              <div
                key={c}
                onMouseDown={(e) => {
                  if (e.button !== 0) return;
                  s.select(cellId(c, 0));
                  s.setSelectionEnd(cellId(c, s.sheet.rowCount - 1));
                  s.gridRef.current?.focus();
                }}
                onContextMenu={(e) => {
                  e.preventDefault(); e.stopPropagation();
                  s.select(cellId(c, 0));
                  s.setSelectionEnd(cellId(c, s.sheet.rowCount - 1));
                  s.setContextMenu({ x: e.clientX, y: e.clientY, cellId: cellId(c, 0), type: "col" });
                }}
                style={{
                  width: w, flexShrink: 0, position: "relative",
                  display: "flex", alignItems: "center", justifyContent: "center",
                  background: colSel ? "var(--color-line)" : "var(--color-panel)",
                  borderBottom: "2px solid var(--color-line)",
                  borderRight: "1px solid var(--color-line)",
                  fontSize: "0.6875rem", fontWeight: 600,
                  color: colSel ? "var(--color-ink)" : "var(--color-muted)",
                  userSelect: "none",
                  cursor: "pointer",
                }}
              >
                {colLabel(c)}
                <div
                  onMouseDown={(e) => s.handleColResizeStart(c, e)}
                  onDoubleClick={() => s.handleColResizeDoubleClick(c)}
                  style={{ position: "absolute", right: -2, top: 0, bottom: 0, width: 5, cursor: "col-resize", zIndex: 4 }}
                />
              </div>
            );
          })}
        </div>

        {/* Virtualized data rows */}
        {Array.from({ length: s.endRow - s.startRow + 1 }, (_, i) => {
          const r = s.startRow + i;
          if (s.editingRow !== null && r !== s.editingRow && r === s.endRow && s.editingRow > s.endRow) return null;
          // Skip rows that are covered by the frozen row stickied at the top
          if (s.frozenRows > 0 && r < s.frozenRows) return null;
          const rowSel = s.selectionRange
            ? r >= s.selectionRange.minR && r <= s.selectionRange.maxR
            : parseCellRef(s.selectedCell)?.row === r;
          return (
            <div key={r} style={{ position: "absolute", top: s.rowTop(r), left: 0, height: s.getRowHeight(r), display: "flex", width: totalW }}>
              <div
                onMouseDown={(e) => {
                  if (e.button !== 0) return;
                  s.select(cellId(0, r));
                  s.setSelectionEnd(cellId(s.sheet.colCount - 1, r));
                  s.gridRef.current?.focus();
                }}
                onContextMenu={(e) => {
                  e.preventDefault(); e.stopPropagation();
                  s.select(cellId(0, r));
                  s.setSelectionEnd(cellId(s.sheet.colCount - 1, r));
                  s.setContextMenu({ x: e.clientX, y: e.clientY, cellId: cellId(0, r), type: "row" });
                }}
                style={{
                  position: "sticky", left: 0, zIndex: 1, width: s.HEADER_WIDTH, flexShrink: 0,
                  display: "flex", alignItems: "center", justifyContent: "center",
                  background: rowSel ? "var(--color-line)" : "var(--color-panel)",
                  borderBottom: "1px solid var(--color-line)",
                  borderRight: "1px solid var(--color-line)",
                  fontSize: "0.6875rem", fontWeight: 500,
                  color: rowSel ? "var(--color-ink)" : "var(--color-muted)",
                  userSelect: "none", cursor: "pointer",
                }}
              >
                {r + 1}
                <div
                  onMouseDown={(e) => s.handleRowResizeStart(r, e)}
                  onDoubleClick={() => s.handleRowResizeDoubleClick(r)}
                  style={{ position: "absolute", left: 0, right: 0, bottom: -2, height: 5, cursor: "row-resize", zIndex: 4 }}
                />
              </div>
              {Array.from({ length: s.sheet.colCount }, (_, c) => {
                const id = cellId(c, r);
                const isSelected = s.selectedCell === id;
                const isEditing = s.editingCell === id;
                const isPointed = s.pointHighlight.has(id);
                const inRange = s.selectionRange?.cells.has(id) ?? false;
                const display = s.displayValues[id] ?? "";
                const fmt = s.sheet.formats[id];
                const cond = s.evalConditional(id, display);
                const isFindMatch = findSet.has(id);
                const isCurrentMatch = id === currentMatch;
                const isFillPreview = fillPreview.has(id);
                const isAnchor = id === anchorCell;
                const zebraColor = r % 2 === 1 ? "var(--color-zebra)" : undefined;
                const w = s.getColWidth(c);
                const rowH = s.getRowHeight(r);
                const strong = !!(cond?.bold || fmt?.bold);
                const label = cellLabel(s, c, r, w, display, fmt, strong, !!fmt?.italic);

                return (
                  <div
                    key={c}
                    onMouseDown={(e) => s.handleCellMouseDown(id, e)}
                    onDoubleClick={() => { if (!s.editingCell) s.startEditing(id); }}
                    onContextMenu={(e) => {
                      e.preventDefault(); e.stopPropagation();
                      s.select(id);
                      s.setContextMenu({ x: e.clientX, y: e.clientY, cellId: id });
                    }}
                    style={{
                      width: w, minWidth: w, maxWidth: w, flexShrink: 0, position: "relative",
                      borderBottom: "1px solid var(--color-line)",
                      borderRight: "1px solid var(--color-line)",
                      outline: isSelected ? "2px solid var(--color-accent)" : isPointed ? "2px solid #5b8cd6" : "none",
                      outlineOffset: "-1px",
                      background: isCurrentMatch ? "rgba(255,180,0,0.35)"
                        : isFindMatch ? "rgba(255,220,80,0.2)"
                        : isFillPreview ? "rgba(192,133,82,0.20)"
                        : isPointed && !isSelected ? "rgba(91,140,214,0.12)"
                        : inRange && !isSelected ? "rgba(192,133,82,0.10)"
                        : cond?.bg ?? fmt?.bg ?? zebraColor,
                      zIndex: label.spill ? 3 : isSelected || isPointed || isAnchor ? 2 : 0,
                      cursor: "cell",
                    }}
                  >
                    {isEditing ? (
                      <input
                        ref={s.editInputRef}
                        value={s.editValue}
                        onChange={(e) => s.handleEditInputChange(e.target.value)}
                        onKeyDown={s.handleInputKeyDown}
                        style={{
                          position: "absolute", inset: 0, border: "none", outline: "none",
                          background: "var(--color-paper)", padding: "0 4px", fontSize: "0.8125rem",
                          color: "var(--color-ink)", width: "100%", height: "100%",
                        }}
                      />
                    ) : (
                      <CellText
                        text={label.text}
                        align={label.align}
                        textFit={label.textFit}
                        spill={label.spill}
                        bold={strong}
                        italic={!!fmt?.italic}
                        error={isError(display)}
                        color={isError(display) ? "#d94040" : cond?.color ?? fmt?.color ?? "var(--color-ink)"}
                        rowHeight={rowH}
                      />
                    )}
                    {isAnchor && !isEditing && (
                      <div
                        onMouseDown={startAutoFill}
                        title="Drag to fill"
                        style={{
                          position: "absolute", right: -3, bottom: -3, width: 8, height: 8,
                          background: "var(--color-accent)",
                          border: "1px solid var(--color-paper)",
                          cursor: "crosshair", zIndex: 5,
                        }}
                      />
                    )}
                  </div>
                );
              })}
            </div>
          );
        })}

        {/* Frozen rows -- rendered as sticky elements that stay below the column header */}
        {s.frozenRows > 0 && Array.from({ length: s.frozenRows }, (_, r) => {
          const rowSel = s.selectionRange
            ? r >= s.selectionRange.minR && r <= s.selectionRange.maxR
            : parseCellRef(s.selectedCell)?.row === r;
          return (
            <div key={`frozen-${r}`} style={{ position: "sticky", top: s.rowTop(r), zIndex: 9, height: s.getRowHeight(r), display: "flex", width: totalW, marginTop: -s.getRowHeight(r) }}>
              <div style={{
                position: "sticky", left: 0, zIndex: 1, width: s.HEADER_WIDTH, flexShrink: 0,
                display: "flex", alignItems: "center", justifyContent: "center",
                background: rowSel ? "var(--color-line)" : "var(--color-panel)",
                borderBottom: "2px solid var(--color-accent)",
                borderRight: "1px solid var(--color-line)",
                fontSize: "0.6875rem", fontWeight: 500,
                color: rowSel ? "var(--color-ink)" : "var(--color-muted)",
                userSelect: "none",
              }}>
                {r + 1}
                <div
                  onMouseDown={(e) => s.handleRowResizeStart(r, e)}
                  onDoubleClick={() => s.handleRowResizeDoubleClick(r)}
                  style={{ position: "absolute", left: 0, right: 0, bottom: -2, height: 5, cursor: "row-resize", zIndex: 4 }}
                />
              </div>
              {Array.from({ length: s.sheet.colCount }, (_, c) => {
                const id = cellId(c, r);
                const isSelected = s.selectedCell === id;
                const isPointed = s.pointHighlight.has(id);
                const inRange = s.selectionRange?.cells.has(id) ?? false;
                const display = s.displayValues[id] ?? "";
                const fmt = s.sheet.formats[id];
                const cond = s.evalConditional(id, display);
                const w = s.getColWidth(c);
                const rowH = s.getRowHeight(r);
                const strong = !!(cond?.bold || fmt?.bold);
                const label = cellLabel(s, c, r, w, display, fmt, strong, !!fmt?.italic);

                return (
                  <div
                    key={c}
                    onMouseDown={(e) => s.handleCellMouseDown(id, e)}
                    onDoubleClick={() => { if (!s.editingCell) s.startEditing(id); }}
                    onContextMenu={(e) => {
                      e.preventDefault(); e.stopPropagation();
                      s.select(id);
                      s.setContextMenu({ x: e.clientX, y: e.clientY, cellId: id });
                    }}
                    style={{
                      width: w, minWidth: w, maxWidth: w, flexShrink: 0, position: "relative",
                      borderBottom: "2px solid var(--color-accent)",
                      borderRight: "1px solid var(--color-line)",
                      outline: isSelected ? "2px solid var(--color-accent)" : isPointed ? "2px solid #5b8cd6" : "none",
                      outlineOffset: "-1px",
                      background: isPointed && !isSelected ? "rgba(91,140,214,0.12)"
                        : inRange && !isSelected ? "rgba(192,133,82,0.10)"
                        : cond?.bg ?? fmt?.bg ?? "var(--color-paper)",
                      zIndex: label.spill ? 3 : isSelected || isPointed ? 2 : 0,
                      cursor: "cell",
                    }}
                  >
                    <CellText
                      text={label.text}
                      align={label.align}
                      textFit={label.textFit}
                      spill={label.spill}
                      bold={strong}
                      italic={!!fmt?.italic}
                      error={isError(display)}
                      color={isError(display) ? "#d94040" : cond?.color ?? fmt?.color ?? "var(--color-ink)"}
                      rowHeight={rowH}
                    />
                  </div>
                );
              })}
            </div>
          );
        })}

        {/* Render editing row if off-screen */}
        {s.editingRow !== null && (s.editingRow < s.startRow || s.editingRow > s.endRow) && (() => {
          const r = s.editingRow;
          return (
            <div key={`edit-${r}`} style={{ position: "absolute", top: s.rowTop(r), left: 0, height: s.getRowHeight(r), display: "flex", width: totalW }}>
              <div style={{ position: "sticky", left: 0, zIndex: 1, width: s.HEADER_WIDTH, flexShrink: 0, display: "flex", alignItems: "center", justifyContent: "center", background: "var(--color-panel)", borderBottom: "1px solid var(--color-line)", borderRight: "1px solid var(--color-line)", fontSize: "0.6875rem", color: "var(--color-muted)", userSelect: "none" }}>
                {r + 1}
              </div>
              {Array.from({ length: s.sheet.colCount }, (_, c) => {
                const id = cellId(c, r);
                const isEditing = s.editingCell === id;
                return (
                  <div key={c} style={{ width: s.getColWidth(c), flexShrink: 0, position: "relative", borderBottom: "1px solid var(--color-line)", borderRight: "1px solid var(--color-line)" }}>
                    {isEditing && (
                      <input ref={s.editInputRef} value={s.editValue}
                        onChange={(e) => s.handleEditInputChange(e.target.value)}
                        onKeyDown={s.handleInputKeyDown}
                        style={{ position: "absolute", inset: 0, border: "none", outline: "none", background: "var(--color-paper)", padding: "0 4px", fontSize: "0.8125rem", color: "var(--color-ink)", width: "100%", height: "100%" }}
                      />
                    )}
                  </div>
                );
              })}
            </div>
          );
        })()}
      </div>
    </div>
  );
}
