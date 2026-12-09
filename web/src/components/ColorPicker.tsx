import { useLayoutEffect, useRef } from "react";
import type { SpreadsheetState } from "../hooks/useSpreadsheet";

export function ColorPicker({ s }: { s: SpreadsheetState }) {
  const pickerRef = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    const picker = pickerRef.current;
    if (!picker || !s.colorPicker) return;
    const rect = picker.getBoundingClientRect();
    picker.style.left = `${Math.max(8, Math.min(s.colorPicker.x, window.innerWidth - rect.width - 8))}px`;
    picker.style.top = `${Math.max(8, Math.min(s.colorPicker.y, window.innerHeight - rect.height - 8))}px`;
  }, [s.colorPicker, s.textScale]);
  if (!s.colorPicker) return null;

  return (
    <div
      ref={pickerRef}
      onMouseDown={(e) => e.stopPropagation()}
      style={{
        position: "fixed", left: s.colorPicker.x, top: s.colorPicker.y, zIndex: 100,
        background: "var(--color-paper)", border: "1px solid var(--color-line)",
        borderRadius: "var(--radius-btn)", boxShadow: "0 4px 16px rgba(0,0,0,0.12)",
        width: "11.25rem", maxWidth: "calc(100vw - 16px)",
        padding: "0.5rem", display: "grid", gridTemplateColumns: "repeat(6, minmax(0, 1fr))", gap: "0.25rem",
      }}
    >
      {[
        undefined, "#ef4444", "#f97316", "#eab308", "#22c55e", "#3b82f6",
        "#8b5cf6", "#ec4899", "#14b8a6", "#6b7280", "#1e293b", "#fefce8",
        "#fee2e2", "#dbeafe", "#dcfce7", "#f3e8ff", "#fef3c7",
      ].map((c, i) => (
        <button
          key={i}
          onClick={() => {
            s.applyFormat({ [s.colorPicker!.type]: c });
            s.setColorPicker(null);
          }}
          style={{
            width: "100%", height: "1.5rem",
            border: c ? "1px solid var(--color-line)" : "2px dashed var(--color-muted)",
            borderRadius: "0.25rem",
            background: c ?? "transparent",
            cursor: "pointer",
          }}
          title={c ?? "Clear"}
        />
      ))}
    </div>
  );
}
