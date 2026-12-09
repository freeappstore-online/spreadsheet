import type { SpreadsheetState } from "../hooks/useSpreadsheet";
import type { TextFit } from "../types";

function placeTip(host: HTMLSpanElement) {
  const tip = host.querySelector<HTMLElement>("[role=tooltip]");
  if (!tip) return;
  tip.style.visibility = "visible";
  const anchor = host.getBoundingClientRect();
  tip.style.left = `${anchor.left}px`;
  tip.style.top = `${anchor.bottom + 6}px`;
  const rect = tip.getBoundingClientRect();
  const pad = 8;
  let shift = 0;
  if (rect.right > window.innerWidth - pad) shift = window.innerWidth - pad - rect.right;
  if (rect.left + shift < pad) shift = pad - rect.left;
  tip.style.left = `${anchor.left + shift}px`;
}

function Hint({ label, show = true, children }: { label: string; show?: boolean; children: React.ReactNode }) {
  return (
    <span className="hint" onMouseEnter={(e) => placeTip(e.currentTarget)} onFocus={(e) => placeTip(e.currentTarget)}>
      {children}
      {show && <span role="tooltip">{label}</span>}
    </span>
  );
}

function IconButton({ title, active, onClick, children }: {
  title: string;
  active: boolean;
  onClick: () => void;
  children: React.ReactNode;
}) {
  return (
    <Hint label={title}>
      <button
        type="button"
        aria-label={title}
        aria-pressed={active}
        onMouseDown={(e) => e.preventDefault()}
        onClick={onClick}
        style={{
          width: "1.75rem", height: "1.75rem",
          border: active ? "1px solid var(--color-accent)" : "1px solid var(--color-line)",
          borderRadius: "0.25rem",
          background: active ? "rgba(192,133,82,0.12)" : "transparent",
          color: active ? "var(--color-accent)" : "var(--color-muted)",
          cursor: "pointer", padding: 0,
          display: "flex", alignItems: "center", justifyContent: "center",
        }}
      >
        {children}
      </button>
    </Hint>
  );
}

function Bars({ widths, anchor }: { widths: number[]; anchor: "left" | "center" | "right" }) {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      {widths.map((w, i) => {
        const x = anchor === "left" ? 2 : anchor === "right" ? 14 - w : (16 - w) / 2;
        return <rect key={i} x={x} y={3 + i * 4.2} width={w} height="1.7" rx="0.4" fill="currentColor" />;
      })}
    </svg>
  );
}

function ClipIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      <rect x="1.4" y="2.6" width="13.2" height="10.8" rx="1.2" fill="none" stroke="currentColor" strokeWidth="1.3" />
      <rect x="3.2" y="7.15" width="5" height="1.7" rx="0.4" fill="currentColor" />
      <circle cx="10" cy="8" r="0.7" fill="currentColor" />
      <circle cx="12.1" cy="8" r="0.7" fill="currentColor" />
    </svg>
  );
}

function OverlapIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      <rect x="1.3" y="2.8" width="6.4" height="10.4" rx="1" fill="none" stroke="currentColor" strokeWidth="1.3" />
      <path d="M3 8h8.4M9.6 5.7 12.8 8 9.6 10.3" fill="none" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function WrapIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      <path d="M2 4h12M2 8h8.2" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
      <path d="M10.2 8H8.4c-1.6 0-2.4.9-2.4 2.2V11" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
      <path d="M7.6 9.4 6 11.1 7.6 12.8" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

export function FormattingToolbar({ s }: { s: SpreadsheetState }) {
  const align = s.sheet.formats[s.selectedCell]?.align;
  const textFit: TextFit = s.sheet.formats[s.selectedCell]?.textFit ?? "clip";
  return (
    <div
      className="format-bar"
      onScroll={(event) => event.currentTarget.querySelectorAll<HTMLElement>("[role=tooltip]").forEach((tip) => { tip.style.visibility = "hidden"; })}
      style={{
        display: "flex", alignItems: "center", gap: "0.25rem",
        padding: "0.25rem 0.75rem",
        borderBottom: "1px solid var(--color-line)",
        background: "var(--color-panel)", flexShrink: 0, flexWrap: "nowrap", overflowX: "auto",
        position: "relative", zIndex: 20,
      }}
    >
      {[
        { label: "B", title: "Bold (Ctrl+B)", active: !!s.sheet.formats[s.selectedCell]?.bold, action: s.toggleBold, style: { fontWeight: 800 } as React.CSSProperties },
        { label: "I", title: "Italic (Ctrl+I)", active: !!s.sheet.formats[s.selectedCell]?.italic, action: s.toggleItalic, style: { fontStyle: "italic" } as React.CSSProperties },
      ].map(({ label, title, active, action, style }) => (
        <IconButton key={label} title={title} active={active} onClick={action}>
          <span style={style}>{label}</span>
        </IconButton>
      ))}
      <span style={{ width: 1, height: "1rem", background: "var(--color-line)", margin: "0 0.25rem" }} />
      <IconButton title="Align left" active={align === "left"} onClick={() => s.applyFormat({ align: align === "left" ? undefined : "left" })}>
        <Bars widths={[12, 7, 9]} anchor="left" />
      </IconButton>
      <IconButton title="Align center" active={align === "center"} onClick={() => s.applyFormat({ align: align === "center" ? undefined : "center" })}>
        <Bars widths={[12, 7, 9]} anchor="center" />
      </IconButton>
      <IconButton title="Align right" active={align === "right"} onClick={() => s.applyFormat({ align: align === "right" ? undefined : "right" })}>
        <Bars widths={[12, 7, 9]} anchor="right" />
      </IconButton>
      <span style={{ width: 1, height: "1rem", background: "var(--color-line)", margin: "0 0.25rem" }} />
      <IconButton title="Clip text to the cell" active={textFit === "clip"} onClick={() => s.applyFormat({ textFit: undefined })}>
        <ClipIcon />
      </IconButton>
      <IconButton title="Overlap empty cells" active={textFit === "overflow"} onClick={() => s.applyFormat({ textFit: textFit === "overflow" ? undefined : "overflow" })}>
        <OverlapIcon />
      </IconButton>
      <IconButton title="Wrap onto extra lines" active={textFit === "wrap"} onClick={() => s.applyFormat({ textFit: textFit === "wrap" ? undefined : "wrap" })}>
        <WrapIcon />
      </IconButton>
      <span style={{ width: 1, height: "1rem", background: "var(--color-line)", margin: "0 0.25rem" }} />
      {/* Background color */}
      <div style={{ position: "relative" }}>
        <Hint label="Background color" show={s.colorPicker?.type !== "bg"}>
        <button
          aria-label="Background color"
          onMouseDown={(e) => e.preventDefault()}
          onClick={(e) => {
            const rect = e.currentTarget.getBoundingClientRect();
            s.setColorPicker(s.colorPicker?.type === "bg" ? null : { type: "bg", x: rect.left, y: rect.bottom + 4 });
          }}
          style={{
            width: "1.75rem", height: "1.75rem",
            border: "1px solid var(--color-line)", borderRadius: "0.25rem",
            background: "transparent", cursor: "pointer",
            display: "flex", alignItems: "center", justifyContent: "center",
            fontSize: "0.75rem", color: "var(--color-muted)",
          }}
        >
          <span style={{ display: "block", width: 12, height: 12, borderRadius: 2, background: s.sheet.formats[s.selectedCell]?.bg || "var(--color-line)" }} />
        </button>
        </Hint>
      </div>
      {/* Text color */}
      <div style={{ position: "relative" }}>
        <Hint label="Text color" show={s.colorPicker?.type !== "color"}>
        <button
          aria-label="Text color"
          onMouseDown={(e) => e.preventDefault()}
          onClick={(e) => {
            const rect = e.currentTarget.getBoundingClientRect();
            s.setColorPicker(s.colorPicker?.type === "color" ? null : { type: "color", x: rect.left, y: rect.bottom + 4 });
          }}
          style={{
            width: "1.75rem", height: "1.75rem",
            border: "1px solid var(--color-line)", borderRadius: "0.25rem",
            background: "transparent", cursor: "pointer",
            display: "flex", alignItems: "center", justifyContent: "center",
            fontSize: "0.8125rem", fontWeight: 700,
            color: s.sheet.formats[s.selectedCell]?.color || "var(--color-muted)",
          }}
        >
          A
        </button>
        </Hint>
      </div>
      <span style={{ width: 1, height: "1rem", background: "var(--color-line)", margin: "0 0.25rem" }} />
      {/* Number format dropdown */}
      <Hint label="Number format">
      <select
        aria-label="Number format"
        value={s.sheet.formats[s.selectedCell]?.numFmt ?? ""}
        onChange={(e) => {
          const v = e.target.value;
          s.applyFormat({ numFmt: (v === "" ? undefined : v as "currency" | "percent" | "decimal2") });
        }}
        style={{
          height: "1.75rem", border: "1px solid var(--color-line)", borderRadius: "0.25rem",
          background: "var(--color-paper)", color: "var(--color-muted)",
          fontSize: "0.75rem", padding: "0 0.375rem", cursor: "pointer",
        }}
      >
        <option value="">Auto</option>
        <option value="currency">$ Currency</option>
        <option value="percent">% Percent</option>
        <option value="decimal2">0.00 Decimal</option>
      </select>
      </Hint>
      <span style={{ width: 1, height: "1rem", background: "var(--color-line)", margin: "0 0.25rem" }} />
      <Hint label="Conditional formatting">
      <button
        aria-label="Conditional formatting"
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => s.setCondFormatDialog(true)}
        style={{
          height: "1.75rem", padding: "0 0.5rem",
          border: "1px solid var(--color-line)", borderRadius: "0.25rem",
          background: (s.sheet.conditionalRules?.length ?? 0) > 0 ? "rgba(192,133,82,0.12)" : "transparent",
          color: (s.sheet.conditionalRules?.length ?? 0) > 0 ? "var(--color-accent)" : "var(--color-muted)",
          cursor: "pointer", fontSize: "0.75rem", fontWeight: 600,
          display: "flex", alignItems: "center",
        }}
      >
        ▦ Rules{(s.sheet.conditionalRules?.length ?? 0) > 0 ? ` (${s.sheet.conditionalRules!.length})` : ""}
      </button>
      </Hint>
      <span style={{ width: 1, height: "1rem", background: "var(--color-line)", margin: "0 0.25rem" }} />
      <Hint label="Keyboard shortcuts (Ctrl+/)">
      <button
        aria-label="Keyboard shortcuts (Ctrl+/)"
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => s.setShowHelp((p) => !p)}
        style={{
          width: "1.75rem", height: "1.75rem",
          border: "1px solid var(--color-line)", borderRadius: "0.25rem",
          background: "transparent", color: "var(--color-muted)", cursor: "pointer",
          fontSize: "0.8125rem", fontWeight: 600,
          display: "flex", alignItems: "center", justifyContent: "center",
        }}
      >
        ?
      </button>
      </Hint>
    </div>
  );
}
