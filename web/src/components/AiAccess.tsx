import type { BridgeStatus } from "@freeappstore/sdk/bridge";
import type { useAiAccess } from "../hooks/useAiAccess";

const DESKTOP_URL = "https://freeappstore.online/download";
const GUIDE_URL = "https://freeappstore.online/connect-ai";

const STATUS: Record<BridgeStatus, { label: string; dot: string }> = {
  off: { label: "Off", dot: "var(--color-muted)" },
  connecting: { label: "Desktop app not running", dot: "#d4a017" },
  connected: { label: "Connected", dot: "#3a9d5d" },
  rejected: { label: "Rejected by the desktop app", dot: "#c0392b" },
};

const REMOTE_ERRORS: Record<string, string> = {
  global_daily_activation_limit: "Today's pilot limit is reached; try again after 00:00 UTC",
  daily_activation_limit: "Your daily limit is reached; try again after 00:00 UTC",
  session_limit_stop_another_session: "Too many open sessions; stop one on another device",
  signed_out: "Signed out",
  page_hidden: "Stopped when the page was hidden",
};

const linkButton = { background: "none", border: "none", padding: 0, color: "var(--color-accent)", cursor: "pointer", font: "inherit", textDecoration: "underline" } as const;

/** The hosted connection: explicit connect, visible status, Stop. */
function RemoteAccess({ signedIn, remote, remoteError, connectRemote, stopRemote }: ReturnType<typeof useAiAccess>) {
  const live = remote === "connecting" || remote === "open";
  const label =
    remote === "connecting" ? "Connecting remote AI…"
    : remote === "open" ? "Remote AI connected"
    : remote === "off" ? null
    : REMOTE_ERRORS[remoteError ?? ""] ?? `Remote AI disconnected${remoteError ? ` (${remoteError})` : ""}`;
  return (
    <span
      title="Let an assistant connected to mcp.freeappstore.online (Claude, ChatGPT, Grok…) read and edit this workbook while this page is open. The assistant's provider receives what it reads."
      style={{ display: "inline-flex", alignItems: "center", gap: "0.25rem 0.5rem", flexWrap: "wrap" }}
    >
      {label && (
        <span aria-live="polite" style={{ display: "inline-flex", alignItems: "center", gap: "0.25rem", whiteSpace: "nowrap" }}>
          <span aria-hidden style={{ width: 7, height: 7, borderRadius: "50%", background: remote === "open" ? "#3a9d5d" : live ? "#d4a017" : "#c0392b" }} />
          {label}
        </span>
      )}
      {live ? (
        <button type="button" onClick={stopRemote} style={linkButton}>Stop</button>
      ) : (
        <button type="button" onClick={connectRemote} style={linkButton}>
          {signedIn ? (remote === "off" ? "Connect remote AI" : "Connect again") : "Sign in to connect remote AI"}
        </button>
      )}
    </span>
  );
}

export function AiAccess(props: ReturnType<typeof useAiAccess>) {
  const { allowed, setAllowed, status } = props;
  const shown = allowed ? STATUS[status] : STATUS.off;
  return (
    <span style={{ display: "inline-flex", alignItems: "center", flexWrap: "wrap", gap: "0.25rem 0.5rem", fontSize: "0.75rem", color: "var(--color-muted)", minWidth: 0 }}>
      <label
        title="Let an AI on this computer (e.g. Claude Code) read and edit this workbook through the FreeAppStore desktop app. Your data stays in this browser."
        style={{ display: "inline-flex", alignItems: "center", gap: "0.375rem", cursor: "pointer", fontWeight: 600, whiteSpace: "nowrap" }}
      >
        <input
          type="checkbox"
          role="switch"
          checked={allowed}
          onChange={(e) => setAllowed(e.target.checked)}
          onMouseDown={(e) => e.preventDefault()}
          style={{ accentColor: "var(--color-accent)", margin: 0 }}
        />
        Allow AI access
      </label>
      {allowed && (
        <span aria-live="polite" style={{ display: "inline-flex", alignItems: "center", gap: "0.25rem", whiteSpace: "nowrap" }}>
          <span aria-hidden style={{ width: 7, height: 7, borderRadius: "50%", background: shown.dot }} />
          {shown.label}
        </span>
      )}
      {allowed && status !== "connected" && (
        <a href={DESKTOP_URL} target="_blank" rel="noopener noreferrer" style={{ color: "var(--color-muted)" }}>
          Install and open the FreeAppStore desktop app
        </a>
      )}
      {allowed && <RemoteAccess {...props} />}
      <a
        href={GUIDE_URL}
        target="_blank"
        rel="noopener noreferrer"
        title="Once, add FreeAppStore (https://mcp.freeappstore.online/mcp) to your assistant and allow live app access. Then connect here and ask it to list your open FreeAppStore apps."
        style={{ color: "var(--color-muted)" }}
      >
        How to connect
      </a>
    </span>
  );
}
