import { useCallback, useEffect, useRef, useState } from "react";
import { exposeTools, type AppTool, type BridgeStatus, type ToolBridge } from "@freeappstore/sdk/bridge";
import { RUNTIME_LIMITS, type RuntimeSession, type RuntimeStatus, type RuntimeTool, type RuntimeToolDefinition } from "@freeappstore/sdk";
import type { SpreadsheetState } from "./useSpreadsheet";
import { MAX_CELLS } from "../lib/ai-tools";
import { fas } from "../lib/fas";

const STORAGE_KEY = "spreadsheet_ai_access";

/** Fits both the desktop bridge and the hosted runtime's schema subset (no union types, short descriptions). */
type SheetTool = RuntimeToolDefinition & {
  // biome-ignore lint/suspicious/noExplicitAny: each inputSchema describes its arguments
  handler: (args: Record<string, any>) => unknown;
};

const sheetArg = {
  type: "string",
  description: "Sheet name (case-insensitive). Omit for the sheet the user is looking at.",
} as const;

const FUNCTIONS =
  "SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, IF, ROUND, ABS, FLOOR, CEILING, INT, MOD, POWER, SQRT, SIGN, PI, " +
  "LEN, UPPER, LOWER, TRIM, LEFT, RIGHT, MID, CONCAT, SUBSTITUTE, VALUE, TEXT, NOW, TODAY";

export function sheetTools(ai: SpreadsheetState["ai"]): SheetTool[] {
  return [
    {
      name: "list_sheets",
      description:
        "List the workbook's sheets with each one's used range (null if empty), filled cell count and grid size, " +
        "plus the sheet and cell selection the user is looking at. Call this first.",
      inputSchema: { type: "object", properties: {} },
      readOnly: true,
      destructive: false,
      handler: () => ai.listSheets(),
    },
    {
      name: "read_range",
      description:
        `Read an A1 range, e.g. "A1:D20" or "B3". Returns "values" (computed results row by row, empty cells as "") and ` +
        `"formulas" (each cell's "=..." formula, or null). At most ${MAX_CELLS} cells; remote connections return at most ` +
        "about 12 KB, so read large sheets in blocks of a few hundred cells.",
      inputSchema: {
        type: "object",
        properties: { sheet: sheetArg, range: { type: "string", description: 'A1 range, e.g. "A1:D20", or one cell, e.g. "B3".' } },
        required: ["range"],
      },
      readOnly: true,
      destructive: false,
      handler: ({ sheet, range }) => ai.readRange(sheet, range),
    },
    {
      name: "set_cells",
      description:
        'Write values row by row from the top-left of `range`. Every value is a string: "3.5" is a number, "=SUM(B2:B9)" a ' +
        `formula (upper-case references; Sheet2!A1 for other sheets), "" clears. Functions: ${FUNCTIONS}. ` +
        "The edit shows live and the user can undo it. The sheet grows if needed.",
      inputSchema: {
        type: "object",
        properties: {
          sheet: sheetArg,
          range: {
            type: "string",
            description: 'Start cell, e.g. "A1", or a range whose size matches `values` exactly, e.g. "A1:B2".',
          },
          values: {
            type: "array",
            description: 'Rows of cell values, e.g. [["Item", "Price"], ["Tea", "3.5"], ["Total", "=SUM(B2:B2)"]].',
            items: { type: "array", items: { type: "string" } },
          },
        },
        required: ["range", "values"],
      },
      readOnly: false,
      destructive: false,
      handler: ({ sheet, range, values }) => ai.setCells(sheet, range, values),
    },
    {
      name: "clear_range",
      description: `Clear the contents of every cell in an A1 range (formatting stays). Undoable. At most ${MAX_CELLS} cells per call.`,
      inputSchema: {
        type: "object",
        properties: { sheet: sheetArg, range: { type: "string", description: 'A1 range, e.g. "A1:D20".' } },
        required: ["range"],
      },
      readOnly: false,
      destructive: true,
      handler: ({ sheet, range }) => ai.clearRange(sheet, range),
    },
    {
      name: "add_sheet",
      description:
        'Add an empty sheet at the end of the workbook. Names must be unique; use letters, digits and "_" (no spaces) ' +
        "if formulas on other sheets will refer to it.",
      inputSchema: {
        type: "object",
        properties: { name: { type: "string", description: 'New sheet name. Default "Sheet <n>".' } },
      },
      readOnly: false,
      destructive: false,
      handler: ({ name }) => ai.addSheet(name),
    },
    {
      name: "rename_sheet",
      description: "Rename a sheet. Formulas on other sheets that use the old name are not updated.",
      inputSchema: {
        type: "object",
        properties: {
          sheet: { type: "string", description: "Current sheet name." },
          new_name: { type: "string", description: "New, unique sheet name." },
        },
        required: ["sheet", "new_name"],
      },
      readOnly: false,
      destructive: false,
      handler: ({ sheet, new_name }) => ai.renameSheet(sheet, new_name),
    },
  ];
}

/** Room for the relay's envelope around the result */
const REMOTE_RESULT_BYTES = RUNTIME_LIMITS.maxResultBytes - 512;

/** The sheet tools for a remote assistant. The relay passes on a thrown error only as "tool_failed", so the
 *  tools' instructions come back as an { error } result instead, as does a result too large to carry. */
export function remoteSheetTools(ai: SpreadsheetState["ai"]): RuntimeTool[] {
  return sheetTools(ai).map((t) => ({
    ...t,
    handler: async (args, { signal }) => {
      if (signal.aborted) return { error: "Stopped before it ran." };
      try {
        const result = await t.handler(args);
        if (new TextEncoder().encode(JSON.stringify(result ?? null)).length > REMOTE_RESULT_BYTES) {
          return { error: "The result is larger than a remote connection carries (about 12 KB). Read a smaller range, a few hundred cells at a time." };
        }
        return result;
      } catch (e) {
        return { error: e instanceof Error ? e.message : String(e) };
      }
    },
  }));
}

function loadAllowed(): boolean {
  try { return localStorage.getItem(STORAGE_KEY) === "1"; } catch { return false; }
}

export type RemoteStatus = RuntimeStatus | "off";

/** "Allow AI access" toggle: offers the sheet tools to the FreeAppStore desktop app while on, and to a
 *  remote assistant through mcp.freeappstore.online once the user explicitly connects (never on load). */
export function useAiAccess(ai: SpreadsheetState["ai"]) {
  const [allowed, setAllowed] = useState(loadAllowed);
  const [status, setStatus] = useState<BridgeStatus>("off");
  const bridgeRef = useRef<ToolBridge | null>(null);
  const [signedIn, setSignedIn] = useState(() => !!fas.auth.user);
  const [remote, setRemote] = useState<RemoteStatus>("off");
  const [remoteError, setRemoteError] = useState<string | null>(null);
  const sessionRef = useRef<RuntimeSession | null>(null);

  // The bridge is created on the first switch-on and kept; `ai` is stable.
  useEffect(() => {
    try { localStorage.setItem(STORAGE_KEY, allowed ? "1" : "0"); } catch { /* ignore */ }
    if (!allowed) {
      bridgeRef.current?.setEnabled(false);
      sessionRef.current?.stop();
      return;
    }
    if (bridgeRef.current) bridgeRef.current.setEnabled(true);
    else bridgeRef.current = exposeTools({ appId: "spreadsheet", tools: sheetTools(ai).map((t): AppTool => ({ ...t, inputSchema: { ...t.inputSchema } })), onStatus: setStatus });
  }, [allowed, ai]);

  useEffect(() => fas.auth.onChange((user) => setSignedIn(!!user)), []);

  useEffect(() => () => {
    bridgeRef.current?.close();
    bridgeRef.current = null;
    sessionRef.current?.stop();
  }, []);

  const connectRemote = useCallback(() => {
    if (!fas.auth.user) {
      fas.auth.signIn();
      return;
    }
    sessionRef.current?.stop();
    setRemoteError(null);
    try {
      const session = fas.runtime.expose({
        label: /Mobi|Android|iPhone|iPad/i.test(navigator.userAgent) ? "My phone" : "My browser",
        tools: remoteSheetTools(ai),
        onStatus: (s) => {
          if (sessionRef.current !== session) return;
          setRemote(s);
          if (s === "closed" || s === "error") setRemoteError(session.error?.code ?? null);
        },
      });
      sessionRef.current = session;
      setRemote(session.status);
    } catch (e) {
      setRemote("error");
      setRemoteError((e as { code?: string }).code ?? "unavailable");
    }
  }, [ai]);

  const stopRemote = useCallback(() => {
    const session = sessionRef.current;
    sessionRef.current = null;
    session?.stop();
    setRemote("off");
    setRemoteError(null);
  }, []);

  return { allowed, setAllowed, status, signedIn, remote, remoteError, connectRemote, stopRemote };
}
