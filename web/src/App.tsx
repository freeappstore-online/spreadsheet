import { useEffect, useLayoutEffect, useRef } from "react";
import { useTheme } from "@freeappstore/sdk/hooks";
import { canFollowLink, ProfilePage, profileReturnHref, TEXT_SIZES, useCurrentLocation, useTextSize } from "@freeappstore/sdk/ui";
import { useSpreadsheet } from "./hooks/useSpreadsheet";
import { useAiAccess } from "./hooks/useAiAccess";
import { TopBar } from "./components/TopBar";
import { FormulaBar } from "./components/FormulaBar";
import { FormattingToolbar } from "./components/FormattingToolbar";
import { ColorPicker } from "./components/ColorPicker";
import { Grid } from "./components/Grid";
import { FindBar } from "./components/FindBar";
import { SheetTabs } from "./components/SheetTabs";
import { StatusBar } from "./components/StatusBar";
import { ContextMenu } from "./components/ContextMenu";
import { HelpDialog } from "./components/HelpDialog";
import { ConditionalFormatDialog } from "./components/ConditionalFormatDialog";
import { fas } from "./lib/fas";
import { AiAccess } from "./components/AiAccess";

export function App() {
  useTheme();
  const { size } = useTextSize();
  const scale = TEXT_SIZES.find((step) => step.value === size)?.scale;
  const s = useSpreadsheet(scale ? parseFloat(scale) / 100 : 1);
  const aiAccess = useAiAccess(s.ai);
  const [location, setLocation] = useCurrentLocation();
  const path = new URL(location, window.location.origin).pathname.replace(/\/+$/, "") || "/";
  const onSettings = path === "/settings" || path === "/profile";
  const settingsRef = useRef<HTMLElement>(null);
  const wasSettings = useRef(onSettings);
  const navigate = (href: string) => {
    window.history.pushState(null, "", href);
    setLocation(href);
  };

  useLayoutEffect(() => {
    if (path !== "/profile") return;
    const url = new URL(location, window.location.origin);
    url.pathname = "/settings";
    const href = url.pathname + url.search + url.hash;
    window.history.replaceState(window.history.state, "", href);
    setLocation(href);
  }, [location, path, setLocation]);

  useEffect(() => {
    document.title = onSettings ? "Settings — Spreadsheet" : "Spreadsheet";
    if (onSettings) {
      s.finishEditing();
      const heading = settingsRef.current?.querySelector("h1");
      (heading ?? settingsRef.current)?.focus({ preventScroll: true });
    } else if (wasSettings.current) {
      s.gridRef.current?.focus({ preventScroll: true });
    }
    wasSettings.current = onSettings;
    // Only route transitions move focus or finish a cell edit.
  }, [onSettings]);

  const closeHref = profileReturnHref(location);
  return (
    <div className="app-frame">
      {onSettings && (
        <>
          <header className="settings-header">
            <span className="wordmark">spreadsheet</span>
            <a href={closeHref} className="navbar-icon" aria-label="Back to spreadsheet" title="Back to spreadsheet" onClick={(event) => {
              if (!canFollowLink(event, closeHref)) return;
              event.preventDefault();
              navigate(closeHref);
            }}><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="m12 5-7 7 7 7M5 12h15" /></svg></a>
          </header>
          <main ref={settingsRef} className="settings-screen" tabIndex={-1}>
            <ProfilePage app={fas} appName="Spreadsheet" signIn about="A spreadsheet with multiple sheets, formulas, formatting, and CSV import and export. Your workbook stays in this browser; sign-in enables remote AI access.">
              <section className="settings-section" aria-labelledby="ai-settings-title">
                <h2 id="ai-settings-title">AI access</h2>
                <p>Choose whether an assistant can read and edit this workbook while the app is open.</p>
                <AiAccess {...aiAccess} />
              </section>
            </ProfilePage>
          </main>
        </>
      )}
      <div className="workbook-screen" style={{ display: onSettings ? "none" : "flex" }}>
        <TopBar s={s} aiAccess={aiAccess} location={location} onNavigate={navigate} />
        <FormulaBar s={s} />
        <FormattingToolbar s={s} />
        <ColorPicker s={s} />
        <Grid s={s} />
        {s.findBar.open && <FindBar s={s} />}
        <SheetTabs s={s} />
        <StatusBar s={s} />
        {s.contextMenu && <ContextMenu s={s} />}
        {s.showHelp && <HelpDialog s={s} />}
        {s.condFormatDialog && <ConditionalFormatDialog s={s} />}
      </div>
    </div>
  );
}

export default App;
