import { activeWpsDocument, attempt, openWpsDocumentKeys, wpsApp, wpsDocumentKey, wpsHost, type WpsObject } from "./api.js";

const panes = new Set<{ document: WpsObject; pane: WpsObject; id: number }>();
let closeCheck: number | undefined;

function removeClosedPanes(): void {
  const open = openWpsDocumentKeys(wpsHost());
  if (!open) return;
  for (const entry of panes) {
    if (open.has(wpsDocumentKey(entry.document))) continue;
    panes.delete(entry);
    attempt(() => entry.pane.Delete(), undefined);
  }
  if (panes.size === 0) {
    window.clearInterval(closeCheck);
    closeCheck = undefined;
  }
}

function togglePane(): void {
  const app = wpsApp();
  const document = attempt(() => activeWpsDocument(wpsHost(app), app), null);
  const key = wpsDocumentKey(document);
  if (!key) return;

  removeClosedPanes();
  for (const entry of panes) {
    if (wpsDocumentKey(entry.document) !== key) continue;
    const pane = attempt(() => app.GetTaskPane(entry.id), null);
    if (pane) {
      pane.Visible = !pane.Visible;
      return;
    }
    panes.delete(entry);
    break;
  }

  const url = new URL("../taskpane/index.html?runtime=wps", window.location.href);
  // A fragment stays in the WebView and identifies the file even if the user changes tabs before it boots.
  url.hash = new URLSearchParams({ wpsDocument: key }).toString();
  const pane = app.CreateTaskPane(url.href);
  if (!pane) return;
  pane.DockPosition = app.Enum?.msoCTPDockPositionRight || 2;
  pane.Visible = true;
  panes.add({ document, pane, id: pane.ID });
  // Closing can be cancelled by WPS's save dialog. Check the collection after the close actually happens.
  closeCheck ??= window.setInterval(removeClosedPanes, 2_000);
}

// WPS invokes these globals by name from ribbon.xml.
Object.assign(window, {
  OnAddinLoad(ribbonUI: unknown) {
    wpsApp().ribbonUI = ribbonUI;
    return true;
  },
  GetImage: () => "../assets/icon-32.png",
  OnAction(control: { Id: string }) {
    if (control.Id === "opOpenPane") togglePane();
    return true;
  },
});
