/* Office Partner for WPS Office: ribbon entry. WPS loads this page (index.html) and ribbon.xml from the add-in URL, then calls the
 * global callbacks named in ribbon.xml. The task pane is the same web page as in Microsoft Office, served by the same bridge; the
 * `runtime=wps` query makes the bridge leave Office.js out of it. */
var PANE_KEY = "office_partner_pane_id";
var PANE_PAGE = "../taskpane/index.html?runtime=wps";

function paneUrl() {
  return location.href.replace(/[^/]*([?#].*)?$/, "") + PANE_PAGE;
}

function OnAddinLoad(ribbonUI) {
  window.Application.ribbonUI = ribbonUI;
  return true;
}

function GetImage() {
  return "../assets/icon-32.png";
}

/** Show the pane, creating it the first time; the button hides it again. */
function togglePane() {
  var app = window.Application;
  var id = app.PluginStorage.getItem(PANE_KEY);
  var pane = id ? app.GetTaskPane(id) : null;
  if (!pane) {
    pane = app.CreateTaskPane(paneUrl());
    app.PluginStorage.setItem(PANE_KEY, pane.ID);
    pane.DockPosition = app.Enum && app.Enum.msoCTPDockPositionRight ? app.Enum.msoCTPDockPositionRight : 2;
    pane.Visible = true;
    return;
  }
  pane.Visible = !pane.Visible;
}

function OnAction(control) {
  if (control.Id === "opOpenPane") togglePane();
  return true;
}
