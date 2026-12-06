# WPS API probes

Throw-away pages that run many calls of WPS's object model inside a WPS task pane and report each result to the bridge log
(`PROBE <name> OK|FAIL <detail>`). They produced `docs/wps-api-matrix.md`. Use them again to measure a new area (Writer,
Presentation) or a new WPS build.

1. Start the bridge with `BRIDGE_DEV=1` (the report route `POST /addin/wps-report` exists only then), for example `npm run dev`.
2. Copy `probe*.js` and `probe.html` into `frontend/wps/` and set the URL passed to `CreateTaskPane` in `frontend/taskpane/wps/ribbon.ts` to
   `probe.html?set=3` (1, 2 or 3 picks the round). Register the add-in with `node scripts/wps-register.mjs --port <port>`.
3. Quit WPS completely, open a workbook, then press the Office Partner button. Read the lines from the bridge log.
4. Undo steps 2's file changes before committing.
