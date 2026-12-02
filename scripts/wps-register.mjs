/**
 * Registers (or removes) the Office Partner add-in in WPS Office for a bridge on a given port: for trying a working copy
 * (`npm run dev` picks 8777 while the installed bridge runs). The installed product does this itself in `office-partner setup`.
 *
 *   node scripts/wps-register.mjs --port 8777     register against https://localhost:8777/addin/wps/
 *   node scripts/wps-register.mjs --remove        remove it again
 *
 * WPS reads publish.xml when it starts, so quit WPS fully before and start it again after.
 */
import { registerWps, unregisterWps } from "../bin/wps-addin.mjs";

const arg = (flag) => { const i = process.argv.indexOf(flag); return i > 0 ? process.argv[i + 1] : undefined; };

if (process.argv.includes("--remove")) {
  const result = unregisterWps();
  console.log(result.skipped ? `Left ${result.file} alone: it has entries this tool does not understand.` : `${result.changed ? "Removed" : "Nothing to remove in"} ${result.file}.`);
} else {
  const port = Number(arg("--port") ?? 8765);
  if (!Number.isInteger(port) || port < 1 || port > 65535) { console.error("Choose a port from 1 to 65535."); process.exit(1); }
  const result = registerWps({ origin: `https://localhost:${port}` });
  console.log(result.skipped ? `Left ${result.file} alone: it has entries this tool does not understand.` : `${result.changed ? "Registered" : "Already registered"} in ${result.file}. Restart WPS.`);
}
