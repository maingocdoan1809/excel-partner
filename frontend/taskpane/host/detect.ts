import type { HostId } from "../../../protocol/src/index.js";
import { activeRuntime } from "./runtime.js";

/** Which application this task pane runs in, according to the runtime (Office.js or WPS) of the page. */
export function detectHost(): HostId {
  return activeRuntime().detectHost();
}
