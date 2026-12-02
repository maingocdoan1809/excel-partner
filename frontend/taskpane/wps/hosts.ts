import type { HostId } from "../../../protocol/src/index.js";
import type { HostAdapter } from "../host/types.js";
import { wpsExcelHost } from "./excel/host.js";
import { wpsPowerPointHost } from "./powerpoint/host.js";
import { wpsWordHost } from "./word/host.js";

const HOSTS: Record<HostId, HostAdapter> = { excel: wpsExcelHost, word: wpsWordHost, powerpoint: wpsPowerPointHost };

/** The adapter of one application when it runs in WPS. */
export function wpsHostFor(id: HostId): HostAdapter {
  return HOSTS[id];
}
