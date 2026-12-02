import { boot } from "./chat/boot.js";
import { activeRuntime } from "./host/runtime.js";

// Excel, Word and PowerPoint, in Office and in WPS, share this pane; everything the pane does starts in chat/boot.ts.
activeRuntime().whenReady((host) => boot(String(host)));
