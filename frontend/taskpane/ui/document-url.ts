import { activeRuntime } from "../host/runtime.js";

/** The open file's url when the application already reports it, else the last one found by `currentDocumentUrl`; "" for a file that is not saved. */
export function knownDocumentUrl(): string {
  return activeRuntime().documentUrl();
}

/** The open file's url; asks the application for the file properties when the url is not at hand yet. "" for a file that is not saved. */
export function currentDocumentUrl(): Promise<string> {
  return activeRuntime().fetchDocumentUrl();
}
