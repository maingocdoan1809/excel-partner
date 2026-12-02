import type { HostId, ToolResult } from "../../../protocol/src/index.js";
import type { SelectionLabel } from "../ui/selection.js";

/** A cell range to show: on a named sheet, or the open one. */
export interface RangePlace { sheet?: string; address: string }

/**
 * What the task pane needs from the open file of one application (Excel, Word, PowerPoint) in one runtime (Office.js or WPS).
 * Everything host-specific sits behind this; what differs between the runtimes alone is `HostRuntime`.
 */
export interface HostAdapter {
  readonly id: HostId;
  /** Name of the application, for the interface ("Connected to Excel"). */
  readonly app: string;
  /** What the open file is called in the interface: workbook, document, presentation. */
  readonly noun: string;
  /** Tools that change the file. The Changes list shows their results. */
  readonly writeTools: ReadonlySet<string>;
  /** The tools `execute` can run. Left out: every tool of the host. Sent to the bridge so the model is offered no more than that. */
  readonly tools?: readonly string[];
  /** The application opens a file by path and writes one on request, so the bridge hands it pictures and workbooks as files (see `ClientInfo.localFiles`). */
  readonly readsLocalFiles?: boolean;
  /** Run one tool request in the open file. Arguments were validated by the bridge. */
  execute(tool: string, args: unknown, signal?: AbortSignal): Promise<ToolResult>;
  /** The name the open file has now, or null when the application cannot say. */
  readName(): Promise<string | null>;
  /** Short text for the selection chip. Throws when the selection cannot be identified. */
  readSelectionLabel(): Promise<{ label: string; title: string }>;
  /** Excel only: sheets, cell links, shape-selection events and cross-file features. */
  readonly hasSheets: boolean;
  /** The testing tools (a test-case sheet, results written back into it) work in this host. */
  readonly supportsTesting?: boolean;
  /** Spreadsheets: the sheet names, in order. */
  readSheetNames?(): Promise<string[]>;
  /** Spreadsheets: activate the sheet and select the range. Throws with a sentence for the person when it cannot. */
  selectRange?(place: RangePlace): Promise<void>;
  /** Spreadsheets: report when a shape gets selected (events the selection change event does not cover). Returns what to call to refresh or stop. */
  watchShapeSelection?(options: { onSelection(): void; onActivated?(value: SelectionLabel): void; onError(error: unknown): void }): { refresh(): Promise<unknown>; stop(): Promise<unknown> };
  /** Runs once at start: undo what a pane that stopped mid-write may have left behind. */
  recover?(): Promise<void>;
}
