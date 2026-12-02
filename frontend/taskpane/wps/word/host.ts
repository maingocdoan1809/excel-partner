import { WordToolInputSchemas } from "../../../../protocol/src/index.js";
import type { HostAdapter } from "../../host/types.js";
import { wpsApp } from "../api.js";
import { scriptTool } from "../script.js";
import { SHARED_TOOLS, wpsToolRunner, type Handler } from "../tool-runner.js";
import { editDocParagraphs, editDocText } from "./edit.js";
import { applyStyle, manageHeadersFooters, setPageLayout } from "./layout.js";
import { collapseBlankParagraphs, editDocList } from "./lists.js";
import { document } from "./model.js";
import { insertImage, manageContentControls, manageDocPictures } from "./objects.js";
import { proposeDocEdits } from "./proposal.js";
import { getDocOutline, getWordSelection, getWordSelectionLabel, readDocSection, searchDocText } from "./read.js";
import { insertBookmark, insertField, insertFootnote, insertHyperlink, insertToc, updateFields, updateToc } from "./references.js";
import { acceptRejectChanges, addComment, readComments, readTrackedChanges, replyComment, resolveComment, setTrackChanges } from "./review.js";
import { editTable, insertTable } from "./tables.js";

/** The tools WPS Writer runs, by name. The names and arguments are the Word tools': the model sees one catalog. */
const READ_TOOLS: Record<string, Handler> = {
  get_selection: getWordSelection,
  get_doc_outline: getDocOutline,
  read_doc_section: readDocSection,
  search_doc_text: searchDocText,
  read_comments: readComments,
  read_tracked_changes: readTrackedChanges,
  ...SHARED_TOOLS,
};

/** Tools that change the document; the task pane lists their results as changes. */
const WRITE_TOOLS: Record<string, Handler> = {
  edit_doc_text: editDocText,
  edit_doc_paragraphs: editDocParagraphs,
  edit_doc_list: editDocList,
  collapse_blank_paragraphs: collapseBlankParagraphs,
  propose_doc_edits: proposeDocEdits,
  add_comment: addComment,
  reply_comment: replyComment,
  resolve_comment: resolveComment,
  accept_reject_changes: acceptRejectChanges,
  set_track_changes: setTrackChanges,
  apply_style: applyStyle,
  insert_table: insertTable,
  edit_table: editTable,
  manage_content_controls: manageContentControls,
  manage_doc_pictures: manageDocPictures,
  insert_field: insertField,
  update_fields: updateFields,
  insert_toc: insertToc,
  update_toc: updateToc,
  insert_hyperlink: insertHyperlink,
  insert_bookmark: insertBookmark,
  manage_headers_footers: manageHeadersFooters,
  insert_footnote: insertFootnote,
  set_page_layout: setPageLayout,
  insert_image: insertImage,
  /** WPS script in place of Office.js: the code sees `Application`, `document` and `selection`. */
  execute_office_js: scriptTool(["Application", "document", "selection"], () => [wpsApp(), document(), wpsApp().Selection]),
};

const TOOLS: Record<string, Handler> = { ...READ_TOOLS, ...WRITE_TOOLS };

export const wpsWordHost: HostAdapter = {
  id: "word",
  app: "WPS Writer",
  noun: "document",
  writeTools: new Set(Object.keys(WRITE_TOOLS)),
  tools: Object.keys(TOOLS),
  readsLocalFiles: true,
  execute: wpsToolRunner(TOOLS, WordToolInputSchemas),
  readName: async () => { try { return String(document().Name ?? "") || null; } catch { return null; } },
  readSelectionLabel: getWordSelectionLabel,
  hasSheets: false,
};
