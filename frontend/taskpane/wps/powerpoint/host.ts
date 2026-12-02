import { PptToolInputSchemas } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import type { HostAdapter } from "../../host/types.js";
import { wpsApp } from "../api.js";
import { scriptTool } from "../script.js";
import { SHARED_TOOLS, wpsToolRunner, type Handler } from "../tool-runner.js";
import { addSlide, duplicateSlide, editSlideText, modifyPresentationStructure, moveSlide, setSlideNotes } from "./edit.js";
import { insertImage } from "./media.js";
import { presentation } from "./model.js";
import { getPptSelection, getPptSelectionLabel, getPresentationMetadata, listLayouts, listSlideShapes, readSlideNotes, readSlideText } from "./read.js";
import {
  alignShapes, groupShapes, insertSlideElement, removeSlideElement, setShapeAltText, setShapeZOrder, setSlideBackground, setSlideHyperlink, ungroupShapes, updateSlideShape,
} from "./shapes.js";
import { editSlideTable, insertSlideTable } from "./tables.js";
import { exportSlideImage, verifySlides, verifySlideVisual } from "./verify.js";

/**
 * `edit_slide_xml` rewrites a slide's OOXML: PowerPoint exports the slide as a one-slide file, the code changes its XML and the slide goes
 * back in its place. WPS Presentation has no such export or import, so the escape hatch here is `execute_office_js` (WPS script), which
 * reaches everything the VBA object model does.
 */
const editSlideXml: Handler = async () => {
  throw new ToolFailure("unsupported", "WPS Presentation cannot export a slide as .pptx to change its XML. Use the other slide tools (insert_slide_element, update_slide_shape, set_slide_background, ...), or execute_office_js, which runs WPS script against the presentation.");
};

/** The tools WPS Presentation runs, by name. The names and arguments are the PowerPoint tools': the model sees one catalog. */
const READ_TOOLS: Record<string, Handler> = {
  get_selection: getPptSelection,
  get_presentation_metadata: getPresentationMetadata,
  list_layouts: listLayouts,
  list_slide_shapes: listSlideShapes,
  read_slide_text: readSlideText,
  read_slide_notes: readSlideNotes,
  verify_slides: verifySlides,
  verify_slide_visual: verifySlideVisual,
  export_slide_image: exportSlideImage,
  ...SHARED_TOOLS,
};

/** Tools that change the presentation; the task pane lists their results as changes. */
const WRITE_TOOLS: Record<string, Handler> = {
  add_slide: addSlide,
  edit_slide_text: editSlideText,
  set_slide_notes: setSlideNotes,
  duplicate_slide: duplicateSlide,
  move_slide: moveSlide,
  modify_presentation_structure: modifyPresentationStructure,
  insert_slide_element: insertSlideElement,
  remove_slide_element: removeSlideElement,
  update_slide_shape: updateSlideShape,
  insert_slide_table: insertSlideTable,
  edit_slide_table: editSlideTable,
  set_slide_background: setSlideBackground,
  set_shape_alt_text: setShapeAltText,
  set_slide_hyperlink: setSlideHyperlink,
  set_shape_zorder: setShapeZOrder,
  group_shapes: groupShapes,
  ungroup_shapes: ungroupShapes,
  align_shapes: alignShapes,
  insert_image: insertImage,
  edit_slide_xml: editSlideXml,
  /** WPS script in place of Office.js: the code sees `Application`, `presentation` and `slide` (the one in view). */
  execute_office_js: scriptTool(["Application", "presentation", "slide"], () => [wpsApp(), presentation(), wpsApp().ActiveWindow?.View?.Slide ?? null]),
};

const TOOLS: Record<string, Handler> = { ...READ_TOOLS, ...WRITE_TOOLS };

export const wpsPowerPointHost: HostAdapter = {
  id: "powerpoint",
  app: "WPS Presentation",
  noun: "presentation",
  writeTools: new Set(Object.keys(WRITE_TOOLS)),
  tools: Object.keys(TOOLS),
  readsLocalFiles: true,
  execute: wpsToolRunner(TOOLS, PptToolInputSchemas),
  readName: async () => { try { return String(presentation().Name ?? "") || null; } catch { return null; } },
  readSelectionLabel: getPptSelectionLabel,
  hasSheets: false,
};
