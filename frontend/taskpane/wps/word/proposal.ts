import type { ProposeDocEditsInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { stageProposal, type ProposalHost } from "../../executor/word/proposal.js";
import { editDocText } from "./edit.js";
import { loadParagraphs } from "./model.js";
import { findMatches } from "./search.js";

/** Writer: count with the paragraph search the other WPS tools use, and write each accepted edit through `edit_doc_text`, which searches again. */
const host: ProposalHost = {
  count: (edits) => {
    const paragraphs = loadParagraphs({ structure: false });
    return edits.map((edit) => findMatches(paragraphs, edit.old_text, { matchCase: edit.match_case ?? true }).length);
  },
  async apply(chosen) {
    const applied: number[] = [];
    const notFound: Array<{ index: number; message: string }> = [];
    for (const { index, edit, text } of chosen) {
      try {
        await editDocText({ old_text: edit.old_text, new_text: text, match_case: edit.match_case ?? true, occurrence: edit.occurrence ?? 1, all: false });
        applied.push(index);
      } catch (error) {
        if (error instanceof ToolFailure && (error.code === "range_not_found" || error.code === "invalid_arguments")) notFound.push({ index, message: error.message });
        else return { applied, notFound, failure: { index, message: error instanceof Error ? error.message : String(error) } };
      }
    }
    return { applied, notFound };
  },
};

/** `propose_doc_edits`: the review card is the pane's, shared with Word; nothing is written until the person accepts. */
export const proposeDocEdits = (input: ProposeDocEditsInput, signal?: AbortSignal): Promise<unknown> => stageProposal(input, host, signal);
