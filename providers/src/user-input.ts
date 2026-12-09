import { UserInputRequestSchema, validateUserInputResponse, CANCELLED_USER_INPUT, type UserInputRequest } from "../../protocol/src/index.js";
import type { StartSessionContext } from "./types.js";

export type RequestUserInput = StartSessionContext["requestUserInput"];

export async function askProviderQuestions(request: UserInputRequest, ask: RequestUserInput, signal?: AbortSignal) {
  if (!ask || signal?.aborted) return CANCELLED_USER_INPUT;
  const parsed = UserInputRequestSchema.parse(request);
  const response = await ask(parsed, signal);
  return signal?.aborted ? CANCELLED_USER_INPUT : validateUserInputResponse(parsed, response);
}

export async function answerCodexQuestions(params: Record<string, any>, ask: RequestUserInput, signal?: AbortSignal) {
  const request = UserInputRequestSchema.parse({ questions: params.questions?.map((q: Record<string, any>) => ({
    ...q, options: q.options ?? [], allowFreeform: !q.options?.length || q.isOther === true,
  })) });
  const response = await askProviderQuestions(request, ask, signal);
  return { answers: Object.fromEntries(request.questions.map(q => [q.id, { answers: response.cancelled ? [] : response.answers[q.id] }])) };
}

export async function answerClaudeQuestion(input: Record<string, any>, ask: RequestUserInput, signal?: AbortSignal) {
  const request = UserInputRequestSchema.parse({ questions: input.questions?.map((q: Record<string, any>, i: number) => ({
    ...q, id: String(i), allowFreeform: true,
  })) });
  const response = await askProviderQuestions(request, ask, signal);
  if (response.cancelled) return { behavior: "deny", message: "The user cancelled the question. Do not assume an answer." };
  return { behavior: "allow", updatedInput: { ...input,
    answers: Object.fromEntries(request.questions.map(q => [q.question, response.answers[q.id]!.join(", ")])),
  } };
}

/** Antigravity's `ask_question` tool call as a pane question, or null when the input is not one. */
export function antigravityQuestions(input: unknown): UserInputRequest | null {
  const questions = (input as { questions?: unknown } | null)?.questions;
  if (!Array.isArray(questions) || !questions.length) return null;
  const parsed = UserInputRequestSchema.safeParse({ questions: questions.map((q: Record<string, any>, i: number) => ({
    id: String(i), question: q?.question, multiSelect: q?.is_multi_select === true, allowFreeform: true,
    options: Array.isArray(q?.options) ? q.options.map((label: unknown) => ({ label })) : [],
  })) });
  return parsed.success ? parsed.data : null;
}

/** The answers as the next message to the agent: Antigravity ends its turn after asking, so the reply is a new prompt. */
export function antigravityAnswerText(request: UserInputRequest, answers: Record<string, string[]>): string {
  return request.questions.map(q => `${q.question}\n→ ${(answers[q.id] ?? []).join(", ")}`).join("\n\n");
}
