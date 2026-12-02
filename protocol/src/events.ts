import { z } from "zod";
import { ProviderIdSchema } from "./providers.js";
import { ProviderOptionSchema } from "./provider-options.js";
import { TokenUsageSchema } from "./usage.js";

/** Why a turn ended. */
export const TurnFinishReasonSchema = z.enum(["completed", "cancelled", "error"]);

/**
 * Provider output normalised by every adapter so the task pane never has to
 * understand a CLI-specific stream format.
 */
export const ProviderEventSchema = z.discriminatedUnion("type", [
  z.object({
    type: z.literal("followup_status"),
    requestId: z.string(),
    id: z.string(),
    state: z.enum(["pending", "delivered", "next_turn", "rejected"]),
    message: z.string().optional(),
  }),
  z.object({
    type: z.literal("session_info"),
    requestId: z.string(),
    provider: ProviderIdSchema,
    providerSessionId: z.string().min(1).max(128),
    title: z.string().max(200).optional(),
  }),
  z.object({
    type: z.literal("usage_update"),
    requestId: z.string(),
    /** Cumulative snapshot for this turn, replacing earlier snapshots. */
    usage: TokenUsageSchema,
  }),
  z.object({
    /** The provider CLI is being opened for this request; `turn_started` follows once it is ready. */
    type: z.literal("session_starting"),
    requestId: z.string(),
  }),
  z.object({
    type: z.literal("provider_progress"),
    requestId: z.string(),
    state: z.enum(["waiting", "retrying"]),
    message: z.string().max(300),
  }),
  z.object({
    /** What the CLI offers to change for this session (a mode, for example), as it reports it at the start of a turn and after a change. */
    type: z.literal("provider_options"),
    requestId: z.string(),
    options: z.array(ProviderOptionSchema).max(20),
  }),
  z.object({
    type: z.literal("turn_started"),
    requestId: z.string(),
  }),
  z.object({
    /** What the model reasons before answering (full text or the provider's summary of it), shown while the turn runs. */
    type: z.literal("thinking_delta"),
    requestId: z.string(),
    text: z.string(),
  }),
  z.object({
    type: z.literal("message_delta"),
    requestId: z.string(),
    text: z.string(),
  }),
  z.object({
    type: z.literal("message_completed"),
    requestId: z.string(),
    text: z.string(),
  }),
  z.object({
    type: z.literal("tool_started"),
    requestId: z.string(),
    callId: z.string(),
    tool: z.string(),
    args: z.unknown(),
    /** The call that runs this one (a sub-agent's tool call names the agent's own call). Absent for the main agent. */
    parentCallId: z.string().optional(),
    /** This call is a sub-agent: the calls that name it as their parent are its work. */
    kind: z.literal("agent").optional(),
  }),
  z.object({
    type: z.literal("tool_finished"),
    requestId: z.string(),
    callId: z.string(),
    tool: z.string(),
    ok: z.boolean(),
    error: z.string().nullable(),
    /** What a sub-agent (`kind: "agent"`) reported when it finished, shortened. */
    summary: z.string().max(2000).optional(),
  }),
  z.object({
    type: z.literal("turn_finished"),
    requestId: z.string(),
    reason: TurnFinishReasonSchema,
  }),
  z.object({
    type: z.literal("error"),
    requestId: z.string().nullable(),
    code: z.string(),
    message: z.string(),
  }),
]);
export type ProviderEvent = z.infer<typeof ProviderEventSchema>;
