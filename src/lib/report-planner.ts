import { createServerFn } from "@tanstack/react-start";
import { getRequest, setResponseHeader } from "@tanstack/react-start/server";
import { z } from "zod";
import { requireSupabaseAuth } from "@/integrations/supabase/auth-middleware";
import {
  reportMetadataSchema,
  reportPlanSchema,
  reportProposalSchema,
  validateReportPlan,
} from "./dynamic-report-plan";

export const reportPlannerInput = z
  .object({
    metadata: reportMetadataSchema,
    currentPlan: reportPlanSchema.nullable().optional(),
    messages: z
      .array(
        z
          .object({
            role: z.enum(["user", "assistant"]),
            content: z.string().trim().min(1).max(2000),
          })
          .strict(),
      )
      .min(1)
      .max(6),
  })
  .strict()
  .refine(
    (input) => input.messages.at(-1)?.role === "user",
    "The last message must be a reporting request.",
  )
  .refine(
    (input) => new TextEncoder().encode(JSON.stringify(input)).byteLength <= 24_000,
    "The report request is too large.",
  );

export const planCustomReport = createServerFn({ method: "POST" })
  .middleware([requireSupabaseAuth])
  .validator(reportPlannerInput)
  .handler(async ({ data, context }) => {
    setResponseHeader("Cache-Control", "no-store, private");
    if (data.currentPlan) validateReportPlan(data.currentPlan, data.metadata);
    const { streamSupportAiReply } = await import("./support-ai.server");
    const reply = await streamSupportAiReply(data.messages, {
      apiKey: process.env.GROQ_API_KEY,
      model: process.env.GROQ_REPORT_MODEL,
      userId: context.userId,
      signal: getRequest().signal,
      reportPlanning: { metadata: data.metadata, currentPlan: data.currentPlan },
    });
    if (reply.status !== "ready")
      return { status: reply.status, retryAfterSeconds: reply.retryAfterSeconds };
    try {
      const proposal = reportProposalSchema.parse(
        JSON.parse(await new Response(reply.stream).text()),
      );
      return {
        status: "ready" as const,
        proposal: {
          ...proposal,
          plan: proposal.plan ? validateReportPlan(proposal.plan, data.metadata) : null,
        },
        source: reply.source,
      };
    } catch {
      return { status: "invalid-plan" as const };
    }
  });
