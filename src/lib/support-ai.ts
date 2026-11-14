import { createServerFn } from "@tanstack/react-start";
import { getRequest } from "@tanstack/react-start/server";
import { z } from "zod";
import { requireSupabaseAuth } from "@/integrations/supabase/auth-middleware";

export const supportAiInput = z
  .object({
    topic: z.enum(["daily", "monthly", "doctor", "planned", "avg", "mrep"]).optional(),
    language: z.enum(["english", "urdu", "romanUrdu"]).optional(),
    messages: z
      .array(
        z.object({
          role: z.enum(["user", "assistant"]),
          content: z.string().trim().min(1).max(2000),
        }),
      )
      .min(1)
      .max(8),
  })
  .refine(
    (input) => input.messages.at(-1)?.role === "user",
    "The last message must be from the customer.",
  );

export const askSupportAi = createServerFn({ method: "POST" })
  .middleware([requireSupabaseAuth])
  .validator(supportAiInput)
  .handler(async ({ data, context }) => {
    const { streamSupportAiReply } = await import("./support-ai.server");
    const result = await streamSupportAiReply(data.messages, {
      apiKey: process.env.GROQ_API_KEY,
      model: process.env.GROQ_SUPPORT_MODEL,
      userId: context.userId,
      topic: data.topic,
      language: data.language,
      signal: getRequest().signal,
    });
    const headers = new Headers({
      "Cache-Control": "no-store, private",
      "X-Content-Type-Options": "nosniff",
    });
    if (result.status !== "ready") {
      headers.set("Content-Type", "application/json");
      return new Response(JSON.stringify(result), { headers });
    }
    headers.set("Content-Type", "text/plain; charset=utf-8");
    headers.set("X-Support-Source", result.source);
    headers.set("X-Accel-Buffering", "no");
    return new Response(result.stream, { headers });
  });
