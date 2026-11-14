import {
  REPORT_PLANNING_INSTRUCTIONS,
  reportPlanningContext,
  validReportProposal,
} from "./report-planner.server.ts";
import type { ReportMetadata, ReportPlan } from "./dynamic-report-plan.ts";
import {
  compactSupportContext,
  type SupportAiMessage,
  type SupportTopic,
} from "./support-ai-context.ts";
import {
  selectSupportKnowledge,
  SUPPORT_AI_INSTRUCTIONS,
  SUPPORT_PROMPT_VERSION,
} from "./support-ai-knowledge.server.ts";

export { SUPPORT_AI_INSTRUCTIONS } from "./support-ai-knowledge.server.ts";
export type { SupportAiMessage } from "./support-ai-context.ts";

export const DEFAULT_SUPPORT_MODEL = "openai/gpt-oss-20b";
export const SUPPORT_CACHE_TTL_MS = 5 * 60_000;
const encoder = new TextEncoder();
type Failure = {
  status: "not-configured" | "unavailable" | "rate-limited";
  retryAfterSeconds?: number;
};
export type SupportAiStreamResult =
  | Failure
  | { status: "ready"; stream: ReadableStream<Uint8Array>; source: "groq" | "cache" | "coalesced" };
type RequestOptions = {
  apiKey?: string;
  model?: string;
  userId?: string;
  signal?: AbortSignal;
  topic?: SupportTopic;
  reportPlanning?: { metadata: ReportMetadata; currentPlan?: ReportPlan | null };
  language?: "english" | "urdu" | "romanUrdu";
};
type CacheEntry = { text: string; expiresAt: number };
type Job = { subscribe: (signal?: AbortSignal) => ReadableStream<Uint8Array> };

function textStream(text: string): ReadableStream<Uint8Array> {
  return new ReadableStream({
    start(controller) {
      controller.enqueue(encoder.encode(text));
      controller.close();
    },
  });
}

async function digest(text: string): Promise<string> {
  const hash = await crypto.subtle.digest("SHA-256", encoder.encode(text));
  return Array.from(new Uint8Array(hash), (byte) => byte.toString(16).padStart(2, "0")).join("");
}

export function createSupportAiService(
  settings: {
    fetchImpl?: typeof fetch;
    now?: () => number;
    cacheTtlMs?: number;
    maxCacheEntries?: number;
    maxConcurrent?: number;
    requestsPerUserPerMinute?: number;
    requestsPerMinute?: number;
  } = {},
) {
  const now = settings.now ?? Date.now;
  const cache = new Map<string, CacheEntry>();
  const inflight = new Map<string, { promise: Promise<Job | Failure>; readers: number }>();
  const users = new Map<string, { started: number; count: number }>();
  const activeUsers = new Map<string, number>();
  let active = 0;
  let cooldownUntil = 0;
  let windowStart = now();
  let windowCount = 0;

  function prune() {
    for (const [key, entry] of cache) if (entry.expiresAt <= now()) cache.delete(key);
    for (const [key, entry] of users) if (entry.started + 60_000 <= now()) users.delete(key);
  }
  function remember(key: string, text: string) {
    prune();
    cache.delete(key);
    cache.set(key, { text, expiresAt: now() + (settings.cacheTtlMs ?? SUPPORT_CACHE_TTL_MS) });
    while (cache.size > (settings.maxCacheEntries ?? 100)) cache.delete(cache.keys().next().value!);
  }
  function permit(user: string): boolean {
    if (now() - windowStart >= 60_000) {
      windowStart = now();
      windowCount = 0;
    }
    const entry = users.get(user) ?? { started: now(), count: 0 };
    if (
      entry.count >= (settings.requestsPerUserPerMinute ?? 8) ||
      windowCount >= (settings.requestsPerMinute ?? 20)
    )
      return false;
    entry.count++;
    windowCount++;
    users.set(user, entry);
    while (users.size > 500) users.delete(users.keys().next().value!);
    return true;
  }

  function createJob(
    response: Response,
    key: string,
    user: string,
    abort: AbortController,
    timeout: ReturnType<typeof setTimeout>,
    validateReply?: (text: string) => boolean,
  ): Job {
    let text = "";
    let ended = false;
    let failed = false;
    const listeners = new Set<ReadableStreamDefaultController<Uint8Array>>();
    const cleanups = new Map<ReadableStreamDefaultController<Uint8Array>, () => void>();
    const release = () => {
      clearTimeout(timeout);
      inflight.delete(key);
      active--;
      activeUsers.delete(user);
      for (const cleanup of cleanups.values()) cleanup();
      cleanups.clear();
    };
    const emit = (delta: string) => {
      if (encoder.encode(text + delta).byteLength > 12_000)
        throw new Error("Output budget exceeded");
      text += delta;
      for (const listener of listeners) listener.enqueue(encoder.encode(delta));
    };
    const finish = (success: boolean) => {
      if (ended) return;
      ended = true;
      failed = !success || !text.trim() || Boolean(validateReply && !validateReply(text));
      if (!failed) remember(key, text);
      for (const listener of listeners) {
        if (failed) listener.error(new Error("Support response interrupted"));
        else listener.close();
      }
      listeners.clear();
      release();
    };

    // Read Groq SSE incrementally. Only display content deltas; never forward reasoning.
    void (async () => {
      const reader = response.body!.getReader();
      const decoder = new TextDecoder();
      let buffer = "";
      let finishReason: string | undefined;
      let doneEvent = false;
      const line = (value: string) => {
        if (!value.startsWith("data:")) return;
        const data = value.slice(5).trim();
        if (data === "[DONE]") {
          doneEvent = true;
          return;
        }
        if (!data) return;
        const event = JSON.parse(data) as {
          error?: unknown;
          choices?: { delta?: { content?: string }; finish_reason?: string | null }[];
        };
        if (event.error) throw new Error("Provider stream failed");
        const choice = event.choices?.[0];
        if (typeof choice?.delta?.content === "string") emit(choice.delta.content);
        if (choice?.finish_reason) finishReason = choice.finish_reason;
      };
      try {
        while (true) {
          const chunk = await reader.read();
          if (chunk.done) break;
          buffer += decoder.decode(chunk.value, { stream: true });
          if (buffer.length > 64_000) throw new Error("Invalid event size");
          let newline: number;
          while ((newline = buffer.indexOf("\n")) >= 0) {
            line(buffer.slice(0, newline).replace(/\r$/, ""));
            buffer = buffer.slice(newline + 1);
          }
          if (doneEvent) break;
        }
        buffer += decoder.decode();
        if (buffer.trim()) line(buffer.replace(/\r$/, ""));
        // A length-limited or abruptly disconnected answer must never enter the cache.
        finish(finishReason === "stop");
      } catch {
        finish(false);
      } finally {
        await reader.cancel().catch(() => {});
        reader.releaseLock();
      }
    })();

    return {
      subscribe(signal) {
        let controller: ReadableStreamDefaultController<Uint8Array>;
        const detach = () => {
          if (!controller) return;
          listeners.delete(controller);
          cleanups.get(controller)?.();
          cleanups.delete(controller);
          if (!ended && !listeners.size) abort.abort();
        };
        return new ReadableStream<Uint8Array>({
          start(value) {
            controller = value;
            if (signal?.aborted) {
              controller.error(new Error("Request cancelled"));
              detach();
              return;
            }
            if (text) controller.enqueue(encoder.encode(text));
            if (ended) {
              if (failed) controller.error(new Error("Support response interrupted"));
              else controller.close();
              return;
            }
            listeners.add(controller);
            const cancel = () => {
              controller.error(new Error("Request cancelled"));
              detach();
            };
            signal?.addEventListener("abort", cancel, { once: true });
            cleanups.set(controller, () => signal?.removeEventListener("abort", cancel));
          },
          cancel() {
            detach();
          },
        });
      },
    };
  }

  async function streamReply(
    input: SupportAiMessage[],
    options: RequestOptions,
  ): Promise<SupportAiStreamResult> {
    if (!options.apiKey?.trim()) return { status: "not-configured" };
    if (!options.userId || options.signal?.aborted) return { status: "unavailable" };
    const messages = compactSupportContext(input);
    if (!messages.length || messages.at(-1)?.role !== "user") return { status: "unavailable" };
    const model =
      options.model?.trim() ||
      (options.reportPlanning ? "openai/gpt-oss-120b" : DEFAULT_SUPPORT_MODEL);
    const prompt = options.reportPlanning
      ? [
          { role: "system", content: REPORT_PLANNING_INSTRUCTIONS },
          {
            role: "system",
            content: reportPlanningContext(
              options.reportPlanning.metadata,
              options.reportPlanning.currentPlan,
            ),
          },
          ...messages,
        ]
      : [
          { role: "system", content: SUPPORT_AI_INSTRUCTIONS },
          {
            role: "system",
            content:
              "Preferred reply language: " +
              (options.language ?? "english") +
              "\n" +
              selectSupportKnowledge(messages, options.topic),
          },
          ...messages,
        ];
    // Full context, account, model, knowledge version and credential all affect the exact key.
    // Neither plaintext questions nor the key are retained in cache keys or logs.
    const key = await digest(
      JSON.stringify([
        options.userId,
        options.apiKey.trim(),
        model,
        SUPPORT_PROMPT_VERSION,
        prompt,
      ]),
    );
    prune();
    const saved = cache.get(key);
    if (saved) {
      cache.delete(key);
      cache.set(key, saved); // LRU, without extending absolute TTL.
      return { status: "ready", source: "cache", stream: textStream(saved.text) };
    }
    const existing = inflight.get(key);
    if (existing) {
      if (existing.readers >= 4) return { status: "rate-limited", retryAfterSeconds: 2 };
      existing.readers++;
      const job = await existing.promise;
      return "status" in job
        ? job
        : { status: "ready", source: "coalesced", stream: job.subscribe(options.signal) };
    }
    if (now() < cooldownUntil)
      return {
        status: "rate-limited",
        retryAfterSeconds: Math.max(1, Math.ceil((cooldownUntil - now()) / 1000)),
      };
    if (active >= (settings.maxConcurrent ?? 2) || activeUsers.has(options.userId))
      return { status: "rate-limited", retryAfterSeconds: 2 };
    if (!permit(options.userId)) return { status: "rate-limited", retryAfterSeconds: 60 };
    active++;
    activeUsers.set(options.userId, 1);
    const abort = new AbortController();
    const timeout = setTimeout(() => abort.abort(), 15_000);
    const promise: Promise<Job | Failure> = (async () => {
      try {
        const response = await (settings.fetchImpl ?? fetch)(
          "https://api.groq.com/openai/v1/chat/completions",
          {
            method: "POST",
            headers: {
              Authorization: "Bearer " + options.apiKey!.trim(),
              "Content-Type": "application/json",
              Accept: options.reportPlanning ? "application/json" : "text/event-stream",
            },
            body: JSON.stringify({
              model,
              messages: prompt,
              stream: !options.reportPlanning,
              ...(options.reportPlanning ? { response_format: { type: "json_object" } } : {}),
              temperature: 0.2,
              max_completion_tokens: options.reportPlanning ? 2304 : 768,
              ...(model.startsWith("openai/gpt-oss-")
                ? { reasoning_effort: "low", include_reasoning: false }
                : {}),
            }),
            signal: abort.signal,
          },
        );
        if (!response.ok || !response.body) {
          if (response.status === 429) {
            const header = response.headers.get("retry-after") ?? "";
            const seconds = Number(header) || (Date.parse(header) - now()) / 1000 || 30;
            const delay = Math.max(1, Math.min(300, Math.ceil(seconds)));
            cooldownUntil = now() + delay * 1000;
            return { status: "rate-limited", retryAfterSeconds: delay };
          }
          cooldownUntil = now() + 5000;
          return { status: "unavailable" };
        }
        if (options.reportPlanning) {
          const completion = (await response.json()) as {
            choices?: { message?: { content?: string }; finish_reason?: string }[];
          };
          const choice = completion.choices?.[0];
          const content = choice?.message?.content ?? "";
          const event = "data: " + JSON.stringify({ choices: [{ delta: { content } }] }) + "\n\n";
          const end =
            "data: " +
            JSON.stringify({ choices: [{ delta: {}, finish_reason: choice?.finish_reason }] }) +
            "\n\ndata: [DONE]\n\n";
          return createJob(
            new Response(event + end),
            key,
            options.userId!,
            abort,
            timeout,
            (text) => validReportProposal(text, options.reportPlanning!.metadata),
          );
        }
        return createJob(response, key, options.userId!, abort, timeout);
      } catch {
        return { status: "unavailable" };
      }
    })();
    inflight.set(key, { promise, readers: 1 });
    const job = await promise;
    if ("status" in job) {
      clearTimeout(timeout);
      inflight.delete(key);
      active--;
      activeUsers.delete(options.userId);
      return job;
    }
    return { status: "ready", source: "groq", stream: job.subscribe(options.signal) };
  }

  return {
    streamReply,
    stats: () => ({ cacheEntries: cache.size, inFlight: inflight.size, active }),
  };
}

const supportAiService = createSupportAiService();
export const streamSupportAiReply = supportAiService.streamReply;

/** Non-streaming adapter for callers that need a complete answer. */
export async function requestSupportAiReply(
  messages: SupportAiMessage[],
  options: RequestOptions & { fetchImpl?: typeof fetch },
) {
  const service = options.fetchImpl
    ? createSupportAiService({ fetchImpl: options.fetchImpl })
    : supportAiService;
  const result = await service.streamReply(messages, options);
  if (result.status !== "ready") return result;
  try {
    return {
      status: "ready" as const,
      text: await new Response(result.stream).text(),
      source: result.source,
    };
  } catch {
    return { status: "unavailable" as const };
  }
}
