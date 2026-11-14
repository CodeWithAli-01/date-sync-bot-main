import test from "node:test";
import assert from "node:assert/strict";
import { createSupportAiService, requestSupportAiReply } from "./support-ai.server.ts";
import {
  compactSupportContext,
  isInstantSupportQuestion,
  MAX_CONTEXT_BYTES,
  truncateSupportText,
} from "./support-ai-context.ts";
import { selectSupportKnowledge } from "./support-ai-knowledge.server.ts";

const question = (content = "Why are daily report employee IDs not matching?") => [
  { role: "user" as const, content },
];
const options = { apiKey: "test-key", userId: "account-a" };
const encoder = new TextEncoder();
function event(text: string) {
  return "data: " + JSON.stringify({ choices: [{ delta: { content: text } }] }) + "\n\n";
}
const end = (reason = "stop") =>
  "data: " +
  JSON.stringify({ choices: [{ delta: {}, finish_reason: reason }] }) +
  "\n\ndata: [DONE]\n\n";
function completion(text = "Check the Employee Code in the sample and call log.", reason = "stop") {
  return new Response(event(text) + end(reason), {
    headers: { "Content-Type": "text/event-stream" },
  });
}
async function read(
  result: Awaited<ReturnType<ReturnType<typeof createSupportAiService>["streamReply"]>>,
) {
  assert.equal(result.status, "ready");
  if (result.status !== "ready") throw Error("Expected a stream");
  return new Response(result.stream).text();
}

test("missing credentials and missing authenticated identity never call Groq", async () => {
  let calls = 0;
  const service = createSupportAiService({
    fetchImpl: async () => {
      calls++;
      return completion();
    },
  });
  assert.equal((await service.streamReply(question(), { userId: "a" })).status, "not-configured");
  assert.equal((await service.streamReply(question(), { apiKey: "key" })).status, "unavailable");
  assert.equal(calls, 0);
});

test("Groq request uses streamed chat completions, a fixed prefix, selected guides and bounded output", async () => {
  let calls = 0;
  const service = createSupportAiService({
    fetchImpl: async (url, init) => {
      calls++;
      assert.equal(url, "https://api.groq.com/openai/v1/chat/completions");
      const body = JSON.parse(String(init?.body));
      assert.equal(body.model, "openai/gpt-oss-20b");
      assert.equal(body.stream, true);
      assert.equal(body.reasoning_effort, "low");
      assert.equal(body.include_reasoning, false);
      assert.equal(body.max_completion_tokens, 768);
      assert.match(body.messages[0].content, /Roman Urdu/);
      assert.match(body.messages[1].content, /daily:\n/);
      assert.match(body.messages[1].content, /Call Log Live/);
      assert.doesNotMatch(body.messages[1].content, /doctor:\n/);
      assert.equal(body.messages.at(-1).role, "user");
      assert.equal(new Headers(init?.headers).get("Authorization"), "Bearer test-key");
      return completion();
    },
  });
  assert.match(await read(await service.streamReply(question(), options)), /Employee Code/);
  assert.equal(calls, 1);
});

test("exact cache hits cost no provider call; accounts, credentials, model and context are isolated", async () => {
  let calls = 0;
  const service = createSupportAiService({ fetchImpl: async () => completion("Reply " + ++calls) });
  const first = await read(await service.streamReply(question(), options));
  const cached = await service.streamReply(question(), options);
  assert.equal(cached.status === "ready" && cached.source, "cache");
  assert.equal(await read(cached), first);
  await read(await service.streamReply(question(), { ...options, userId: "account-b" }));
  await read(await service.streamReply(question(), { ...options, apiKey: "rotated-key" }));
  await read(await service.streamReply(question(), { ...options, model: "another-model" }));
  await read(
    await service.streamReply(
      [
        { role: "user", content: "Monthly Report" },
        { role: "assistant", content: "Use PDFs." },
        ...question(),
      ],
      options,
    ),
  );
  assert.equal(calls, 5);
});

test("TTL is absolute and LRU stays bounded", async () => {
  let clock = 1000;
  let calls = 0;
  const service = createSupportAiService({
    now: () => clock,
    cacheTtlMs: 100,
    maxCacheEntries: 2,
    fetchImpl: async () => completion("Reply " + ++calls),
  });
  await read(await service.streamReply(question("one"), options));
  clock += 90;
  await read(await service.streamReply(question("one"), options));
  assert.equal(calls, 1);
  clock += 11;
  await read(await service.streamReply(question("one"), options));
  assert.equal(calls, 2);
  await read(await service.streamReply(question("two"), options));
  await read(await service.streamReply(question("one"), options));
  await read(await service.streamReply(question("three"), options));
  assert.equal(service.stats().cacheEntries, 2);
  await read(await service.streamReply(question("two"), options));
  assert.equal(calls, 5);
});

test("concurrent identical questions share one live stream, including already emitted content", async () => {
  let calls = 0;
  let push!: ReadableStreamDefaultController<Uint8Array>;
  const service = createSupportAiService({
    fetchImpl: async () => {
      calls++;
      return new Response(
        new ReadableStream<Uint8Array>({
          start(controller) {
            push = controller;
          },
        }),
      );
    },
  });
  const [a, b] = await Promise.all([
    service.streamReply(question(), options),
    service.streamReply(question(), options),
  ]);
  assert.equal(a.status === "ready" && a.source, "groq");
  assert.equal(b.status === "ready" && b.source, "coalesced");
  const first = read(a),
    second = read(b);
  push.enqueue(encoder.encode(event("First part. ")));
  await new Promise((resolve) => setTimeout(resolve, 0));
  const late = await service.streamReply(question(), options);
  const third = read(late);
  push.enqueue(encoder.encode(event("Second part.") + end()));
  push.close();
  assert.deepEqual(await Promise.all([first, second, third]), [
    "First part. Second part.",
    "First part. Second part.",
    "First part. Second part.",
  ]);
  assert.equal(calls, 1);
  assert.equal(service.stats().active, 0);
});

test("a cancelled subscriber does not cancel another subscriber", async () => {
  let push!: ReadableStreamDefaultController<Uint8Array>;
  const service = createSupportAiService({
    fetchImpl: async () =>
      new Response(
        new ReadableStream<Uint8Array>({
          start(c) {
            push = c;
          },
        }),
      ),
  });
  const [a, b] = await Promise.all([
    service.streamReply(question(), options),
    service.streamReply(question(), options),
  ]);
  if (a.status !== "ready") throw Error("Missing stream");
  await a.stream.cancel();
  const second = read(b);
  push.enqueue(encoder.encode(event("Still available.") + end()));
  push.close();
  assert.equal(await second, "Still available.");
});

test("split UTF-8 SSE chunks render correctly and reasoning is not exposed", async () => {
  const text = "\u0627\u0633\u0644\u0627\u0645 \ud83d\ude0a";
  const raw = encoder.encode(
    'data: {"choices":[{"delta":{"reasoning":"private reasoning"}}]}\n\n' + event(text) + end(),
  );
  const result = await requestSupportAiReply(question(), {
    ...options,
    fetchImpl: async () =>
      new Response(
        new ReadableStream({
          start(c) {
            for (const byte of raw) c.enqueue(Uint8Array.of(byte));
            c.close();
          },
        }),
      ),
  });
  assert.equal(result.status, "ready");
  if (result.status === "ready") assert.equal(result.text, text);
});

test("interrupted, malformed, empty and token-limited streams never enter cache", async () => {
  for (const raw of [
    event("Partial answer"),
    event("Truncated") + end("length"),
    "data: not-json\n\n",
    end(),
  ]) {
    const service = createSupportAiService({ fetchImpl: async () => new Response(raw) });
    await assert.rejects(() => readResult());
    async function readResult() {
      return read(await service.streamReply(question(), options));
    }
    assert.equal(service.stats().cacheEntries, 0);
    assert.equal(service.stats().active, 0);
  }
});

test("provider rate limiting respects Retry-After without automatic retries and then recovers", async () => {
  let clock = 1000,
    calls = 0;
  const service = createSupportAiService({
    now: () => clock,
    fetchImpl: async () =>
      ++calls === 1
        ? new Response("private provider error", { status: 429, headers: { "Retry-After": "10" } })
        : completion(),
  });
  const first = await service.streamReply(question(), options);
  assert.deepEqual(first, { status: "rate-limited", retryAfterSeconds: 10 });
  assert.equal((await service.streamReply(question("different"), options)).status, "rate-limited");
  assert.equal(calls, 1);
  clock += 10_001;
  assert.match(await read(await service.streamReply(question(), options)), /Employee Code/);
  assert.equal(calls, 2);
});

test("application rate limits apply to new calls while cache hits remain available", async () => {
  const service = createSupportAiService({
    requestsPerUserPerMinute: 1,
    fetchImpl: async () => completion(),
  });
  await read(await service.streamReply(question("one"), options));
  assert.equal((await service.streamReply(question("two"), options)).status, "rate-limited");
  assert.match(await read(await service.streamReply(question("one"), options)), /Employee Code/);
});

test("concurrency is bounded and a fully cancelled request stops its provider stream", async () => {
  let aborted = false;
  const service = createSupportAiService({
    maxConcurrent: 1,
    fetchImpl: async (_url, init) =>
      new Response(
        new ReadableStream<Uint8Array>({
          start(controller) {
            init?.signal?.addEventListener(
              "abort",
              () => {
                aborted = true;
                controller.error(new Error("cancelled"));
              },
              { once: true },
            );
          },
        }),
      ),
  });
  const first = await service.streamReply(question(), options);
  assert.equal(
    (await service.streamReply(question("other"), { ...options, userId: "b" })).status,
    "rate-limited",
  );
  if (first.status !== "ready") throw Error("Missing stream");
  await first.stream.cancel();
  await new Promise((resolve) => setTimeout(resolve, 0));
  assert.equal(aborted, true);
  assert.equal(service.stats().active, 0);
  assert.equal(service.stats().cacheEntries, 0);
});

test("upstream errors never expose provider details or credentials", async () => {
  const service = createSupportAiService({
    fetchImpl: async () => new Response("private-key-and-provider-debug", { status: 500 }),
  });
  const result = await service.streamReply(question(), options);
  assert.deepEqual(result, { status: "unavailable" });
  assert.doesNotMatch(JSON.stringify(result), /private|test-key/);
});

test("context budget preserves the newest question and complete Unicode characters", () => {
  const messages = Array.from({ length: 30 }, (_, index) => ({
    role: index % 2 ? ("user" as const) : ("assistant" as const),
    content: "\u0627\ud83d\ude0a".repeat(1000),
  }));
  const compact = compactSupportContext(messages);
  assert(compact.length <= 8);
  assert.equal(compact.at(-1)?.role, "user");
  assert(
    compact.reduce((sum, item) => sum + encoder.encode(item.content).byteLength, 0) <=
      MAX_CONTEXT_BYTES,
  );
  assert(
    compact.every(
      (item) =>
        !/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u.test(
          item.content,
        ),
    ),
  );
  assert.equal(truncateSupportText("\ud83d\ude0a", 3), "");
});

test("knowledge selection follows topic switches and separates MREP from PDF monthly reports", () => {
  const selected = selectSupportKnowledge([
    { role: "user", content: "Daily Report" },
    { role: "assistant", content: "Daily guidance" },
    { role: "user", content: "MREP Monthly Report sample columns" },
  ]);
  assert.match(selected, /mrep:\n/);
  assert.doesNotMatch(selected, /\nmonthly:\n|\ndaily:\n/);
  assert.match(selectSupportKnowledge(question("which one should I choose?")), /ask which report/);
});

test("instant routing handles canonical guides and greetings without swallowing troubleshooting", () => {
  for (const input of [
    "How can I generate the Daily Report?",
    "Doctor Coverage",
    "How can I generate the Avg. Per Day report?",
    "hello",
    "thanks",
  ])
    assert(isInstantSupportQuestion(input), input);
  for (const input of [
    "Hello, why is my Daily Report missing rows?",
    "How can I generate the Daily Report when the employee code is missing?",
    "What should I do next?",
  ])
    assert(!isInstantSupportQuestion(input), input);
});

test("long latest questions are preserved while older context is dropped", () => {
  const content = "\u0627".repeat(2000);
  const messages = compactSupportContext([
    { role: "user", content: "old question" },
    { role: "assistant", content: "old answer".repeat(1000) },
    { role: "user", content },
  ]);
  assert.equal(messages.at(-1)?.content, content);
  assert(
    messages.reduce((sum, item) => sum + encoder.encode(item.content).length, 0) <=
      MAX_CONTEXT_BYTES,
  );
});

test("remembered topic supports short follow-ups without replaying the entire chat", () => {
  const knowledge = selectSupportKnowledge(question("What should I check next?"), "doctor");
  assert.match(knowledge, /doctor:\n/);
  const switched = selectSupportKnowledge(question("MREP Monthly Report sample columns"), "doctor");
  assert.match(switched, /mrep:\n/);
  assert.doesNotMatch(switched, /doctor:\n/);
});

test("report planning uses the shared private cache and sends metadata without data rows", async () => {
  const { datasetFromGrid } = await import("./dynamic-report-reader.ts");
  const { reportPlanSchema } = await import("./dynamic-report-plan.ts");
  const dataset = datasetFromGrid("Source", [
    ["Employee Code", "Calls"],
    ["PRIVATE_EMPLOYEE_VALUE", 12],
  ]);
  const proposal = {
    kind: "plan",
    message: "Total calls across the selected sheet.",
    plan: reportPlanSchema.parse({
      title: "Calls",
      metrics: [{ id: "m1", label: "Total calls", operation: "sum", columnId: "c2" }],
      columns: ["m1"],
    }),
  };
  let calls = 0;
  const service = createSupportAiService({
    fetchImpl: async (_url, init) => {
      calls++;
      const body = JSON.parse(String(init?.body));
      assert.equal(body.stream, false);
      assert.equal(body.response_format.type, "json_object");
      assert.equal(body.model, "openai/gpt-oss-120b");
      assert.doesNotMatch(JSON.stringify(body), /PRIVATE_EMPLOYEE_VALUE/);
      assert.match(body.messages[1].content, /Employee Code/);
      return new Response(
        JSON.stringify({
          choices: [{ message: { content: JSON.stringify(proposal) }, finish_reason: "stop" }],
        }),
      );
    },
  });
  const requestOptions = { ...options, reportPlanning: { metadata: dataset.metadata } };
  const first = await read(
    await service.streamReply(question("Total Calls please"), requestOptions),
  );
  assert.deepEqual(JSON.parse(first), proposal);
  const cached = await service.streamReply(question("Total Calls please"), requestOptions);
  assert(cached.status === "ready" && cached.source === "cache");
  await read(cached);
  assert.equal(calls, 1);
});
test("invalid report instructions cannot be cached or executed", async () => {
  const { datasetFromGrid } = await import("./dynamic-report-reader.ts");
  const metadata = datasetFromGrid("Source", [["Calls"], [12]]).metadata;
  const service = createSupportAiService({
    fetchImpl: async () =>
      new Response(
        JSON.stringify({
          choices: [
            {
              message: {
                content: JSON.stringify({
                  kind: "plan",
                  message: "Unsafe",
                  plan: { title: "Wrong", columns: ["c78"] },
                }),
              },
              finish_reason: "stop",
            },
          ],
        }),
      ),
  });
  await assert.rejects(async () =>
    read(
      await service.streamReply(question("Report"), { ...options, reportPlanning: { metadata } }),
    ),
  );
  assert.equal(service.stats().cacheEntries, 0);
});
test("a planner clarification is valid and makes no executable plan", async () => {
  const { datasetFromGrid } = await import("./dynamic-report-reader.ts");
  const metadata = datasetFromGrid("Source", [["Calls"], [12]]).metadata;
  const proposal = {
    kind: "clarify",
    message: "The source has no Region column. Which available column should define groups?",
    plan: null,
  };
  const service = createSupportAiService({
    fetchImpl: async () =>
      new Response(
        JSON.stringify({
          choices: [{ message: { content: JSON.stringify(proposal) }, finish_reason: "stop" }],
        }),
      ),
  });
  assert.deepEqual(
    JSON.parse(
      await read(
        await service.streamReply(question("Group by region"), {
          ...options,
          reportPlanning: { metadata },
        }),
      ),
    ),
    proposal,
  );
});
