# Groq Help & Support

The local app is configured for Groq. The API key lives only in the ignored
server .env file; it is never sent to the browser or stored in source control.
Report processing is independent of AI availability.

## Configuration

Use an account on Groq's Free plan. This integration does not upgrade the plan,
switch to paid providers, or automatically retry requests. Free access remains
subject to the account's current limits and model availability.

Server environment variables:

```dotenv
GROQ_API_KEY=your-private-groq-key
GROQ_SUPPORT_MODEL=openai/gpt-oss-20b
GROQ_REPORT_MODEL=openai/gpt-oss-120b
SUPABASE_URL=your-existing-supabase-url
SUPABASE_PUBLISHABLE_KEY=your-existing-publishable-key
```

Both model variables are optional and show the defaults above. Existing Supabase authentication is required;
the server validates the session before allowing any AI request. Never prefix
the Groq key with VITE_. Do not paste real keys into source, logs or chat.

For local development, load the ignored environment file:

```powershell
node --env-file=.env node_modules/vite/bin/vite.js dev --host 127.0.0.1 --port 8080
```

The local server was restarted with this environment. For a hosted deployment,
configure GROQ_API_KEY in the host's server environment and redeploy. The ignored
local .env file is not deployed through Git. Replace any key shared in chat.

## Response and context flow

1. Canonical report guides, basic greetings, comparisons and saved feedback
   replies are handled immediately without a provider call.
2. Other signed-in questions stream from Groq. Text appears before the answer
   completes. Stop cancels the response, and users can scroll back while it runs.
3. The server keeps at most eight context messages and 6,400 UTF-8 bytes.
   The latest valid 2,000-character question is preserved; older messages have
   an 800-byte cap. Feedback prompts are excluded from model history.
4. A stable system prefix precedes a compact report catalog and at most two
   relevant English guides. Remembered report and language enums preserve
   context for short follow-ups without replaying an unlimited conversation.
5. Default completion budget is 768 tokens, temperature 0.2, low reasoning effort.
   Reasoning content is not displayed. Byte caps conservatively bound input;
   they are not an exact model-token count.
6. Chat rendering retains the most recent 60 messages in memory. Conversations
   are not saved to localStorage. No report files are uploaded to Groq.

If AI is unavailable or rate limited, the UI explicitly identifies saved help.
Interrupted, empty, malformed or length-limited responses are never cached.

## Custom dynamic reports

Open Help & Support, then **Build a report**. Upload an XLSX, XLSM or CSV file,
choose its sheet and header row, and describe the report in plain language.
The AI can suggest source filters, calculated measures, grouped totals,
averages, minimums, maximums, counts, distinct counts, weighted percentages,
result filters, sorting and top-N limits. Follow-up requests receive the
current plan so users can refine it without repeating the instructions.
Ambiguous requests can produce a clarification instead of executable rules.

Only column names, inferred types, missing-value counts, row count, sheet name,
the report request and current rules are sent to Groq. Actual cell values and
sample rows remain in the browser worker. Column names and user-entered request
text may themselves contain sensitive information; review these before sending.
The local three-row sample is never included in the planner request.

Planning uses a separate stable prompt, JSON response mode, low reasoning effort
and a 2,304-token completion budget. At most six planning messages of 2,000
characters each are accepted, with a 24 KB total UTF-8 payload limit. Invalid
or incomplete plans are rejected before execution and are never cached. Plan
cache keys include the schema and current plan in addition to account, prompt,
model and conversation, preventing reuse against a different workbook schema.
Planning shares the support chat's rate limits and in-flight request limits.

Users review the readable rules and explicitly preview before downloading.
An allowlisted deterministic engine performs calculations in a web worker;
it never evaluates AI-generated JavaScript, SQL, spreadsheet formulas or macros.
Plans referencing nonexistent columns, invalid numeric/date ranges or unsafe
dependencies are rejected. An edited plan invalidates its previous preview.
Division by zero becomes blank with a warning. Spreadsheet percent formats are
normalized to 0-100; ID columns and zero-padded Excel IDs retain leading zeros.

Limits: 8 MB per file, 20 sheets, 50,000 source rows, 80 source columns,
10,000 output rows and 100 displayed preview rows. One selected sheet is
processed at a time; cross-sheet joins and arbitrary code are unsupported.
Downloads contain the computed values and a separate **Report rules** audit
worksheet. Manual filters, output selection, sorting and preview remain usable
when AI is unavailable. Generated workbooks are downloaded locally; they are
not automatically saved to report history.

## Caching and quota protection

- Five-minute exact-response TTL with LRU eviction, maximum 100 entries.
  Cache hits do not extend the absolute expiry.
- Keys are SHA-256 digests of account ID, credential, model, prompt version,
  selected documentation, language and compacted full context.
- Answers never cross account boundaries. There is no semantic or fuzzy cache
  that could return another customer's conversation.
- Identical in-flight requests share one provider stream and replay its existing
  text to later subscribers. At most four subscribers share one job.
- One uncached request per account can run at once; at most two run per instance.
  Per-minute limits are eight requests per account and twenty per instance.
- Provider Retry-After is honored, bounded to 1-300 seconds. Failures are not
  retried automatically; successful exact cached answers remain available.
- Raw streaming HTTP responses use Cache-Control: no-store, private. Only the
  deliberate server-side account cache may reuse answers.
- Expired entries are pruned on access and writes. Data is process-memory only
  and disappears on restart. The maximum retained answer payload is about 1.2 MB.
- Groq can additionally reuse the stable prompt prefix for supported models.
  Provider cache hits are automatic and not guaranteed.

The application cache and request limits are per running server instance.
Serverless cold starts lose this cache, and multiple instances do not share
limits. For a multi-instance deployment, use a shared authenticated cache and
atomic quota store before treating these as global account limits. Groq's own
quota enforcement still applies in all cases.

## Validation and files

- Live Groq call succeeded; the identical second call used the response cache,
  with one provider request in total.
- 136 report/support regression tests passed, including daily selfie exports,
  custom report parsing,
  aggregation, percentages, plan validation, export, identifier preservation, cache isolation,
  TTL/LRU eviction, shared streaming, cancellation, UTF-8 parsing, failures,
  rate limits, context bounds and remembered topics.
- Browser checks verify streamed text, Stop, saved-guide fallback, zero-call
  canonical guides, unauthenticated rejection and 375/768/1280 px layouts.
  These browser chat responses use fixtures; provider access was tested
  separately with a real Groq request.
- A live custom-planner call generated a regional totals and weighted-percentage
  report with verified numeric results. Its identical repeat used the cache
  with one provider call total. Separate browser fixtures verify real worker
  parsing, previews, Excel downloads, refinements, invalid-plan blocking and
  manual fallback. Temporary verification outputs are excluded from Git.
- TypeScript and the production build are checked. Existing spreadsheet bundle
  warnings remain unrelated to this integration.

Implementation:

- src/lib/support-ai.ts: authenticated server function and private streaming response.
- src/lib/support-ai.server.ts: Groq transport, bounded cache, deduplication, quotas.
- src/lib/support-ai-context.ts: shared context budgets and instant-question policy.
- src/lib/support-ai-knowledge.server.ts: trusted prompt and targeted guide retrieval.
- src/components/help-support.tsx: streaming, cancellation, following latest text,
  bounded UI history and clear fallback state.
- src/lib/support-ai.test.ts: regression coverage.
- src/components/custom-report-builder.tsx: upload, planning, review, preview and export UI.
- src/lib/report-planner.ts and report-planner.server.ts: authenticated schema-only planning.
- src/lib/dynamic-report-plan.ts: strict plan schema and semantic validation.
- src/lib/dynamic-report.worker.ts: isolated browser processing and export.
- src/lib/dynamic-report-engine.test.ts: deterministic report and workbook tests.

Official references:

- [Groq text generation and streaming](https://console.groq.com/docs/text-chat)
- [Supported models](https://console.groq.com/docs/models)
- [Free-plan rate limits](https://console.groq.com/docs/rate-limits)
- [Prompt caching](https://console.groq.com/docs/prompt-caching)
- [Reasoning controls](https://console.groq.com/docs/reasoning)
