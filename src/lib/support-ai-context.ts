export type SupportAiMessage = { role: "user" | "assistant"; content: string };

export const MAX_SUPPORT_MESSAGES = 8;
export const MAX_CONTEXT_BYTES = 6400;
const encoder = new TextEncoder();

/** Byte limits are deliberately conservative for multilingual tokenization. */
export function truncateSupportText(text: string, limit: number): string {
  let result = "";
  let bytes = 0;
  for (const character of text) {
    bytes += encoder.encode(character).byteLength;
    if (bytes > limit) break;
    result += character;
  }
  return result;
}

export function compactSupportContext(messages: SupportAiMessage[]): SupportAiMessage[] {
  const selected: SupportAiMessage[] = [];
  let budget = MAX_CONTEXT_BYTES;
  for (const message of messages.slice(-MAX_SUPPORT_MESSAGES).reverse()) {
    if (budget <= 0) break;
    const content = truncateSupportText(
      message.content.trim(),
      Math.min(budget, selected.length ? 800 : 6000),
    );
    if (!content) continue;
    selected.unshift({ role: message.role, content });
    budget -= encoder.encode(content).byteLength;
  }
  while (selected[0]?.role === "assistant") selected.shift();
  return selected;
}

/** Only canonical guide requests bypass AI; nuanced follow-ups still reach Groq. */
export function isInstantSupportQuestion(message: string): boolean {
  const text = message
    .trim()
    .replace(/[.!?]+$/g, "")
    .trim();
  return (
    /^(?:(?:how (?:can|do) i (?:generate|create)|steps (?:for|to create)) (?:the )?)?(?:daily report|monthly report|doctor coverage(?: report)?|planned summary(?: report)?|mrep monthly report|avg\.? per day(?: report)?)$/i.test(
      text,
    ) ||
    /^(?:hi|hello|hey|salam|assalamualaikum|thanks|thank you|thnx|bye|allah hafiz)[!\s.]*$/i.test(
      message.trim(),
    )
  );
}

export type SupportTopic = "daily" | "monthly" | "doctor" | "planned" | "avg" | "mrep";

export function isCustomReportingRequest(message: string): boolean {
  if (isInstantSupportQuestion(message)) return false;
  return (
    /\b(custom|dynamic|ad[- ]hoc)\s+(?:[a-z]+\s+)?report\b/i.test(message) ||
    (/\b(create|build|make|generate)\b.*\b(report|summary|workbook)\b/i.test(message) &&
      !/\bhow\b|\bcan i\b/i.test(message))
  );
}
