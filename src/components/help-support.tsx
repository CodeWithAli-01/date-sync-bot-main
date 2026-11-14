import { CustomReportBuilder } from "@/components/custom-report-builder";
import { Tabs, TabsList, TabsTrigger, TabsContent } from "@/components/ui/tabs";
import { useEffect, useRef, useState, type FormEvent } from "react";
import {
  BarChart3,
  Bot,
  CalendarDays,
  FileSpreadsheet,
  Mail,
  MessageSquare,
  Phone,
  PieChart,
  Send,
  TableProperties,
  Square,
} from "lucide-react";
import { Button } from "@/components/ui/button";
import { Card } from "@/components/ui/card";
import { Textarea } from "@/components/ui/textarea";
import type { SupportLanguage } from "@/lib/daily-report-help";
import {
  ADMIN_CONTACT,
  SUPPORT_COPY,
  planSupportReply,
  type SupportReply,
} from "@/lib/support-feedback";
import { askSupportAi } from "@/lib/support-ai";
import {
  compactSupportContext,
  isInstantSupportQuestion,
  isCustomReportingRequest,
} from "@/lib/support-ai-context";
import { supabase } from "@/integrations/supabase/client";

const QUICK_MESSAGES = [
  { report: "Daily Report", icon: TableProperties },
  { report: "Monthly Report", icon: FileSpreadsheet },
  { report: "Doctor Coverage", icon: BarChart3 },
  { report: "Planned Summary", icon: CalendarDays },
  { report: "MREP Monthly Report", icon: PieChart },
  { report: "Avg. Per Day", icon: BarChart3 },
].map((item) => ({
  ...item,
  message:
    "How can I generate the " + item.report + (/report$/i.test(item.report) ? "" : " report") + "?",
}));

function SupportMessageText({ text }: { text: string }) {
  return (
    <>
      {text.split("\n").map((line, index) => {
        const stepNumber = line.match(
          /^(\s*[0-9۰-۹٠-٩]+[.)])|(?:\bStep\s+|مرحلہ\s+)([0-9۰-۹٠-٩]+)/i,
        );
        const number = stepNumber?.[1] ?? stepNumber?.[2];
        const numberIndex =
          stepNumber && number ? stepNumber.index! + stepNumber[0].indexOf(number) : -1;
        return (
          <span key={index}>
            {index > 0 && "\n"}
            {number && numberIndex >= 0 ? (
              <>
                {line.slice(0, numberIndex)}
                <strong className="font-bold">{number}</strong>
                {line.slice(numberIndex + number.length)}
              </>
            ) : (
              line
            )}
          </span>
        );
      })}
    </>
  );
}

export function HelpSupport() {
  const [tab, setTab] = useState("help");
  const [seed, setSeed] = useState({ text: "", id: 0 });
  const buildReport = (text = "") => {
    setSeed((current) => ({ text, id: current.id + 1 }));
    setTab("report");
  };
  return (
    <Tabs value={tab} onValueChange={setTab} className="space-y-4">
      <TabsList className="h-auto max-w-full p-1">
        <TabsTrigger value="help" className="min-h-11 gap-2">
          <MessageSquare className="h-4 w-4" />
          Ask for help
        </TabsTrigger>
        <TabsTrigger value="report" className="min-h-11 gap-2">
          <FileSpreadsheet className="h-4 w-4" />
          Build a report
        </TabsTrigger>
      </TabsList>
      <TabsContent value="help" forceMount className="data-[state=inactive]:hidden">
        <SupportChat onBuildReport={buildReport} />
      </TabsContent>
      <TabsContent value="report" forceMount className="data-[state=inactive]:hidden">
        <CustomReportBuilder seed={seed} />
      </TabsContent>
    </Tabs>
  );
}

function SupportChat({ onBuildReport }: { onBuildReport: (text?: string) => void }) {
  const [draft, setDraft] = useState("");
  const [messages, setMessages] = useState<(SupportReply & { role: "user" | "assistant" })[]>([]);
  const [feedbackLanguage, setFeedbackLanguage] = useState<SupportLanguage | null>(null);
  const [conversationLanguage, setConversationLanguage] = useState<SupportLanguage>("english");
  const [dailyReportContext, setDailyReportContext] = useState(false);
  const [monthlyReportContext, setMonthlyReportContext] = useState(false);
  const [doctorCoverageContext, setDoctorCoverageContext] = useState(false);
  const [plannedSummaryContext, setPlannedSummaryContext] = useState(false);
  const [avgPerDayContext, setAvgPerDayContext] = useState(false);
  const [mrepMonthlyContext, setMrepMonthlyContext] = useState(false);
  const [unresolvedCount, setUnresolvedCount] = useState(0);
  const [feedbackPromptIndex, setFeedbackPromptIndex] = useState<number | null>(null);
  const [typingLanguage, setTypingLanguage] = useState<SupportLanguage | null>(null);
  const [aiStatus, setAiStatus] = useState<
    "ready" | "not-configured" | "unavailable" | "rate-limited" | "saved" | null
  >(null);
  const [streamingText, setStreamingText] = useState("");
  const inFlight = useRef(false);
  const requestVersion = useRef(0);
  const requestAbort = useRef<AbortController | null>(null);
  const conversationRef = useRef<HTMLDivElement>(null);
  const followLatestRef = useRef(true);
  const latestQuestionRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const latestQuestionIndex = messages.reduce(
    (last, message, index) => (message.role === "user" ? index : last),
    -1,
  );

  useEffect(() => {
    const conversation = conversationRef.current;
    if (conversation && followLatestRef.current) conversation.scrollTop = conversation.scrollHeight;
  }, [messages, streamingText]);

  useEffect(() => {
    const conversation = conversationRef.current;
    if (!conversation) return;
    const observer = new ResizeObserver(() => {
      if (followLatestRef.current) conversation.scrollTop = conversation.scrollHeight;
    });
    observer.observe(conversation);
    return () => observer.disconnect();
  }, []);

  useEffect(
    () => () => {
      requestVersion.current++;
      requestAbort.current?.abort();
    },
    [],
  );

  const sendMessage = async (event?: FormEvent) => {
    event?.preventDefault();
    const message = draft.trim();
    if (!message || message.length > 2000 || inFlight.current) return;
    if (isCustomReportingRequest(message)) {
      setDraft("");
      onBuildReport(message);
      return;
    }
    inFlight.current = true;
    const version = ++requestVersion.current;
    const abort = new AbortController();
    requestAbort.current = abort;
    const plan = planSupportReply(message, feedbackLanguage, {
      language: conversationLanguage,
      dailyReport: dailyReportContext,
      monthlyReport: monthlyReportContext,
      doctorCoverage: doctorCoverageContext,
      plannedSummary: plannedSummaryContext,
      avgPerDay: avgPerDayContext,
      mrepMonthly: mrepMonthlyContext,
      unresolvedCount,
    });
    setMessages((current) => [...current.slice(-59), { role: "user", text: message }]);
    setStreamingText("");
    followLatestRef.current = true;
    setFeedbackPromptIndex(null);
    setDraft("");
    inputRef.current?.focus();
    setTypingLanguage(plan.language);
    const loadReply = async () => {
      if (plan.forceSavedReply || isInstantSupportQuestion(message))
        return { status: "saved" as const };
      let text = "";
      try {
        const { data } = await supabase.auth.getSession();
        if (!data.session?.access_token) return { status: "unavailable" as const };
        const history = messages
          .filter((item) => !item.feedback)
          .slice(-7)
          .map((item) => ({ role: item.role, content: item.text.slice(0, 2000) }));
        const response = await askSupportAi({
          data: {
            topic: plan.mrepMonthly
              ? "mrep"
              : plan.avgPerDay
                ? "avg"
                : plan.plannedSummary
                  ? "planned"
                  : plan.doctorCoverage
                    ? "doctor"
                    : plan.monthlyReport
                      ? "monthly"
                      : plan.dailyReport
                        ? "daily"
                        : undefined,
            language: plan.language,
            messages: compactSupportContext([...history, { role: "user", content: message }]),
          },
          headers: { Authorization: "Bearer " + data.session.access_token },
          signal: abort.signal,
        });
        if (!response.ok) return { status: "unavailable" as const };
        if (response.headers.get("Content-Type")?.includes("application/json")) {
          const failure = (await response.json()) as { status?: string };
          return {
            status:
              failure.status === "not-configured"
                ? ("not-configured" as const)
                : failure.status === "rate-limited"
                  ? ("rate-limited" as const)
                  : ("unavailable" as const),
          };
        }
        if (!response.body) return { status: "unavailable" as const };
        const reader = response.body.getReader();
        const decoder = new TextDecoder();
        const cancelReader = () => {
          void reader.cancel().catch(() => {});
        };
        abort.signal.addEventListener("abort", cancelReader, { once: true });
        try {
          while (true) {
            const chunk = await reader.read();
            if (chunk.done) break;
            text += decoder.decode(chunk.value, { stream: true });
            if (version === requestVersion.current && !abort.signal.aborted) {
              setStreamingText(text);
              setAiStatus("ready");
            }
          }
          text += decoder.decode();
        } finally {
          abort.signal.removeEventListener("abort", cancelReader);
          reader.releaseLock();
        }
        if (abort.signal.aborted) return { status: "cancelled" as const, text };
        return text.trim()
          ? { status: "ready" as const, text }
          : { status: "unavailable" as const };
      } catch {
        return abort.signal.aborted
          ? { status: "cancelled" as const, text }
          : { status: "unavailable" as const };
      }
    };
    try {
      const ai = await loadReply();
      if (version !== requestVersion.current) return;
      if (ai.status === "cancelled") {
        if (ai.text.trim())
          setMessages((current) =>
            [...current, { role: "assistant" as const, text: ai.text }].slice(-60),
          );
        return;
      }
      setAiStatus(ai.status);
      const replies: SupportReply[] =
        ai.status === "ready"
          ? [
              {
                text: ai.text,
                ...(plan.replies.some((item) => item.contact) ? { contact: true } : {}),
              },
              ...plan.replies.filter((item) => item.feedback),
            ]
          : plan.replies;
      setMessages((current) =>
        [...current, ...replies.map((reply) => ({ ...reply, role: "assistant" as const }))].slice(
          -60,
        ),
      );
      const questionIndex = replies.findIndex((reply) => reply.feedback);
      setFeedbackPromptIndex(
        questionIndex >= 0
          ? Math.min(60, Math.min(messages.length, 59) + 1 + replies.length) -
              replies.length +
              questionIndex
          : null,
      );
      setFeedbackLanguage(plan.nextFeedback);
      setConversationLanguage(plan.language);
      setDailyReportContext(plan.dailyReport);
      setMonthlyReportContext(plan.monthlyReport);
      setDoctorCoverageContext(plan.doctorCoverage);
      setPlannedSummaryContext(plan.plannedSummary);
      setAvgPerDayContext(plan.avgPerDay);
      setMrepMonthlyContext(plan.mrepMonthly);
      setUnresolvedCount(ai.status === "ready" ? 0 : plan.unresolvedCount);
    } finally {
      if (version === requestVersion.current) {
        setTypingLanguage(null);
        setStreamingText("");
        requestAbort.current = null;
        inFlight.current = false;
      }
    }
  };

  return (
    <main className="mx-auto max-w-5xl">
      <Card className="flex h-[calc(100svh-18rem)] min-h-[24rem] flex-col overflow-hidden border-border bg-card shadow-[var(--shadow-soft)] lg:h-[calc(100svh-13rem)]">
        <header className="flex shrink-0 items-center justify-between gap-3 border-b border-border/60 bg-[var(--gradient-card)] px-4 py-4 sm:px-6 sm:py-5">
          <div className="flex min-w-0 items-center gap-3">
            <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-2xl bg-primary text-primary-foreground shadow-[var(--shadow-soft)]">
              <MessageSquare className="h-5 w-5" />
            </div>
            <div className="min-w-0">
              <h1 className="text-base font-semibold text-foreground sm:text-lg">
                Help &amp; Support
              </h1>
              <p className="mt-0.5 text-xs text-muted-foreground">Your reporting assistant</p>
            </div>
          </div>
          <span className="shrink-0 rounded-full border border-primary/15 bg-primary/5 px-3 py-1 text-xs font-medium text-primary">
            {aiStatus === "ready" ? "AI assistant" : aiStatus ? "Saved guides" : "Support chat"}
          </span>
        </header>

        <div
          ref={conversationRef}
          onScroll={(event) => {
            const log = event.currentTarget;
            followLatestRef.current = log.scrollHeight - log.scrollTop - log.clientHeight < 72;
          }}
          role="log"
          aria-label="Support conversation"
          aria-live="polite"
          className="min-h-0 flex-1 space-y-5 overflow-y-auto bg-gradient-to-b from-primary/[0.035] to-transparent p-4 [overflow-anchor:none] sm:p-6"
        >
          <div className="flex items-start gap-2.5 sm:gap-3">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-xl bg-primary/10 text-primary">
              <Bot className="h-4 w-4" />
            </div>
            <div className="w-full max-w-sm space-y-4 rounded-2xl rounded-tl-sm border border-border/60 bg-card p-4 shadow-sm">
              <p className="text-sm font-medium leading-relaxed text-foreground">
                How can I help you?
              </p>
              <Button
                variant="outline"
                className="min-h-11 w-full justify-start"
                onClick={() => onBuildReport()}
              >
                <FileSpreadsheet className="h-4 w-4" />
                Build a custom report
              </Button>
              <div className="flex flex-col gap-2" aria-label="Report help quick messages">
                {QUICK_MESSAGES.map(({ report, message, icon: Icon }) => (
                  <Button
                    key={report}
                    type="button"
                    variant="outline"
                    aria-pressed={draft === message}
                    className="min-h-11 w-full justify-start rounded-lg px-3 text-sm font-medium shadow-none"
                    onClick={() => {
                      setDraft(message);
                      inputRef.current?.focus();
                    }}
                  >
                    <Icon className="h-4 w-4 shrink-0" />
                    {report}
                  </Button>
                ))}
              </div>
            </div>
          </div>
          {messages.map((message, index) => (
            <div
              key={index}
              ref={index === latestQuestionIndex ? latestQuestionRef : undefined}
              className={`flex ${message.role === "user" ? "justify-end" : "items-start gap-2.5 sm:gap-3"}`}
            >
              {message.role === "assistant" && (
                <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-xl bg-primary/10 text-primary">
                  <Bot className="h-4 w-4" />
                </div>
              )}
              <div
                dir="auto"
                className={`max-w-[85%] whitespace-pre-wrap break-words rounded-2xl px-4 py-3 text-sm leading-relaxed shadow-sm sm:max-w-[75%] ${message.role === "user" ? "rounded-tr-sm bg-primary text-primary-foreground" : "rounded-tl-sm border border-border/60 bg-card text-foreground"}`}
              >
                {message.role === "assistant" ? (
                  <SupportMessageText text={message.text} />
                ) : (
                  message.text
                )}
                {message.contact && (
                  <div
                    className="mt-3 flex flex-col gap-2 border-t border-border/60 pt-3"
                    dir="ltr"
                  >
                    <a
                      href={ADMIN_CONTACT.phoneHref}
                      className="flex items-center gap-2 text-primary hover:underline"
                    >
                      <Phone className="h-4 w-4 shrink-0" />
                      {ADMIN_CONTACT.phone}
                    </a>
                    <a
                      href={`mailto:${ADMIN_CONTACT.email}`}
                      className="flex items-center gap-2 break-all text-primary hover:underline"
                    >
                      <Mail className="h-4 w-4 shrink-0" />
                      {ADMIN_CONTACT.email}
                    </a>
                  </div>
                )}
                {message.feedback && (
                  <div className="mt-3 flex flex-wrap gap-2">
                    {[SUPPORT_COPY[message.feedback].yes, SUPPORT_COPY[message.feedback].no].map(
                      (label) => (
                        <Button
                          key={label}
                          type="button"
                          size="sm"
                          variant="outline"
                          className="h-auto whitespace-normal py-2"
                          disabled={Boolean(typingLanguage) || feedbackPromptIndex !== index}
                          onClick={() => {
                            setDraft(label);
                            inputRef.current?.focus();
                          }}
                        >
                          {label}
                        </Button>
                      ),
                    )}
                  </div>
                )}
              </div>
            </div>
          ))}
          {streamingText && (
            <div className="flex items-start gap-3" aria-live="off">
              <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-xl bg-primary/10 text-primary">
                <Bot className="h-4 w-4" />
              </div>
              <div
                dir="auto"
                aria-busy="true"
                className="max-w-[85%] whitespace-pre-wrap break-words rounded-2xl rounded-tl-sm border border-border/60 bg-card px-4 py-3 text-sm leading-relaxed sm:max-w-[75%]"
              >
                <SupportMessageText text={streamingText} />
              </div>
            </div>
          )}
          {typingLanguage && !streamingText && (
            <div
              className="flex items-start gap-3"
              role="status"
              aria-label={SUPPORT_COPY[typingLanguage].typing}
            >
              <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-xl bg-primary/10 text-primary">
                <Bot className="h-4 w-4" />
              </div>
              <div className="rounded-2xl rounded-tl-sm border border-border/60 bg-card px-4 py-3 shadow-sm">
                <div className="mb-1 flex gap-1" aria-hidden="true">
                  {[0, 150, 300].map((delay) => (
                    <span
                      key={delay}
                      className="h-1.5 w-1.5 animate-bounce rounded-full bg-primary/65 motion-reduce:animate-none"
                      style={{ animationDelay: `${delay}ms` }}
                    />
                  ))}
                </div>
                <p dir="auto" className="text-xs text-muted-foreground">
                  {SUPPORT_COPY[typingLanguage].typing}
                </p>
              </div>
            </div>
          )}
        </div>

        <form
          onSubmit={sendMessage}
          className="shrink-0 border-t border-border/60 bg-card p-3 sm:p-5"
        >
          {aiStatus && aiStatus !== "ready" && aiStatus !== "saved" && (
            <p role="status" className="mb-3 text-xs leading-5 text-muted-foreground">
              {aiStatus === "not-configured"
                ? "AI support is not connected. Saved reporting guides are available."
                : aiStatus === "rate-limited"
                  ? "AI support is busy. Here is help from our saved reporting guides."
                  : "AI support is temporarily unavailable. Saved reporting guides are available."}
            </p>
          )}
          <div className="flex items-end gap-2 rounded-2xl border border-border/80 bg-background/70 p-2 shadow-[var(--shadow-inset)] focus-within:border-primary/40 focus-within:ring-2 focus-within:ring-primary/10 sm:gap-3">
            <Textarea
              ref={inputRef}
              value={draft}
              onChange={(event) => setDraft(event.target.value)}
              dir="auto"
              aria-label="Message to support"
              placeholder="Type your message..."
              maxLength={2000}
              rows={2}
              className="max-h-36 min-h-12 min-w-0 resize-none border-0 bg-transparent px-2 py-2 text-sm shadow-none focus-visible:ring-0"
              onKeyDown={(event) => {
                if (event.key === "Enter" && !event.shiftKey && !event.nativeEvent.isComposing) {
                  event.preventDefault();
                  sendMessage();
                }
              }}
            />
            {typingLanguage ? (
              <Button
                type="button"
                variant="outline"
                className="h-11 shrink-0"
                onClick={() => requestAbort.current?.abort()}
                aria-label="Stop response"
              >
                <Square className="h-4 w-4" />
                Stop
              </Button>
            ) : (
              <Button
                type="submit"
                disabled={!draft.trim()}
                className="h-11 shrink-0 gap-2 rounded-xl px-4 shadow-[var(--shadow-elegant)] sm:px-5"
                aria-label="Send message"
              >
                <Send className="h-4 w-4" />
                <span>Send</span>
              </Button>
            )}
          </div>
        </form>
      </Card>
    </main>
  );
}
