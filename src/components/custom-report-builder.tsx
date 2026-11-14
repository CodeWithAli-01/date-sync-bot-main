import { useEffect, useRef, useState } from "react";
import {
  AlertTriangle,
  Check,
  Download,
  FileSpreadsheet,
  Loader2,
  Sparkles,
  Upload,
  X,
  Eye,
  Plus,
  Trash2,
} from "lucide-react";
import { Button } from "@/components/ui/button";
import { Card } from "@/components/ui/card";
import { Input } from "@/components/ui/input";
import { Textarea } from "@/components/ui/textarea";
import { supabase } from "@/integrations/supabase/client";
import { useReportWorker } from "@/hooks/use-report-worker";
import { planCustomReport } from "@/lib/report-planner";
import {
  reportPlanSchema,
  validateReportPlan,
  type ReportPlan,
  type ReportMetadata,
  type ReportFilter,
} from "@/lib/dynamic-report-plan";
import { describeReportPlan } from "@/lib/dynamic-report-engine";
import type { ReportInspection, ReportPreview } from "@/lib/dynamic-report-protocol";

const selectClass =
  "min-h-11 w-full min-w-0 rounded-lg border border-input bg-card px-3 py-2 text-sm";
const operators: Record<ReportFilter["operator"], string> = {
  equals: "equals",
  notEquals: "does not equal",
  contains: "contains",
  notContains: "does not contain",
  gt: "is greater than",
  gte: "is at least",
  lt: "is less than",
  lte: "is at most",
  between: "is between",
  isEmpty: "is blank",
  isNotEmpty: "is not blank",
};
type ChatTurn = { role: "user" | "assistant"; content: string };
export function CustomReportBuilder({ seed }: { seed: { text: string; id: number } }) {
  const worker = useReportWorker();
  const [fileName, setFileName] = useState("");
  const [inspection, setInspection] = useState<ReportInspection | null>(null);
  const [headerDraft, setHeaderDraft] = useState(1);
  const [instruction, setInstruction] = useState(seed.text);
  const [turns, setTurns] = useState<ChatTurn[]>([]);
  const [plan, setPlan] = useState<ReportPlan | null>(null);
  const [explanation, setExplanation] = useState("");
  const [preview, setPreview] = useState<ReportPreview | null>(null);
  const [busy, setBusy] = useState<"file" | "sheet" | "planning" | "preview" | "export" | null>(
    null,
  );
  const [error, setError] = useState("");
  const [downloaded, setDownloaded] = useState(false);
  const input = useRef<HTMLInputElement>(null);
  const requestAbort = useRef<AbortController | null>(null);
  const revision = useRef(0);
  const previewRef = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (seed.text) setInstruction(seed.text);
  }, [seed]);
  useEffect(
    () => () => {
      revision.current++;
      requestAbort.current?.abort();
    },
    [],
  );
  const invalidate = () => {
    setPreview(null);
    setDownloaded(false);
    setError("");
  };
  const changePlan = (update: ReportPlan) => {
    setPlan(update);
    invalidate();
  };
  const clear = () => {
    revision.current++;
    requestAbort.current?.abort();
    worker.reset();
    setInspection(null);
    setFileName("");
    setPlan(null);
    setTurns([]);
    setExplanation("");
    invalidate();
  };
  const load = async (file: File) => {
    if (busy) return;
    clear();
    setBusy("file");
    try {
      const reply = await worker.request({ type: "load", file });
      if (reply.type !== "inspection") throw new Error("The workbook could not be inspected.");
      setInspection(reply.data);
      setHeaderDraft(reply.data.headerRow);
      setFileName(file.name);
    } catch (e) {
      setError(e instanceof Error ? e.message : "The file could not be read.");
    } finally {
      setBusy(null);
    }
  };
  const selectSheet = async (sheet: string, headerRow: number) => {
    if (busy || !inspection) return;
    setBusy("sheet");
    setError("");
    setPlan(null);
    setTurns([]);
    setExplanation("");
    invalidate();
    try {
      const reply = await worker.request({ type: "select", sheet, headerRow });
      if (reply.type !== "inspection") throw new Error("The selected sheet could not be read.");
      setInspection(reply.data);
      setHeaderDraft(reply.data.headerRow);
    } catch (e) {
      setInspection(null);
      setError(
        e instanceof Error ? e.message : "The sheet could not be read. Upload the file again.",
      );
    } finally {
      setBusy(null);
    }
  };
  const propose = async () => {
    if (!inspection || !instruction.trim() || busy) return;
    const version = ++revision.current;
    const controller = new AbortController();
    requestAbort.current = controller;
    const question = instruction.trim();
    setBusy("planning");
    setError("");
    setPreview(null);
    setDownloaded(false);
    try {
      const session = await supabase.auth.getSession();
      if (!session.data.session) throw new Error("Sign in again to use AI report planning.");
      const answer = await planCustomReport({
        data: {
          metadata: inspection.metadata,
          currentPlan: plan,
          messages: [...turns.slice(-3), { role: "user", content: question }],
        },
        headers: { Authorization: "Bearer " + session.data.session.access_token },
        signal: controller.signal,
      });
      if (version !== revision.current || controller.signal.aborted) return;
      if (answer.status !== "ready") {
        if (answer.status === "not-configured")
          throw new Error(
            "AI planning is not connected. You can start with all rows and adjust filters below.",
          );
        if (answer.status === "rate-limited")
          throw new Error(
            "AI planning is busy. Try again in " +
              (answer.retryAfterSeconds ?? 30) +
              " seconds, or edit the current rules.",
          );
        if (answer.status === "invalid-plan")
          throw new Error(
            "The AI could not produce valid rules. Try naming the columns and calculations more explicitly.",
          );
        throw new Error(
          "AI planning is temporarily unavailable. Your source and current rules are still available.",
        );
      }
      setExplanation(answer.proposal.message);
      if (answer.proposal.plan)
        setPlan(validateReportPlan(answer.proposal.plan, inspection.metadata));
      setTurns((current) => [
        ...current.slice(-3),
        { role: "user", content: question },
        { role: "assistant", content: answer.proposal.message },
      ]);
      setInstruction("");
    } catch (e) {
      if (!controller.signal.aborted)
        setError(e instanceof Error ? e.message : "The report could not be planned.");
    } finally {
      if (version === revision.current) {
        setBusy(null);
        requestAbort.current = null;
      }
    }
  };
  const runPreview = async () => {
    if (!plan || !inspection || busy) return;
    setBusy("preview");
    setError("");
    try {
      const validated = validateReportPlan(plan, inspection.metadata);
      const reply = await worker.request({ type: "preview", plan: validated });
      if (reply.type !== "preview") throw new Error("The preview could not be prepared.");
      setPlan(validated);
      setPreview(reply.data);
      setTimeout(
        () =>
          previewRef.current?.scrollIntoView({
            behavior: window.matchMedia("(prefers-reduced-motion: reduce)").matches
              ? "instant"
              : "smooth",
            block: "start",
          }),
        0,
      );
    } catch (e) {
      setPreview(null);
      setError(e instanceof Error ? e.message : "The preview could not be prepared.");
    } finally {
      setBusy(null);
    }
  };
  const download = async () => {
    if (!preview || busy) return;
    setBusy("export");
    setError("");
    try {
      const reply = await worker.request({ type: "export" });
      if (reply.type !== "export") throw new Error("The report could not be exported.");
      const url = URL.createObjectURL(reply.data.blob),
        link = document.createElement("a");
      link.href = url;
      link.download = reply.data.fileName;
      document.body.append(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 10_000);
      setDownloaded(true);
    } catch (e) {
      setError(e instanceof Error ? e.message : "The export could not be prepared.");
    } finally {
      setBusy(null);
    }
  };
  const metadata = inspection?.metadata;
  const sourceFields = metadata
    ? [
        ...metadata.columns,
        ...(plan?.calculations ?? []).map((c) => ({
          id: c.id,
          label: c.label,
          type: "number",
          missing: 0,
        })),
      ]
    : [];
  const outputFields = plan?.metrics.length
    ? [
        ...sourceFields.filter((c) => plan.groupBy.includes(c.id)),
        ...plan.metrics.map((m) => ({ id: m.id, label: m.label })),
        ...plan.postCalculations.map((c) => ({ id: c.id, label: c.label })),
      ]
    : [
        ...sourceFields,
        ...(plan?.postCalculations ?? []).map((c) => ({ id: c.id, label: c.label })),
      ];
  return (
    <main className="space-y-5">
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight">Build a custom report</h1>
          <p className="mt-2 max-w-2xl text-sm leading-6 text-muted-foreground">
            Describe the report you need. Review the rules, preview your data, then download the
            workbook.
          </p>
        </div>
        <span className="rounded-full border border-border bg-card px-3 py-1.5 text-xs text-muted-foreground">
          Excel &amp; CSV
        </span>
      </div>
      <div className="custom-report-layout">
        <div className="min-w-0 space-y-5">
          <Card className="space-y-4 p-5 sm:p-6">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex min-w-0 items-center gap-3">
                <span className="tool-icon">
                  <FileSpreadsheet />
                </span>
                <div className="min-w-0">
                  <h2 className="font-semibold">Your source data</h2>
                  <p
                    className="mt-1 max-w-sm truncate text-xs text-muted-foreground"
                    title={fileName}
                  >
                    {fileName || "Upload one workbook or CSV to get started"}
                  </p>
                </div>
              </div>
              <div className="flex gap-2">
                <Button
                  variant="outline"
                  disabled={Boolean(busy)}
                  onClick={() => input.current?.click()}
                >
                  <Upload />
                  {busy === "file"
                    ? "Reading file..."
                    : inspection
                      ? "Replace file"
                      : "Choose file"}
                </Button>
                {inspection && (
                  <Button
                    variant="ghost"
                    size="icon"
                    disabled={Boolean(busy)}
                    aria-label="Remove source file"
                    onClick={clear}
                  >
                    <X />
                  </Button>
                )}
              </div>
            </div>
            <input
              ref={input}
              type="file"
              accept=".xlsx,.xlsm,.csv"
              className="hidden"
              aria-label="Upload report workbook"
              onChange={(event) => {
                const file = event.target.files?.[0];
                event.target.value = "";
                if (file) void load(file);
              }}
            />
            <p className="text-xs leading-5 text-muted-foreground">
              Workbook rows stay on this device. AI receives the selected sheet name, column names
              and types, and row counts. Up to 8 MB, 50,000 rows, and 80 columns.
            </p>
            {(busy === "file" || busy === "sheet") && (
              <p role="status" className="flex items-center gap-2 text-sm text-primary">
                <Loader2 className="h-4 w-4 animate-spin" />
                Inspecting workbook structure...
              </p>
            )}
            {inspection && (
              <div className="flex flex-wrap items-end gap-3">
                <label className="min-w-0 flex-[2_1_12rem] text-sm font-medium">
                  Source sheet
                  <select
                    aria-label="Source sheet"
                    className={selectClass + " mt-2"}
                    disabled={Boolean(busy)}
                    value={metadata!.sheet}
                    onChange={(e) => {
                      const sheet = inspection.sheets.find((s) => s.name === e.target.value)!;
                      void selectSheet(sheet.name, sheet.headerRow);
                    }}
                  >
                    {inspection.sheets.map((sheet) => (
                      <option key={sheet.name} value={sheet.name}>
                        {sheet.name}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="min-w-0 flex-[1_1_7rem] text-sm font-medium">
                  Header row
                  <Input
                    className="mt-2 min-h-11"
                    type="number"
                    min={1}
                    max={100}
                    value={headerDraft}
                    disabled={Boolean(busy)}
                    onChange={(e) => setHeaderDraft(Number(e.target.value))}
                  />
                </label>
                <Button
                  variant="outline"
                  disabled={Boolean(busy) || headerDraft === inspection.headerRow}
                  onClick={() => void selectSheet(metadata!.sheet, headerDraft)}
                >
                  Apply header
                </Button>
              </div>
            )}
            {metadata && (
              <div className="flex flex-wrap gap-3 text-xs">
                <span className="rounded-md bg-muted px-3 py-2">
                  {metadata.rowCount.toLocaleString()} data rows
                </span>
                <span className="rounded-md bg-muted px-3 py-2">
                  {metadata.columns.length} columns
                </span>
                <span className="rounded-md bg-muted px-3 py-2">
                  {metadata.columns.reduce((n, c) => n + c.missing, 0).toLocaleString()} blank cells
                </span>
              </div>
            )}
            {inspection && (
              <details className="rounded-lg border border-border p-3">
                <summary className="cursor-pointer text-sm font-medium">
                  Inspect columns and sample rows
                </summary>
                <div
                  className="mt-3 max-h-64 overflow-auto"
                  tabIndex={0}
                  role="region"
                  aria-label="Source columns"
                >
                  <table className="w-full text-left text-xs">
                    <thead>
                      <tr>
                        <th className="p-2">Column</th>
                        <th className="p-2">Type</th>
                        <th className="p-2">Blank</th>
                      </tr>
                    </thead>
                    <tbody>
                      {metadata!.columns.map((c) => (
                        <tr key={c.id} className="border-t border-border">
                          <td className="p-2">{c.label}</td>
                          <td className="p-2">{c.type}</td>
                          <td className="p-2">{c.missing}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <div
                  className="mt-3 max-h-48 overflow-auto"
                  tabIndex={0}
                  role="region"
                  aria-label="Source sample"
                >
                  <table className="w-full text-left text-xs">
                    <thead>
                      <tr>
                        {metadata!.columns.map((c) => (
                          <th key={c.id} className="whitespace-nowrap p-2">
                            {c.label}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {inspection.sample.map((row, index) => (
                        <tr key={index} className="border-t border-border">
                          {metadata!.columns.map((c) => (
                            <td key={c.id} className="max-w-64 truncate whitespace-nowrap p-2">
                              {String(row[c.id] ?? "")}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </details>
            )}
          </Card>
          <Card className="space-y-4 p-5 sm:p-6">
            <div className="flex items-center gap-2">
              <Sparkles className="h-4 w-4 text-primary" />
              <h2 className="font-semibold">
                {plan ? "Refine your report" : "Describe your report"}
              </h2>
            </div>
            <form
              onSubmit={(e) => {
                e.preventDefault();
                void propose();
              }}
              className="space-y-3"
            >
              <label className="block text-sm font-medium" htmlFor="custom-report-request">
                What should the report show?
              </label>
              <Textarea
                id="custom-report-request"
                value={instruction}
                maxLength={2000}
                rows={4}
                disabled={Boolean(busy)}
                placeholder="For example: group by Region, total Planned and Unplanned calls, calculate planned percentage, and show the top 10 regions."
                onChange={(e) => setInstruction(e.target.value)}
              />
              <div className="flex flex-wrap gap-2">
                {busy === "planning" ? (
                  <Button
                    type="button"
                    variant="outline"
                    onClick={() => requestAbort.current?.abort()}
                  >
                    <X />
                    Stop planning
                  </Button>
                ) : (
                  <Button
                    type="submit"
                    disabled={!inspection || !instruction.trim() || Boolean(busy)}
                  >
                    <Sparkles />
                    {plan ? "Update report rules" : "Suggest report rules"}
                  </Button>
                )}
                <Button
                  type="button"
                  variant="outline"
                  disabled={!inspection || Boolean(busy)}
                  onClick={() => {
                    changePlan(
                      reportPlanSchema.parse({
                        title: "Custom report",
                        columns: metadata!.columns.map((c) => c.id),
                      }),
                    );
                    setExplanation(
                      "Start with all source rows. Adjust filters, columns and sorting, then preview.",
                    );
                  }}
                >
                  Start with all rows
                </Button>
              </div>
            </form>
            {!inspection && (
              <p className="text-xs text-muted-foreground">
                Upload a source file to enable planning.
              </p>
            )}
            {busy === "planning" && (
              <p role="status" className="flex items-center gap-2 text-sm text-primary">
                <Loader2 className="h-4 w-4 animate-spin" />
                Preparing a plan from your column structure...
              </p>
            )}
            {explanation && (
              <p role="status" className="rounded-lg bg-muted p-3 text-sm leading-6">
                {explanation}
              </p>
            )}
          </Card>
          {plan && metadata && (
            <Card className="space-y-4 p-5 sm:p-6">
              <h2 className="font-semibold">Review report rules</h2>
              <div className="grid grid-cols-[repeat(auto-fit,minmax(min(100%,14rem),1fr))] gap-3">
                <label className="text-sm font-medium">
                  Report title
                  <Input
                    value={plan.title}
                    maxLength={80}
                    className="mt-2 min-h-11"
                    disabled={Boolean(busy)}
                    onChange={(e) => changePlan({ ...plan, title: e.target.value })}
                  />
                </label>
                <label className="text-sm font-medium">
                  Maximum rows
                  <Input
                    type="number"
                    min={1}
                    max={10000}
                    value={plan.limit}
                    className="mt-2 min-h-11"
                    disabled={Boolean(busy)}
                    onChange={(e) => changePlan({ ...plan, limit: Number(e.target.value) })}
                  />
                </label>
              </div>
              <ul className="space-y-2 rounded-lg bg-muted p-4 text-sm leading-6">
                {describeReportPlan(plan, metadata).map((line, index) => (
                  <li key={index} className="flex items-start gap-2">
                    <Check className="mt-1 h-3.5 w-3.5 shrink-0 text-primary" />
                    <span>{line}</span>
                  </li>
                ))}
              </ul>
              <details className="rounded-lg border border-border p-3">
                <summary className="cursor-pointer text-sm font-medium">
                  Adjust columns, filters and sorting
                </summary>
                <fieldset disabled={Boolean(busy)} className="mt-4 space-y-4">
                  <legend className="sr-only">Report adjustments</legend>
                  <div>
                    <p className="mb-2 text-xs font-semibold text-muted-foreground">
                      Include columns
                    </p>
                    <div className="grid max-h-48 gap-2 overflow-auto sm:grid-cols-2">
                      {outputFields.map((c) => (
                        <label
                          key={c.id}
                          className="flex min-h-11 items-center gap-2 rounded-md border border-border px-3 py-2 text-sm"
                        >
                          <input
                            type="checkbox"
                            checked={plan.columns.includes(c.id)}
                            onChange={(e) =>
                              changePlan({
                                ...plan,
                                columns: e.target.checked
                                  ? [...plan.columns, c.id]
                                  : plan.columns.filter((id) => id !== c.id),
                              })
                            }
                          />
                          {c.label}
                        </label>
                      ))}
                    </div>
                  </div>
                  <div className="space-y-3">
                    <div className="flex items-center justify-between gap-2">
                      <p className="text-xs font-semibold text-muted-foreground">Source filters</p>
                      <Button
                        size="sm"
                        variant="outline"
                        disabled={plan.filters.length >= 12}
                        onClick={() =>
                          changePlan({
                            ...plan,
                            filters: [
                              ...plan.filters,
                              { columnId: sourceFields[0].id, operator: "equals", value: "" },
                            ],
                          })
                        }
                      >
                        <Plus />
                        Add filter
                      </Button>
                    </div>
                    {plan.filters.map((filter, index) => (
                      <div
                        key={index}
                        className="grid gap-2 rounded-lg border border-border p-3 sm:grid-cols-2"
                      >
                        <label className="text-xs">
                          Column
                          <select
                            aria-label={"Filter " + (index + 1) + " column"}
                            className={selectClass + " mt-1"}
                            value={filter.columnId}
                            onChange={(e) =>
                              changePlan({
                                ...plan,
                                filters: plan.filters.map((f, i) =>
                                  i === index ? { ...f, columnId: e.target.value } : f,
                                ),
                              })
                            }
                          >
                            {sourceFields.map((c) => (
                              <option key={c.id} value={c.id}>
                                {c.label}
                              </option>
                            ))}
                          </select>
                        </label>
                        <label className="text-xs">
                          Condition
                          <select
                            aria-label={"Filter " + (index + 1) + " condition"}
                            className={selectClass + " mt-1"}
                            value={filter.operator}
                            onChange={(e) =>
                              changePlan({
                                ...plan,
                                filters: plan.filters.map((f, i) =>
                                  i === index
                                    ? { ...f, operator: e.target.value as ReportFilter["operator"] }
                                    : f,
                                ),
                              })
                            }
                          >
                            {Object.entries(operators).map(([key, text]) => (
                              <option key={key} value={key}>
                                {text}
                              </option>
                            ))}
                          </select>
                        </label>
                        {!["isEmpty", "isNotEmpty"].includes(filter.operator) && (
                          <label className="text-xs">
                            Value
                            <Input
                              className="mt-1 min-h-11"
                              value={String(filter.value ?? "")}
                              onChange={(e) =>
                                changePlan({
                                  ...plan,
                                  filters: plan.filters.map((f, i) =>
                                    i === index ? { ...f, value: e.target.value } : f,
                                  ),
                                })
                              }
                            />
                          </label>
                        )}
                        {filter.operator === "between" && (
                          <label className="text-xs">
                            End value
                            <Input
                              className="mt-1 min-h-11"
                              value={String(filter.valueTo ?? "")}
                              onChange={(e) =>
                                changePlan({
                                  ...plan,
                                  filters: plan.filters.map((f, i) =>
                                    i === index ? { ...f, valueTo: e.target.value } : f,
                                  ),
                                })
                              }
                            />
                          </label>
                        )}
                        <Button
                          variant="ghost"
                          size="sm"
                          className="justify-self-start"
                          aria-label={"Remove filter " + (index + 1)}
                          onClick={() =>
                            changePlan({
                              ...plan,
                              filters: plan.filters.filter((_, i) => i !== index),
                            })
                          }
                        >
                          <Trash2 />
                          Remove filter
                        </Button>
                      </div>
                    ))}
                    {plan.filters.length > 1 && (
                      <label className="block text-xs">
                        Match
                        <select
                          className={selectClass + " mt-1"}
                          value={plan.filterMode}
                          onChange={(e) =>
                            changePlan({ ...plan, filterMode: e.target.value as "all" | "any" })
                          }
                        >
                          <option value="all">All conditions</option>
                          <option value="any">Any condition</option>
                        </select>
                      </label>
                    )}
                  </div>
                  <div className="grid gap-2 sm:grid-cols-2">
                    <label className="text-xs">
                      Sort by
                      <select
                        className={selectClass + " mt-1"}
                        value={plan.sortBy[0]?.columnId ?? ""}
                        onChange={(e) =>
                          changePlan({
                            ...plan,
                            sortBy: e.target.value
                              ? [
                                  {
                                    columnId: e.target.value,
                                    direction: plan.sortBy[0]?.direction ?? "asc",
                                  },
                                ]
                              : [],
                          })
                        }
                      >
                        <option value="">Source order</option>
                        {outputFields.map((c) => (
                          <option key={c.id} value={c.id}>
                            {c.label}
                          </option>
                        ))}
                      </select>
                    </label>
                    <label className="text-xs">
                      Order
                      <select
                        className={selectClass + " mt-1"}
                        value={plan.sortBy[0]?.direction ?? "asc"}
                        disabled={!plan.sortBy.length}
                        onChange={(e) =>
                          changePlan({
                            ...plan,
                            sortBy: plan.sortBy.map((s, i) =>
                              i === 0 ? { ...s, direction: e.target.value as "asc" | "desc" } : s,
                            ),
                          })
                        }
                      >
                        <option value="asc">Ascending</option>
                        <option value="desc">Descending</option>
                      </select>
                    </label>
                  </div>
                </fieldset>
              </details>
              <Button
                disabled={Boolean(busy) || !plan.columns.length}
                onClick={() => void runPreview()}
              >
                {busy === "preview" ? <Loader2 className="animate-spin" /> : <Eye />}Preview report
              </Button>
              <p className="text-xs leading-5 text-muted-foreground">
                Preview runs these rules on your local data. You can revise the request before
                downloading.
              </p>
            </Card>
          )}
          {error && (
            <div
              role="alert"
              className="flex items-start gap-3 rounded-xl border border-destructive/30 bg-destructive/5 p-4 text-sm leading-6 text-destructive"
            >
              <AlertTriangle className="mt-1 h-4 w-4 shrink-0" />
              <p>{error}</p>
            </div>
          )}
          {preview && (
            <Card ref={previewRef} className="overflow-hidden">
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-border p-5">
                <div>
                  <h2 className="font-semibold">Report preview</h2>
                  <p className="mt-1 text-xs text-muted-foreground">
                    {preview.matchedRows.toLocaleString()} of {preview.sourceRows.toLocaleString()}{" "}
                    source rows matched. {preview.exportRows.toLocaleString()} output rows.
                  </p>
                </div>
                <Button disabled={Boolean(busy)} onClick={() => void download()}>
                  {busy === "export" ? <Loader2 className="animate-spin" /> : <Download />}Download
                  Excel
                </Button>
              </div>
              <div
                className="max-h-[28rem] overflow-auto"
                tabIndex={0}
                role="region"
                aria-label="Custom report preview"
              >
                <table className="w-full text-left text-sm">
                  <thead className="sticky top-0 bg-muted">
                    <tr>
                      {preview.columns.map((c) => (
                        <th key={c.id} className="whitespace-nowrap px-4 py-3 font-semibold">
                          {c.label}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {preview.rows.map((row, index) => (
                      <tr key={index} className="border-t border-border">
                        {preview.columns.map((c) => (
                          <td
                            key={c.id}
                            className="max-w-xs truncate whitespace-nowrap px-4 py-3"
                            title={String(row[c.id] ?? "")}
                          >
                            {formatValue(row[c.id])}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
                {!preview.rows.length && (
                  <p className="p-6 text-center text-sm text-muted-foreground">
                    No rows match these rules. Adjust a filter and preview again.
                  </p>
                )}
              </div>
              <div className="space-y-2 border-t border-border p-4 text-xs leading-5 text-muted-foreground">
                {preview.columns.length > 4 && <p>Scroll the table sideways to see all columns.</p>}
                {preview.exportRows > preview.rows.length && (
                  <p>
                    Showing the first {preview.rows.length} rows. The download includes all{" "}
                    {preview.exportRows.toLocaleString()} result rows.
                  </p>
                )}
                {preview.warnings.map((warning, index) => (
                  <p key={index}>{warning}</p>
                ))}
                {downloaded && (
                  <p role="status" className="font-medium text-success">
                    Your Excel download is ready. The workbook includes a Report rules sheet.
                  </p>
                )}
              </div>
            </Card>
          )}
        </div>
        <aside className="space-y-4">
          <Card className="p-5">
            <h2 className="font-semibold">What you can ask for</h2>
            <ul className="mt-4 space-y-3 text-sm leading-6 text-muted-foreground">
              <li>Filter by date, team, value, or missing data.</li>
              <li>Group by region or employee and calculate totals or averages.</li>
              <li>Count unique doctors, calls, or employees.</li>
              <li>Calculate differences, ratios, and percentages.</li>
              <li>Sort results and return the top rows.</li>
            </ul>
            <p className="mt-4 border-t border-border pt-4 text-xs leading-5 text-muted-foreground">
              One selected sheet per report. For joins, macros, or unsupported calculations, the
              assistant will ask you to simplify or clarify.
            </p>
          </Card>
          {metadata && (
            <Card className="p-5">
              <h2 className="font-semibold">Data quality</h2>
              <p className="mt-3 text-sm leading-6 text-muted-foreground">
                {metadata.columns.filter((c) => c.missing > 0).length} columns contain blanks.
                Numeric summaries exclude missing or non-numeric values.
              </p>
              {inspection!.warnings.map((warning, index) => (
                <p key={index} className="mt-3 text-xs leading-5 text-muted-foreground">
                  {warning}
                </p>
              ))}
            </Card>
          )}
        </aside>
      </div>
    </main>
  );
}
function formatValue(value: unknown): string {
  if (value === null || value === undefined) return "";
  if (typeof value === "number")
    return value.toLocaleString(undefined, { maximumFractionDigits: 4 });
  return String(value);
}
