import { useRef, useState, type ReactNode } from "react";
import { Check, CheckCircle2, Download, Eye, FileSpreadsheet, FileText, Loader2, ShieldCheck, Sparkles } from "lucide-react";
import { toast } from "sonner";
import { UploadCard, EmptyHint, FilePill } from "@/components/report-upload-card";
import { Button } from "@/components/ui/button";
import { Card } from "@/components/ui/card";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select";
import { DEFAULT_ALLOWED_DOCTOR_VISITS, doctorFrequency, duplicateDoctorVisit } from "@/lib/doctor-visit-processor";

const frequencyOptions = Array.from({ length: 15 }, (_, index) => String(index + 1));
const duplicateSteps = ["Filter MIO", "Match Doctor", "Match Speciality", "Match Hospital/Clinic", "Match Location ID"];
const duplicateRules = [
  "Employee codes must differ.",
  "Both employees must have the MIO designation.",
  "Doctor names must match after trimming spaces and ignoring case.",
  "Speciality, Hospital/Clinic Name, and Location ID must match, in that order.",
  "Visits can occur on different dates. Doctor IDs confirm the match when both are available.",
  "Base Town and Brick Name differences appear in the verification summary.",
  "If you upload a sample, both employees must match its Employee Code and Team when the sample includes Team.",
];
const cardClass = "border-border bg-card shadow-[var(--shadow-soft)]";
const accept = ".xlsx,.xlsm";
const automatic = "automatic";
const fileKey = (file: File) => JSON.stringify([file.name, file.size, file.lastModified]);

type ReportResult = { blob: Blob; summary: string[] };

export function DoctorVisitReport({ frequency, buildPreview }: {
  frequency: boolean;
  buildPreview: (blob: Blob) => Promise<ReactNode>;
}) {
  const [sample, setSample] = useState<File | null>(null);
  const [calls, setCalls] = useState<File[]>([]);
  const [gap, setGap] = useState(automatic);
  const [allowedVisits, setAllowedVisits] = useState(automatic);
  const [result, setResult] = useState<ReportResult | null>(null);
  const [error, setError] = useState("");
  const [processing, setProcessing] = useState(false);
  const [preview, setPreview] = useState<ReactNode>(null);
  const [previewLoading, setPreviewLoading] = useState(false);
  const sampleInput = useRef<HTMLInputElement>(null);
  const callsInput = useRef<HTMLInputElement>(null);
  const previewRef = useRef<HTMLDivElement>(null);
  const title = frequency ? "Doctor Frequency" : "Duplicate Doctor Visit";
  const locked = processing || previewLoading;
  const selectedGap = gap === automatic ? null : Number(gap);
  const selectedAllowance = allowedVisits === automatic ? null : Number(allowedVisits);
  const sampleUpload = {
    title: frequency ? "Sample File" : "Sample File (optional)", hint: "Choose sample file",
    icon: FileText, files: sample ? [sample] : [],
    add: (files: File[]) => setSample(files[0] ?? null), remove: () => setSample(null),
    input: sampleInput, multiple: false,
    subtitle: frequency ? "Upload the sample employee file" : "Limit matching to employees in the sample",
  };
  const callUpload = {
    title: "Call Log", hint: frequency ? "Choose one or more call logs" : "Choose call log",
    icon: FileSpreadsheet, files: calls, input: callsInput, multiple: frequency,
    add: (files: File[]) => setCalls((current) => frequency
      ? [...new Map([...current, ...files].map((file) => [fileKey(file), file])).values()]
      : files.slice(0, 1)),
    remove: (file: File) => setCalls((current) => current.filter((item) => item !== file)),
    subtitle: frequency ? "Upload daily or monthly Call Log Excel files together" : "Upload the daily or monthly Call Log Excel",
  };
  const uploads = [sampleUpload, callUpload];
  const steps = [
    ...uploads.filter(({ input }) => frequency || input === callsInput || sample)
      .map(({ title, files }) => ({ label: "Upload " + title, done: files.length > 0 })),
    ...(!frequency ? [{
      label: sample ? "Apply Sample Filter" : "Apply Sample Filter (skipped: no sample)",
      done: Boolean(sample && result),
    }] : []),
    ...(frequency ? [
      "Match Employees",
      `Count Doctor Visits (allowed: ${selectedAllowance ?? DEFAULT_ALLOWED_DOCTOR_VISITS})`,
      ...(selectedGap === null ? [] : [`Check Gaps (${selectedGap} days)`]),
    ] : duplicateSteps).map((label) => ({ label, done: Boolean(result) })),
    { label: "Generate Report", done: Boolean(result) },
    { label: "Preview opened", done: Boolean(preview) },
  ];

  function resetResult() {
    setResult(null);
    setPreview(null);
    setError("");
  }

  async function generate() {
    if (!calls.length || (frequency && !sample)) return;
    resetResult();
    setProcessing(true);
    try {
      const report = frequency && sample
        ? await doctorFrequency(await Promise.all(calls.map((file) => file.arrayBuffer())),
          await sample.arrayBuffer(), selectedGap, selectedAllowance)
        : await duplicateDoctorVisit(await calls[0].arrayBuffer(), false, await sample?.arrayBuffer());
      const blob = new Blob([report.buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      setResult({ blob, summary: report.summary });
      toast.success(title + " report ready.");
    } catch (cause) {
      const message = cause instanceof Error ? cause.message : "Unable to generate the report.";
      setError(message);
      toast.error(message);
    } finally {
      setProcessing(false);
    }
  }

  async function openPreview() {
    if (!result) return;
    setPreviewLoading(true);
    try {
      setPreview(await buildPreview(result.blob));
      window.setTimeout(() => previewRef.current?.scrollIntoView({ behavior: "smooth", block: "start" }), 0);
    } catch {
      toast.error("Unable to open the report preview.");
    } finally {
      setPreviewLoading(false);
    }
  }

  function download() {
    if (!result) return;
    const url = URL.createObjectURL(result.blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = title + ".xlsx";
    link.click();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  return (
    <main className="report-workbench">
      <div className="min-w-0 space-y-5">
        <div className="report-input-grid">
          {uploads.map(({ title: label, subtitle, hint, icon: Icon, files, add, remove, input, multiple }, index) => (
            <UploadCard key={label} step={index + 1} title={label.endsWith("(optional)") ? label : label + " (Excel)"}
              subtitle={files.length > 1 ? `${files.length} files selected` : files.length === 1 ? "File selected" : subtitle}
              icon={<Icon className="h-5 w-5" />} accept={accept} ready={files.length > 0}
              onClick={() => { if (!locked) input.current?.click(); }}>
              <input ref={input} type="file" aria-label={label + " (Excel)"} accept={accept} multiple={multiple}
                className="hidden" disabled={locked}
                onChange={(event) => {
                  const selected = Array.from(event.currentTarget.files ?? []);
                  event.currentTarget.value = "";
                  if (!selected.length) return;
                  add(selected);
                  resetResult();
                }} />
              {files.length ? (
                <div className="space-y-2">
                  {files.map((file) => <FilePill key={fileKey(file)} name={file.name} color="primary" onRemove={() => {
                    if (locked) return;
                    remove(file);
                    resetResult();
                  }} />)}
                </div>
              ) : <EmptyHint icon={<FileSpreadsheet className="h-5 w-5" />} label={hint} />}
            </UploadCard>
          ))}
        </div>

        <Card className={cardClass + " flex flex-col gap-4 p-6 md:flex-row md:items-center md:justify-between"}>
          <div className="min-w-0">
            <div className="text-xs font-semibold text-primary">Step {uploads.length + 1}</div>
            <h2 className="mt-1 text-lg font-semibold text-foreground">Generate {title} report</h2>
            <p className="text-sm text-muted-foreground">
              {frequency ? "Match employees to the sample and check monthly doctor visits." : "Find doctors visited by different MIO employees."}
            </p>
          </div>
          <Button size="lg" className="w-full shrink-0 shadow-[var(--shadow-elegant)] md:w-auto"
            disabled={!calls.length || (frequency && !sample) || locked} onClick={generate}>
            {processing ? <Loader2 className="animate-spin" /> : <Sparkles />}
            {processing ? "Processing..." : "Generate Report"}
          </Button>
        </Card>

        {result && (
          <Card className={cardClass + " space-y-4 p-6"}>
            <div className="flex flex-col items-start justify-between gap-4 md:flex-row md:items-center">
              <div className="flex items-start gap-3">
                <div className="flex h-10 w-10 items-center justify-center rounded-full bg-success/15 text-success">
                  <CheckCircle2 className="h-5 w-5" />
                </div>
                <h3 className="text-lg font-semibold text-foreground">{title} report ready</h3>
              </div>
              <div className="grid w-full gap-2 sm:w-auto sm:grid-cols-2">
                <Button variant="outline" disabled={previewLoading} onClick={openPreview}>
                  {previewLoading ? <Loader2 className="animate-spin" /> : <Eye />}Preview
                </Button>
                <Button onClick={download}><Download />Download</Button>
              </div>
            </div>
          </Card>
        )}

        {(preview || previewLoading) && (
          <Card ref={previewRef} className={cardClass + " p-5"}>
            <div className="mb-3 text-sm font-semibold text-foreground">Report preview</div>
            <div className="max-h-[70vh] overflow-auto rounded-md border border-border bg-background">
              {previewLoading ? (
                <div className="flex items-center gap-2 p-4 text-sm text-muted-foreground">
                  <Loader2 className="h-4 w-4 animate-spin" />Opening preview...
                </div>
              ) : preview}
            </div>
          </Card>
        )}
      </div>

      <aside className="space-y-4">
        <Card className={cardClass + " p-5"}>
          <div className="mb-4 flex items-center justify-between gap-3">
            <div>
              <div className="text-xs font-semibold text-primary">Run status</div>
              <h2 className="mt-1 text-base font-semibold text-foreground">{title} workspace</h2>
            </div>
            <ShieldCheck className="h-5 w-5 shrink-0 text-primary" />
          </div>
          <div className="space-y-3" aria-live="polite">
            {steps.map(({ label, done }) => (
              <div key={label} className="flex min-w-0 items-center gap-2 text-sm">
                <span className={`flex h-5 w-5 shrink-0 items-center justify-center rounded-full border ${done
                  ? "border-success bg-success text-success-foreground"
                  : "border-border bg-muted text-muted-foreground shadow-[var(--shadow-inset)]"}`}>
                  {done && <Check className="h-3 w-3" />}
                </span>
                <span className={done ? "min-w-0 text-foreground" : "min-w-0 text-muted-foreground"}>{label}</span>
              </div>
            ))}
            {processing && <div className="flex items-center gap-2 text-sm text-primary"><Loader2 className="h-4 w-4 animate-spin" />Generating report...</div>}
            {error && <p role="alert" className="text-sm text-destructive">{error}</p>}
            {result?.summary.map((line) => <p key={line} className="text-sm text-muted-foreground">{line}</p>)}
          </div>
        </Card>

        <Card className={cardClass + " space-y-3 p-5"}>
          <h2 className="text-xs font-semibold text-primary">Match Rules</h2>
          {frequency ? (
            <>
              <ul className="list-disc space-y-2 pl-4 text-sm text-muted-foreground">
                <li>Match employees by code, with name as a fallback.</li>
                <li>{selectedAllowance === null
                  ? `Include doctors with ${DEFAULT_ALLOWED_DOCTOR_VISITS + 1} or more visits in a month.`
                  : `Include doctors with more than ${selectedAllowance} visits in a month or a same-shift repeat.`}</li>
                <li>Mark repeat visits to the same doctor on the same date and shift as Duplicate Visit in red.</li>
                {selectedGap !== null && <li>Use light yellow for visits to the same doctor on different dates fewer than {selectedGap} days apart.</li>}
                <li>Planned and Unplanned counts come from Event Type.</li>
              </ul>
              <label htmlFor="doctor-frequency-gap" className="text-sm font-medium">Gap (days)</label>
              <Select value={gap} onValueChange={(value) => { setGap(value); resetResult(); }} disabled={locked}>
                <SelectTrigger id="doctor-frequency-gap"><SelectValue>{selectedGap ?? "Off"}</SelectValue></SelectTrigger>
                <SelectContent>
                  <SelectItem value={automatic}>Off</SelectItem>
                  {frequencyOptions.map((value) => <SelectItem key={value} value={value}>{value}</SelectItem>)}
                </SelectContent>
              </Select>
              <label htmlFor="doctor-frequency-allowed" className="text-sm font-medium">Allowed Visits</label>
              <Select value={allowedVisits} onValueChange={(value) => { setAllowedVisits(value); resetResult(); }} disabled={locked}>
                <SelectTrigger id="doctor-frequency-allowed">
                  <SelectValue>{selectedAllowance ?? `Automatic (${DEFAULT_ALLOWED_DOCTOR_VISITS + 1}+ visits)`}</SelectValue>
                </SelectTrigger>
                <SelectContent>
                  <SelectItem value={automatic}>Automatic ({DEFAULT_ALLOWED_DOCTOR_VISITS + 1}+ visits)</SelectItem>
                  {frequencyOptions.map((value) => <SelectItem key={value} value={value}>{value}</SelectItem>)}
                </SelectContent>
              </Select>
            </>
          ) : (
            <ol className="list-decimal space-y-2 pl-4 text-sm text-muted-foreground">
              {duplicateRules.map((rule) => <li key={rule}>{rule}</li>)}
            </ol>
          )}
        </Card>
      </aside>
    </main>
  );
}
