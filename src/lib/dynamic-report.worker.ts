import { readReportFile, type ReportSource } from "./dynamic-report-reader";
import { executeDynamicReport, type DynamicReportResult } from "./dynamic-report-engine";
import { validateReportPlan, type ReportDataset, type ReportPlan } from "./dynamic-report-plan";
import { exportDynamicReport } from "./dynamic-report-export";
import type { ReportWorkerRequest, ReportWorkerReply } from "./dynamic-report-protocol";

const scope = self as unknown as {
  onmessage: ((event: MessageEvent<ReportWorkerRequest>) => void) | null;
  postMessage: (value: ReportWorkerReply) => void;
};
let source: ReportSource | null = null,
  dataset: ReportDataset | null = null,
  result: DynamicReportResult | null = null,
  plan: ReportPlan | null = null;
scope.onmessage = async ({ data }) => {
  try {
    if (data.type === "load") {
      source = null;
      dataset = null;
      result = null;
      plan = null;
      source = await readReportFile(data.file);
      const first = source.sheets[0];
      dataset = source.select(first.name, first.headerRow);
      scope.postMessage({
        id: data.id,
        type: "inspection",
        data: {
          sheets: source.sheets,
          metadata: dataset.metadata,
          headerRow: first.headerRow,
          sample: dataset.rows.slice(0, 3),
          warnings: dataset.warnings,
        },
      });
    } else if (data.type === "select") {
      if (!source) throw new Error("Upload a source file first.");
      result = null;
      plan = null;
      dataset = source.select(data.sheet, data.headerRow);
      scope.postMessage({
        id: data.id,
        type: "inspection",
        data: {
          sheets: source.sheets,
          metadata: dataset.metadata,
          headerRow: data.headerRow,
          sample: dataset.rows.slice(0, 3),
          warnings: dataset.warnings,
        },
      });
    } else if (data.type === "preview") {
      if (!dataset) throw new Error("Upload a source file first.");
      plan = validateReportPlan(data.plan, dataset.metadata);
      result = executeDynamicReport(dataset, plan);
      scope.postMessage({
        id: data.id,
        type: "preview",
        data: { ...result, rows: result.rows.slice(0, 100), exportRows: result.rows.length },
      });
    } else {
      if (!dataset || !result || !plan)
        throw new Error("Preview the current rules before downloading.");
      scope.postMessage({
        id: data.id,
        type: "export",
        data: await exportDynamicReport(result, plan, dataset.metadata),
      });
    }
  } catch (error) {
    scope.postMessage({
      id: data.id,
      type: "error",
      message: error instanceof Error ? error.message : "The report could not be prepared.",
    });
  }
};
