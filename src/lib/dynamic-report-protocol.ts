import type { ReportPlan, ReportMetadata, ReportRow } from "./dynamic-report-plan";
import type { DynamicReportResult } from "./dynamic-report-engine";

export type ReportWorkerRequest =
  | { id: number; type: "load"; file: File }
  | { id: number; type: "select"; sheet: string; headerRow: number }
  | { id: number; type: "preview"; plan: ReportPlan }
  | { id: number; type: "export" };
export type ReportInspection = {
  sheets: { name: string; estimatedRows: number; headerRow: number }[];
  metadata: ReportMetadata;
  headerRow: number;
  sample: ReportRow[];
  warnings: string[];
};
export type ReportPreview = Omit<DynamicReportResult, "rows"> & {
  rows: ReportRow[];
  exportRows: number;
};
export type ReportWorkerReply =
  | { id: number; type: "inspection"; data: ReportInspection }
  | { id: number; type: "preview"; data: ReportPreview }
  | { id: number; type: "export"; data: { blob: Blob; fileName: string } }
  | { id: number; type: "error"; message: string };
