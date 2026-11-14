import { reportNumber } from "./dynamic-report-values.ts";
import { z } from "zod";

export const MAX_REPORT_ROWS = 50_000;
export const MAX_REPORT_COLUMNS = 80;
export const reportColumnSchema = z
  .object({
    id: z.string().regex(/^c[1-9]\d{0,2}$/),
    label: z.string().min(1).max(80),
    type: z.enum(["number", "text", "date", "boolean", "mixed"]),
    missing: z.number().int().min(0).max(MAX_REPORT_ROWS),
  })
  .strict();
export const reportMetadataSchema = z
  .object({
    sheet: z.string().min(1).max(100),
    rowCount: z.number().int().min(0).max(MAX_REPORT_ROWS),
    columns: z.array(reportColumnSchema).min(1).max(MAX_REPORT_COLUMNS),
  })
  .strict()
  .superRefine((meta, ctx) => {
    if (new Set(meta.columns.map((c) => c.id)).size !== meta.columns.length)
      ctx.addIssue({ code: "custom", message: "Column IDs must be unique." });
    if (meta.columns.some((c) => c.missing > meta.rowCount))
      ctx.addIssue({ code: "custom", message: "Missing counts exceed source rows." });
  });
export type ReportMetadata = z.infer<typeof reportMetadataSchema>;
export type ReportValue = string | number | boolean | null;
export type ReportRow = Record<string, ReportValue>;
export interface ReportDataset {
  metadata: ReportMetadata;
  rows: ReportRow[];
  warnings: string[];
}

const fieldId = z.string().regex(/^(?:c[1-9]\d{0,2}|[dmp][1-9]\d?)$/);
const label = z.string().trim().min(1).max(80);
const operand = z.discriminatedUnion("kind", [
  z.object({ kind: z.literal("column"), columnId: fieldId }).strict(),
  z.object({ kind: z.literal("number"), value: z.number().finite().min(-1e12).max(1e12) }).strict(),
]);
const calculation = z
  .object({
    id: z.string().regex(/^[dp][1-9]\d?$/),
    label,
    left: operand,
    operator: z.enum(["add", "subtract", "multiply", "divide", "percent"]),
    right: operand,
  })
  .strict();
const filter = z
  .object({
    columnId: fieldId,
    operator: z.enum([
      "equals",
      "notEquals",
      "contains",
      "notContains",
      "gt",
      "gte",
      "lt",
      "lte",
      "between",
      "isEmpty",
      "isNotEmpty",
    ]),
    value: z.union([z.string().max(200), z.number().finite(), z.boolean(), z.null()]).optional(),
    valueTo: z.union([z.string().max(200), z.number().finite()]).optional(),
  })
  .strict();
export const reportPlanSchema = z
  .object({
    title: label,
    columns: z
      .array(fieldId)
      .max(MAX_REPORT_COLUMNS + 12)
      .default([]),
    calculations: z.array(calculation).max(6).default([]),
    filters: z.array(filter).max(12).default([]),
    filterMode: z.enum(["all", "any"]).default("all"),
    groupBy: z.array(fieldId).max(3).default([]),
    metrics: z
      .array(
        z
          .object({
            id: z.string().regex(/^m[1-9]\d?$/),
            label,
            operation: z.enum(["sum", "average", "min", "max", "count", "countDistinct"]),
            columnId: fieldId.nullable(),
          })
          .strict(),
      )
      .max(8)
      .default([]),
    postCalculations: z.array(calculation).max(6).default([]),
    aggregateFilters: z.array(filter).max(8).default([]),
    sortBy: z
      .array(z.object({ columnId: fieldId, direction: z.enum(["asc", "desc"]) }).strict())
      .max(3)
      .default([]),
    limit: z.preprocess(
      (value) => (value === null ? 10_000 : value),
      z.number().int().min(1).max(10_000).default(10_000),
    ),
  })
  .strict();
export type ReportPlan = z.infer<typeof reportPlanSchema>;
export type ReportFilter = ReportPlan["filters"][number];
export type ReportCalculation = ReportPlan["calculations"][number];
export const reportProposalSchema = z
  .object({
    kind: z.enum(["plan", "clarify"]),
    message: z.string().trim().min(1).max(1000),
    plan: reportPlanSchema.nullable(),
  })
  .strict()
  .refine(
    (p) => (p.kind === "plan" ? p.plan !== null : p.plan === null),
    "A plan response must include a report plan; a clarification must not.",
  );

export function validateReportPlan(input: unknown, metadata: ReportMetadata): ReportPlan {
  reportMetadataSchema.parse(metadata);
  const plan = reportPlanSchema.parse(input);
  const fields = new Map(metadata.columns.map((c) => [c.id, c.type]));
  const fail = (message: string): never => {
    throw new Error(message);
  };
  const known = (id: string) => {
    if (!fields.has(id)) fail("Unknown column: " + id + ".");
  };
  const numeric = (id: string) => {
    known(id);
    if (!["number", "mixed"].includes(fields.get(id)!))
      fail("A numeric column is required for " + id + ".");
  };
  const calculations = (items: ReportCalculation[], prefix: "d" | "p") => {
    for (const item of items) {
      if (!item.id.startsWith(prefix) || fields.has(item.id))
        fail("Calculation IDs must be unique and start with " + prefix + ".");
      for (const value of [item.left, item.right])
        if (value.kind === "column") numeric(value.columnId);
      fields.set(item.id, "number");
    }
  };
  const checkFilters = (items: ReportFilter[]) => {
    for (const item of items) {
      known(item.columnId);
      if (!["isEmpty", "isNotEmpty"].includes(item.operator) && item.value === undefined)
        fail("A value is required for " + item.operator + ".");
      if (!["isEmpty", "isNotEmpty"].includes(item.operator) && item.value === null)
        fail("Use isEmpty to find blank cells.");
      if (item.operator === "between" && item.valueTo === undefined)
        fail("Between needs a start and end value.");
      if (["gt", "gte", "lt", "lte", "between"].includes(item.operator)) {
        const type = fields.get(item.columnId);
        if (!["number", "mixed", "date"].includes(type!))
          fail("Range filters need a numeric or date column.");
        if (
          type !== "date" &&
          (reportNumber(item.value) === null ||
            (item.operator === "between" && reportNumber(item.valueTo) === null))
        )
          fail("Numeric filters need valid numeric values.");
        if (
          item.operator === "between" &&
          type !== "date" &&
          reportNumber(item.value)! > reportNumber(item.valueTo)!
        )
          fail("The start of a range must not exceed its end.");
        if (
          type === "date" &&
          item.operator === "between" &&
          String(item.value) > String(item.valueTo)
        )
          fail("The start date must not exceed the end date.");
        if (item.value === null || typeof item.value === "boolean")
          fail("A range value must be a number or ISO date.");
        if (
          type === "date" &&
          (!/^\d{4}-\d{2}-\d{2}$/.test(String(item.value)) ||
            (item.operator === "between" && !/^\d{4}-\d{2}-\d{2}$/.test(String(item.valueTo))))
        )
          fail("Date filters must use YYYY-MM-DD.");
        if (type === "date") {
          const validDate = (value: unknown) => {
            const date = new Date(String(value) + "T00:00:00Z");
            return (
              Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === String(value)
            );
          };
          if (!validDate(item.value) || (item.operator === "between" && !validDate(item.valueTo)))
            fail("Choose a real calendar date.");
        }
      }
    }
  };
  calculations(plan.calculations, "d");
  checkFilters(plan.filters);
  for (const id of plan.groupBy) known(id);
  if (new Set(plan.groupBy).size !== plan.groupBy.length) fail("Grouping columns must be unique.");
  const sourceFields = new Map(fields);
  if (plan.groupBy.length && !plan.metrics.length) fail("Grouping requires at least one metric.");
  if (plan.metrics.length) {
    fields.clear();
    for (const id of plan.groupBy) fields.set(id, sourceFields.get(id)!);
    for (const metric of plan.metrics) {
      if (fields.has(metric.id)) fail("Metric IDs must be unique.");
      if (metric.columnId === null && metric.operation !== "count")
        fail("Only a row count can omit its column.");
      if (metric.columnId !== null) {
        if (!sourceFields.has(metric.columnId))
          fail("Unknown metric column: " + metric.columnId + ".");
        if (
          !["count", "countDistinct"].includes(metric.operation) &&
          !["number", "mixed"].includes(sourceFields.get(metric.columnId)!)
        )
          fail("The metric " + metric.label + " requires a numeric column.");
      }
      fields.set(metric.id, "number");
    }
  }
  calculations(plan.postCalculations, "p");
  checkFilters(plan.aggregateFilters);
  for (const sort of plan.sortBy) known(sort.columnId);
  const selected = plan.columns.length ? plan.columns : [...fields.keys()];
  for (const id of selected) known(id);
  if (new Set(selected).size !== selected.length) fail("Output columns must be unique.");
  const labels = new Map(metadata.columns.map((c) => [c.id, c.label]));
  for (const item of [...plan.calculations, ...plan.metrics, ...plan.postCalculations])
    labels.set(item.id, item.label);
  const outputLabels = selected.map((id) => labels.get(id)!.toLowerCase());
  if (new Set(outputLabels).size !== outputLabels.length)
    fail("Output labels must be unique. Rename duplicate labels.");
  return { ...plan, columns: selected };
}
