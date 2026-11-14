import { reportNumber } from "./dynamic-report-values.ts";
export { reportNumber } from "./dynamic-report-values.ts";
import {
  validateReportPlan,
  type ReportDataset,
  type ReportPlan,
  type ReportRow,
  type ReportValue,
  type ReportCalculation,
  type ReportFilter,
} from "./dynamic-report-plan.ts";

export interface DynamicReportResult {
  title: string;
  columns: { id: string; label: string; type: string }[];
  rows: ReportRow[];
  sourceRows: number;
  matchedRows: number;
  totalOutputRows: number;
  warnings: string[];
}
const empty = (value: ReportValue | undefined) =>
  value === null || value === undefined || (typeof value === "string" && !value.trim());
function matches(row: ReportRow, item: ReportFilter, types: Map<string, string>): boolean {
  const current = row[item.columnId];
  if (item.operator === "isEmpty") return empty(current);
  if (item.operator === "isNotEmpty") return !empty(current);
  if (empty(current)) return false;
  if (
    ["gt", "gte", "lt", "lte", "between"].includes(item.operator) &&
    ["number", "mixed"].includes(types.get(item.columnId) ?? "") &&
    reportNumber(current) === null
  )
    return false;
  const asNumber =
    ["number", "mixed"].includes(types.get(item.columnId) ?? "") && reportNumber(current) !== null;
  const left = asNumber ? reportNumber(current)! : String(current).trim().toLocaleLowerCase();
  const right = asNumber
    ? reportNumber(item.value)
    : String(item.value ?? "")
        .trim()
        .toLocaleLowerCase();
  if (right === null) return false;
  switch (item.operator) {
    case "equals":
      return left === right;
    case "notEquals":
      return left !== right;
    case "contains":
      return String(left).includes(String(right));
    case "notContains":
      return !String(left).includes(String(right));
    case "gt":
      return left > right;
    case "gte":
      return left >= right;
    case "lt":
      return left < right;
    case "lte":
      return left <= right;
    case "between": {
      const to = asNumber ? reportNumber(item.valueTo) : String(item.valueTo).toLocaleLowerCase();
      return to !== null && left >= right && left <= to;
    }
    default:
      return false;
  }
}
export function executeDynamicReport(dataset: ReportDataset, input: unknown): DynamicReportResult {
  const plan = validateReportPlan(input, dataset.metadata);
  const types = new Map(dataset.metadata.columns.map((c) => [c.id, c.type as string]));
  const labels = new Map(dataset.metadata.columns.map((c) => [c.id, c.label]));
  let invalidCalculations = 0,
    invalidNumbers = 0;
  const calculate = (row: ReportRow, items: ReportCalculation[]) => {
    for (const item of items) {
      const get = (operand: ReportCalculation["left"]) =>
        operand.kind === "number" ? operand.value : reportNumber(row[operand.columnId]);
      const a = get(item.left),
        b = get(item.right);
      let value: number | null = null;
      if (a !== null && b !== null) {
        if (item.operator === "add") value = a + b;
        if (item.operator === "subtract") value = a - b;
        if (item.operator === "multiply") value = a * b;
        if (item.operator === "divide") value = b === 0 ? null : a / b;
        if (item.operator === "percent") value = b === 0 ? null : (a / b) * 100;
      }
      if (value === null || !Number.isFinite(value)) {
        value = null;
        invalidCalculations++;
      }
      row[item.id] = value;
    }
  };
  for (const item of [...plan.calculations, ...plan.metrics, ...plan.postCalculations]) {
    types.set(item.id, "number");
    labels.set(item.id, item.label);
  }
  let rows = dataset.rows
    .map((source) => {
      const row = { ...source };
      calculate(row, plan.calculations);
      return row;
    })
    .filter(
      (row) =>
        !plan.filters.length ||
        (plan.filterMode === "all"
          ? plan.filters.every((f) => matches(row, f, types))
          : plan.filters.some((f) => matches(row, f, types))),
    );
  const matchedRows = rows.length;
  if (plan.metrics.length) {
    type Acc = {
      row: ReportRow;
      metrics: Map<
        string,
        { sum: number; count: number; min: number; max: number; distinct: Set<string> }
      >;
    };
    const groups = new Map<string, Acc>();
    const create = (row: ReportRow) => {
      const output: ReportRow = {};
      for (const id of plan.groupBy) output[id] = row[id] ?? null;
      return {
        row: output,
        metrics: new Map(
          plan.metrics.map((m) => [
            m.id,
            { sum: 0, count: 0, min: Infinity, max: -Infinity, distinct: new Set<string>() },
          ]),
        ),
      };
    };
    if (!plan.groupBy.length) groups.set("all", create({}));
    for (const row of rows) {
      const key = plan.groupBy.length
        ? JSON.stringify(plan.groupBy.map((id) => row[id] ?? null))
        : "all";
      if (!groups.has(key)) {
        if (groups.size >= 10_000)
          throw new Error(
            "More than 10,000 groups. Add a filter or choose fewer grouping columns.",
          );
        groups.set(key, create(row));
      }
      const group = groups.get(key)!;
      for (const metric of plan.metrics) {
        const acc = group.metrics.get(metric.id)!;
        const value = metric.columnId === null ? null : row[metric.columnId];
        if (metric.operation === "count") {
          if (metric.columnId === null || !empty(value)) acc.count++;
          continue;
        }
        if (metric.operation === "countDistinct") {
          if (!empty(value)) acc.distinct.add(JSON.stringify(value));
          continue;
        }
        const numeric = reportNumber(value);
        if (numeric === null) {
          if (!empty(value)) invalidNumbers++;
          continue;
        }
        acc.sum += numeric;
        acc.count++;
        acc.min = Math.min(acc.min, numeric);
        acc.max = Math.max(acc.max, numeric);
      }
    }
    rows = [...groups.values()].map((group) => {
      for (const metric of plan.metrics) {
        const acc = group.metrics.get(metric.id)!;
        const value =
          metric.operation === "count"
            ? acc.count
            : metric.operation === "countDistinct"
              ? acc.distinct.size
              : !acc.count
                ? null
                : metric.operation === "sum"
                  ? acc.sum
                  : metric.operation === "average"
                    ? acc.sum / acc.count
                    : metric.operation === "min"
                      ? acc.min
                      : acc.max;
        group.row[metric.id] = value !== null && Number.isFinite(value) ? value : null;
      }
      return group.row;
    });
  }
  for (const row of rows) calculate(row, plan.postCalculations);
  rows = rows.filter((row) => plan.aggregateFilters.every((item) => matches(row, item, types)));
  rows.sort((a, b) => {
    for (const sort of plan.sortBy) {
      const x = a[sort.columnId],
        y = b[sort.columnId];
      if (empty(x) && empty(y)) continue;
      // Missing values are always last, in either direction.
      if (empty(x)) return 1;
      if (empty(y)) return -1;
      const xn = types.get(sort.columnId) === "number" ? reportNumber(x) : null,
        yn = types.get(sort.columnId) === "number" ? reportNumber(y) : null;
      const difference =
        xn !== null && yn !== null
          ? xn - yn
          : String(x).localeCompare(String(y), undefined, { numeric: false });
      if (difference) return sort.direction === "asc" ? difference : -difference;
    }
    return 0;
  });
  const warnings = [...dataset.warnings];
  if (invalidCalculations)
    warnings.push(
      invalidCalculations +
        " calculated values were left blank because an input was missing, non-numeric, or a divisor was zero.",
    );
  if (invalidNumbers) warnings.push(invalidNumbers + " non-numeric metric values were excluded.");
  const totalOutputRows = rows.length;
  if (totalOutputRows > plan.limit)
    warnings.push(
      "Output limited to " + plan.limit + " of " + totalOutputRows + " rows after sorting.",
    );
  rows = rows
    .slice(0, plan.limit)
    .map((row) => Object.fromEntries(plan.columns.map((id) => [id, row[id] ?? null])) as ReportRow);
  return {
    title: plan.title,
    columns: plan.columns.map((id) => ({ id, label: labels.get(id)!, type: types.get(id)! })),
    rows,
    sourceRows: dataset.rows.length,
    matchedRows,
    totalOutputRows,
    warnings,
  };
}

export function describeReportPlan(
  plan: ReportPlan,
  metadata: ReportDataset["metadata"],
): string[] {
  const labels = new Map(metadata.columns.map((c) => [c.id, c.label]));
  const operand = (value: ReportCalculation["left"]) =>
    value.kind === "number" ? String(value.value) : (labels.get(value.columnId) ?? value.columnId);
  const symbol = { add: "+", subtract: "-", multiply: "x", divide: "/", percent: "/" };
  const calculated = (items: ReportCalculation[]) =>
    items.map((c) => {
      const expression = operand(c.left) + " " + symbol[c.operator] + " " + operand(c.right);
      const line =
        c.label + " = " + (c.operator === "percent" ? "(" + expression + ") x 100" : expression);
      labels.set(c.id, c.label);
      return line;
    });
  const lines = calculated(plan.calculations);
  const filters = (items: ReportFilter[], prefix: string) =>
    items.map(
      (f) =>
        prefix +
        (labels.get(f.columnId) ?? f.columnId) +
        " " +
        {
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
        }[f.operator] +
        (f.value === undefined ? "" : " " + String(f.value)) +
        (f.valueTo === undefined ? "" : " to " + String(f.valueTo)),
    );
  lines.push(...filters(plan.filters, "Filter: "));
  if (plan.groupBy.length)
    lines.push("Group by: " + plan.groupBy.map((id) => labels.get(id) ?? id).join(", "));
  for (const metric of plan.metrics) {
    lines.push(
      metric.label +
        " = " +
        metric.operation +
        "(" +
        (metric.columnId === null ? "all rows" : labels.get(metric.columnId)) +
        ")",
    );
    labels.set(metric.id, metric.label);
  }
  lines.push(
    ...calculated(plan.postCalculations),
    ...filters(plan.aggregateFilters, "Result filter: "),
  );
  if (plan.sortBy.length)
    lines.push(
      "Sort: " +
        plan.sortBy
          .map(
            (s) =>
              (labels.get(s.columnId) ?? s.columnId) +
              " " +
              (s.direction === "asc" ? "ascending" : "descending"),
          )
          .join(", "),
    );
  lines.push("Return up to " + plan.limit.toLocaleString() + " rows.");
  return lines;
}
