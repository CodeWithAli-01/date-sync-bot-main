import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import { datasetFromGrid, parseReportCsv, readReportFile } from "./dynamic-report-reader.ts";
import { executeDynamicReport, describeReportPlan, reportNumber } from "./dynamic-report-engine.ts";
import { exportDynamicReport } from "./dynamic-report-export.ts";
import { reportPlanSchema, validateReportPlan, type ReportPlan } from "./dynamic-report-plan.ts";

const data = () =>
  datasetFromGrid("Activity", [
    ["Employee Code", "Region", "Planned", "Unplanned", "Target", "Date"],
    ["001", "North", 10, 5, 20, "2026-11-01"],
    ["002", "North", 20, 5, 40, "2026-11-02"],
    ["003", "South", 5, 5, 0, "2026-11-03"],
    ["004", "South", null, "N/A", 10, "2026-11-04"],
  ]);
const plan = (extra: Partial<ReportPlan> = {}) =>
  reportPlanSchema.parse({ title: "Regional report", ...extra });
const column = (id: string) => ({ kind: "column" as const, columnId: id });
const constant = (value: number) => ({ kind: "number" as const, value });

test("CSV handles quoted delimiters, escaped quotes, newlines, BOM and semicolons", () => {
  assert.deepEqual(
    parseReportCsv('\uFEFFName,Notes\r\nAli,"first, second"\r\nSara,"one\n""two"""\r\n'),
    [
      ["Name", "Notes"],
      ["Ali", "first, second"],
      ["Sara", 'one\n"two"'],
    ],
  );
  assert.deepEqual(parseReportCsv("Name;Calls\nAli;12"), [
    ["Name", "Calls"],
    ["Ali", "12"],
  ]);
  assert.throws(() => parseReportCsv('Name,Notes\nAli,"unfinished'), /unfinished/);
  assert.throws(() => parseReportCsv('Name,Notes\nAli,"done"bad'), /quoting/);
});
test("inspection creates unique labels, preserves identifiers and measures missing cells", () => {
  const source = datasetFromGrid("Data", [
    ["Employee Code", "Calls", "Calls", null],
    ["001", 10, null, "x"],
    ["002", 20, 5, null],
  ]);
  assert.deepEqual(
    source.metadata.columns.map((c) => c.label),
    ["Employee Code", "Calls", "Calls (2)", "Column 4"],
  );
  assert.equal(source.rows[0].c1, "001");
  assert.equal(source.metadata.columns[0].type, "text");
  assert.equal(source.metadata.columns[2].missing, 1);
  assert.equal(source.metadata.columns[1].type, "number");
});

test("delimiter detection ignores punctuation inside quoted headers", () => {
  assert.deepEqual(parseReportCsv('"Name; note; note",Calls\nAli,12'), [
    ["Name; note; note", "Calls"],
    ["Ali", "12"],
  ]);
  assert.deepEqual(parseReportCsv('"Name, note, note";Calls\nAli;12'), [
    ["Name, note, note", "Calls"],
    ["Ali", "12"],
  ]);
});

test("date ranges reject impossible calendar dates", () => {
  assert.throws(
    () =>
      validateReportPlan(
        plan({ filters: [{ columnId: "c6", operator: "gte", value: "2026-02-30" }] }),
        data().metadata,
      ),
    /calendar date/,
  );
});

test("wide source reports retain added calculation columns and explain percentages", () => {
  const source = datasetFromGrid("Wide", [
    Array.from({ length: 80 }, (_, i) => "Measure " + i),
    Array(80).fill(10),
  ]);
  const rules = validateReportPlan(
    plan({
      calculations: [
        { id: "d1", label: "Share", left: column("c1"), operator: "percent", right: column("c2") },
      ],
    }),
    source.metadata,
  );
  assert.equal(executeDynamicReport(source, rules).columns.length, 81);
  assert(
    describeReportPlan(rules, source.metadata).includes("Share = (Measure 0 / Measure 1) x 100"),
  );
});

test("Excel numeric identifiers retain their displayed leading zeros", async () => {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet("IDs");
  sheet.addRow(["Employee Code", "Calls"]);
  sheet.addRow([12, 5]);
  sheet.getCell("A2").numFmt = "0000";
  const source = await readReportFile(new File([await wb.xlsx.writeBuffer()], "ids.xlsx"));
  assert.equal(source.select("IDs", 1).rows[0].c1, "0012");
});
test("source filters combine correctly and comparisons do not coerce identifiers", () => {
  const source = data();
  const all = executeDynamicReport(
    source,
    plan({
      filters: [
        { columnId: "c2", operator: "equals", value: "north" },
        { columnId: "c3", operator: "gt", value: 10 },
      ],
    }),
  );
  assert.equal(all.rows.length, 1);
  assert.equal(all.rows[0].c1, "002");
  const any = executeDynamicReport(
    source,
    plan({
      filterMode: "any",
      filters: [
        { columnId: "c1", operator: "equals", value: "001" },
        { columnId: "c3", operator: "lt", value: 10 },
      ],
    }),
  );
  assert.deepEqual(
    any.rows.map((r) => r.c1),
    ["001", "003"],
  );
  assert.equal(
    executeDynamicReport(
      source,
      plan({ filters: [{ columnId: "c1", operator: "equals", value: "1" }] }),
    ).rows.length,
    0,
  );
});
test("date ranges are inclusive and blank operators are explicit", () => {
  const source = data();
  assert.deepEqual(
    executeDynamicReport(
      source,
      plan({
        filters: [
          { columnId: "c6", operator: "between", value: "2026-11-02", valueTo: "2026-11-03" },
        ],
      }),
    ).rows.map((r) => r.c1),
    ["002", "003"],
  );
  assert.equal(
    executeDynamicReport(source, plan({ filters: [{ columnId: "c3", operator: "isEmpty" }] }))
      .rows[0].c1,
    "004",
  );
  assert.equal(
    executeDynamicReport(source, plan({ filters: [{ columnId: "c3", operator: "isNotEmpty" }] }))
      .rows.length,
    3,
  );
});
test("numeric range filters never include non-numeric values in mixed columns", () => {
  assert.equal(
    executeDynamicReport(data(), plan({ filters: [{ columnId: "c4", operator: "gt", value: 4 }] }))
      .rows.length,
    3,
  );
  assert.throws(
    () =>
      validateReportPlan(
        plan({ filters: [{ columnId: "c4", operator: "gte", value: "many" }] }),
        data().metadata,
      ),
    /numeric values/,
  );
  assert.throws(
    () =>
      validateReportPlan(
        plan({ filters: [{ columnId: "c4", operator: "between", value: 10, valueTo: 1 }] }),
        data().metadata,
      ),
    /start/,
  );
});
test("grouped totals and weighted percentages use aggregate results", () => {
  const rules = plan({
    groupBy: ["c2"],
    metrics: [
      { id: "m1", label: "Planned calls", columnId: "c3", operation: "sum" },
      { id: "m2", label: "Targets", columnId: "c5", operation: "sum" },
      { id: "m3", label: "Employees", columnId: "c1", operation: "countDistinct" },
    ],
    postCalculations: [
      {
        id: "p1",
        label: "Achievement %",
        left: column("m1"),
        operator: "percent",
        right: column("m2"),
      },
    ],
    columns: ["c2", "m1", "m2", "m3", "p1"],
    sortBy: [{ columnId: "m1", direction: "desc" }],
  });
  const result = executeDynamicReport(data(), rules);
  assert.deepEqual(result.rows, [
    { c2: "North", m1: 30, m2: 60, m3: 2, p1: 50 },
    { c2: "South", m1: 5, m2: 10, m3: 2, p1: 50 },
  ]);
  assert.equal(result.sourceRows, 4);
  assert.equal(result.matchedRows, 4);
});
test("all numeric aggregates exclude blanks and invalid cells; counts have explicit semantics", () => {
  const result = executeDynamicReport(
    data(),
    plan({
      metrics: [
        { id: "m1", label: "Sum", operation: "sum", columnId: "c4" },
        { id: "m2", label: "Average", operation: "average", columnId: "c4" },
        { id: "m3", label: "Min", operation: "min", columnId: "c4" },
        { id: "m4", label: "Max", operation: "max", columnId: "c4" },
        { id: "m5", label: "Rows", operation: "count", columnId: null },
        { id: "m6", label: "Values", operation: "count", columnId: "c3" },
        { id: "m7", label: "Regions", operation: "countDistinct", columnId: "c2" },
      ],
    }),
  );
  assert.deepEqual(result.rows[0], { m1: 15, m2: 5, m3: 5, m4: 5, m5: 4, m6: 3, m7: 2 });
  assert(result.warnings.some((w) => w.includes("non-numeric")));
});
test("calculations are sequential and do not mutate the original data", () => {
  const source = data(),
    snapshot = structuredClone(source);
  const result = executeDynamicReport(
    source,
    plan({
      calculations: [
        { id: "d1", label: "Total", left: column("c3"), operator: "add", right: column("c4") },
        { id: "d2", label: "Per day", left: column("d1"), operator: "divide", right: constant(2) },
      ],
      columns: ["c1", "d1", "d2"],
    }),
  );
  assert.deepEqual(result.rows[0], { c1: "001", d1: 15, d2: 7.5 });
  assert.deepEqual(source, snapshot);
});
test("zero divisors and missing inputs produce blanks, never Infinity or NaN", () => {
  const result = executeDynamicReport(
    data(),
    plan({
      calculations: [
        {
          id: "d1",
          label: "Achievement",
          left: column("c3"),
          operator: "percent",
          right: column("c5"),
        },
      ],
      columns: ["c1", "d1"],
    }),
  );
  assert.equal(result.rows[2].d1, null);
  assert.equal(result.rows[3].d1, null);
  assert(result.warnings.some((w) => w.includes("divisor was zero")));
  assert.doesNotMatch(JSON.stringify(result), /Infinity|NaN/);
});
test("result filtering happens after aggregation, then sorting and limiting", () => {
  const result = executeDynamicReport(
    data(),
    plan({
      groupBy: ["c2"],
      metrics: [{ id: "m1", label: "Calls", operation: "sum", columnId: "c3" }],
      aggregateFilters: [{ columnId: "m1", operator: "gte", value: 10 }],
      sortBy: [{ columnId: "m1", direction: "desc" }],
      limit: 1,
      columns: ["c2", "m1"],
    }),
  );
  assert.deepEqual(result.rows, [{ c2: "North", m1: 30 }]);
  assert.equal(result.totalOutputRows, 1);
});
test("missing sort values are last even when descending; top limits are applied last", () => {
  const result = executeDynamicReport(
    data(),
    plan({ sortBy: [{ columnId: "c3", direction: "desc" }], limit: 2, columns: ["c1", "c3"] }),
  );
  assert.deepEqual(result.rows, [
    { c1: "002", c3: 20 },
    { c1: "001", c3: 10 },
  ]);
  assert.equal(result.totalOutputRows, 4);
  assert(result.warnings.some((w) => w.includes("limited")));
});
test("empty data yields a count of zero and no fabricated numeric total", () => {
  const source = datasetFromGrid("Empty", [["Calls"]]);
  const result = executeDynamicReport(
    source,
    plan({ metrics: [{ id: "m1", label: "Row count", operation: "count", columnId: null }] }),
  );
  assert.deepEqual(result.rows, [{ m1: 0 }]);
  assert.equal(executeDynamicReport(source, plan()).rows.length, 0);
});
test("unknown columns, arbitrary code and invalid dependencies are rejected", () => {
  const source = data();
  const bad = [
    { ...plan(), columns: ["c79"] },
    { ...plan(), formula: "process.exit()" },
    {
      ...plan(),
      calculations: [
        { id: "d1", label: "Loop", left: column("d1"), operator: "add", right: constant(1) },
      ],
    },
    {
      ...plan(),
      calculations: [
        { id: "d1", label: "Code", left: column("c1"), operator: "add", right: constant(1) },
      ],
    },
    { ...plan(), groupBy: ["c2"] },
    { ...plan(), metrics: [{ id: "m1", label: "Wrong", operation: "sum", columnId: null }] },
    {
      ...plan(),
      groupBy: ["c2"],
      metrics: [{ id: "m1", label: "Calls", operation: "sum", columnId: "c3" }],
      columns: ["c3"],
    },
    {
      ...plan(),
      metrics: [{ id: "m1", label: "Region", operation: "count", columnId: null }],
      groupBy: ["c2"],
      columns: ["c2", "m1"],
    },
  ];
  for (const input of bad) assert.throws(() => validateReportPlan(input, source.metadata));
  assert.throws(() => reportPlanSchema.parse({ ...plan(), limit: 10001 }));
});
test("numbers accept known formatting and reject malformed or infinite values", () => {
  assert.equal(reportNumber("1,200.5"), 1200.5);
  assert.equal(reportNumber("$20"), 20);
  assert.equal(reportNumber("80%"), 80);
  assert.equal(reportNumber("1,2"), null);
  assert.equal(reportNumber(""), null);
  assert.equal(reportNumber(Infinity), null);
});
test("workbook reading detects title/header rows, cached formulas and percentages", async () => {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet("Team");
  sheet.addRow(["Team performance"]);
  sheet.addRow(["Employee Code", "Calls", "Coverage", "Pending"]);
  sheet.addRow(["001", { formula: "1+2", result: 3 }, 0.5, { formula: "1+1" }]);
  sheet.getCell("C3").numFmt = "0%";
  const file = new File([await wb.xlsx.writeBuffer()], "source.xlsx");
  const source = await readReportFile(file);
  assert.equal(source.sheets[0].headerRow, 2);
  const dataset = source.select("Team", 2);
  assert.equal(dataset.rows[0].c1, "001");
  assert.equal(dataset.rows[0].c2, 3);
  assert.equal(dataset.rows[0].c3, 50);
  assert.equal(dataset.rows[0].c4, null);
  assert.equal(dataset.warnings.length, 2);
});
test("CSV and workbook size/type limits fail clearly instead of truncating data", async () => {
  await assert.rejects(() => readReportFile(new File(["x"], "old.xls")), /xlsx/);
  await assert.rejects(
    () => readReportFile(new File([new Uint8Array(8 * 1024 * 1024 + 1)], "large.xlsx")),
    /8 MB/,
  );
  assert.throws(
    () => parseReportCsv(Array.from({ length: 81 }, (_, i) => "col" + i).join(",")),
    /80 columns/,
  );
  assert.throws(() => datasetFromGrid("Bad", [[1]], 0), /header row/);
});
test("Excel export contains real values, audit rules, numeric cells and literal formula-like strings", async () => {
  const source = datasetFromGrid("Source", [
    ["Name", "Calls"],
    ['=HYPERLINK("https://invalid.test")', 12],
  ]);
  const rules = validateReportPlan(plan({ title: "Calls: report / export" }), source.metadata);
  const result = executeDynamicReport(source, rules);
  const exported = await exportDynamicReport(result, rules, source.metadata);
  assert.doesNotMatch(exported.fileName, /[<>:"/\\|?*]/);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await exported.blob.arrayBuffer());
  assert.equal(wb.worksheets[0].getCell("A2").type, ExcelJS.ValueType.String);
  assert.equal(wb.worksheets[0].getCell("B2").value, 12);
  assert.equal(wb.worksheets[1].name, "Report rules");
  const auditText: string[] = [];
  wb.worksheets[1].eachRow((row) => row.eachCell((cell) => auditText.push(cell.text)));
  assert(auditText.some((text) => text.includes("Return up to")));
});
