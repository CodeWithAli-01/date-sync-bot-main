import type { DynamicReportResult } from "./dynamic-report-engine.ts";
import { describeReportPlan } from "./dynamic-report-engine.ts";
import type { ReportMetadata, ReportPlan } from "./dynamic-report-plan.ts";

export async function exportDynamicReport(
  result: DynamicReportResult,
  plan: ReportPlan,
  metadata: ReportMetadata,
): Promise<{ blob: Blob; fileName: string }> {
  const { default: Excel } = await import("exceljs");
  const workbook = new Excel.Workbook();
  workbook.creator = "Reporting Management";
  const sheet = workbook.addWorksheet("Custom report");
  sheet.addRow(result.columns.map((c) => c.label));
  for (const row of result.rows) sheet.addRow(result.columns.map((c) => row[c.id] ?? null));
  sheet.views = [{ state: "frozen", ySplit: 1 }];
  sheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: Math.max(1, sheet.rowCount), column: result.columns.length },
  };
  sheet.getRow(1).height = 26;
  sheet.getRow(1).eachCell((cell) => {
    cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF087F8C" } };
    cell.alignment = { vertical: "middle", wrapText: true };
  });
  result.columns.forEach((column, index) => {
    const count = plan.metrics.some(
      (m) => m.id === column.id && ["count", "countDistinct"].includes(m.operation),
    );
    sheet.getColumn(index + 1).width = Math.min(34, Math.max(16, column.label.length + 4));
    if (column.type === "number") sheet.getColumn(index + 1).numFmt = count ? "#,##0" : "#,##0.00";
  });
  const audit = workbook.addWorksheet("Report rules");
  audit.addRows([
    ["Report", result.title],
    ["Source sheet", metadata.sheet],
    ["Source rows", result.sourceRows],
    ["Matched rows", result.matchedRows],
    ["Exported rows", result.rows.length],
    [],
    ["Rules"],
    ...describeReportPlan(plan, metadata).map((rule) => [rule]),
    [],
    ["Notes"],
    ...result.warnings.map((warning) => [warning]),
  ]);
  audit.getColumn(1).width = 90;
  audit.getColumn(2).width = 45;
  audit.eachRow((row) => {
    row.alignment = { wrapText: true, vertical: "top" };
  });
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const name =
    result.title
      .split("")
      .filter((char) => char.charCodeAt(0) >= 32)
      .join("")
      .replace(/[<>:"/\\|?*]/g, " ")
      .trim()
      .slice(0, 70) || "Custom report";
  return { blob, fileName: name + ".xlsx" };
}
