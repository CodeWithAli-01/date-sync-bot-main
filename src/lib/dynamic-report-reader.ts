import type ExcelJS from "exceljs";
import {
  MAX_REPORT_ROWS,
  MAX_REPORT_COLUMNS,
  type ReportDataset,
  type ReportValue,
} from "./dynamic-report-plan.ts";
import { reportNumber } from "./dynamic-report-engine.ts";

export interface ReportSource {
  sheets: { name: string; estimatedRows: number; headerRow: number }[];
  select: (sheet: string, headerRow: number) => ReportDataset;
}
const MAX_FILE_BYTES = 8 * 1024 * 1024;
function headerRow(grid: ReportValue[][]): number {
  let best = 0,
    score = -Infinity;
  for (let r = 0; r < Math.min(grid.length, 30); r++) {
    const filled = grid[r].filter((v) => v !== null && String(v).trim());
    const strings = filled.filter((v) => typeof v === "string" && reportNumber(v) === null).length;
    const unique = new Set(filled.map((v) => String(v).toLowerCase())).size;
    const current = strings * 3 + unique - filled.length * 0.2 - r * 0.1;
    if (current > score) {
      score = current;
      best = r;
    }
  }
  return best + 1;
}
export function parseReportCsv(text: string): ReportValue[][] {
  text = text.replace(/^\uFEFF/, "");
  let inQuotes = false,
    commas = 0,
    semicolons = 0;
  for (let i = 0; i < text.length; i++) {
    if (text[i] === '"') {
      if (inQuotes && text[i + 1] === '"') {
        i++;
        continue;
      }
      inQuotes = !inQuotes;
    }
    if (!inQuotes) {
      if (text[i] === "\n" || text[i] === "\r") break;
      if (text[i] === ",") commas++;
      if (text[i] === ";") semicolons++;
    }
  }
  const separator = semicolons > commas ? ";" : ",";
  const rows: string[][] = [];
  let row: string[] = [],
    cell = "",
    quoted = false,
    closed = false;
  const pushCell = () => {
    row.push(cell);
    cell = "";
    closed = false;
    if (row.length > MAX_REPORT_COLUMNS)
      throw new Error("A report source can contain at most " + MAX_REPORT_COLUMNS + " columns.");
  };
  const pushRow = () => {
    pushCell();
    rows.push(row);
    row = [];
    if (rows.length > MAX_REPORT_ROWS + 100)
      throw new Error("A report source can contain at most " + MAX_REPORT_ROWS + " data rows.");
  };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') {
        cell += '"';
        i++;
      } else if (ch === '"') {
        quoted = false;
        closed = true;
      } else cell += ch;
    } else if (ch === '"' && !cell && !closed) quoted = true;
    else if (ch === separator) pushCell();
    else if (ch === "\n" || ch === "\r") {
      pushRow();
      if (ch === "\r" && text[i + 1] === "\n") i++;
    } else if (closed && !/\s/.test(ch)) throw new Error("The CSV contains invalid quoting.");
    else if (!closed) cell += ch;
  }
  if (quoted) throw new Error("The CSV has an unfinished quoted value.");
  if (cell || row.length || closed) pushRow();
  return rows.map((r) => r.map((v) => (v.trim() ? v : null)));
}
export function datasetFromGrid(
  sheet: string,
  grid: ReportValue[][],
  header = 1,
  warnings: string[] = [],
): ReportDataset {
  if (!Number.isInteger(header) || header < 1 || header > Math.min(100, grid.length))
    throw new Error("Choose a header row between 1 and " + Math.min(100, grid.length) + ".");
  const names = grid[header - 1];
  const width = Math.max(names.length, ...grid.slice(header).map((row) => row.length), 0);
  if (!width) throw new Error("The selected sheet is empty.");
  if (width > MAX_REPORT_COLUMNS)
    throw new Error("Use a source with no more than " + MAX_REPORT_COLUMNS + " columns.");
  const used = new Set<string>();
  const columns = Array.from({ length: width }, (_, index) => {
    const base =
      String(names[index] ?? "")
        .trim()
        .slice(0, 70) || "Column " + (index + 1);
    let label = base,
      n = 1;
    while (used.has(label.toLowerCase())) label = base + " (" + ++n + ")";
    used.add(label.toLowerCase());
    return {
      id: "c" + (index + 1),
      label,
      type: "text" as "number" | "text" | "date" | "boolean" | "mixed",
      missing: 0,
    };
  });
  const kinds = columns.map(() => new Set<string>());
  const rows = grid
    .slice(header)
    .filter((row) => row.some((v) => v !== null && String(v).trim()))
    .map((values) => {
      const row: Record<string, ReportValue> = {};
      columns.forEach((column, index) => {
        let value = values[index] ?? null;
        const identity = /\b(code|id|identifier)\b/i.test(column.label);
        if (identity && value !== null) value = String(value);
        if (typeof value === "string") value = value.trim() || null;
        if (typeof value === "number" && !Number.isFinite(value)) value = null;
        row[column.id] = value;
        if (value === null) column.missing++;
        else
          kinds[index].add(
            identity
              ? "text"
              : typeof value === "boolean"
                ? "boolean"
                : typeof value === "number" || reportNumber(value) !== null
                  ? "number"
                  : /^\d{4}-\d{2}-\d{2}$/.test(String(value))
                    ? "date"
                    : "text",
          );
      });
      return row;
    });
  if (rows.length > MAX_REPORT_ROWS)
    throw new Error(
      "Use a source with no more than " + MAX_REPORT_ROWS.toLocaleString() + " data rows.",
    );
  columns.forEach((column, index) => {
    column.type = (
      kinds[index].size > 1 ? "mixed" : ([...kinds[index]][0] ?? "text")
    ) as typeof column.type;
  });
  return { metadata: { sheet, rowCount: rows.length, columns }, rows, warnings: [...warnings] };
}

export async function readReportFile(file: File): Promise<ReportSource> {
  if (file.size > MAX_FILE_BYTES) throw new Error("Choose a workbook or CSV smaller than 8 MB.");
  if (!/\.(xlsx|xlsm|csv)$/i.test(file.name))
    throw new Error("Choose an .xlsx, .xlsm, or .csv file.");
  const grids = new Map<string, ReportValue[][]>();
  const warnings = new Map<string, string[]>();
  if (/\.csv$/i.test(file.name)) grids.set("CSV data", parseReportCsv(await file.text()));
  else {
    const { default: Excel } = await import("exceljs");
    const workbook = new Excel.Workbook();
    try {
      await workbook.xlsx.load(await file.arrayBuffer());
    } catch {
      throw new Error(
        "The workbook could not be read. Open it in Excel and save a new .xlsx copy.",
      );
    }
    if (workbook.worksheets.length > 20) throw new Error("Use a workbook with at most 20 sheets.");
    for (const sheet of workbook.worksheets) {
      if (sheet.state === "veryHidden") continue;
      if (sheet.rowCount > MAX_REPORT_ROWS + 100 || sheet.actualColumnCount > MAX_REPORT_COLUMNS) {
        // Reject the whole input instead of silently truncating an oversized sheet.
        throw new Error(
          "Sheet " +
            sheet.name +
            " exceeds the 50,000-row or 80-column limit. Remove unused rows or columns.",
        );
      }
      let uncached = 0,
        percent = 0;
      const grid: ReportValue[][] = [];
      for (let r = 1; r <= sheet.rowCount; r++) {
        const values: ReportValue[] = [];
        for (let c = 1; c <= sheet.actualColumnCount; c++) {
          const cell = sheet.getCell(r, c);
          let value: ExcelJS.CellValue = cell.value;
          if (
            value &&
            typeof value === "object" &&
            ("formula" in value || "sharedFormula" in value)
          ) {
            value = value.result ?? null;
            if (value === null) uncached++;
          }
          let plain: ReportValue = null;
          if (value instanceof Date)
            plain = Number.isFinite(value.getTime()) ? value.toISOString().slice(0, 10) : null;
          else if (typeof value === "number") {
            plain =
              /^0{2,}$/.test(cell.numFmt ?? "") && Number.isInteger(value)
                ? String(value).padStart(cell.numFmt.length, "0")
                : /%/.test(cell.numFmt ?? "")
                  ? value * 100
                  : value;
            if (/%/.test(cell.numFmt ?? "")) percent++;
          } else if (typeof value === "boolean") plain = value;
          else if (typeof value === "string") plain = value.trim() || null;
          else if (value && typeof value === "object" && "richText" in value)
            plain = value.richText.map((part) => part.text).join("");
          else if (value && typeof value === "object" && "hyperlink" in value) plain = value.text;
          values.push(plain);
        }
        grid.push(values);
      }
      grids.set(sheet.name, grid);
      warnings.set(sheet.name, [
        ...(uncached
          ? [
              uncached +
                " formulas have no saved result and are treated as blank. Recalculate the source in Excel if needed.",
            ]
          : []),
        ...(percent ? ["Percent-formatted source cells use the 0-100 scale in this report."] : []),
      ]);
    }
  }
  const sheets = [...grids]
    .filter(([, grid]) => grid.some((row) => row.some((v) => v !== null)))
    .map(([name, grid]) => ({ name, estimatedRows: grid.length, headerRow: headerRow(grid) }));
  if (!sheets.length) throw new Error("No data was found in this file.");
  return {
    sheets,
    select(sheet, header) {
      const grid = grids.get(sheet);
      if (!grid) throw new Error("The selected sheet is unavailable.");
      return datasetFromGrid(sheet, grid, header, warnings.get(sheet) ?? []);
    },
  };
}
