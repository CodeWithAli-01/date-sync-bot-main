import ExcelJS from "exceljs";
import { readMonthlySelfieCounts } from "./monthly-selfie-counts.ts";

export interface MonthlyPlannedResult {
  totalEmployees: number;
  matchedEmployees: number;
  unmatchedEmployees: string[];
  warnings: string[];
  debug: {
    sourceRows: number;
    faceToFaceRows: number;
    contactPointRows: number;
    templateRows: number;
  };
  blob: Blob;
  fileName: string;
  sheetName: string;
  dates: string[];
  preview: { name: string; total: number }[];
  performanceRows: MonthlyPlannedPerformanceRow[];
}

export interface MonthlyPlannedPerformanceRow {
  morningCalls: number;
  eveningCalls: number;
  teamName: string;
  employeeCode: string;
  name: string;
  region: string;
  designation: string;
  planned: number;
  unplanned: number;
  totalCalls: number;
  plannedPercent: number;
  cpAvgTime: string;
  dailyDetails: MonthlyPlannedDayDetail[];
  lateCpDays: number;
  lowCallDays: number;
  missingShiftDays: number;
  lowWorkingHourDays: number;
  lowReasons: string[];
  topQualified: boolean;
  lowQualified: boolean;
}

export interface MonthlyPlannedDayDetail {
  date: string;
  cpTime: string;
  cpMinutes: number | null;
  planned: number;
  unplanned: number;
  totalCalls: number;
  morningCalls: number;
  morningFirstCall: string;
  morningLastCall: string;
  morningHours: number;
  morningMinutes: number;
  eveningCalls: number;
  eveningFirstCall: string;
  eveningLastCall: string;
  eveningHours: number;
  eveningMinutes: number;
  totalWorkingHours: number;
  totalWorkingMinutes: number;
  activities: string[];
  issues: string[];
}

interface MonthlySummary {
  code: string;
  name: string;
  teamName: string;
  sourceName: string;
  cpTimes: number[];
  planned: number;
  unplanned: number;
  totalCalls: number;
  morningCalls: number;
  eveningCalls: number;
  dailyDetails: Map<string, MutableMonthlyDayDetail>;
}

interface MutableMonthlyDayDetail {
  date: string;
  cpMinutes: number | null;
  planned: number;
  unplanned: number;
  totalCalls: number;
  excludedFromCallAverages: boolean;
  morningCalls: number;
  morningFirstMinutes: number | null;
  morningLastMinutes: number | null;
  eveningCalls: number;
  eveningFirstMinutes: number | null;
  eveningLastMinutes: number | null;
  activities: string[];
  averageTimes: MonthlyAverageTimes;
}

// Precise endpoints are private to averages; daily details and performance rules
// retain their existing minute-based calculations.
interface MonthlyAverageTimes {
  cpMinutes: number | null;
  morningLastMinutes: number | null;
  eveningFirstMinutes: number | null;
  eveningLastMinutes: number | null;
}

interface MonthlyColumns {
  headerRow: number;
  codeCol: number;
  nameCol: number;
  regionCol?: number;
  designationCol?: number;
  plannedCol: number;
  plannedAvgCol: number;
  unplannedCol: number;
  unplannedAvgCol: number;
  totalCallsCol: number;
  totalCallsAvgCol: number;
  cpAvgTimeCol: number;
  morningWorkingAvgCol: number;
  eveningWorkingAvgCol: number;
  totalWorkingAvgCol: number;
  totalMorningCallsCol: number;
  totalEveningCallsCol: number;
}

const CALL_HEADER_HINTS: Record<string, string[]> = {
  code: ["emp. id", "emp id", "employee id", "employee code"],
  name: ["employee name", "name"],
  date: ["date"],
  startTime: ["start time"],
  eventType: ["event type"],
  meetingType: ["meeting type"],
  shift: ["shift"],
  team: ["team name", "team", "team id", "team code"],
};

const TEMPLATE_HEADER_HINTS: Record<string, string[]> = {
  code: ["employee code", "emp code", "employee id", "code"],
  name: ["name", "employee name"],
  region: ["region", "zone", "area"],
  designation: ["designation", "desig", "position", "title"],
};

const MONTHLY_LOW_DAY_LIMIT = 10;
const MONTHLY_LATE_CP_MINUTES = 11 * 60;
const MONTHLY_LOW_CALL_LIMIT = 5;
const MONTHLY_LOW_WORKING_HOURS = 5;
const MILLISECONDS_PER_DAY = 86_400_000;
const NON_CALL_AVERAGE_ACTIVITY =
  /\b(?:meetings?|lunch(?:es)?|launch(?:es)?|trainings?|travel(?:l?ing|s)?|travling|tours?|head\s+office\s+visits?)\b/;
const MONTHLY_DATA_BORDER = { style: "thin", color: { argb: "FF000000" } } satisfies ExcelJS.Border;

export async function processMonthlyPlannedReport(
  callLogFile: File | File[],
  templateFile: File,
  selfieFiles: File[] = [],
): Promise<MonthlyPlannedResult> {
  const callLog = await readMonthlyCallLog(callLogFile);
  const selfies = selfieFiles.length ? await readMonthlySelfieCounts(selfieFiles) : null;
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await templateFile.arrayBuffer());
  const candidateSheets = workbook.worksheets.filter((sheet) => findTemplateIdentityColumns(sheet));
  const sheets =
    candidateSheets.length > 1 ? candidateSheets : [workbook.worksheets[0]].filter(Boolean);
  if (!sheets.length) throw new Error("Sample workbook does not contain a sheet.");

  const unmatched = new Set(callLog.summaries.map(monthlySummaryKey));
  const preview: { name: string; total: number }[] = [];
  const performanceRows: MonthlyPlannedPerformanceRow[] = [];
  let matchedEmployees = 0;
  let templateRows = 0;
  let firstSheetName = sheets[0].name;

  for (const sheet of sheets) {
    const summaries = callLog.summaries;
    const result = fillMonthlyPlannedSheet(sheet, summaries, callLog.dates, callLog.workingDays);
    if (selfies) fillMonthlySelfies(sheet, result.columns, selfies.counts);
    extendMonthlyTitle(sheet, result.columns.headerRow);
    firstSheetName = firstSheetName || sheet.name;
    matchedEmployees += result.matchedEmployees;
    templateRows += result.templateRows;
    result.matchedKeys.forEach((key) => {
      unmatched.delete(key);
    });
    preview.push(...result.preview);
    performanceRows.push(...result.performanceRows);
  }

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });

  return {
    totalEmployees: templateRows,
    matchedEmployees,
    unmatchedEmployees: [...unmatched],
    warnings: [
      ...(unmatched.size ? [`${unmatched.size} monthly call log employee(s) were not found in the sample file.`] : []),
      ...(selfies?.warnings ?? []),
    ],
    debug: {
      sourceRows: callLog.sourceRows,
      faceToFaceRows: callLog.faceToFaceRows,
      contactPointRows: callLog.contactPointRows,
      templateRows,
    },
    blob,
    fileName: templateFile.name.replace(/\.xlsx$/i, "") + " - Monthly Planned Unplanned.xlsx",
    sheetName: firstSheetName,
    dates: callLog.dates,
    preview: preview.sort((a, b) => b.total - a.total).slice(0, 10),
    performanceRows,
  };
}

function fillMonthlySelfies(
  sheet: ExcelJS.Worksheet,
  columns: MonthlyColumns,
  counts: Map<string, number>,
) {
  const header = sheet.getRow(columns.headerRow);
  const labels = new Map<string, number>();
  header.eachCell((cell, col) => labels.set(normalize(cellText(cell)), col));
  const existing = labels.get("selfies count") ?? labels.get("selfies");
  const col = existing ?? findLastUsedColumn(sheet) + 1;
  const headerCell = header.getCell(col);
  if (!existing) {
    headerCell.style = structuredClone(header.getCell(columns.totalWorkingAvgCol).style);
    sheet.getColumn(col).width = 18;
  }
  headerCell.value = "Selfies Count";
  for (let rowNumber = columns.headerRow + 1; rowNumber <= sheet.rowCount; rowNumber++) {
    const row = sheet.getRow(rowNumber);
    const code = normalizeEmployeeCode(cellText(row.getCell(columns.codeCol)));
    if (!code) continue;
    const cell = row.getCell(col);
    if (!existing) styleMonthlyDataCell(cell, row.getCell(columns.nameCol));
    cell.value = counts.get(code) ?? 0;
    if (!cell.numFmt) cell.numFmt = "0";
  }
}

function fillMonthlyPlannedSheet(
  sheet: ExcelJS.Worksheet,
  summaries: MonthlySummary[],
  dates: string[],
  workingDays: number,
) {
  const summariesByCode = new Map(summaries.map((item) => [item.code, item]));
  const columns = ensureMonthlyColumns(sheet);
  const matchedKeys = new Set<string>();
  const preview: { name: string; total: number }[] = [];
  const performanceRows: MonthlyPlannedPerformanceRow[] = [];
  let matchedEmployees = 0;
  let templateRows = 0;

  for (let rowNumber = 1; rowNumber <= sheet.rowCount; rowNumber++) {
    const row = sheet.getRow(rowNumber);
    const code = normalizeEmployeeCode(cellText(row.getCell(columns.codeCol)));
    const name = cellText(row.getCell(columns.nameCol));
    if (!code) continue;
    templateRows++;

    const match = summariesByCode.get(code);
    if (!match) {
      clearMonthlyCells(row, columns);
      performanceRows.push({
        morningCalls: 0,
        eveningCalls: 0,
        teamName: sheet.name,
        employeeCode: code,
        name,
        region: columns.regionCol ? cellText(row.getCell(columns.regionCol)) : "",
        designation: columns.designationCol ? cellText(row.getCell(columns.designationCol)) : "",
        planned: 0,
        unplanned: 0,
        totalCalls: 0,
        plannedPercent: 0,
        cpAvgTime: "",
        dailyDetails: [],
        lateCpDays: 0,
        lowCallDays: 0,
        missingShiftDays: 0,
        lowWorkingHourDays: 0,
        lowReasons: dates.length ? ["No call log data"] : [],
        topQualified: false,
        lowQualified: false,
      });
      continue;
    }

    const callAverages = monthlyCallAverages(match, workingDays);
    matchedEmployees++;
    matchedKeys.add(monthlySummaryKey(match));

    const dailyDetails = monthlyDailyDetails(match);

    row.getCell(columns.plannedCol).value = match.planned;
    row.getCell(columns.plannedAvgCol).value = callAverages.planned;
    row.getCell(columns.unplannedCol).value = match.unplanned;
    row.getCell(columns.unplannedAvgCol).value = callAverages.unplanned;
    row.getCell(columns.totalCallsCol).value = match.totalCalls;
    row.getCell(columns.totalMorningCallsCol).value = match.morningCalls;
    row.getCell(columns.totalEveningCallsCol).value = match.eveningCalls;
    row.getCell(columns.totalCallsAvgCol).value = callAverages.total;
    const { cpAvgTime, morningWorkingAvg, eveningWorkingAvg, totalWorkingAvg } =
      monthlyTimeAverages(match);
    row.getCell(columns.cpAvgTimeCol).value = cpAvgTime;
    row.getCell(columns.morningWorkingAvgCol).value = morningWorkingAvg;
    row.getCell(columns.eveningWorkingAvgCol).value = eveningWorkingAvg;
    row.getCell(columns.totalWorkingAvgCol).value = totalWorkingAvg;
    styleMonthlyCells(row, columns);

    const issueCounts = monthlyIssueCounts(dailyDetails);
    const lowReasons = monthlyLowReasons(issueCounts);
    if (match.totalCalls > 0) preview.push({ name: name || match.name, total: match.totalCalls });
    performanceRows.push({
      morningCalls: match.morningCalls,
      eveningCalls: match.eveningCalls,
      teamName: match.teamName || sheet.name,
      employeeCode: code,
      name: name || match.name,
      region: columns.regionCol ? cellText(row.getCell(columns.regionCol)) : "",
      designation: columns.designationCol ? cellText(row.getCell(columns.designationCol)) : "",
      planned: match.planned,
      unplanned: match.unplanned,
      totalCalls: match.totalCalls,
      plannedPercent: percent(match.planned, match.totalCalls),
      cpAvgTime,
      dailyDetails,
      lateCpDays: issueCounts.lateCpDays,
      lowCallDays: issueCounts.lowCallDays,
      missingShiftDays: issueCounts.missingShiftDays,
      lowWorkingHourDays: issueCounts.lowWorkingHourDays,
      lowReasons,
      topQualified: lowReasons.length === 0 && percent(match.planned, match.totalCalls) >= 70,
      lowQualified: lowReasons.length > 0,
    });
  }

  return { columns, matchedEmployees, templateRows, matchedKeys, preview, performanceRows };
}

async function readMonthlyCallLog(input: File | File[]): Promise<{
  summaries: MonthlySummary[];
  dates: string[];
  workingDays: number;
  sourceRows: number;
  faceToFaceRows: number;
  contactPointRows: number;
}> {
  const files = Array.isArray(input) ? input : [input];
  const seenCallIds = files.length > 1 ? new Set<string>() : undefined;
  const byCode = new Map<string, MonthlySummary>();
  const dates = new Set<string>();
  let firstDay = Infinity;
  let lastDay = -Infinity;
  let sourceRows = 0;
  let faceToFaceRows = 0;
  let contactPointRows = 0;

  for (const file of files) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await file.arrayBuffer());
    const sheets = workbook.worksheets.filter((sheet) => findMonthlyCallLogColumns(sheet));
    const sourceSheets = sheets.length ? sheets : workbook.worksheets.slice(0, 1);
    if (!sourceSheets.length) throw new Error("Call log workbook does not contain a sheet.");

    for (const sheet of sourceSheets) {
      const columns = findMonthlyCallLogColumns(sheet);
      if (!columns) {
        throw new Error(
          "Call log columns were not found. Required: Emp ID, Name, Date, Start Time, Event Type, and Meeting Type.",
        );
      }

      for (let rowNumber = columns.headerRow + 1; rowNumber <= sheet.rowCount; rowNumber++) {
        const row = sheet.getRow(rowNumber);
        const code = normalizeEmployeeCode(cellText(row.getCell(columns.codeCol)));
        if (!code) continue;

        const dateCell = row.getCell(columns.dateCol);
        const dateKey = normalizeDateKey(dateCell.value, cellText(dateCell));
        if (isMonthlyCalendarDate(dateKey)) {
          const date = Date.parse(dateKey);
          firstDay = Math.min(firstDay, date);
          lastDay = Math.max(lastDay, date);
        }
        const meetingTypeText = cellText(row.getCell(columns.meetingTypeCol)).trim();
        const meetingType = normalize(meetingTypeText);
        if (!meetingType) continue;
        if (seenCallIds && columns.callIdCol) {
          const callId = cellText(row.getCell(columns.callIdCol)).trim();
          if (callId && seenCallIds.has(callId)) continue;
          if (callId) seenCallIds.add(callId);
        }

        const name = cellText(row.getCell(columns.nameCol)).trim();
        const eventType = normalize(cellText(row.getCell(columns.eventTypeCol)));
        const shift = columns.shiftCol ? normalizeShift(cellText(row.getCell(columns.shiftCol))) : "";
        const teamName = columns.teamCol ? cellText(row.getCell(columns.teamCol)).trim() : "";
        const sourceName = `${file.name} ${sheet.name}`;
        const summaryKey = code;
        let summary = byCode.get(summaryKey);
        if (!summary) {
          summary = {
            code,
            name,
            teamName: teamName || sheet.name,
            sourceName,
            cpTimes: [],
            planned: 0,
            unplanned: 0,
            totalCalls: 0,
            morningCalls: 0,
            eveningCalls: 0,
            dailyDetails: new Map(),
          };
          byCode.set(summaryKey, summary);
        }

        sourceRows++;
        const isContactPoint = matchesAny(meetingType, ["contact point", "contactpoint", "cp"]);
        const isFaceToFaceCall = [
          "face to face call",
          "face to face",
          "face to face calls",
          "f2f",
          "f2f call",
          "face toface",
        ].some((label) => meetingType === normalize(label));
        const isPlannedCall = matchesAny(eventType, ["planned", "planned call", "plannedcall"]);
        const isUnplannedCall = matchesAny(eventType, ["unplanned", "unplanned call", "unplannedcall"]);

        if (dateKey && isFaceToFaceCall) dates.add(dateKey);
        const day = dateKey ? ensureMonthlyDayDetail(summary, dateKey) : null;
        if (day && NON_CALL_AVERAGE_ACTIVITY.test(meetingType)) {
          day.excludedFromCallAverages = true;
        }
        const preciseTime = preciseTimeToMinutes(row.getCell(columns.startTimeCol).value, cellText(row.getCell(columns.startTimeCol)));

        if (isContactPoint) {
          contactPointRows++;
          const cpTime = timeToMinutes(
            row.getCell(columns.startTimeCol).value,
            cellText(row.getCell(columns.startTimeCol)),
          );
          if (cpTime >= 0) {
            summary.cpTimes.push(cpTime);
            if (day)
              day.cpMinutes = day.cpMinutes === null ? cpTime : Math.min(day.cpMinutes, cpTime);
            if (day && preciseTime >= 0)
              day.averageTimes.cpMinutes = minNullable(day.averageTimes.cpMinutes, preciseTime);
          }
          continue;
        }

        const callTime = timeToMinutes(
          row.getCell(columns.startTimeCol).value,
          cellText(row.getCell(columns.startTimeCol)),
        );

        if (isFaceToFaceCall) faceToFaceRows++;
        if (!isFaceToFaceCall && day) {
          day.activities.push(monthlyActivityText(meetingTypeText, callTime, shift || "No shift"));
        }
        if (!isFaceToFaceCall) continue;
        summary.totalCalls++;
        if (shift === "morning") summary.morningCalls++;
        if (shift === "evening") summary.eveningCalls++;
        if (day) day.totalCalls++;
        if (isPlannedCall) {
          summary.planned++;
          if (day) day.planned++;
        }
        if (isUnplannedCall) {
          summary.unplanned++;
          if (day) day.unplanned++;
        }
        if (day) {
          if (shift === "morning") {
            day.morningCalls++;
            if (callTime >= 0) {
              day.morningFirstMinutes = minNullable(day.morningFirstMinutes, callTime);
              day.morningLastMinutes = maxNullable(day.morningLastMinutes, callTime);
              if (preciseTime >= 0) day.averageTimes.morningLastMinutes = maxNullable(day.averageTimes.morningLastMinutes, preciseTime);
            }
          } else if (shift === "evening") {
            day.eveningCalls++;
            if (callTime >= 0) {
              day.eveningFirstMinutes = minNullable(day.eveningFirstMinutes, callTime);
              day.eveningLastMinutes = maxNullable(day.eveningLastMinutes, callTime);
              if (preciseTime >= 0) {
                day.averageTimes.eveningFirstMinutes = minNullable(day.averageTimes.eveningFirstMinutes, preciseTime);
                day.averageTimes.eveningLastMinutes = maxNullable(day.averageTimes.eveningLastMinutes, preciseTime);
              }
            }
          }
        }
      }
    }
  }

  return {
    summaries: [...byCode.values()],
    dates: [...dates].sort((a, b) => a.localeCompare(b)),
    workingDays: monthlyWorkingDays(firstDay, lastDay),
    sourceRows,
    faceToFaceRows,
    contactPointRows,
  };
}

function filterMonthlySummariesForSheet(
  summaries: MonthlySummary[],
  sheet: ExcelJS.Worksheet,
  isBulkTemplate: boolean,
): MonthlySummary[] {
  if (!isBulkTemplate) return summaries;
  const teamSummaries = summaries.filter((summary) =>
    [summary.teamName, summary.sourceName].some((value) => teamNamesMatch(value, sheet.name)),
  );
  return teamSummaries.length ? teamSummaries : summaries;
}

function monthlySummaryKey(summary: MonthlySummary): string {
  return `${summary.sourceName}|${summary.teamName}|${summary.code}`;
}

function findMonthlyCallLogColumns(sheet: ExcelJS.Worksheet) {
  for (let rowNumber = 1; rowNumber <= Math.min(sheet.rowCount, 10); rowNumber++) {
    const row = sheet.getRow(rowNumber);
    const headers = new Map<string, number>();
    for (let c = 1; c <= sheet.columnCount; c++)
      headers.set(normalize(cellText(row.getCell(c))), c);
    const codeCol = findHeader(headers, CALL_HEADER_HINTS.code, false);
    const nameCol = findHeader(headers, CALL_HEADER_HINTS.name, false);
    const dateCol = findHeader(headers, CALL_HEADER_HINTS.date, false);
    const startTimeCol = findHeader(headers, CALL_HEADER_HINTS.startTime, false);
    const eventTypeCol = findHeader(headers, CALL_HEADER_HINTS.eventType, false);
    const meetingTypeCol = findHeader(headers, CALL_HEADER_HINTS.meetingType, false);
    const shiftCol = findHeader(headers, CALL_HEADER_HINTS.shift, false);
    const teamCol = findHeader(headers, CALL_HEADER_HINTS.team, false);
    if (codeCol && nameCol && dateCol && startTimeCol && eventTypeCol && meetingTypeCol) {
      return {
        headerRow: rowNumber,
        callIdCol: headers.get("call id"),
        codeCol,
        nameCol,
        dateCol,
        startTimeCol,
        eventTypeCol,
        meetingTypeCol,
        shiftCol,
        teamCol,
      };
    }
  }
  return null;
}

function findTemplateIdentityColumns(sheet: ExcelJS.Worksheet): boolean {
  for (let rowNumber = 1; rowNumber <= Math.min(sheet.rowCount, 12); rowNumber++) {
    const row = sheet.getRow(rowNumber);
    const labels = new Map<string, number>();
    for (let c = 1; c <= sheet.columnCount; c++) labels.set(normalize(cellText(row.getCell(c))), c);
    if (
      findHeader(labels, TEMPLATE_HEADER_HINTS.code, false) &&
      findHeader(labels, TEMPLATE_HEADER_HINTS.name, false)
    ) {
      return true;
    }
  }
  return false;
}

function ensureMonthlyColumns(sheet: ExcelJS.Worksheet): MonthlyColumns {
  for (let rowNumber = 1; rowNumber <= Math.min(sheet.rowCount, 12); rowNumber++) {
    const row = sheet.getRow(rowNumber);
    const labels = new Map<string, number>();
    for (let c = 1; c <= sheet.columnCount; c++) labels.set(normalize(cellText(row.getCell(c))), c);

    const codeCol = findHeader(labels, TEMPLATE_HEADER_HINTS.code, false);
    const nameCol = findHeader(labels, TEMPLATE_HEADER_HINTS.name, false);
    const regionCol = findHeader(labels, TEMPLATE_HEADER_HINTS.region, false);
    const designationCol = findHeader(labels, TEMPLATE_HEADER_HINTS.designation, false);
    if (!codeCol || !nameCol) continue;

    const lastUsedCol = Math.max(findLastUsedColumn(sheet), nameCol);
    const columns: Array<[keyof MonthlyColumns, string, ...string[]]> = [
      ["plannedCol", "Total Planned", "planned"],
      ["plannedAvgCol", "Planned Avg", "planned"],
      ["unplannedCol", "Total Unplanned", "unplanned"],
      ["unplannedAvgCol", "Unplanned Avg", "unplanned"],
      ["totalMorningCallsCol", "Total Morning Calls", "mor", "morning"],
      ["totalEveningCallsCol", "Total Evening Calls", "eve", "evening"],
      ["totalCallsCol", "Total Calls", "total"],
      ["totalCallsAvgCol", "Total Calls Avg", "total"],
      ["cpAvgTimeCol", "CP Avg Time", "cp"],
      ["morningWorkingAvgCol", "Morning Working Avg"],
      ["eveningWorkingAvgCol", "Evening Working Avg"],
      ["totalWorkingAvgCol", "Total Working Avg"],
    ];

    const result: MonthlyColumns = {
      headerRow: rowNumber,
      codeCol,
      nameCol,
      regionCol: regionCol || undefined,
      designationCol: designationCol || undefined,
      plannedCol: 0,
      plannedAvgCol: 0,
      unplannedCol: 0,
      unplannedAvgCol: 0,
      totalCallsCol: 0,
      totalCallsAvgCol: 0,
      cpAvgTimeCol: 0,
      morningWorkingAvgCol: 0,
      eveningWorkingAvgCol: 0,
      totalWorkingAvgCol: 0,
      totalMorningCallsCol: 0,
      totalEveningCallsCol: 0,
    };

    const lastHeaderCol = Math.max(...labels.values());
    for (let index = 0; index < columns.length; index++) {
      const [key, label, ...sampleLabels] = columns[index];
      const col = lastUsedCol + index + 1;
      result[key] = col;
      const cell = row.getCell(col);
      const sampleCol = [normalize(label), ...sampleLabels]
        .map((sampleLabel) => labels.get(sampleLabel))
        .find((sampleCol) => sampleCol !== undefined);
      cell.style = structuredClone(row.getCell(sampleCol ?? lastHeaderCol).style);
      cell.value = label;
      const reportColumn = sheet.getColumn(col);
      if (reportColumn.width === undefined) reportColumn.width = Math.max(label.length + 4, 13);
      for (let dataRow = rowNumber + 1; dataRow <= sheet.rowCount; dataRow++) {
        const employee = sheet.getRow(dataRow);
        if (!normalizeEmployeeCode(cellText(employee.getCell(codeCol)))) continue;
        styleMonthlyDataCell(employee.getCell(col), employee.getCell(sampleCol ?? nameCol));
      }
    }
    row.commit();
    return result;
  }

  throw new Error("Sample columns were not found. Required: Employee Code and Name.");
}

function clearMonthlyCells(row: ExcelJS.Row, columns: MonthlyColumns) {
  for (const col of monthlyValueColumns(columns)) row.getCell(col).value = null;
}

function styleMonthlyCells(row: ExcelJS.Row, columns: MonthlyColumns) {
  const textColumns = new Set([
    columns.cpAvgTimeCol,
    columns.morningWorkingAvgCol,
    columns.eveningWorkingAvgCol,
    columns.totalWorkingAvgCol,
  ]);
  for (const col of monthlyValueColumns(columns)) {
    const cell = row.getCell(col);
    if (!cell.numFmt && !textColumns.has(col)) cell.numFmt = "0";
  }
}

function monthlyValueColumns(columns: MonthlyColumns): number[] {
  return [
    columns.plannedCol,
    columns.plannedAvgCol,
    columns.unplannedCol,
    columns.unplannedAvgCol,
    columns.totalCallsCol,
    columns.totalCallsAvgCol,
    columns.cpAvgTimeCol,
    columns.morningWorkingAvgCol,
    columns.eveningWorkingAvgCol,
    columns.totalWorkingAvgCol,
    columns.totalMorningCallsCol,
    columns.totalEveningCallsCol,
  ];
}

function findLastUsedColumn(sheet: ExcelJS.Worksheet): number {
  let lastUsedCol = 0;
  for (let rowNumber = 1; rowNumber <= Math.min(sheet.rowCount, 12); rowNumber++) {
    const row = sheet.getRow(rowNumber);
    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      if (cellText(cell).trim()) lastUsedCol = Math.max(lastUsedCol, colNumber);
    });
  }
  return lastUsedCol || sheet.columnCount;
}

function styleMonthlyDataCell(cell: ExcelJS.Cell, sample: ExcelJS.Cell) {
  const style = structuredClone({ ...sample.style, ...cell.style });
  cell.style = {
    ...style,
    font: { ...style.font, bold: false, color: { argb: "FF000000" } },
    fill: { type: "pattern", pattern: "none" },
    alignment: { ...style.alignment, horizontal: "center", vertical: "middle" },
    border: {
      top: MONTHLY_DATA_BORDER,
      right: MONTHLY_DATA_BORDER,
      bottom: MONTHLY_DATA_BORDER,
      left: MONTHLY_DATA_BORDER,
      ...style.border,
    },
  };
}

function extendMonthlyTitle(sheet: ExcelJS.Worksheet, headerRow: number) {
  if (headerRow <= 1) return;
  const titleRow = sheet.getRow(headerRow - 1);
  const titles: ExcelJS.Cell[] = [];
  titleRow.eachCell((cell) => {
    if (cell.master.address === cell.address && cellText(cell).trim()) titles.push(cell);
  });
  if (titles.length !== 1) return;

  const [title] = titles;
  const header = sheet.getRow(headerRow);
  const lastCol = header.cellCount;
  if (lastCol <= Number(title.col)) return;
  if (header.getCell(title.col).master.address === title.address) return;
  for (let col = Number(title.col) + 1; col <= lastCol; col++) {
    const cell = titleRow.getCell(col);
    if (cell.isMerged && cell.master.address !== title.address) return;
  }
  if (title.isMerged) sheet.unMergeCells(title.address);
  sheet.mergeCells(headerRow - 1, Number(title.col), headerRow - 1, lastCol);
}

function findHeader(headers: Map<string, number>, hints: string[], required = true): number {
  for (const hint of hints) {
    const exact = headers.get(normalize(hint));
    if (exact) return exact;
  }
  for (const [label, col] of headers) {
    if (hints.some((hint) => label.includes(normalize(hint)))) return col;
  }
  if (!required) return 0;
  throw new Error(`Required column not found: ${hints[0]}`);
}

function average(total: number, days: number): number {
  return days > 0 ? Math.round(total / days) : 0;
}

function isMonthlyCalendarDate(date: string): boolean {
  return /^\d{4}-\d{2}-\d{2}$/.test(date) && Number.isFinite(Date.parse(date));
}

function workingDayWeight(date: number): number {
  const weekday = new Date(date).getUTCDay();
  if (weekday === 0) return 0;
  return weekday === 6 ? 0.5 : 1;
}

function monthlyWorkingDays(firstDay: number, lastDay: number): number {
  if (lastDay < firstDay) return 0;
  const calendarDays = (lastDay - firstDay) / MILLISECONDS_PER_DAY + 1;
  const fullWeeks = Math.floor(calendarDays / 7);
  let workingDays = fullWeeks * 5.5;
  for (let offset = fullWeeks * 7; offset < calendarDays; offset++) {
    workingDays += workingDayWeight(firstDay + offset * MILLISECONDS_PER_DAY);
  }
  return workingDays;
}

function monthlyCallAverages(summary: MonthlySummary, workingDays: number) {
  let eligibleDays = workingDays;
  let planned = 0;
  let unplanned = 0;
  let total = 0;
  for (const day of summary.dailyDetails.values()) {
    if (!isMonthlyCalendarDate(day.date)) continue;
    if (day.excludedFromCallAverages) {
      eligibleDays -= workingDayWeight(Date.parse(day.date));
    }
    planned += day.planned;
    unplanned += day.unplanned;
    total += day.totalCalls;
  }
  return {
    planned: average(planned, eligibleDays),
    unplanned: average(unplanned, eligibleDays),
    total: average(total, eligibleDays),
  };
}

function percent(part: number, total: number): number {
  return total > 0 ? Math.round((part / total) * 100) : 0;
}

function ensureMonthlyDayDetail(summary: MonthlySummary, date: string): MutableMonthlyDayDetail {
  const existing = summary.dailyDetails.get(date);
  if (existing) return existing;
  const detail: MutableMonthlyDayDetail = {
    date,
    cpMinutes: null,
    planned: 0,
    unplanned: 0,
    totalCalls: 0,
    excludedFromCallAverages: false,
    morningCalls: 0,
    morningFirstMinutes: null,
    morningLastMinutes: null,
    eveningCalls: 0,
    eveningFirstMinutes: null,
    eveningLastMinutes: null,
    activities: [],
    averageTimes: { cpMinutes: null, morningLastMinutes: null, eveningFirstMinutes: null, eveningLastMinutes: null },
  };
  summary.dailyDetails.set(date, detail);
  return detail;
}

function monthlyDailyDetails(summary: MonthlySummary): MonthlyPlannedDayDetail[] {
  return [...summary.dailyDetails.values()]
    .sort((a, b) => a.date.localeCompare(b.date))
    .map((detail) => {
      const morningMinutes = shiftMinutes(
        detail.cpMinutes,
        null,
        detail.morningLastMinutes,
      );
      const eveningMinutes = shiftMinutes(
        null,
        detail.eveningFirstMinutes,
        detail.eveningLastMinutes,
      );
      const morningHours = roundHours(morningMinutes / 60);
      const eveningHours = roundHours(eveningMinutes / 60);
      const totalCalls = detail.totalCalls;
      const totalWorkingMinutes = morningMinutes + eveningMinutes;
      const totalWorkingHours = roundHours(totalWorkingMinutes / 60);
      const issues = monthlyDayIssues({
        cpMinutes: detail.cpMinutes,
        totalCalls,
        morningCalls: detail.morningCalls,
        eveningCalls: detail.eveningCalls,
        totalWorkingHours,
      });

      return {
        date: detail.date,
        cpTime: minutesToTimeOrBlank(detail.cpMinutes),
        cpMinutes: detail.cpMinutes,
        planned: detail.planned,
        unplanned: detail.unplanned,
        totalCalls,
        morningCalls: detail.morningCalls,
        morningFirstCall: minutesToTimeOrBlank(detail.morningFirstMinutes),
        morningLastCall: minutesToTimeOrBlank(detail.morningLastMinutes),
        morningHours,
        morningMinutes,
        eveningCalls: detail.eveningCalls,
        eveningFirstCall: minutesToTimeOrBlank(detail.eveningFirstMinutes),
        eveningLastCall: minutesToTimeOrBlank(detail.eveningLastMinutes),
        eveningHours,
        eveningMinutes,
        totalWorkingHours,
        totalWorkingMinutes,
        activities: [...detail.activities],
        issues,
      };
    });
}

function monthlyActivityText(meetingType: string, minutes: number, shift: string): string {
  const time = minutes >= 0 ? minutesToTime(minutes) : "N/A";
  return `${meetingType}: ${time} (${shift})`;
}

function monthlyDayIssues(day: {
  cpMinutes: number | null;
  totalCalls: number;
  morningCalls: number;
  eveningCalls: number;
  totalWorkingHours: number;
}): string[] {
  const issues: string[] = [];
  if (day.cpMinutes !== null && day.cpMinutes >= MONTHLY_LATE_CP_MINUTES) {
    issues.push("Late CP");
  }
  if (day.totalCalls <= MONTHLY_LOW_CALL_LIMIT) issues.push("5 or fewer calls");
  if (day.morningCalls === 0 || day.eveningCalls === 0) issues.push("Missing morning/evening");
  if (day.totalWorkingHours <= MONTHLY_LOW_WORKING_HOURS) issues.push("5 or fewer working hours");
  return issues;
}

function monthlyIssueCounts(details: MonthlyPlannedDayDetail[]): {
  lateCpDays: number;
  lowCallDays: number;
  missingShiftDays: number;
  lowWorkingHourDays: number;
} {
  return {
    lateCpDays: details.filter((detail) => detail.issues.includes("Late CP")).length,
    lowCallDays: details.filter((detail) => detail.issues.includes("5 or fewer calls")).length,
    missingShiftDays: details.filter((detail) => detail.issues.includes("Missing morning/evening"))
      .length,
    lowWorkingHourDays: details.filter((detail) =>
      detail.issues.includes("5 or fewer working hours"),
    ).length,
  };
}

function monthlyLowReasons(counts: ReturnType<typeof monthlyIssueCounts>): string[] {
  return [
    counts.lateCpDays > MONTHLY_LOW_DAY_LIMIT ? `Late CP ${counts.lateCpDays} days` : "",
    counts.lowCallDays > MONTHLY_LOW_DAY_LIMIT ? `5 or fewer calls ${counts.lowCallDays} days` : "",
    counts.missingShiftDays > MONTHLY_LOW_DAY_LIMIT
      ? `Missing morning/evening ${counts.missingShiftDays} days`
      : "",
    counts.lowWorkingHourDays > MONTHLY_LOW_DAY_LIMIT
      ? `5 or fewer working hours ${counts.lowWorkingHourDays} days`
      : "",
  ].filter(Boolean);
}

function shiftMinutes(
  preferredStartMinutes: number | null,
  firstCallMinutes: number | null,
  lastCallMinutes: number | null,
): number {
  if (lastCallMinutes === null) return 0;
  const start = preferredStartMinutes ?? firstCallMinutes;
  if (start === null || lastCallMinutes <= start) return 0;
  return lastCallMinutes - start;
}

function roundHours(value: number): number {
  return Math.round(value * 100) / 100;
}

function minNullable(a: number | null, b: number | null): number | null {
  if (a === null) return b;
  if (b === null) return a;
  return Math.min(a, b);
}

function maxNullable(a: number | null, b: number | null): number | null {
  if (a === null) return b;
  if (b === null) return a;
  return Math.max(a, b);
}

function averageTime(minutes: number[]): string {
  if (!minutes.length) return "";
  const seconds = averageSeconds(minutes);
  const time = minutesToTime(Math.floor(seconds / 60));
  return seconds % 60 ? time.replace(" ", `:${String(seconds % 60).padStart(2, "0")} `) : time;
}

function monthlyTimeAverages(summary: MonthlySummary) {
  const cpTimes: number[] = [];
  const morningTimes: number[] = [];
  const eveningTimes: number[] = [];
  for (const day of summary.dailyDetails.values()) {
    const { cpMinutes, morningLastMinutes, eveningFirstMinutes, eveningLastMinutes } =
      day.averageTimes;
    if (cpMinutes !== null) cpTimes.push(cpMinutes);
    if (!day.totalCalls) continue;

    const hasMorning = cpMinutes !== null && morningLastMinutes !== null &&
      morningLastMinutes >= cpMinutes;
    const hasEvening = eveningFirstMinutes !== null && eveningLastMinutes !== null;
    if (!hasMorning && !hasEvening) continue;

    morningTimes.push(shiftMinutes(cpMinutes, null, morningLastMinutes));
    eveningTimes.push(shiftMinutes(null, eveningFirstMinutes, eveningLastMinutes));
  }

  const cpAvgTime = averageTime(cpTimes);
  if (!morningTimes.length) {
    return { cpAvgTime, morningWorkingAvg: "", eveningWorkingAvg: "", totalWorkingAvg: "" };
  }
  const morningSeconds = averageSeconds(morningTimes);
  const eveningSeconds = averageSeconds(eveningTimes);
  return {
    cpAvgTime,
    morningWorkingAvg: formatWorkingTime(morningSeconds),
    eveningWorkingAvg: formatWorkingTime(eveningSeconds),
    totalWorkingAvg: formatWorkingTime(morningSeconds + eveningSeconds),
  };
}

function formatWorkingTime(seconds: number): string {
  const hours = Math.floor(seconds / 3600);
  const mins = Math.floor(seconds / 60) % 60;
  return `${hours} ${hours === 1 ? "hour" : "hours"} ${mins} min${seconds % 60 ? ` ${seconds % 60} sec` : ""}`;
}

function averageSeconds(minutes: number[]): number {
  return Math.round(minutes.reduce((sum, minute) => sum + Math.round(minute * 60), 0) / minutes.length);
}

function preciseTimeToMinutes(value: unknown, text: string): number {
  if (value instanceof Date) return value.getUTCHours() * 60 + value.getUTCMinutes() + value.getUTCSeconds() / 60;
  if (typeof value === "number" && Number.isFinite(value)) return (Math.round(((value % 1 + 1) % 1) * 86400) % 86400) / 60;
  const match = String(text ?? "").match(/\b(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?\b/i);
  if (!match) return -1;
  let hour = Number(match[1]);
  const minute = Number(match[2]);
  const second = Number(match[3] ?? 0);
  const suffix = match[4]?.toUpperCase();
  if (minute > 59 || second > 59 || (suffix ? hour < 1 || hour > 12 : hour > 23)) return -1;
  if (suffix) hour = hour % 12 + (suffix === "PM" ? 12 : 0);
  return hour * 60 + minute + second / 60;
}

function minutesToTimeOrBlank(totalMinutes: number | null): string {
  return totalMinutes === null ? "" : minutesToTime(totalMinutes);
}

function timeToMinutes(value: unknown, text: string): number {
  if (value instanceof Date) return value.getUTCHours() * 60 + value.getUTCMinutes();
  if (typeof value === "number" && Number.isFinite(value)) return Math.round(((value % 1 + 1) % 1) * 1440) % 1440;
  const match = String(text ?? "").match(/\b(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?\b/i);
  if (!match) return -1;
  let hour = Number(match[1]);
  const minute = Number(match[2]);
  const suffix = match[3]?.toUpperCase();
  if (minute > 59 || (suffix ? hour < 1 || hour > 12 : hour > 23)) return -1;
  if (suffix) hour = hour % 12 + (suffix === "PM" ? 12 : 0);
  return hour * 60 + minute;
}

function minutesToTime(totalMinutes: number): string {
  const normalized = ((totalMinutes % 1440) + 1440) % 1440;
  let hour = Math.floor(normalized / 60);
  const minute = normalized % 60;
  const suffix = hour >= 12 ? "PM" : "AM";
  hour = hour % 12 || 12;
  return `${hour}:${String(minute).padStart(2, "0")} ${suffix}`;
}

function normalize(value: string): string {
  return String(value ?? "")
    .replace(/[_-]+/g, " ")
    .replace(/\s+/g, " ")
    .replace(/[()]/g, " ")
    .trim()
    .toLowerCase();
}

function matchesAny(value: string, labels: string[]): boolean {
  const normalized = normalize(value);
  const valueWords = normalized.split(/\s+/).filter(Boolean);

  return labels.some((label) => {
    const normalizedLabel = normalize(label);
    if (!normalizedLabel) return false;
    if (normalized === normalizedLabel) return true;

    const labelWords = normalizedLabel.split(/\s+/).filter(Boolean);
    if (labelWords.length === 1) return valueWords.includes(normalizedLabel);

    for (let index = 0; index <= valueWords.length - labelWords.length; index++) {
      const phrase = valueWords.slice(index, index + labelWords.length).join(" ");
      if (phrase === normalizedLabel) return true;
    }

    return false;
  });
}

function normalizeShift(value: string): string {
  const normalized = normalize(value);
  if (["morning", "am", "m"].includes(normalized)) return "morning";
  if (["evening", "pm", "e", "eve", "even"].includes(normalized)) return "evening";
  return normalized;
}

function cellText(cell: ExcelJS.Cell): string {
  const value = cell.value;
  if (value == null) return "";
  if (typeof value === "object") {
    if ("text" in value) return String((value as { text?: unknown }).text ?? "");
    if ("result" in value) return String((value as { result?: unknown }).result ?? "");
    if ("richText" in value && Array.isArray((value as { richText?: unknown }).richText)) {
      return (value as { richText: Array<{ text?: string }> }).richText
        .map((part) => part.text ?? "")
        .join("");
    }
    return "";
  }
  return String(value);
}

function normalizeEmployeeCode(value: string): string {
  const digits =
    String(value ?? "")
      .match(/\d+/g)
      ?.join("") ?? "";
  return digits.length >= 3 ? digits : "";
}

function normalizeTeamName(value: string): string {
  return normalize(value).replace(/[^a-z0-9]+/g, "");
}

function teamNamesMatch(sourceValue: string, sheetName: string): boolean {
  const sourceKey = normalizeTeamName(sourceValue);
  const sheetKey = normalizeTeamName(sheetName);
  if (!sourceKey || !sheetKey) return false;
  return sourceKey.includes(sheetKey) || sheetKey.includes(sourceKey);
}

function normalizeDateKey(value: unknown, text: string): string {
  const date = value instanceof Date ? value : new Date(text);
  if (!Number.isNaN(date.getTime())) return date.toISOString().slice(0, 10);
  return normalize(text);
}
