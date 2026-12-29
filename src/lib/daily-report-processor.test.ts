import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";

import { processDailyReport } from "./daily-report-processor.ts";
import { processMonthlyPlannedReport } from "./monthly-planned-processor.ts";

async function makeCallLogWorkbook(rows: unknown[][], fileName: string) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Call Log");
  rows.forEach((row) => sheet.addRow(row));
  const buffer = await workbook.xlsx.writeBuffer();
  return new File([buffer], fileName, {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}

async function makeTemplateWorkbook(fileName: string, employeeCodes = ["123"]) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Team A");
  sheet.addRow([
    "Employee Code",
    "Name",
    "Planned",
    "Unplanned",
    "Morning",
    "Evening",
    "Total",
    "CP",
  ]);
  employeeCodes.forEach((code) => sheet.addRow([code, "Ali", 0, 0, 0, 0, 0, null]));
  const buffer = await workbook.xlsx.writeBuffer();
  return new File([buffer], fileName, {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}

async function makeSelfieWorkbook(fileName: string) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Chat");
  sheet.addRow(["Message Time", "Message Type", "Message Body"]);
  sheet.addRow(["2026-10-01", "Image", "image attachment"]);
  const buffer = await workbook.xlsx.writeBuffer();
  return new File([buffer], fileName, {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}

test("Daily and Monthly Planned reports count an overlapping Call ID once", async () => {
  const header = [
    "Call ID", "Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift",
  ];
  const call = (id: number | null) => [
    id, "123", "Ali", "2026-12-16", "08:00", "Planned", "Face to Face Call", "Morning",
  ];
  const logs = [
    await makeCallLogWorkbook([header, call(1), call(null)], "live.xlsx"),
    await makeCallLogWorkbook([header, call(1), call(2), call(null)], "regular.xlsx"),
  ];
  const sample = await makeTemplateWorkbook("sample.xlsx");
  const daily = await processDailyReport(logs, sample);
  const monthly = await processMonthlyPlannedReport(logs, sample);
  assert.equal(daily.performanceRows[0].totalCalls, 4);
  assert.equal(monthly.performanceRows[0].totalCalls, 4);
});

test("daily report reads the CP shift when the time is missing AM or PM", async () => {
  const cases = [
    { time: "04:50", shift: "Evening", expected: "4:50 PM" },
    { time: "04:50", shift: "Morning", expected: "4:50 AM" },
    { time: "06:30:00", shift: "Eve", expected: "6:30 PM" },
    { time: "06:30", shift: "PM", expected: "6:30 PM" },
    { time: "04:50:00 AM", shift: "Evening", expected: "4:50 AM" },
    { time: "04:50 PM", shift: "Morning", expected: "4:50 PM" },
    { time: "16:50", shift: "Morning", expected: "4:50 PM" },
    { time: "12:00", shift: "Morning", expected: "12:00 PM" },
    { time: "00:00", shift: "", expected: "12:00 AM" },
    { time: new Date(Date.UTC(2026, 11, 16, 16, 50)), shift: "Evening", expected: "4:50 PM" },
    { time: (16 * 60 + 50) / (24 * 60), shift: "Evening", expected: "4:50 PM" },
  ];
  const codes = cases.map((_, index) => String(100 + index));
  const header = [
    "Emp ID",
    "Employee Name",
    "Date",
    "Start Time",
    "Event Type",
    "Meeting Type",
    "Shift",
  ];
  const cpRows = cases.map(({ time, shift }, index) => [
    codes[index],
    "Ali",
    "2026-12-16",
    time,
    "",
    "Contact Point",
    shift,
  ]);
  const morningCalls = ["09:00", "11:00"].map((time) => [
    codes[0],
    "Ali",
    "2026-12-16",
    time,
    "Planned",
    "Face to Face Call",
    "Morning",
  ]);
  const callLog = await makeCallLogWorkbook([header, ...cpRows, ...morningCalls], "call-log.xlsx");
  const template = await makeTemplateWorkbook("template.xlsx", codes);

  const report = await processDailyReport(callLog, template);
  const expectedTimes = cases.map(({ expected }) => expected);
  assert.deepEqual(report.performanceRows.map((row) => row.cpTime), expectedTimes);
  assert.equal(report.performanceRows[0].morningMinutes, 120);

  const exported = new ExcelJS.Workbook();
  await exported.xlsx.load(await report.blob.arrayBuffer());
  const sheet = exported.worksheets[0];
  let cpCol = 0;
  sheet.getRow(1).eachCell((cell, column) => {
    if (cell.text.toLowerCase() === "cp") cpCol = column;
  });
  assert.ok(cpCol, "exported report has a CP column");
  assert.deepEqual(
    cases.map((_, index) => sheet.getRow(index + 2).getCell(cpCol).value),
    expectedTimes,
  );
});

test("daily report rejects name-only selfie files without an employee ID", async () => {
  const callLogFile = await makeCallLogWorkbook(
    [
      ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"],
      ["123", "Ali", "2026-10-01", "08:00", "Planned Call", "Face-to-Face", "Morning"],
    ],
    "call-log.xlsx",
  );
  const templateFile = await makeTemplateWorkbook("template.xlsx");
  const selfieFile = await makeSelfieWorkbook("Ali.xlsx");

  const report = await processDailyReport(callLogFile, templateFile, selfieFile);

  assert.equal(report.debug.selfieMatchedEmployees, 0);
  assert.equal(report.debug.selfieMissingSources, 1);
  assert.equal(report.debug.selfieFallbackMatches, 0);
  assert.equal(report.performanceRows[0].selfies, 0);
});

test("daily report uses zero when the exact day is missing instead of the employee monthly total", async () => {
  const callLogFile = await makeCallLogWorkbook(
    [
      ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"],
      ["123", "Ali", "2026-10-01", "08:00", "Planned Call", "Face-to-Face", "Morning"],
    ],
    "call-log.xlsx",
  );
  const templateFile = await makeTemplateWorkbook("template.xlsx");
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Chat");
  sheet.addRow(["Message Time", "Message Type", "Message Body"]);
  sheet.addRow(["2026-10-02", "Image", "image attachment"]);
  const buffer = await workbook.xlsx.writeBuffer();
  const selfieFile = new File([buffer], "[123 Ali].xlsx", {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });

  const report = await processDailyReport(callLogFile, templateFile, selfieFile);

  assert.equal(report.debug.selfieMatchedEmployees, 1);
  assert.equal(report.debug.selfieFallbackMatches, 0);
  assert.equal(report.debug.selfieDateMisses, 1);
  assert.equal(report.performanceRows[0].selfies, 0);
});

test("daily report ignores similar but different employee names when matching selfies", async () => {
  const callLogFile = await makeCallLogWorkbook(
    [
      ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"],
      ["123", "Ali", "2026-10-01", "08:00", "Planned Call", "Face-to-Face", "Morning"],
    ],
    "call-log.xlsx",
  );
  const templateFile = await makeTemplateWorkbook("template.xlsx");
  const selfieFile = await makeSelfieWorkbook("Ali Raza.xlsx");

  const report = await processDailyReport(callLogFile, templateFile, selfieFile);

  assert.equal(report.debug.selfieMatchedEmployees, 0);
  assert.equal(report.debug.selfieMissingSources, 1);
  assert.equal(report.performanceRows[0].selfies, 0);
});
