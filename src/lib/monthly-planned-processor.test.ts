import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";

import { processMonthlyPlannedReport } from "./monthly-planned-processor.ts";

async function makeWorkbook(rows: unknown[][], fileName: string) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Call Log");
  rows.forEach((row) => sheet.addRow(row));
  const buffer = await workbook.xlsx.writeBuffer();
  return new File([buffer], fileName, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

async function makeTemplateWorkbook(fileName: string) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Template");
  sheet.addRow(["Employee Code", "Name"]);
  sheet.addRow(["123", "Ali"]);
  const buffer = await workbook.xlsx.writeBuffer();
  return new File([buffer], fileName, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

test("monthly report counts planned call variants and AM/PM shifts correctly", async () => {
  const callLogFile = await makeWorkbook(
    [
      ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"],
      ["123", "Ali", "2026-10-01", "08:00", "Planned Call", "Face-to-Face", "AM"],
      ["123", "Ali", "2026-10-01", "12:00", "Planned Call", "Face-to-Face", "AM"],
      ["123", "Ali", "2026-10-01", "18:00", "Unplanned Call", "Face-to-Face", "PM"],
      ["123", "Ali", "2026-10-01", "07:30", "Planned", "Contact Point", ""],
      ["123", "Ali", "2026-10-01", "10:00", "Planned", "Meeting", "Morning"],
      ["123", "Ali", "2026-10-01", "11:00", "Unplanned", "Leave", "Evening"],
    ],
    "monthly-call-log.xlsx",
  );

  const templateFile = await makeTemplateWorkbook("monthly-template.xlsx");
  const result = await processMonthlyPlannedReport(callLogFile, templateFile);

  assert.equal(result.performanceRows[0].planned, 2);
  assert.equal(result.performanceRows[0].unplanned, 1);
  assert.equal(result.performanceRows[0].totalCalls, 3);
  assert.equal(result.performanceRows[0].morningCalls, 2);
  assert.equal(result.performanceRows[0].eveningCalls, 1);
  assert.equal(result.performanceRows[0].dailyDetails[0].morningMinutes, 270);
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await result.blob.arrayBuffer());
  const sheet = workbook.getWorksheet("Template")!;
  const headers = sheet.getRow(1).values;
  assert.ok(Array.isArray(headers));
  assert.deepEqual(headers.slice(5, 10), [
    "Total Unplanned", "Unplanned Avg", "Total Morning Calls", "Total Evening Calls", "Total Calls",
  ]);
  assert.equal(sheet.getCell("G2").value, 2);
  assert.equal(sheet.getCell("H2").value, 1);
});

test("contact-point-only working days count toward the working averages without adding hours", async () => {
  const callLogFile = await makeWorkbook(
    [
      ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"],
      ["123", "Ali", "2026-10-01", "08:00", "Planned Call", "Face-to-Face", "Morning"],
      ["123", "Ali", "2026-10-01", "07:30", "Planned Call", "Contact Point", ""],
      ["123", "Ali", "2026-10-01", "12:00", "Planned Call", "Face-to-Face", "Morning"],
      ["123", "Ali", "2026-10-01", "18:00", "Planned Call", "Face-to-Face", "Evening"],
      ["123", "Ali", "2026-10-02", "11:00", "Planned Call", "Contact Point", ""],
    ],
    "monthly-call-log-avg.xlsx",
  );

  const templateFile = await makeTemplateWorkbook("monthly-template-avg.xlsx");
  const result = await processMonthlyPlannedReport(callLogFile, templateFile);

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await result.blob.arrayBuffer());
  const row = workbook.getWorksheet("Template")?.getRow(2);

  assert.equal(row?.getCell(3).value, 3);
  assert.equal(row?.getCell(11).value, "9:15 AM");
  assert.equal(row?.getCell(12).value, "2 hours 15 min");
  assert.equal(row?.getCell(13).value, "0 hours 0 min");
  assert.equal(row?.getCell(14).value, "2 hours 15 min");
});

test("monthly report aggregates employees across files and counts every face-to-face call", async () => {
  const header = ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"];
  const first = await makeWorkbook([header,
    ["123", "Ali", "2026-10-01", "8:30 AM", "Planned", "Contact Point", ""],
    ["123", "Ali", "2026-10-01", "9:30 AM", "Planned", "Face to Face Call", "Morning"],
    ["123", "Ali", "2026-10-01", "12:30 PM", "Other", "Face to Face Call", "Morning"],
    ["123", "Ali", "2026-10-01", "2:00 PM", "Planned", "Meeting", "Evening"],
  ], "first.xlsx");
  const second = await makeWorkbook([header,
    ["123", "Ali", "2026-10-02", "9:30 AM", "Planned", "Contact Point", ""],
    ["123", "Ali", "2026-10-02", "10:00 AM", "Unplanned", "Face to Face Call", "Morning"],
    ["123", "Ali", "2026-10-02", "12:00 PM", "Planned", "Face to Face Call", "Morning"],
  ], "second.xlsx");
  const result = await processMonthlyPlannedReport([first, second], await makeTemplateWorkbook("template.xlsx"));
  const employee = result.performanceRows[0];
  assert.equal(employee.planned, 2);
  assert.equal(employee.unplanned, 1);
  assert.equal(employee.totalCalls, 4);
  assert.equal(employee.cpAvgTime, "9:00 AM");
  assert.deepEqual(employee.dailyDetails.map((day) => day.morningMinutes), [240, 150]);
});

test("working averages use CP to last morning call and first to last evening call", async () => {
  const file = await makeWorkbook([
    ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"],
    ["123", "Ali", "2026-10-01", "8:00 AM", "Planned", "Contact Point", ""],
    ["123", "Ali", "2026-10-01", "9:00 AM", "Planned", "Face to Face Call", "Morning"],
    ["123", "Ali", "2026-10-01", "12:00 PM", "Planned", "Face to Face Call", "Morning"],
    ["123", "Ali", "2026-10-01", "4:00 PM", "Planned", "Face to Face Call", "Evening"],
    ["123", "Ali", "2026-10-01", "7:30 PM", "Unplanned", "Face to Face Call", "Evening"],
    ["123", "Ali", "2026-10-02", "9:00 AM", "Planned", "Face to Face Call", "Morning"],
  ], "calls.xlsx");
  const result = await processMonthlyPlannedReport(file, await makeTemplateWorkbook("template.xlsx"));
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await result.blob.arrayBuffer());
  const row = workbook.worksheets[0].getRow(2);
  assert.equal(row.getCell(12).value, "2 hours 0 min");
  assert.equal(row.getCell(13).value, "1 hour 45 min");
  assert.equal(row.getCell(14).value, "3 hours 45 min");
});

test("monthly call averages count two Saturdays as one day and keep activity-day calls", async () => {
  const header = ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"];
  const entry = (date: string, meetingType: string, eventType = "Unplanned") => [
    "123", "Ali", date, "09:00", eventType, meetingType, "Morning",
  ];
  const first = await makeWorkbook([
    header,
    ...Array.from({ length: 8 }, () => entry("2026-12-12", "Face to Face Call", "Planned")),
    ...Array.from({ length: 4 }, () => entry("2026-12-12", "Face to Face Call")),
    entry("2026-12-14", "MEETING DAY"),
    entry("2026-12-15", "Lunch"),
    entry("2026-12-16", "MEETING/TRAINING/PRODUCT LAUNCH"),
  ], "first.xlsx");
  const second = await makeWorkbook([
    header,
    ...Array.from({ length: 8 }, () => entry("2026-12-14", "Face to Face Call")),
    entry("2026-12-17", "VISIT/TOUR/TRAVELLING"),
    entry("2026-12-18", "Training"),
    entry("2026-12-19", "Casual Leave"),
    entry("2026-12-20", "Sick Leave"),
  ], "second.xlsx");
  const result = await processMonthlyPlannedReport(
    [first, second],
    await makeTemplateWorkbook("template.xlsx"),
  );
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await result.blob.arrayBuffer());
  const row = workbook.worksheets[0].getRow(2);
  // Saturdays Dec 12 and 19 are half days. Sundays and the five activity dates have zero weight.
  assert.deepEqual([4, 6, 10].map((col) => row.getCell(col).value), [8, 12, 20]);
  assert.deepEqual([3, 5, 9].map((col) => row.getCell(col).value), [8, 12, 20]);
});

test("activity flags remove only the date's working weight and retain calls", async () => {
  const callLog = await makeWorkbook([
    ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"],
    ["123", "Ali", "2026-12-18", "08:00", "Planned", "Face to Face Call", "Morning"],
    ["123", "Ali", "2026-12-19", "08:00", "Planned", "Face to Face Call", "Morning"],
    ["123", "Ali", "2026-12-19", "09:00", "Unplanned", "Head Office Visit", "Morning"],
    ["123", "Ali", "2026-12-20", "08:00", "Unplanned", "Face to Face Call", "Morning"],
    ["123", "Ali", "2026-12-20", "09:00", "Unplanned", "Meeting", "Morning"],
    ["123", "Ali", "2026-12-21", "09:00", "Unplanned", "Sick Leave", "Morning"],
  ], "calls.xlsx");
  const result = await processMonthlyPlannedReport(callLog, await makeTemplateWorkbook("template.xlsx"));
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await result.blob.arrayBuffer());
  const row = workbook.worksheets[0].getRow(2);
  // Friday and Monday count as two days. The Saturday activity removes half a day, and Sunday is zero.
  assert.deepEqual([4, 6, 10].map((col) => row.getCell(col).value), [1, 1, 2]);
  assert.deepEqual([3, 5, 9].map((col) => row.getCell(col).value), [2, 1, 3]);
});

test("monthly call averages are zero when all dates are excluded for that employee", async () => {
  const callLog = await makeWorkbook([
    ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"],
    ["123", "Ali", "2026-12-16", "08:00", "Planned", "Face to Face Call", "Morning"],
    ["123", "Ali", "2026-12-16", "10:00", "Unplanned", "Product Launch", "Morning"],
  ], "calls.xlsx");
  const result = await processMonthlyPlannedReport(callLog, await makeTemplateWorkbook("template.xlsx"));
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await result.blob.arrayBuffer());
  const row = workbook.worksheets[0].getRow(2);
  assert.deepEqual([4, 6, 10].map((col) => row.getCell(col).value), [0, 0, 0]);
  assert.equal(row.getCell(9).value, 1);
});

test("monthly report extends the sample title and inherits the sample header and row formatting", async () => {
  const log = await makeWorkbook([
    ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"],
    ["123", "Ali", "2026-12-16", "08:00", "Planned", "Face to Face Call", "Morning"],
  ], "calls.xlsx");
  const sample = new ExcelJS.Workbook();
  const sheet = sample.addWorksheet("ALPHA 3");
  sheet.mergeCells("A1:C1");
  sheet.getCell("A1").value = "ALPHA 3";
  sheet.getCell("A1").font = { name: "Cambria", size: 28 };
  sheet.getCell("A1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF24535F" } };
  sheet.addRow(["Employee Code", "Name", "Planned"]);
  sheet.addRow(["123", "Ali", 4]);
  sheet.getCell("C2").font = { name: "Aptos", italic: true };
  sheet.getCell("C2").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFABCDEF" } };
  sheet.getCell("C3").font = { name: "Cambria", bold: true, color: { argb: "FF990000" } };
  sheet.getCell("C3").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
  sheet.getCell("C3").alignment = { horizontal: "right" };
  const result = await processMonthlyPlannedReport(
    log,
    new File([await sample.xlsx.writeBuffer()], "sample.xlsx"),
  );
  const exported = new ExcelJS.Workbook();
  await exported.xlsx.load(await result.blob.arrayBuffer());
  const output = exported.worksheets[0];
  assert.deepEqual(output.model.merges, ["A1:O1"]);
  assert.equal(output.getCell("O1").master.text, "ALPHA 3");
  assert.deepEqual(output.getCell("A1").font, sheet.getCell("A1").font);
  assert.deepEqual(output.getCell("A1").fill, sheet.getCell("A1").fill);
  for (const address of ["D2", "E2"]) {
    assert.deepEqual(output.getCell(address).font, output.getCell("C2").font);
    assert.deepEqual(output.getCell(address).fill, output.getCell("C2").fill);
  }
  assert.equal(output.getCell("D3").font.name, output.getCell("C3").font.name);
  assert.equal(Boolean(output.getCell("D3").font.bold), false);
  assert.deepEqual(output.getCell("D3").font.color, { argb: "FF000000" });
  assert.deepEqual(output.getCell("D3").fill, { type: "pattern", pattern: "none" });
  assert.equal(output.getCell("D3").alignment.horizontal, "center");
  assert.equal(output.getCell("D3").border.bottom?.style, "thin");
  assert.equal(output.getCell("C3").font.bold, true);
  assert.equal(output.getCell("C3").value, 4);
  assert.equal(output.getCell("D3").value, 1);
});
