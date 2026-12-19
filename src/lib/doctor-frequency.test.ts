import assert from "node:assert/strict";
import test from "node:test";
import ExcelJS from "exceljs";
import { doctorFrequency } from "./doctor-visit-processor.ts";

test("Doctor Frequency reports same-shift duplicates below the monthly allowance", async () => {
  const sample = new ExcelJS.Workbook();
  const roster = sample.addWorksheet("ALPHA 3");
  roster.mergeCells("A1:F1");
  roster.getCell("A1").value = "ALPHA 3";
  roster.addRow(["SR#", "Region", "Employee Code", "Name", "City", "Designation"]);
  roster.addRow([1, "LHR", "123", "Ali", "Lahore", "MIO"]);

  const calls = new ExcelJS.Workbook();
  const sheet = calls.addWorksheet("Call Log");
  sheet.addRow([
    "Emp. ID", "Employee Name", "Designation Name", "Employee BaseTown", "Team",
    "Doctor ID", "Doctor Name", "Specialty", "Hospital / Clinic Name", "Location Id",
    "Brick Name", "Date", "Start Time", "Event Type", "Meeting Type", "Event Status", "Shift",
  ]);
  for (const [doctor, date, time, status, shift] of [
    ["101", "2026-12-04", "09:30", "HAPPENED", "Morning"],
    ["101", "2026-12-01", "3:00 PM", "HAPPENED", "Morning"],
    ["101", "2026-12-03", "08:00", "NOT HAPPENED", "Morning"],
    ["101", "2026-12-01", "09:00", "HAPPENED", "Morning"],
    ["101", "2026-12-01", "16:00", "HAPPENED", "Evening"],
    ["101", "2026-12-01", "17:00", "HAPPENED", ""],
    ["102", "2026-12-01", "11:00", "HAPPENED", "Morning"],
    ["102", "2026-12-01", "17:00", "HAPPENED", "Evening"],
    ["103", "2026-12-05", "09:00", "HAPPENED", "Morning"],
    ["103", "2026-12-05", "10:00", "HAPPENED", "Morning"],
  ]) {
    sheet.addRow([
      "123", "Ali", "MIO", "Lahore", "ALPHA 3", doctor, "Dr Ahmed", "GP", "Clinic",
      "901", "LHR", date, time, "PLANNED", "FACE TO FACE CALL", status, shift,
    ]);
  }
  const result = await doctorFrequency(
    await calls.xlsx.writeBuffer(),
    await sample.xlsx.writeBuffer(),
    5,
    5,
  );
  const output = new ExcelJS.Workbook();
  await output.xlsx.load(result.buffer);
  const report = output.worksheets[0];
  assert.equal(report.rowCount, 4);
  assert.ok(report.model.merges.includes("A1:R1"));
  assert.equal(report.getCell("R1").master.text, "ALPHA 3");
  assert.deepEqual(report.getCell("A1").fill, {
    type: "gradient",
    gradient: "angle",
    degree: 90,
    stops: [
      { position: 0, color: { argb: "FFFFFF00" } },
      { position: 1, color: { argb: "FFB7B7A4" } },
    ],
  });
  assert.equal(report.getCell("M3").value, 5);
  assert.deepEqual(["N", "O", "P", "Q", "R"].map((col) => report.getCell(`${col}2`).text), [
    "Visit 1 Date", "Visit 2 Date", "Visit 3 Date", "Visit 4 Date", "Visit 5 Date",
  ]);
  assert.deepEqual(["N", "O", "P", "Q", "R"].map((col) => report.getCell(`${col}3`).value), [
    new Date("2026-12-01"), new Date("2026-12-01"), new Date("2026-12-01"),
    new Date("2026-12-01"), new Date("2026-12-04"),
  ]);
  for (const address of ["N3", "P3", "R3"]) {
    assert.equal(report.getCell(address).numFmt, "dd-mmm-yyyy");
    assert.notEqual(report.getCell(address).font.color?.argb, "FF9C0006");
  }
  const mixedShiftFill = report.getCell("P3").fill;
  assert.equal(mixedShiftFill && "fgColor" in mixedShiftFill ? mixedShiftFill.fgColor?.argb : undefined, undefined);
  for (const address of ["O3", "Q3"]) {
    assert.equal(report.getCell(address).numFmt, 'dd-mmm-yyyy" Duplicate Visit"');
    assert.equal(report.getCell(address).font.color?.argb, "FF9C0006");
  }
  for (const address of ["O3", "Q3", "O4"]) {
    const fill = report.getCell(address).fill;
    assert.equal(fill && "fgColor" in fill ? fill.fgColor?.argb : "", "FFFFC7CE");
  }
  const nearbyFill = report.getCell("R3").fill;
  assert.equal(nearbyFill && "fgColor" in nearbyFill ? nearbyFill.fgColor?.argb : "", "FFFFF2CC");
  assert.equal(report.getCell("N4").numFmt, "dd-mmm-yyyy");
  const firstVisitFill = report.getCell("N4").fill;
  assert.equal(firstVisitFill && "fgColor" in firstVisitFill ? firstVisitFill.fgColor?.argb : undefined, undefined);
  assert.equal(report.getCell("R4").value, null);
  for (const address of ["A3", "A4", "N3", "N4", "R4"]) {
    const { border } = report.getCell(address);
    assert.ok(border.top?.style && border.bottom?.style && border.left?.style && border.right?.style);
  }
  assert.equal(report.getCell("S4").border?.left, undefined);
  assert.equal(report.getCell("R5").border?.top, undefined);
});

test("Doctor Frequency combines call logs and applies automatic and selected settings independently", async () => {
  const sample = new ExcelJS.Workbook();
  sample.addWorksheet("ALPHA 3").addRows([
    ["ALPHA 3"],
    ["SR#", "Region", "Employee Code", "Name", "City", "Designation"],
    [1, "LHR", "123", "Ali", "Lahore", "MIO"],
    [2, "LHR", "456", "Sara", "Lahore", "MIO"],
  ]);
  const makeLog = async (entries: [number, string, string, number][]) => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Calls");
    sheet.addRow([
      "Call ID", "Emp. ID", "Employee Name", "Designation Name", "Employee BaseTown", "Team",
      "Doctor ID", "Doctor Name", "Specialty", "Hospital / Clinic Name", "Location Id",
      "Brick Name", "Date", "Start Time", "Event Type", "Meeting Type", "Event Status", "Shift",
    ]);
    for (const [id, employee, doctor, day] of entries) {
      sheet.addRow([
        id, employee, employee === "123" ? "Ali" : "Sara", "MIO", "Lahore", "ALPHA 3",
        doctor, "Doctor", "GP", "Clinic", "901", "LHR", new Date(Date.UTC(2026, 11, day)),
        "09:00", "PLANNED", "FACE TO FACE CALL", "HAPPENED", "Morning",
      ]);
    }
    return workbook.xlsx.writeBuffer();
  };
  const files = [
    await makeLog([
      [1, "123", "101", 1], [2, "123", "101", 2], [3, "123", "101", 3],
      [7, "123", "102", 1], [8, "123", "102", 1],
    ]),
    await makeLog([
      [3, "123", "101", 3], [4, "123", "101", 4], [5, "123", "101", 5], [6, "123", "101", 6],
      [9, "456", "103", 1], [10, "456", "103", 2], [11, "456", "103", 3],
      [12, "456", "103", 4], [13, "456", "103", 5], [14, "456", "103", 6],
    ]),
  ];
  const roster = await sample.xlsx.writeBuffer();
  async function exportSheet(gap?: number | null, allowed?: number | null) {
    const report = await doctorFrequency(files, roster, gap, allowed);
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(report.buffer);
    return output.worksheets[0];
  }
  const auto = await exportSheet();
  assert.deepEqual([3, 4].map((row) => auto.getCell(row, 3).text), ["123", "456"]);
  assert.deepEqual([3, 4].map((row) => auto.getCell(row, 13).value), [6, 6]);
  assert.equal(auto.rowCount, 4);
  const color = (cell: ExcelJS.Cell) =>
    cell.fill && "fgColor" in cell.fill ? cell.fill.fgColor?.argb : undefined;
  assert.equal(color(auto.getCell("O3")), undefined);
  assert.equal(color((await exportSheet(2)).getCell("O3")), "FFFFF2CC");
  const custom = await exportSheet(null, 6);
  assert.equal(custom.rowCount, 3);
  assert.equal(custom.getCell("G3").text, "102");
  assert.equal(custom.getCell("M3").value, 2);
  assert.equal(color(custom.getCell("O3")), "FFFFC7CE");
});
