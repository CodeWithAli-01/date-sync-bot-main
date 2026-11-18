import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import { processMonthlyPlannedReport } from "./monthly-planned-processor.ts";

const header = [
  "Emp ID",
  "Employee Name",
  "Date",
  "Start Time",
  "Event Type",
  "Meeting Type",
  "Shift",
];
const cp = (day: number, time: unknown) => [
  "1031",
  "Ali",
  `2026-11-${String(day).padStart(2, "0")}`,
  time,
  "Planned",
  "Contact Point",
  "",
];
const call = (day: number, time: unknown, shift = "Morning") => [
  "1031",
  "Ali",
  `2026-11-${String(day).padStart(2, "0")}`,
  time,
  "Planned",
  "Face-to-Face",
  shift,
];
async function run(rows: unknown[][]) {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("Calls");
  [header, ...rows].forEach((row) => sheet.addRow(row));
  const template = new ExcelJS.Workbook();
  template.addWorksheet("Team").addRows([
    ["Employee Code", "Name"],
    [1031, "Ali"],
  ]);
  const result = await processMonthlyPlannedReport(
    new File([await source.xlsx.writeBuffer()], "calls.xlsx"),
    new File([await template.xlsx.writeBuffer()], "sample.xlsx"),
  );
  const output = new ExcelJS.Workbook();
  await output.xlsx.load(await result.blob.arrayBuffer());
  return { result, row: output.worksheets[0].getRow(2) };
}

test("CP average preserves exact seconds from the user's five monthly times", async () => {
  const { result, row } = await run(
    ["09:52am", "09:32am", "09:05am", "09:23am", "10:00am"].map((time, i) => cp(i + 1, time)),
  );
  assert.equal(result.performanceRows[0].cpAvgTime, "9:34:24 AM");
  assert.equal(row.getCell(9).value, "9:34:24 AM");
});

test("text, Excel numeric and Excel Date times produce the same second-precise CP mean", async () => {
  const seconds = [9 * 3600 + 59, 9 * 3600 + 119];
  const representations: unknown[][] = [
    ["09:00:59 AM", "09:01:59 AM"],
    seconds.map((s) => s / 86400),
    seconds.map((s) => new Date(Date.UTC(2026, 10, 1, 0, 0, s))),
  ];
  for (const times of representations) {
    const { result } = await run(times.map((time, i) => cp(i + 1, time)));
    assert.equal(result.performanceRows[0].cpAvgTime, "9:01:29 AM");
  }
});

test("working averages retain endpoint seconds and round only the final mean", async () => {
  const { row } = await run([
    cp(1, "08:00:10"),
    call(1, "12:00:20"),
    call(1, "16:00:20", "Evening"),
    call(1, "18:00:50", "Evening"),
    cp(2, "08:00:40"),
    call(2, "12:00:20"),
    call(2, "16:00:30", "Evening"),
    call(2, "18:00:20", "Evening"),
  ]);
  assert.equal(row.getCell(10).value, "3 hours 59 min 55 sec");
  assert.equal(row.getCell(11).value, "2 hours 0 min 10 sec");
  assert.equal(row.getCell(12).value, "6 hours 0 min 5 sec");
});

test("CP averages keep one earliest CP per day; missing times never add midnight zeros", async () => {
  const { result } = await run([
    cp(1, "09:00:50"),
    cp(1, "11:00:00"),
    cp(2, "09:01:10"),
    cp(3, ""),
    cp(4, "invalid"),
  ]);
  assert.equal(result.performanceRows[0].cpAvgTime, "9:01 AM");
});

test("noon and midnight parse correctly without mixing AM and PM", async () => {
  assert.equal(
    (await run([cp(1, "11:59:59 AM"), cp(2, "12:00:01 PM")])).result.performanceRows[0].cpAvgTime,
    "12:00 PM",
  );
  assert.equal(
    (await run([cp(1, "12:00:10 AM"), cp(2, "12:00:20 AM")])).result.performanceRows[0].cpAvgTime,
    "12:00:15 AM",
  );
});

test("missing working endpoints excluded while valid zero-length shifts remain zero", async () => {
  const { row } = await run([
    cp(1, "08:00:10"),
    call(1, "12:00:20"),
    cp(2, "10:00:00"),
    call(3, "11:00:00"),
    call(4, "16:00:00", "Evening"),
  ]);
  assert.equal(row.getCell(10).value, "4 hours 0 min 10 sec");
  assert.equal(row.getCell(11).value, "0 hours 0 min");
  assert.equal(row.getCell(12).value, "2 hours 0 min 5 sec");
});
