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
  "End Time",
];
const cp = (day: number, time: unknown) => [
  "1031",
  "Ali",
  `2026-06-${String(day).padStart(2, "0")}`,
  time,
  "Planned",
  "Contact Point",
  "",
];
const call = (day: number, time: unknown, shift = "Morning") => [
  "1031",
  "Ali",
  `2026-06-${String(day).padStart(2, "0")}`,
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

test("CP average displays hours and minutes in the report and workbook", async () => {
  const { result, row } = await run(
    ["09:52am", "09:32am", "09:05am", "09:23am", "10:00am"].map((time, i) => cp(i + 1, time)),
  );
  assert.equal(result.performanceRows[0].cpAvgTime, "9:34 AM");
  assert.equal(row.getCell(11).value, "9:34 AM");
});

test("text, Excel numeric and Excel Date times produce the same CP average", async () => {
  const seconds = [9 * 3600 + 59, 9 * 3600 + 119];
  const representations: unknown[][] = [
    ["09:00:59 AM", "09:01:59 AM"],
    seconds.map((s) => s / 86400),
    seconds.map((s) => new Date(Date.UTC(2026, 10, 1, 0, 0, s))),
  ];
  for (const times of representations) {
    const { result } = await run(times.map((time, i) => cp(i + 1, time)));
    assert.equal(result.performanceRows[0].cpAvgTime, "9:01 AM");
  }
});

test("working averages round the final durations to the nearest minute", async () => {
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
  assert.equal(row.getCell(12).value, "4 hours 0 min");
  assert.equal(row.getCell(13).value, "2 hours 0 min");
  assert.equal(row.getCell(14).value, "6 hours 0 min");
});

test("working averages resolve bare evening times and preserve explicit afternoon times", async () => {
  const { row, result } = await run([
    cp(1, "09:00"),
    call(1, "13:15"),
    call(1, "15:00", "Evening"),
    call(1, "04:50:30", "Eve"),
    cp(2, "09:00"),
    call(2, "01:15 PM"),
    call(2, "03:00 PM", "Evening"),
    call(2, "16:49:30", "Evening"),
  ]);

  assert.equal(row.getCell(12).value, "4 hours 15 min");
  assert.equal(row.getCell(13).value, "1 hour 50 min");
  assert.equal(row.getCell(14).value, "6 hours 5 min");
  assert.equal(result.performanceRows[0].dailyDetails[0].eveningLastCall, "4:50 PM");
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
    "12:00 AM",
  );
});

test("Excel numeric, Date and text times agree in daily details and monthly averages near midnight", async () => {
  const seconds = [9 * 3600 + 59, 13 * 3600 + 59, 18 * 3600 + 59, 86400 - 1];
  const representations = [
    ["09:00:59 AM", "01:00:59 PM", "06:00:59 PM", "11:59:59 PM"],
    seconds.map((value) => value / 86400),
    seconds.map((value) => new Date(Date.UTC(2026, 5, 1, 0, 0, value))),
  ];
  for (const [checkIn, morningLast, eveningFirst, eveningLast] of representations) {
    const { result, row } = await run([
      cp(1, checkIn),
      call(1, morningLast),
      call(1, eveningFirst, "Evening"),
      call(1, eveningLast, "Evening"),
    ]);
    const [day] = result.performanceRows[0].dailyDetails;
    assert.equal(day.cpTime, "9:00 AM");
    assert.equal(day.eveningLastCall, "11:59 PM");
    assert.equal(day.totalWorkingMinutes, 599);
    assert.equal(row.getCell(11).value, "9:00 AM");
    assert.equal(row.getCell(14).value, "9 hours 59 min");
  }
});

test("working averages skip days with no elapsed time for the shift", async () => {
  const { row } = await run([
    cp(1, "08:00:10"),
    call(1, "12:00:20"),
    cp(2, "10:00:00"),
    call(3, "11:00:00"),
    call(4, "16:00:00", "Evening"),
  ]);
  assert.equal(row.getCell(12).value, "4 hours 0 min");
  assert.equal(row.getCell(13).value, "");
  assert.equal(row.getCell(14).value, "4 hours 0 min");
});

test("call averages retain calendar rules when working averages use recorded shift times", async () => {
  const activities = [
    [9, "Traning"],
    [10, "Dinner"],
    [11, "Visit"],
    [12, "Travling"],
    [13, "Casual Leave"],
    [15, "Sick Leave"],
  ] as const;
  const { row, result } = await run([
    cp(5, "09:35 AM"),
    call(5, "10:28 AM"),
    call(5, "12:00 PM"),
    call(5, "01:55 PM"),
    call(5, "06:05 PM", "Evening"),
    call(5, "09:00 PM", "Evening"),
    ...activities.map(([day, meetingType]) => {
      const activity = call(day, "10:00 AM");
      activity[5] = meetingType;
      return activity;
    }),
  ]);

  const [friday] = result.performanceRows[0].dailyDetails;
  assert.equal(friday.morningMinutes, 260);
  assert.equal(friday.eveningMinutes, 175);
  assert.equal(friday.totalWorkingMinutes, 435);

  // June 5, 8, and 15 count as full days. Saturdays June 6 and 13 count as half days.
  assert.equal(row.getCell(10).value, 1);
  assert.equal(row.getCell(12).value, "4 hours 20 min");
  assert.equal(row.getCell(13).value, "2 hours 55 min");
  assert.equal(row.getCell(14).value, "7 hours 15 min");
});

test("each shift averages its first start to latest end and the total rounds after summing", async () => {
  const activity = call(6, "10:00:00");
  activity[5] = "Training";
  const { row, result } = await run([
    cp(5, "09:00:00"),
    [...call(5, "11:45:00"), "12:00:20"],
    [...call(5, "16:00:00", "Evening"), "17:00:20"],
    [...call(5, "16:55:00", "Evening"), "16:57:00"],
    [...activity, "11:00:20"],
  ]);

  assert.deepEqual([12, 13, 14].map((col) => row.getCell(col).value), [
    "2 hours 0 min", "1 hour 0 min", "3 hours 1 min",
  ]);
  assert.equal(result.performanceRows[0].dailyDetails[0].morningMinutes, 165);
});
