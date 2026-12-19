import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import { processDailyReport, processBulkDailyReports } from "./daily-report-processor.ts";

const headers = [
  "Emp ID",
  "Employee Name",
  "Date",
  "Start Time",
  "Event Type",
  "Meeting Type",
  "Shift",
  "Team",
];
const call = (id: string, date: unknown, team = "Team A") => [
  id,
  "Ali Hassan",
  date,
  "09:00",
  "Planned",
  "Face to Face Call",
  "Morning",
  team,
];
const image = (date: unknown) => [date, "Image", "image attachment"];
async function workbookFile(name: string, sheets: Record<string, unknown[][]>) {
  const wb = new ExcelJS.Workbook();
  for (const [name, rows] of Object.entries(sheets)) {
    const sheet = wb.addWorksheet(name);
    rows.forEach((row) => sheet.addRow(row));
  }
  return new File([await wb.xlsx.writeBuffer()], name);
}
const logs = (rows: unknown[][]) =>
  workbookFile("Call Log Live.xlsx", { "Call Log": [headers, ...rows] });
const selfies = (id: string, rows: unknown[][]) =>
  workbookFile(`[${id} Ali Hassan].xlsx`, {
    Chat: [["Message Time", "Message Type", "Message Body"], ...rows],
  });
const template = (ids = ["3885"]) =>
  workbookFile("sample.xlsx", {
    "Team A": [["Employee Code", "Name"], ...ids.map((id) => [id, "Ali Hassan"])],
  });
async function outputSelfies(blob: Blob, sheetName = "Team A") {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await blob.arrayBuffer());
  const sheet = wb.getWorksheet(sheetName)!;
  let selfieCol = 0;
  sheet.getRow(1).eachCell((cell, col) => {
    if (cell.text === "Selfies") selfieCol = col;
  });
  assert(selfieCol, "Export must contain Selfies column");
  return new Map(
    Array.from({ length: sheet.rowCount - 1 }, (_, i) => [
      sheet.getRow(i + 2).getCell(1).text,
      sheet.getRow(i + 2).getCell(selfieCol).text,
    ]),
  );
}

test("Daily Report highlights zero selfies in gold and 1 through 12 in yellow", async () => {
  const counts = [0, 1, 12, 13, 14];
  const ids = ["3885", "4885", "5885", "6885", "7885"];
  const expectedColors = ["FFFFC000", "FFFFFF00", "FFFFFF00", undefined, undefined];
  const date = "2026-12-16";
  const result = await processDailyReport(
    await logs(ids.map((id) => call(id, date))),
    await template(ids),
    await Promise.all(
      ids.map((id, index) => selfies(id, Array.from({ length: counts[index] }, () => image(date)))),
    ),
  );
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await result.blob.arrayBuffer());
  const sheet = workbook.worksheets[0];
  const columns = new Map<string, number>();
  sheet.getRow(1).eachCell((cell, col) => columns.set(cell.text, col));
  const color = (cell: ExcelJS.Cell) =>
    cell.fill && "fgColor" in cell.fill ? cell.fill.fgColor?.argb : undefined;
  for (const [index, count] of counts.entries()) {
    const row = sheet.getRow(index + 2);
    assert.equal(result.performanceRows[index].selfies, count);
    const selfieCell = row.getCell(columns.get("Selfies")!);
    assert.equal(color(selfieCell), expectedColors[index]);
    assert.notEqual(color(row.getCell(columns.get("Total")!)), "FFFFFF00");
    assert.ok(selfieCell.border.left?.style);
  }
});

test("183 monthly images with no images on call-log day export zero, not 183", async () => {
  const result = await processDailyReport(
    await logs([call("3885", "2026-11-14")]),
    await template(),
    await selfies(
      "3885",
      Array.from({ length: 183 }, () => image("2026-11-13")),
    ),
  );
  assert.equal(result.performanceRows[0].selfies, 0);
  assert.equal((await outputSelfies(result.blob)).get("3885"), "0 selfies 0 locations");
  assert.equal(result.debug.selfieDateMisses, 1);
  assert.equal(result.debug.selfieFallbackMatches, 0);
  assert(result.warnings.some((w) => w.includes("exact call-log date")));
});

test("counts exactly 3 same-day images and excludes the other 180 monthly images", async () => {
  const rows = [
    ...Array.from({ length: 180 }, () => image("2026-11-13")),
    ...Array.from({ length: 3 }, () => image("14/11/2026 23:59:00")),
  ];
  const result = await processDailyReport(
    await logs([call("3885", "2026-11-14")]),
    await template(),
    await selfies("3885", rows),
  );
  assert.equal(result.performanceRows[0].selfies, 3);
  assert.equal((await outputSelfies(result.blob)).get("3885"), "3 selfies with locations");
});

test("same-name employees never borrow each other's images or dates", async () => {
  const result = await processDailyReport(
    await logs([
      call("3885", "2026-11-14"),
      call("4885", "2026-11-15"),
      call("5885", "2026-11-14"),
    ]),
    await template(["3885", "4885", "5885"]),
    [
      await selfies("3885", [image("2026-11-14"), image("2026-11-15"), image("2026-11-15")]),
      await selfies("4885", [
        image("2026-11-14"),
        image("2026-11-15"),
        image("2026-11-15"),
        image("2026-11-15"),
      ]),
    ],
  );
  assert.deepEqual(
    result.performanceRows.map((r) => r.selfies),
    [1, 3, 0],
  );
  const exported = await outputSelfies(result.blob);
  assert.equal(exported.get("3885"), "1 selfie with location");
  assert.equal(exported.get("4885"), "3 selfies with locations");
  assert.equal(exported.get("5885"), "0 selfies 0 locations");
});

for (const [label, date] of [
  ["blank", null],
  ["invalid", "2026-02-30"],
  ["unreadable", "not a date"],
  ["time only", "09:00"],
] as const) {
  test(`a ${label} call date never uses monthly images`, async () => {
    const result = await processDailyReport(
      await logs([call("3885", date)]),
      await template(),
      await selfies("3885", [image("2026-11-14")]),
    );
    assert.equal(result.performanceRows[0].selfies, 0);
    assert.equal((await outputSelfies(result.blob)).get("3885"), "0 selfies 0 locations");
    assert(result.warnings.some((w) => w.includes("no readable call date")));
  });
}

for (const [label, date] of [
  ["ISO timestamp", "2026-11-14T09:00:00+05:00"],
  ["day-first timestamp", "14/11/2026 09:00:00"],
  ["Excel date cell", new Date("2026-11-14T00:00:00Z")],
  ["Excel serial", (Date.UTC(2026, 10, 14) - Date.UTC(1899, 11, 30)) / 86400000],
] as const) {
  test(`${label} matches the same calendar date`, async () => {
    const result = await processDailyReport(
      await logs([call("3885", date)]),
      await template(),
      await selfies("3885", [
        image("2026-11-13 23:59:59"),
        image("2026-11-14 00:00:00"),
        image("2026-11-14 23:59:59"),
        image("2026-11-15 00:00:00"),
      ]),
    );
    assert.equal(result.performanceRows[0].selfies, 2);
  });
}

test("repeated calls count images once; multiple files/sheets count each matching image row", async () => {
  const source = await workbookFile("export [3885 Ali Hassan].xlsx", {
    First: [
      ["Message Time", "Message Type", "Message Body"],
      image("2026-11-14"),
      image("2026-11-13"),
    ],
    Second: [["Message Time", "Message Type", "Message Body"], image("2026-11-14")],
  });
  const result = await processDailyReport(
    await logs([call("3885", "2026-11-14"), call("3885", "2026-11-14")]),
    await template(),
    [
      source,
      await selfies("3885", [
        image("2026-11-14"),
        ["2026-11-14", "Text", "send image please"],
        ["2026-11-14", "Location", "image location"],
        image("bad date"),
        image("2026-02-30"),
      ]),
    ],
  );
  assert.equal(result.performanceRows[0].selfies, 3);
});

test("employee without calls uses only an unambiguous report date and matching ID", async () => {
  const result = await processDailyReport(
    await logs([call("4885", "2026-11-14")]),
    await template(["3885", "4885"]),
    await selfies("3885", [image("2026-11-14"), image("2026-11-13")]),
  );
  assert.equal(result.performanceRows[0].selfies, 1);
  assert.equal((await outputSelfies(result.blob)).get("3885"), "1 selfie with location");
  const ambiguous = await processDailyReport(
    await logs([call("4885", "2026-11-14"), call("4885", "2026-11-15")]),
    await template(),
    await selfies("3885", [image("2026-11-14"), image("2026-11-15")]),
  );
  assert.equal(ambiguous.performanceRows[0].selfies, 0);
});

test("bulk reports use each employee's own dates and preserve corrected workbook values", async () => {
  const teams = await workbookFile("teams.xlsx", {
    "Team A": [
      ["Employee Code", "Name"],
      ["3885", "Ali Hassan"],
    ],
    "Team B": [
      ["Employee Code", "Name"],
      ["4885", "Ali Hassan"],
    ],
  });
  const result = await processBulkDailyReports(
    await logs([call("3885", "2026-11-14"), call("4885", "2026-11-15", "Team B")]),
    teams,
    [
      await selfies("3885", [image("2026-11-13")]),
      await selfies("4885", [image("2026-11-14"), image("2026-11-15")]),
    ],
  );
  assert.equal(result.failedReports, 0);
  assert.deepEqual(
    result.performanceRows.map((r) => r.selfies),
    [0, 1],
  );
  assert.equal((await outputSelfies(result.blob)).get("3885"), "0 selfies 0 locations");
  assert.equal((await outputSelfies(result.blob, "Team B")).get("4885"), "1 selfie with location");
});

test("dates match full year/month/day, including Excel message dates and leap days", async () => {
  const result = await processDailyReport(
    await logs([call("3885", "29/02/2024")]),
    await template(),
    await selfies("3885", [
      image(new Date("2024-02-29T00:00:00Z")),
      image("2024/02/29 23:59:00"),
      image("2023-02-29"),
      image("2024-03-29"),
      image("2025-02-28"),
    ]),
  );
  assert.equal(result.performanceRows[0].selfies, 2);
  assert.equal((await outputSelfies(result.blob)).get("3885"), "2 selfies with locations");
});

test("multiple call-log files union dates without multiplying selfies for duplicate calls", async () => {
  const result = await processDailyReport(
    [
      await logs([call("3885", "2026-11-14")]),
      await logs([call("3885", "2026-11-14"), call("3885", "2026-11-15")]),
    ],
    await template(),
    await selfies("3885", [image("2026-11-14"), image("2026-11-15"), image("2026-11-16")]),
  );
  assert.equal(result.performanceRows[0].selfies, 2);
  assert.equal(result.performanceRows[0].totalCalls, 3);
});

test("WhatsApp extension chat rows with an IMAGE marker are counted only on the call-log date", async () => {
  const result = await processDailyReport(
    await logs([call("3885", "2026-11-14")]),
    await template(),
    await selfies("3885", [
      ["2026-11-14 09:30:00", "chat", "【IMAGE】"],
      ["2026-11-14 10:30:00", "chat", "【IMAGE】"],
      ["2026-11-13 09:30:00", "chat", "【IMAGE】"],
      ["2026-11-14 09:31:00", "location", "[Unsupported message type: location]"],
      ["2026-11-14 09:32:00", "chat", "Please send an image"],
      ["2026-11-14 09:33:00", "chat", "【VIDEO】"],
    ]),
  );
  assert.equal(result.performanceRows[0].selfies, 2);
  assert.equal((await outputSelfies(result.blob)).get("3885"), "2 selfies with locations");
});
