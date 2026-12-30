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

test("Daily Report preserves template designations, unbolds metrics and keeps selfie highlights", async () => {
  const cases = [
    { calls: 1, count: 0, color: "FFFF0000" },
    { calls: 12, count: 0, color: "FFFF0000" },
    { calls: 1, count: 1, color: "FFFFC000" },
    { calls: 11, count: 4, color: "FFFFC000" },
    { calls: 12, count: 4, color: "FFFFC000" },
    { calls: 11, count: 5, color: "FFFFC000" },
    { calls: 12, count: 5, color: "FFFFC000" },
    { calls: 12, count: 6, color: "FFFFFF00" },
    { calls: 19, count: 7, color: "FFFFFF00" },
    { calls: 15, count: 9, color: "FFFFFF00" },
    { calls: 19, count: 12, color: "FFFFFF00" },
    { calls: 11, count: 13, color: "FFFFFFFF" },
    { calls: 0, count: 0, remark: "SICK LEAVE", color: "FFFFFFFF" },
    { calls: 0, count: 0, remark: "Team Meeting", color: "FFFFFFFF" },
    { calls: 1, count: 5, remark: "Team Meeting", color: "FFFFFFFF" },
    { calls: 15, count: 9, remark: "Team Meeting", color: "FFFFFFFF" },
    { calls: 0, count: 0, remark: "Training", color: "FFFFFFFF" },
    { calls: 0, count: 4, remark: "Training", color: "FFFFFFFF" },
  ];
  const ids = cases.map((_, index) => String(3885 + index));
  const date = "2026-12-16";
  const sample = new ExcelJS.Workbook();
  const sampleSheet = sample.addWorksheet("Team A");
  const solid = (argb: string): ExcelJS.Fill => ({ type: "pattern", pattern: "solid", fgColor: { argb } });
  const roleColors = { HOS: "FFFFC000", ASM: "FFFFFF66", MIO: "FFDDEBF7" };
  const roles = ["HOS", "ASM", "MIO"] as const;
  sampleSheet.mergeCells("A1:F1");
  sampleSheet.getCell("A1").value = "Team A";
  sampleSheet.getCell("A1").font = { bold: true };
  const headersRow = sampleSheet.addRow(["Employee Code", "Name", "Designation", "Planned", "Unplanned", "Mor", "Eve", "Total", "CP"]);
  headersRow.getCell(4).font = { bold: true };
  const section = sampleSheet.addRow(["Region group"]);
  sampleSheet.mergeCells("A3:C3");
  section.getCell(1).fill = solid("FFDAEEF3");
  section.getCell(1).font = { bold: true };
  for (const [index, id] of ids.entries()) {
    const role = roles[index % roles.length];
    const row = sampleSheet.addRow([id, "Ali Hassan", role, 0, 0, 0, 0, 0, null]);
    row.fill = solid(roleColors[role]);
    row.font = { bold: role !== "MIO", name: "Cambria", size: 11 };
    row.getCell(4).font = { ...row.font, italic: true };
  }
  const outsideReport = sampleSheet.getCell(cases.length + 5, 1);
  outsideReport.fill = solid("FFFFFF66");

  const result = await processDailyReport(
    await logs(cases.flatMap(({ calls, remark }, index) => {
      const rows = Array.from({ length: calls }, () => call(ids[index], date));
      if (remark) {
        const activity = call(ids[index], date);
        activity[5] = remark;
        rows.push(activity);
      }
      return rows;
    })),
    new File([await sample.xlsx.writeBuffer()], "sample.xlsx"),
    await Promise.all(
      ids.map((id, index) => selfies(id, Array.from({ length: cases[index].count }, () => image(date)))),
    ),
  );
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await result.blob.arrayBuffer());
  const sheet = workbook.worksheets[0];
  const columns = new Map<string, number>();
  sheet.getRow(2).eachCell((cell, col) => columns.set(cell.text, col));
  const color = (cell: ExcelJS.Cell) =>
    cell.fill && "fgColor" in cell.fill ? cell.fill.fgColor?.argb : undefined;
  const lastCol = columns.get("Remarks")!;
  assert.equal(sheet.getCell(1, lastCol).master.address, "A1");
  assert.equal(sheet.getCell(1, lastCol).border.right?.style, "thin");
  assert.equal(sheet.getCell("A1").value, "Team A");
  assert.equal(sheet.getCell("A1").font.bold, true);
  assert.equal(sheet.getCell("D2").font.bold, true);
  assert.equal(sheet.getCell("C3").master.address, "A3");
  assert.equal(color(sheet.getCell("A3")), "FFDAEEF3");
  assert.equal(sheet.getCell("A3").font.bold, true);
  assert.equal(sheet.getCell(outsideReport.address).border?.top, undefined);
  for (const [index, { calls, count, color: selfieColor }] of cases.entries()) {
    const row = sheet.getRow(index + 4);
    const role = roles[index % roles.length];
    assert.equal(result.performanceRows[index].totalCalls, calls);
    assert.equal(result.performanceRows[index].selfies, count);
    for (const [header, col] of columns) {
      const cell = row.getCell(col);
      if (col <= 3) {
        assert.equal(color(cell), roleColors[role], header);
        assert.equal(Boolean(cell.font.bold), role !== "MIO", header);
      } else {
        assert.equal(color(cell), header === "Selfies" ? selfieColor : "FFFFFFFF", header);
        if (header !== "Selfies" && header !== "Remarks") assert.equal(Boolean(cell.font?.bold), false, header);
      }
      assert.equal(cell.border.left?.style, "thin", header);
      assert.equal(cell.border.bottom?.style, "thin", header);
    }
    const planned = row.getCell(columns.get("Planned")!);
    assert.equal(planned.font.name, "Cambria");
    assert.equal(planned.font.size, 11);
    assert.equal(planned.font.italic, true);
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
