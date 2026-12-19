import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import { processMonthlyPlannedReport } from "./monthly-planned-processor.ts";
import { readMonthlySelfieCounts } from "./monthly-selfie-counts.ts";

async function file(name: string, sheets: Record<string, unknown[][]>) {
  const workbook = new ExcelJS.Workbook();
  for (const [label, rows] of Object.entries(sheets)) {
    const sheet = workbook.addWorksheet(label);
    rows.forEach((row) => sheet.addRow(row));
  }
  return new File([await workbook.xlsx.writeBuffer()], name);
}
const header = ["Message Time", "Message Type", "Message Body", "Message Id"];
const image = (id: string, date = "2026-11-30") => [date, "chat", "【IMAGE】", id];
const selfies = (id: string, rows: unknown[][]) =>
  file(`WA Download Chat Export_[${id} - Ali] [PHOTOS].xlsx`, { Chat: [header, ...rows] });
async function inputs() {
  return {
    log: await file("calls.xlsx", {
      Calls: [
        ["Emp ID", "Employee Name", "Date", "Start Time", "Event Type", "Meeting Type", "Shift"],
        ["1031", "Source name", "2026-11-01", "09:00", "Planned", "Face-to-Face", "Morning"],
      ],
    }),
    template: await file("sample.xlsx", {
      Alpha: [
        ["Employee Code", "Name"],
        [1031, "Ali"],
        [2031, "Ali"],
      ],
      Beta: [["Team Beta"], ["Employee Code", "Name"], [1031, "Ali"], [3031, "Selfie only"]],
    }),
  };
}
async function workbook(blob: Blob) {
  const w = new ExcelJS.Workbook();
  await w.xlsx.load(await blob.arrayBuffer());
  return w;
}

test("planned monthly selfies use exact IDs and all uploaded dates, including employees without calls", async () => {
  const { log, template } = await inputs();
  const result = await processMonthlyPlannedReport(log, template, [
    await selfies("1031", [image("a"), image("b", "2026-11-01")]),
    await selfies("3031", [image("c")]),
  ]);
  const w = await workbook(result.blob);
  const a = w.getWorksheet("Alpha")!,
    b = w.getWorksheet("Beta")!;
  assert.equal(a.getRow(1).getCell(15).value, "Selfies Count");
  assert.equal(a.getRow(2).getCell(15).value, 2);
  assert.equal(a.getRow(3).getCell(15).value, 0); // Same name, different ID.
  assert.equal(b.getRow(3).getCell(15).value, 2);
  assert.equal(b.getRow(4).getCell(15).value, 1); // No call row required.
  assert.equal(result.matchedEmployees, 2); // Original call matching unchanged.
});

test("optional selfies preserve every existing call value, style and performance result", async () => {
  const { log, template } = await inputs();
  const baseline = await processMonthlyPlannedReport(log, template);
  const empty = await processMonthlyPlannedReport(log, template, []);
  const added = await processMonthlyPlannedReport(log, template, [
    await selfies("1031", [image("a")]),
  ]);
  const before = await workbook(baseline.blob),
    after = await workbook(added.blob),
    omitted = await workbook(empty.blob);
  for (const s of before.worksheets) {
    const next = after.getWorksheet(s.name)!;
    assert.equal(omitted.getWorksheet(s.name)!.columnCount, s.columnCount);
    for (let r = 1; r <= s.rowCount; r++)
      for (let c = 1; c <= s.columnCount; c++) {
        assert.deepEqual(next.getRow(r).getCell(c).value, s.getRow(r).getCell(c).value);
        assert.deepEqual(next.getRow(r).getCell(c).style, s.getRow(r).getCell(c).style);
      }
    assert.deepEqual(next.model.merges, s.name === "Beta" ? ["A1:O1"] : s.model.merges);
  }
  assert.deepEqual(added.performanceRows, baseline.performanceRows);
  assert.deepEqual(added.debug, baseline.debug);
  assert.deepEqual(added.dates, baseline.dates);
  assert.deepEqual(added.preview, baseline.preview);
});

test("image rows counted once, locations and text mentions excluded, overlapping IDs deduplicated per employee", async () => {
  const first = await selfies("1031", [
    image("a"),
    ["", "image", "image.jpg", "b"],
    ["", "location", "photo location", "c"],
    ["", "chat", "please send image", "d"],
  ]);
  const overlap = await selfies("1031", [image("a"), image("e")]);
  const other = await selfies("2031", [image("a")]);
  const { counts, warnings } = await readMonthlySelfieCounts([first, first, overlap, other]);
  assert.equal(counts.get("1031"), 3);
  assert.equal(counts.get("2031"), 1);
  assert.deepEqual(warnings, []);
});

test("all worksheets count; missing message IDs do not collapse same-second images", async () => {
  const exportFile = await file("[1031 - Name].xlsx", {
    One: [header, image(""), image("")],
    Two: [header, image("three"), image("three")],
  });
  assert.equal((await readMonthlySelfieCounts([exportFile, exportFile])).counts.get("1031"), 3);
});

test("unidentified, unreadable, wrong-schema and empty exports give actionable warnings", async () => {
  const invalidName = await file("Ali.xlsx", { Chat: [header, image("one")] });
  const corrupt = new File(["broken"], "[1031 - Name].xlsx");
  const wrong = await file("[2031 - Name].xlsx", {
    Data: [
      ["Name", "Images"],
      ["Ali", 300],
    ],
  });
  const empty = await file("[3031 - Name].xlsx", { Chat: [header] });
  const { counts, warnings } = await readMonthlySelfieCounts([invalidName, corrupt, wrong, empty]);
  assert.equal(counts.get("3031"), 0);
  assert.equal(counts.has("1031"), false);
  assert.equal(counts.has("2031"), false);
  assert.equal(warnings.length, 3);
});
