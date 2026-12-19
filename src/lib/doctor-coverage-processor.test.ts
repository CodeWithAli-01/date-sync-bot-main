import assert from "node:assert/strict";
import test from "node:test";
import ExcelJS from "exceljs";
import { processDoctorCoverageReport } from "./doctor-coverage-processor.ts";

test("Doctor Coverage formats numeric percentages and does not borrow a different employee's result", async () => {
  const source = new ExcelJS.Workbook();
  const coverage = source.addWorksheet("Coverage");
  coverage.addRows([
    ["Employee Code", "Employee Name", "Target Doctors", "Covered Doctors", "Coverage %"],
    ["123", "Ali", 100, 75, 0.75],
    ["444", "Nadia", 50, 20, 0.4],
    [null, "Sara", 10, 9, { formula: "D4/C4", result: 0.9 }],
  ]);
  coverage.getCell("E2").numFmt = "0%";
  coverage.getCell("E4").numFmt = "0%";
  const template = new ExcelJS.Workbook();
  template.addWorksheet("ALPHA 3").addRows([
    ["Employee Code", "Name"],
    ["123", "Ali"],
    ["456", "Nadia"],
    ["789", "Sara"],
  ]);

  const result = await processDoctorCoverageReport(
    new File([await source.xlsx.writeBuffer()], "coverage.xlsx"),
    new File([await template.xlsx.writeBuffer()], "sample.xlsx"),
  );
  const output = new ExcelJS.Workbook();
  await output.xlsx.load(await result.blob.arrayBuffer());
  const sheet = output.worksheets[0];
  assert.equal(result.matchedEmployees, 2);
  assert.equal(sheet.getCell("E2").value, "75%");
  assert.equal(sheet.getCell("E3").value, null);
  assert.equal(sheet.getCell("E4").value, "90%");
});
