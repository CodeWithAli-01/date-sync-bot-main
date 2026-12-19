import assert from "node:assert/strict";
import test from "node:test";
import { extractDailyCallMetrics, extractDateFromFilename } from "./pdf-extractor.ts";

test("PDF report reads numeric daily report filenames as day-month-year", () => {
  assert.equal(extractDateFromFilename("Alpha 3( 02 12 2026 ).pdf"), "2026-12-02");
  assert.equal(extractDateFromFilename("Alpha 4 - 7.12.2026.pdf"), "2026-12-07");
  assert.equal(extractDateFromFilename("Focus_12-12-2026.pdf"), "2026-12-12");
  assert.equal(extractDateFromFilename("Alpha 3 - 31 02 2026.pdf"), null);
});

test("PDF report still reads ISO and named-month filenames", () => {
  assert.equal(extractDateFromFilename("Alpha 3 2026-12-02.pdf"), "2026-12-02");
  assert.equal(extractDateFromFilename("Alpha 3 02 December 2026.pdf"), "2026-12-02");
  assert.equal(extractDateFromFilename("Alpha 3 - 2026-02-31.pdf"), null);
});

test("PDF report reads Total from its own column when Red Calls precedes it", () => {
  const text = "Ali Khan LHR MIO 7 5 8 4 2 12 9:01 AM 4 selfies";
  const items = [{ x: 485, str: "2" }, { x: 535, str: "12" }];
  assert.deepEqual(extractDailyCallMetrics(text, items, 535, true), {
    planned: 7, unplanned: 5, total: 12,
  });
  assert.equal(extractDailyCallMetrics("Ali Khan LHR MIO 7 5 8 4 12", [], null, false).total, 12);
});
