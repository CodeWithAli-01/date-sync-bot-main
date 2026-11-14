// Re-export one explicitly reviewed group/day using exact observed message IDs.
// Does not infer duplicates from resolution, download state, hash, or timing.
import fs from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import ExcelJS from 'exceljs';

export function reviewedRows(rows, review) {
  if (review?.diagnosticVersion !== 2 || review.validObservation !== true ||
      typeof review.groupId !== 'string' || !review.groupId.endsWith('@g.us') ||
      !/^\d{4}-\d{2}-\d{2}$/.test(review.selectedDate) || !Array.isArray(review.records))
    throw Error('A valid version 2 observation is required.');
  if (!review.records.length || review.cachedImages !== review.records.length)
    throw Error('Review cache counts are inconsistent.');
  const selected = review.records.filter(r => r.observedInChat === true);
  if (!selected.length || review.observedImages !== selected.length)
    throw Error('Review has no observed images or inconsistent observation counts.');
  const all = new Set(), accepted = new Set();
  for (const r of review.records) {
    if (typeof r.id !== 'string' || !r.id.includes('_' + review.groupId + '_') || all.has(r.id))
      throw Error('Review contains duplicate IDs or IDs from another group.');
    all.add(r.id);
    if (r.observedInChat === true) accepted.add(r.id);
  }
  const h = rows[0];
  const body = h.indexOf('Message Body'), time = h.indexOf('Message Time'), id = h.indexOf('Message Id'), type = h.indexOf('Message Type');
  if ([body,time,id,type].some(n => n < 0)) throw Error('Source export headers missing.');
  const source = new Set(), retained = new Set();
  let removed = 0;
  const output = rows.filter((row, index) => {
    if (!index) return true;
    const image = String(row[body] ?? '').trim().toLowerCase() === '【image】' || String(row[type]).toLowerCase() === 'image';
    if (!image || String(row[time]).slice(0,10) !== review.selectedDate) return true;
    if (!all.has(row[id])) throw Error('Unreviewed same-day image ID in source; review again.');
    if (source.has(row[id])) throw Error('Source has repeated same-day image IDs; investigate before review export.');
    source.add(row[id]);
    if (!accepted.has(row[id])) { removed++; return false; }
    retained.add(row[id]); return true;
  });
  if (source.size !== all.size || retained.size !== accepted.size)
    throw Error('Review IDs do not match the source export.');
  return { rows: output, selectedImages: retained.size, excludedImages: removed };
}

export async function writeReviewed(source, reviewPath, destination) {
  if (fs.existsSync(destination)) throw Error('Destination exists; original/output will not be overwritten.');
  const review = JSON.parse(fs.readFileSync(reviewPath, 'utf8'));
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(source);
  if (wb.worksheets.length !== 1) throw Error('Expected one-sheet extension export.');
  const sheet = wb.worksheets[0];
  const grid = Array.from({length: sheet.rowCount}, (_, i) => Array.from({length:sheet.columnCount}, (_, j) => sheet.getRow(i+1).getCell(j+1).value));
  const result = reviewedRows(grid, review);
  const out = new ExcelJS.Workbook();
  const target = out.addWorksheet(sheet.name); result.rows.forEach(r => target.addRow(r));
  const bytes = await out.xlsx.writeBuffer(); fs.writeFileSync(destination, Buffer.from(bytes), {flag:'wx'});
  const audit = {groupId:review.groupId,date:review.selectedDate,selectedImages:result.selectedImages,excludedImages:result.excludedImages,policy:'Explicit reviewed exact IDs only; other dates and non-image rows preserved. No general HD filtering.'};
  console.log(JSON.stringify(audit)); return audit;
}
if (process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href) {
  const args = process.argv.slice(2);
  if (args.length !== 3) throw Error('Usage: node reviewed-export.mjs SOURCE.xlsx OBSERVATION.json NEW-OUTPUT.xlsx');
  await writeReviewed(...args);
}
