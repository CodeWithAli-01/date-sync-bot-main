import ExcelJS from "exceljs";

/** Monthly export totals, isolated from the daily report's date-specific rules. */
export async function readMonthlySelfieCounts(files: File[]) {
  const counts = new Map<string, number>();
  const warnings: string[] = [];
  const seenMessages = new Map<string, Set<string>>();
  const seenFiles = new Set<string>();

  for (const file of files) {
    const identity =
      file.name.match(/\[\s*(\d{3,})(?=\s*[-_ ]|\s*\])/) ??
      file.name.match(/^\s*(\d{3,})(?=\s*[-_ ]|\.xlsx$)/i);
    const code = identity?.[1];
    if (!code) {
      warnings.push(
        `Selfie file "${file.name}" was skipped: include the employee ID in its filename, e.g. [1031 - Name].`,
      );
      continue;
    }

    let workbook: ExcelJS.Workbook;
    try {
      const bytes = await file.arrayBuffer();
      const digest = new Uint8Array(await crypto.subtle.digest("SHA-256", bytes));
      const fileKey = `${code}:${Array.from(digest, (b) => b.toString(16).padStart(2, "0")).join("")}`;
      if (seenFiles.has(fileKey)) continue;
      workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(bytes);
      seenFiles.add(fileKey);
    } catch {
      warnings.push(`Selfie file "${file.name}" could not be read. Upload a valid .xlsx export.`);
      continue;
    }

    let readableSheet = false;
    const seen = seenMessages.get(code) ?? new Set<string>();
    seenMessages.set(code, seen);
    for (const sheet of workbook.worksheets) {
      for (let r = 1; r <= Math.min(sheet.rowCount, 20); r++) {
        const header = sheet.getRow(r);
        const columns = new Map<string, number>();
        header.eachCell((cell, col) => columns.set(cell.text.trim().toLowerCase(), col));
        const bodyCol = columns.get("message body");
        const typeCol = columns.get("message type") ?? columns.get("type");
        const idCol =
          columns.get("message id") ?? columns.get("messageid") ?? columns.get("msg id");
        if (!bodyCol && !typeCol) continue;
        readableSheet = true;
        for (let rowNumber = r + 1; rowNumber <= sheet.rowCount; rowNumber++) {
          const row = sheet.getRow(rowNumber);
          const type = typeCol ? row.getCell(typeCol).text.trim().toLowerCase() : "";
          const body = bodyCol ? row.getCell(bodyCol).text.trim().toLowerCase() : "";
          if (type !== "image" && body !== "【image】") continue;
          const messageId = idCol ? row.getCell(idCol).text.trim() : "";
          if (messageId && seen.has(messageId)) continue;
          if (messageId) seen.add(messageId);
          counts.set(code, (counts.get(code) ?? 0) + 1);
        }
        break;
      }
    }
    if (!readableSheet)
      warnings.push(
        `Selfie file "${file.name}" has no Message Body or Message Type columns and was skipped.`,
      );
    else if (!counts.has(code)) counts.set(code, 0);
  }
  return { counts, warnings };
}
