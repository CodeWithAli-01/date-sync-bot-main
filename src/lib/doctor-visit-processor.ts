import ExcelJS from "exceljs";

const DAY = 86_400_000;
const EVENING_SHIFT_START = 14 * 60 * 60 * 1000;
export const DEFAULT_ALLOWED_DOCTOR_VISITS = 5;
const FIRST_FREQUENCY_DATE_COLUMN = 14;
const FREQUENCY_DATE_FORMAT = "dd-mmm-yyyy";
const DUPLICATE_VISIT_DATE_FORMAT = `${FREQUENCY_DATE_FORMAT}" Duplicate Visit"`;
const VISIT_HIGHLIGHT_FONT = { bold: true, color: { argb: "FF9C0006" } };
const BLACK_CELL_EDGE = { style: "thin", color: { argb: "FF000000" } } as const;
const clean = (value: string) => value.trim().replace(/\s+/g, " ");
const normalize = (value: string) => clean(value).toLowerCase();
const tuple = (...values: (string | number)[]) => JSON.stringify(values);

const callHeaders = [
  "Emp. ID", "Employee Name", "Designation Name", "Employee BaseTown", "Team",
  "Doctor ID", "Doctor Name", "Specialty", "Hospital / Clinic Name", "Location Id",
  "Brick Name", "Date", "Start Time", "Event Type", "Meeting Type", "Event Status",
] as const;

async function load(input: ArrayBuffer) {
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(input);
  return book;
}

function headers(row: ExcelJS.Row) {
  const columns = new Map<string, number>();
  row.eachCell((cell, col) => columns.set(normalize(cell.text), col));
  return columns;
}

function calendarDay(value: ExcelJS.CellValue, date1904: boolean) {
  if (value instanceof Date) return Math.floor(value.getTime() / DAY);
  if (typeof value === "number") return Math.floor(value) + (date1904 ? -24107 : -25569);
  if (typeof value === "string") {
    const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(value.trim());
    const local = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(value.trim());
    const parts = iso ? [iso[1], iso[2], iso[3]] : local ? [local[3], local[2], local[1]] : [];
    if (parts.length) {
      const [year, month, day] = parts.map(Number);
      const date = new Date(Date.UTC(year, month - 1, day));
      if (date.getUTCMonth() === month - 1 && date.getUTCDate() === day) return date.getTime() / DAY;
    }
  }
  return NaN;
}

const displayDate = (day: number) => new Date(day * DAY).toISOString().slice(0, 10);

function timeText(cell: ExcelJS.Cell) {
  const value = cell.value;
  if (value instanceof Date) return value.toISOString().slice(11, 19);
  if (typeof value === "number") {
    return new Date(Math.round((value % 1) * DAY)).toISOString().slice(11, 19);
  }
  const time = clean(cell.text);
  const match = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(time);
  return match ? `${match[1].padStart(2, "0")}:${match[2]}:${match[3] ?? "00"}` : time;
}

function visitTimeOffset(time: string): number | null {
  const match = /^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(am|pm)?$/i.exec(time);
  if (!match) return null;
  let hour = Number(match[1]);
  const minute = Number(match[2]);
  const second = Number(match[3] ?? 0);
  const suffix = match[4]?.toLowerCase();
  if (minute > 59 || second > 59 || (suffix ? hour < 1 || hour > 12 : hour > 23)) return null;
  if (suffix) hour = (hour % 12) + (suffix === "pm" ? 12 : 0);
  return ((hour * 60 + minute) * 60 + second) * 1000;
}

async function readCalls(input: ArrayBuffer) {
  const book = await load(input);
  const visits = book.worksheets.flatMap((sheet) => {
    const columns = headers(sheet.getRow(1));
    if (!callHeaders.every((name) => columns.has(normalize(name)))) return [];
    const shiftColumn = columns.get("shift");
    const callIdColumn = columns.get("call id");
    const rows = [];
    for (let index = 2; index <= sheet.rowCount; index++) {
      const row = sheet.getRow(index);
      if (!row.hasValues) continue;
      const cell = (name: typeof callHeaders[number]) => row.getCell(columns.get(normalize(name))!);
      const value = (name: typeof callHeaders[number]) => clean(cell(name).text);
      rows.push({
        callId: callIdColumn ? clean(row.getCell(callIdColumn).text) : "",
        employee: value("Emp. ID"), name: value("Employee Name"),
        designation: value("Designation Name"), baseTown: value("Employee BaseTown"),
        team: value("Team"), doctorId: value("Doctor ID"), doctor: value("Doctor Name"),
        specialty: value("Specialty"), hospital: value("Hospital / Clinic Name"),
        location: value("Location Id"), brick: value("Brick Name"),
        day: calendarDay(cell("Date").value, Boolean(book.properties.date1904)),
        time: timeText(cell("Start Time")), status: value("Event Type"),
        meeting: value("Meeting Type"), event: value("Event Status"),
        shift: shiftColumn ? normalize(row.getCell(shiftColumn).text) : "",
      });
    }
    return rows;
  });
  if (!visits.length) throw new Error("No call rows found. Use the original Call Log export with its headers in row 1.");
  return visits;
}

type Visit = Awaited<ReturnType<typeof readCalls>>[number];
const byDate = (a: Visit, b: Visit) => a.day - b.day || a.time.localeCompare(b.time);
const happened = (visit: Visit) => normalize(visit.event) === "happened";
const faceToFace = (visit: Visit) => normalize(visit.meeting) === "face to face call";
const usable = (value: string) => Boolean(value) && normalize(value) !== "call id";

function frequencyShiftKey(visit: Visit): string | null {
  if (visit.shift === "morning" || visit.shift === "evening") {
    return tuple(visit.day, visit.shift);
  }
  const time = visitTimeOffset(visit.time);
  if (time === null) return null;
  return tuple(visit.day, time < EVENING_SHIFT_START ? "morning" : "evening");
}

function frequencyDuplicates(visits: Visit[]): boolean[] {
  const shifts = new Set<string>();
  return visits.map((visit) => {
    const key = frequencyShiftKey(visit);
    if (key === null) return false;
    const duplicate = shifts.has(key);
    shifts.add(key);
    return duplicate;
  });
}

function groupBy<T>(items: T[], key: (item: T) => string) {
  const groups = new Map<string, T[]>();
  for (const item of items) {
    const id = key(item);
    const existing = groups.get(id);
    if (existing) existing.push(item);
    else groups.set(id, [item]);
  }
  return groups;
}

function fill(cell: ExcelJS.Cell, color: string) {
  cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: color } };
}

function yellowHeader(row: ExcelJS.Row, width: number, separator = 0) {
  for (let index = 1; index <= width; index++) {
    if (index === separator) continue;
    const cell = row.getCell(index);
    cell.fill = {
      type: "gradient", gradient: "angle", degree: 90,
      stops: [
        { position: 0, color: { argb: "FFFFFF00" } },
        { position: 1, color: { argb: "FFB7B7A4" } },
      ],
    };
    cell.font = { name: "Calibri", size: 11, bold: true };
    cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
    cell.border = {
      top: BLACK_CELL_EDGE, bottom: BLACK_CELL_EDGE, left: BLACK_CELL_EDGE, right: BLACK_CELL_EDGE,
    };
  }
}

async function duplicateSampleFilter(input: ArrayBuffer) {
  const book = await load(input);
  const codes = new Set<string>();
  const teams = new Set<string>();
  let foundHeader = false;
  for (const sheet of book.worksheets) {
    for (let index = 1; index <= Math.min(sheet.rowCount, 10); index++) {
      const columns = headers(sheet.getRow(index));
      const codeColumn = columns.get("employee code") ?? columns.get("emp. id") ?? columns.get("employee id");
      if (!codeColumn) continue;
      const teamColumn = columns.get("team");
      foundHeader = true;
      for (let row = index + 1; row <= sheet.rowCount; row++) {
        const entry = sheet.getRow(row);
        const code = normalize(entry.getCell(codeColumn).text);
        if (!usable(code)) continue;
        if (teamColumn) teams.add(tuple(code, normalize(entry.getCell(teamColumn).text)));
        else codes.add(code);
      }
      break;
    }
  }
  if (!foundHeader) throw new Error("The sample file must contain an Employee Code column.");
  return (visit: Visit) => codes.has(normalize(visit.employee)) ||
    teams.has(tuple(normalize(visit.employee), normalize(visit.team)));
}

export async function duplicateDoctorVisit(input: ArrayBuffer, sameDay: boolean, sample?: ArrayBuffer) {
  const calls = await readCalls(input);
  const allowed = sample ? await duplicateSampleFilter(sample) : () => true;
  const mio = calls.filter((visit) => normalize(visit.designation) === "mio");
  const eligible = mio.filter((visit) => allowed(visit) && happened(visit) && faceToFace(visit) &&
    Number.isFinite(visit.day) &&
    [visit.employee, visit.doctor, visit.specialty, visit.hospital, visit.location].every(usable));
  const identity = (visit: Visit) =>
    [visit.doctor, visit.specialty, visit.hospital, visit.location].map(normalize);
  const groupKey = (visit: Visit) => tuple(...identity(visit), sameDay ? visit.day : "");
  function compatibleIds(a: Visit, b: Visit) {
    return !usable(a.doctorId) || !usable(b.doctorId) || normalize(a.doctorId) === normalize(b.doctorId);
  }
  const orderedEmployees = (a: Visit, b: Visit) =>
    [normalize(a.employee), normalize(b.employee)].sort();
  const pairKey = (a: Visit, b: Visit) =>
    tuple(...identity(a), ...orderedEmployees(a, b));
  const pairs = new Map<string, [Visit, Visit]>();
  for (const group of groupBy(eligible, groupKey).values()) {
    const employees = [...groupBy(group, (visit) => normalize(visit.employee)).entries()]
      .sort(([a], [b]) => a.localeCompare(b));
    employees.forEach(([, visits], index) => {
      for (const [, others] of employees.slice(index + 1)) {
        const a = [...visits].sort(byDate).find((visit) => others.some((other) => compatibleIds(visit, other)));
        if (!a) continue;
        const b = [...others].sort(byDate).find((other) => compatibleIds(a, other))!;
        const key = pairKey(a, b);
        const previous = pairs.get(key);
        if (!previous || byDate(a, previous[0]) < 0 ||
          (byDate(a, previous[0]) === 0 && byDate(b, previous[1]) < 0)) pairs.set(key, [a, b]);
      }
    });
  }

  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet("Duplicate Doctor Visit", { views: [{ state: "frozen", ySplit: 2 }] });
  const labels = ["SR#", "Employee Code", "Name", "Employee Base Town", "Designation", "Team",
    "Doctor ID", "Doctor Name", "Speciality", "Hospital/Clinic Name", "Location ID", "Brick Name",
    "Date", "Time", "", "Employee Code", "Name", "Employee Base Town", "Designation", "Team",
    "Doctor ID", "Date", "Time"];
  sheet.mergeCells(1, 1, 1, labels.length);
  sheet.getCell("A1").value = "Duplicate Doctor Visit";
  yellowHeader(sheet.getRow(1), 1);
  sheet.getCell("A1").font = { name: "Times New Roman", size: 24, bold: true };
  sheet.getRow(1).height = 30;
  yellowHeader(sheet.addRow(labels), labels.length, 15);
  sheet.getRow(2).height = 30;
  const widths = [7, 15, 24, 19, 14, 14, 18, 26, 20, 30, 14, 20, 14, 12, 4, 15, 24, 19, 14, 14, 18, 14, 12];
  widths.forEach((width, index) => { sheet.getColumn(index + 1).width = width; });
  function qualifies(a: Visit, b: Visit) {
    return normalize(a.employee) !== normalize(b.employee) &&
      normalize(a.designation) === "mio" && normalize(b.designation) === "mio" &&
      normalize(a.doctor) === normalize(b.doctor) && normalize(a.specialty) === normalize(b.specialty) &&
      normalize(a.hospital) === normalize(b.hospital) && normalize(a.location) === normalize(b.location) &&
      (!sameDay || a.day === b.day) && compatibleIds(a, b);
  }
  const expected = new Set<string>();
  // Start from each doctor's name and check every candidate visit pair directly.
  for (const visits of groupBy(eligible, (visit) => normalize(visit.doctor)).values()) {
    visits.forEach((a, index) => {
      for (let other = index + 1; other < visits.length; other++) {
        const b = visits[other];
        if (qualifies(a, b)) expected.add(pairKey(a, b));
      }
    });
  }
  const missed = [...expected].filter((key) => !pairs.has(key)).length;
  let baseTownDifferences = 0;
  let brickDifferences = 0;
  const employeeCells = (visit: Visit) =>
    [visit.employee, visit.name, visit.baseTown, visit.designation, visit.team, visit.doctorId];
  const ordered = [...pairs].sort(([, [a, b]], [, [otherA, otherB]]) =>
    normalize(a.employee).localeCompare(normalize(otherA.employee)) ||
    normalize(b.employee).localeCompare(normalize(otherB.employee)));
  const checks: { row: number; key: string; a: Visit; b: Visit }[] = [];
  const merges: { start: number; end: number; firstColumn: number; lastColumn: number }[] = [];
  const serials: { row: number; serial: number }[] = [];
  let serial = 0;
  function mergeEmployee(start: number, end: number, firstColumn: number, lastColumn: number) {
    if (start === end) return;
    merges.push({ start, end, firstColumn, lastColumn });
    for (let column = firstColumn; column <= lastColumn; column++) {
      sheet.getCell(start, column).alignment = { vertical: "middle" };
      sheet.mergeCells(start, column, end, column);
    }
  }
  for (const left of groupBy(ordered, ([, [visit]]) => normalize(visit.employee)).values()) {
    const leftStart = sheet.rowCount + 1;
    serials.push({ row: leftStart, serial: ++serial });
    for (const right of groupBy(left, ([, [, visit]]) => normalize(visit.employee)).values()) {
      const rightStart = sheet.rowCount + 1;
      for (const [key, [a, b]] of right) {
        const row = sheet.addRow([serial, ...employeeCells(a), a.doctor, a.specialty, a.hospital,
          a.location, a.brick, displayDate(a.day), a.time, null, ...employeeCells(b), displayDate(b.day), b.time]);
        checks.push({ row: row.number, key, a, b });
        if (normalize(a.baseTown) !== normalize(b.baseTown)) baseTownDifferences++;
        if (normalize(a.brick) !== normalize(b.brick)) brickDifferences++;
      }
      mergeEmployee(rightStart, sheet.rowCount, 16, 20);
    }
    mergeEmployee(leftStart, sheet.rowCount, 1, 6);
  }
  const summary = [
    `Call Log rows: ${calls.length} | MIO rows: ${mio.length} | Eligible visits: ${eligible.length} | Duplicate pairs: ${pairs.size}`,
    `${checks.length} rows checked, 0 violations | ${missed} valid pairs missed`,
    sample ? "Apply Sample Filter: applied" : "Apply Sample Filter: skipped (no sample)",
    `Base Town differences: ${baseTownDifferences} | Brick Name differences: ${brickDifferences}`,
  ];
  const verification = book.addWorksheet("Verification");
  verification.getColumn(1).width = 100;
  summary.forEach((line) => verification.addRow([line]));
  const buffer = await book.xlsx.writeBuffer();
  const exported = (await load(buffer)).getWorksheet(sheet.name)!;
  let violations = 0;
  for (const { row, key, a, b } of checks) {
    const output = exported.getRow(row);
    const left = normalize(output.getCell(2).text);
    const right = normalize(output.getCell(16).text);
    if (!qualifies(a, b) || !allowed(a) || !allowed(b) || !expected.has(key) ||
      left === right || left !== normalize(a.employee) || right !== normalize(b.employee) ||
      [5, 19].some((col) => normalize(output.getCell(col).text) !== "mio") ||
      [8, 9, 10, 11].some((col, index) => normalize(output.getCell(col).text) !== identity(b)[index])) violations++;
  }
  for (const { start, end, firstColumn, lastColumn } of merges) {
    for (let col = firstColumn; col <= lastColumn; col++) {
      for (let row = start + 1; row <= end; row++) {
        if (exported.getCell(row, col).master.address !== exported.getCell(start, col).address) violations++;
      }
    }
  }
  violations += serials.filter(({ row, serial: value }) => exported.getCell(row, 1).value !== value).length;
  if (violations || missed) throw new Error(`Verification failed: ${violations} violations and ${missed} missed pairs.`);
  return { buffer, summary };
}

export async function doctorFrequency(
  input: ArrayBuffer | ArrayBuffer[],
  sample: ArrayBuffer,
  gap: number | null = null,
  allowedVisits: number | null = null,
  employee = "",
) {
  if (![gap, allowedVisits].every((value) =>
    value === null || (Number.isInteger(value) && value >= 1 && value <= 15))) {
    throw new Error("Gap and Allowed Visits must be whole numbers from 1 to 15.");
  }
  const files = Array.isArray(input) ? input : [input];
  if (!files.length) throw new Error("Upload at least one Call Log Excel file.");
  const calls: Visit[] = [];
  const previousCallIds = new Set<string>();
  for (const [index, file] of files.entries()) {
    let visits: Visit[];
    try {
      visits = await readCalls(file);
    } catch (error) {
      if (files.length === 1 || !(error instanceof Error)) throw error;
      throw new Error(`Call Log file ${index + 1}: ${error.message}`);
    }
    const eligible = visits.filter((visit) =>
      happened(visit) && faceToFace(visit) && usable(visit.doctorId) && Number.isFinite(visit.day));
    for (const visit of eligible) {
      if (!visit.callId || !previousCallIds.has(visit.callId)) calls.push(visit);
    }
    for (const visit of eligible) if (visit.callId) previousCallIds.add(visit.callId);
  }
  const visitLimit = allowedVisits ?? DEFAULT_ALLOWED_DOCTOR_VISITS;
  const includeGroup = (count: number, hasDuplicate: boolean) =>
    count > visitLimit || (allowedVisits !== null && hasDuplicate);
  const book = await load(sample);
  const requested = normalize(employee);
  const roster: { sheet: ExcelJS.Worksheet; row: number; code: string; name: string }[] = [];
  for (const sheet of [...book.worksheets]) {
    const columns = headers(sheet.getRow(2));
    const code = columns.get("employee code");
    const name = columns.get("name");
    if (!code || !name) continue;
    sheet.eachRow((row, index) => {
      if (index <= 2) return;
      const id = clean(row.getCell(code).text);
      const fullName = clean(row.getCell(name).text);
      if (id || fullName) roster.push({ sheet, row: index, code: id, name: fullName });
    });
  }
  if (!roster.length) throw new Error("The sample must have Employee Code and Name headings in row 2.");
  const rosterByCode = groupBy(roster.filter((entry) => entry.code), (entry) => normalize(entry.code));
  const rosterByName = groupBy(roster.filter((entry) => entry.name), (entry) => normalize(entry.name));
  const employeeKey = (entry: typeof roster[number]) => entry.code
    ? tuple("code", normalize(entry.code))
    : tuple("name", normalize(entry.name));
  const firstRosterEntry = groupBy(roster, employeeKey);
  const matched = new Map<typeof roster[number], Visit[]>();
  for (const visit of calls) {
    const matches = rosterByCode.get(normalize(visit.employee));
    const fallback = rosterByName.get(normalize(visit.name));
    const entry = matches?.length === 1 ? matches[0] : matches?.length
      ? matches.find((item) => normalize(item.name) === normalize(visit.name))
      : fallback?.length === 1 ? fallback[0] : undefined;
    if (!entry || (requested && requested !== normalize(entry.code))) continue;
    const canonical = firstRosterEntry.get(employeeKey(entry))![0];
    const visits = matched.get(canonical) ?? [];
    visits.push(visit);
    matched.set(canonical, visits);
  }
  if (!matched.size) throw new Error("No eligible visits matched the employee roster.");
  const employees = roster.filter((entry) => matched.has(entry)).map((entry) => ({
    ...entry,
    groups: [...groupBy(matched.get(entry)!, (visit) =>
      tuple(displayDate(visit.day).slice(0, 7), normalize(visit.doctorId))).values()]
      .map((visits) => {
        visits.sort((a, b) => a.day - b.day ||
          (visitTimeOffset(a.time) ?? DAY) - (visitTimeOffset(b.time) ?? DAY));
        return { visits, duplicates: frequencyDuplicates(visits) };
      })
      .filter(({ visits, duplicates }) => includeGroup(visits.length, duplicates.some(Boolean))),
  }));
  const maxVisitDates = employees.reduce((max, entry) =>
    entry.groups.reduce((count, group) => Math.max(count, group.visits.length), max), 0);
  const lastFrequencyColumn = FIRST_FREQUENCY_DATE_COLUMN - 1 + maxVisitDates;
  const distinct = (values: string[]) => [...new Set(values.filter(usable))].join(" / ");
  const visitStatus = (visit: Visit) => normalize(visit.status);
  const statusLabel = (value: string) => value ? value[0].toUpperCase() + value.slice(1) : "Unknown";
  const statusSummary = (visits: Visit[]) => [...groupBy(visits, visitStatus)]
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([status, items]) => `${statusLabel(status)}: ${items.length}`).join(" / ");

  const report = new ExcelJS.Workbook();
  const doctorMonthKey = (employee: string, visit: Visit) =>
    tuple(employee, normalize(visit.doctorId), displayDate(visit.day).slice(0, 7));
  const expectedGroups = new Map<string, { count: number; shifts: Set<string>; hasDuplicate: boolean }>();
  for (const [entry, visits] of matched) {
    for (const visit of visits) {
      const key = doctorMonthKey(employeeKey(entry), visit);
      let group = expectedGroups.get(key);
      if (!group) {
        group = { count: 0, shifts: new Set(), hasDuplicate: false };
        expectedGroups.set(key, group);
      }
      group.count++;
      const shift = frequencyShiftKey(visit);
      if (shift !== null) {
        if (group.shifts.has(shift)) group.hasDuplicate = true;
        group.shifts.add(shift);
      }
    }
  }
  const checks: { sheet: string; row: number; employee: string; visits: Visit[]; duplicates: boolean[] }[] = [];
  const blocks: { sheet: string; start: number; end: number; serial: number }[] = [];
  let serial = 0;
  for (const data of groupBy(employees, (entry) => entry.sheet.name).values()) {
    const source = data[0].sheet;
    const sheet = report.addWorksheet(source.name, { views: [{ state: "frozen", ySplit: 2 }] });
    sheet.mergeCells(1, 1, 1, lastFrequencyColumn);
    const title = sheet.getCell("A1");
    title.value = source.getCell("A1").text || source.name;
    yellowHeader(sheet.getRow(1), 1);
    title.font = { name: "Times New Roman", size: 36, bold: true };
    sheet.getRow(1).height = 50;
    const extra = ["Doctor Code", "Doctor Name", "Hospital Name", "Location ID", "Speciality",
      "Planned/Unplanned", "Total Visits",
      ...Array.from({ length: maxVisitDates }, (_, index) => `Visit ${index + 1} Date`)];
    const sampleLabels = ["SR#", "Region", "Employee Code", "Name", "City", "Designation"];
    sheet.addRow([...sampleLabels, ...extra]);
    yellowHeader(sheet.getRow(2), sampleLabels.length + extra.length);
    sheet.getRow(2).height = 24;
    for (let col = 1; col <= 6; col++) {
      sheet.getColumn(col).width = source.getColumn(col).width;
    }
    extra.forEach((_, index) => {
      sheet.getColumn(index + 7).width = [18, 29, 39, 19, 24, 29, 15][index] ?? 31;
    });
    for (const entry of data) {
      if (!entry.groups.length) continue;
      const start = sheet.rowCount + 1;
      const end = start + entry.groups.length - 1;
      serial++;
      blocks.push({ sheet: sheet.name, start, end, serial });
      for (const { visits, duplicates } of entry.groups) {
        const row = sheet.addRow([]);
        const first = visits[0];
        const values = [first.doctorId, first.doctor, distinct(visits.map((visit) => visit.hospital)),
          distinct(visits.map((visit) => visit.location)), distinct(visits.map((visit) => visit.specialty)),
          statusSummary(visits), visits.length];
        values.forEach((value, index) => { row.getCell(index + 7).value = value; });
        visits.forEach((visit, index) => {
          const cell = row.getCell(index + FIRST_FREQUENCY_DATE_COLUMN);
          const duplicate = duplicates[index];
          cell.value = new Date(visit.day * DAY);
          cell.numFmt = duplicate ? DUPLICATE_VISIT_DATE_FORMAT : FREQUENCY_DATE_FORMAT;
          const daysSincePrevious = visit.day - (visits[index - 1]?.day ?? -Infinity);
          if (duplicate) {
            fill(cell, "FFFFC7CE");
            cell.font = VISIT_HIGHLIGHT_FONT;
          } else if (gap !== null && daysSincePrevious > 0 && daysSincePrevious < gap) {
            fill(cell, "FFFFF2CC");
          }
        });
        checks.push({ sheet: sheet.name, row: row.number, employee: employeeKey(entry), visits, duplicates });
      }
      for (let col = 1; col <= 6; col++) {
        const original = source.getRow(entry.row).getCell(col);
        const cell = sheet.getRow(start).getCell(col);
        cell.value = col === 1 ? serial : original.master.value;
        cell.style = {
          ...original.style, fill: undefined, alignment: { vertical: "middle", horizontal: "center" },
        };
        if (end > start) sheet.mergeCells(start, col, end, col);
      }
    }
    for (let rowNumber = 3; rowNumber <= sheet.rowCount; rowNumber++) {
      for (let col = 1; col <= lastFrequencyColumn; col++) {
        const cell = sheet.getCell(rowNumber, col);
        cell.style = {
          ...cell.style,
          border: {
            top: BLACK_CELL_EDGE, bottom: BLACK_CELL_EDGE, left: BLACK_CELL_EDGE, right: BLACK_CELL_EDGE,
          },
        };
      }
    }
  }
  const buffer = await report.xlsx.writeBuffer();
  const exported = await load(buffer);
  let violations = 0;
  for (const sheet of exported.worksheets) {
    const title = sheet.getCell("A1");
    if (sheet.getCell(1, lastFrequencyColumn).master !== title ||
      sheet.getCell(1, lastFrequencyColumn + 1).isMerged) violations++;
  }
  const exportedKeys = new Set<string>();
  for (const check of checks) {
    const row = exported.getWorksheet(check.sheet)!.getRow(check.row);
    const count = row.getCell(13).value;
    const counts = new Map<string, number>();
    for (const visit of check.visits) {
      const label = statusLabel(visitStatus(visit));
      counts.set(label, (counts.get(label) ?? 0) + 1);
    }
    const statuses = row.getCell(12).text.split(" / ");
    const validStatuses = statuses.length === counts.size &&
      [...counts].every(([label, total]) => statuses.includes(`${label}: ${total}`));
    const validDates = Array.from({ length: maxVisitDates }, (_, index) => {
      const cell = row.getCell(index + FIRST_FREQUENCY_DATE_COLUMN);
      const value = cell.value;
      const visit = check.visits[index];
      if (!visit) return value == null;
      const duplicate = check.duplicates[index];
      const cellFill = cell.fill;
      const redFill = cellFill && "fgColor" in cellFill && cellFill.fgColor?.argb === "FFFFC7CE";
      return value instanceof Date && value.getTime() === visit.day * DAY &&
        cell.numFmt === (duplicate ? DUPLICATE_VISIT_DATE_FORMAT : FREQUENCY_DATE_FORMAT) &&
        (cell.font.color?.argb === VISIT_HIGHLIGHT_FONT.color.argb) === duplicate &&
        Boolean(redFill) === duplicate &&
        row.worksheet.getCell(2, cell.col).text === `Visit ${index + 1} Date`;
    }).every(Boolean);
    const key = doctorMonthKey(check.employee, check.visits[0]);
    const expected = expectedGroups.get(key);
    if (!expected || count !== expected.count || count !== check.visits.length ||
      !includeGroup(expected.count, expected.hasDuplicate) ||
      normalize(row.getCell(7).text) !== normalize(check.visits[0].doctorId) ||
      exportedKeys.has(key) || !validStatuses || !validDates) violations++;
    exportedKeys.add(key);
  }
  for (const [key, group] of expectedGroups) {
    if (includeGroup(group.count, group.hasDuplicate) && !exportedKeys.has(key)) violations++;
  }
  for (const block of blocks) {
    const sheet = exported.getWorksheet(block.sheet)!;
    if (sheet.getCell(block.start, 1).value !== block.serial) violations++;
    for (let col = 1; col <= 6; col++) {
      const anchor = sheet.getCell(block.start, col);
      for (let row = block.start + 1; row <= block.end; row++) {
        if (sheet.getCell(row, col).master !== anchor) violations++;
      }
    }
  }
  if (violations) throw new Error(`Doctor Frequency verification failed (${violations} violations).`);
  return { buffer, summary: [
    `${matched.size} matched employee(s) | ${serial} included employee(s) | ${checks.length} doctor-month row(s)`,
    `Call Log files: ${files.length} | Allowed Visits: ${visitLimit}${allowedVisits === null ? " (automatic)" : ""} | Gap (days): ${gap ?? "Off"}`,
    `${checks.length} rows checked, 0 violations`,
  ] };
}
