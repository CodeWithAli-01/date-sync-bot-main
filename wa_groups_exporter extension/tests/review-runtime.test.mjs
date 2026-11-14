import test from "node:test";
import fs from "node:fs";
import vm from "node:vm";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
const root = new URL("../", import.meta.url);
const GROUP = "123456@g.us",
  DAY = "2026-11-13";
const ids = Array.from({ length: 15 }, (_, n) => "false_" + GROUP + "_image" + n + "_sender@lid");
const observation = {
  diagnosticVersion: 2,
  validObservation: true,
  groupId: GROUP,
  selectedDate: DAY,
  cachedImages: 15,
  observedImages: 9,
  records: ids.map((id, n) => ({ id, observedInChat: n < 9 })),
};
const dayRows = [
  ...ids.map((id) => ({
    id,
    type: "image",
    dateTime: DAY + " 10:00:00",
    body: "\u3010IMAGE\u3011",
  })),
  { id: "location", type: "location", dateTime: DAY + " 10:01:00", body: "location" },
];
async function backgroundDownload(patch = {}, options = {}) {
  let listener, download;
  const context = vm.createContext({
    Blob,
    TextEncoder,
    Uint8Array,
    btoa,
    console,
    chrome: {
      runtime: { onMessage: { addListener: (fn) => (listener = fn) } },
      storage: {
        local: {
          get: async () => ({ wa_group_xlsx_v11: { profiles: {}, ...options.state } }),
        },
      },
      downloads: {
        download: async (options) => {
          download = options;
          return 123;
        },
      },
    },
    importScripts: (...names) => {
      for (const name of names) {
        if (name === "verified-photos.js" && options.verifiedPhotos !== undefined) {
          context.WAVerifiedPhotos = structuredClone(options.verifiedPhotos);
        } else vm.runInContext(fs.readFileSync(new URL(name, root), "utf8"), context);
      }
    },
  });
  vm.runInContext(fs.readFileSync(new URL("background.js", root), "utf8"), context);
  const message = {
    type: "CREATE_XLSX",
    name: "Synthetic group",
    rows: dayRows,
    complete: true,
    review: observation,
    groupId: observation.groupId,
    from: observation.selectedDate,
    to: observation.selectedDate,
    ...patch,
  };
  const reply = await new Promise((resolve) => listener(message, {}, resolve));
  let wb = null,
    bytes = null;
  if (download) {
    bytes = Buffer.from(download.url.split(",")[1], "base64");
    wb = new ExcelJS.Workbook();
    await wb.xlsx.load(bytes);
  }
  return { reply, download, wb, bytes };
}
const check = test;
await check('Native protocol exports nine photos across arbitrary groups/ranges without an imported review', async()=>{
  const rows=dayRows.map((r,n)=>({...r,mediaIdentity:r.type==='image'?(n<7?'sd-image-parent':n<9?'unknown':'hd-image-child'):undefined}));
  const out=await backgroundDownload({review:null,groupId:'unseen@g.us',from:'2026-11-01',to:'2026-11-30',mediaProtocolVersion:1,rows},{verifiedPhotos:[]});
  assert.equal(out.reply.ok,true,JSON.stringify(out.reply));
  assert.equal(out.reply.hdChildrenExcluded,6);
  assert.equal(out.reply.photoImages,9);
  assert.match(out.download.filename,/PHOTOS/);
  assert.deepEqual(Array.from({length:10},(_,n)=>out.wb.worksheets[0].getRow(n+2).getCell(8).text),[...ids.slice(0,9),'location']);
});
await check('Native protocol preserves albums, ordinary HD photos and explicit raw children', async()=>{
  const rows=['sd-image-parent','unknown','album-image','hd-image-child'].map((mediaIdentity,n)=>({...dayRows[n],mediaIdentity}));
  const normal=await backgroundDownload({review:null,mediaProtocolVersion:1,rows},{verifiedPhotos:[]});
  assert.equal(normal.reply.photoImages,3);
  const raw=await backgroundDownload({review:null,mediaProtocolVersion:1,rows,rawArchive:true},{verifiedPhotos:[]});
  assert.equal(raw.wb.worksheets[0].rowCount,5);
});
await check('Native protocol rejects conflicting or missing classifications without a download', async()=>{
  for(const mediaIdentity of ['conflicting',undefined]){
    const out=await backgroundDownload({review:null,mediaProtocolVersion:1,rows:[{...dayRows[0],mediaIdentity}]},{verifiedPhotos:[]});
    assert.match(out.reply.error,/metadata missing or conflicting/);
    assert.equal(out.download,undefined);
  }
});
await check(
  "Synthetic 15 images retain exactly9 explicitly observed IDs through Chrome CREATE_XLSX and download bytes",
  async () => {
    const out = await backgroundDownload();
    assert.equal(out.reply.ok, true, JSON.stringify(out.reply));
    assert.equal(out.reply.reviewedImages, 9);
    assert.equal(out.reply.excludedImages, 6);
    assert.match(out.download.filename, /REVIEWED/);
    const sheet = out.wb.worksheets[0],
      exported = [];
    for (let i = 2; i <= sheet.rowCount; i++) {
      const r = sheet.getRow(i);
      if (r.getCell(7).text === "\u3010IMAGE\u3011") exported.push(r.getCell(8).text);
    }
    assert.equal(exported.length, 9);
    assert.deepEqual(
      [...exported].sort(),
      observation.records
        .filter((r) => r.observedInChat)
        .map((r) => r.id)
        .sort(),
    );
    assert.equal(sheet.rowCount, dayRows.length - 6 + 1);
  },
);
await check(
  "Raw mode still exports15 image IDs without pretending observation reviewed them",
  async () => {
    const out = await backgroundDownload({ review: null, rawArchive: true });
    assert.equal(out.reply.ok, true);
    assert.doesNotMatch(out.download.filename, /REVIEWED/);
    assert.match(out.download.filename, /RAW-UNVERIFIED/);
    const sheet = out.wb.worksheets[0];
    let count = 0;
    for (let i = 2; i <= sheet.rowCount; i++)
      if (sheet.getRow(i).getCell(7).text === "\u3010IMAGE\u3011") count++;
    assert.equal(count, 15);
  },
);

await check("Default missing review blocks unverified image download", async () => {
  const out = await backgroundDownload({ review: null }, { verifiedPhotos: [] });
  assert.match(out.reply.error, /not verified/);
  assert.equal(out.download, undefined);
});

await check("Truthy nonboolean raw flags cannot bypass verified default", async () => {
  for (const rawArchive of ["true", 1, {}, []]) {
    const out = await backgroundDownload({ review: null, rawArchive }, { verifiedPhotos: [] });
    assert.match(out.reply.error, /not verified/);
    assert.equal(out.download, undefined);
  }
});

await check("Default worker automatically looks up matching saved observation", async () => {
  const out = await backgroundDownload(
    { review: null },
    { verifiedPhotos: [], state: { photoReview: observation } },
  );
  assert.equal(out.reply.ok, true);
  assert.equal(out.reply.reviewedImages, observation.observedImages);
  assert.equal(out.reply.excludedImages, observation.cachedImages - observation.observedImages);
  assert.match(out.download.filename, /REVIEWED/);
});

await check("Default worker automatically applies exact bundled group/date evidence", async () => {
  const out = await backgroundDownload({ review: null }, { verifiedPhotos: [observation] });
  assert.equal(out.reply.ok, true);
  assert.equal(out.reply.reviewedImages, observation.observedImages);
  assert.match(out.download.filename, /REVIEWED/);
});

await check("Unrelated saved observation cannot authorize an unverified group", async () => {
  const out = await backgroundDownload(
    { review: null, groupId: "other@g.us" },
    { verifiedPhotos: [observation], state: { photoReview: observation } },
  );
  assert.match(out.reply.error, /not verified/);
  assert.equal(out.download, undefined);
});

await check("Review on a different day cannot authorize a new date or range", async () => {
  for (const scope of [
    { from: "2026-11-14", to: "2026-11-14" },
    { from: DAY, to: "2026-11-14" },
  ]) {
    const out = await backgroundDownload(
      { review: null, ...scope },
      { verifiedPhotos: [observation], state: { photoReview: observation } },
    );
    assert.match(out.reply.error, /not verified/);
    assert.equal(out.download, undefined);
  }
});
await check("Date mismatch identifies selected range and available exact review date", async () => {
  const out = await backgroundDownload(
    { review: null, from: '2026-11-01', to: '2026-11-15' },
    { verifiedPhotos: [observation] },
  );
  assert.match(out.reply.error, /2026-11-01 to 2026-11-15/);
  assert.match(out.reply.error, /Available verified date\(s\) for this group: 2026-11-13/);
  assert.match(out.reply.error, /Set both From and To/);
  assert.equal(out.download, undefined);
});
await check("Wronggroup fails closed before chrome.downloads call", async () => {
  const out = await backgroundDownload({ groupId: "wrong@g.us" });
  assert(out.reply.error);
  assert.equal(out.download, undefined);
});
await check("Wrongdate fails closed before chrome.downloads call", async () => {
  const out = await backgroundDownload({ to: "2026-11-14" });
  assert(out.reply.error);
  assert.equal(out.download, undefined);
});
await check("Missing reviewed image fails closed", async () => {
  const out = await backgroundDownload({
    rows: dayRows.filter((r) => r.id !== observation.records[0].id),
  });
  assert(out.reply.error);
  assert.equal(out.download, undefined);
});
await check("Unexpected newimage fails closed instead of borrowing another review", async () => {
  const out = await backgroundDownload({
    rows: [
      ...dayRows,
      {
        id: "false_" + observation.groupId + "_NEW_ID",
        type: "image",
        dateTime: observation.selectedDate + " 10:00:00",
      },
    ],
  });
  assert(out.reply.error);
  assert.equal(out.download, undefined);
});
await check("DuplicateimageIDs fail closed even in reviewed mode", async () => {
  const image = dayRows.find((r) => r.type === "image");
  const out = await backgroundDownload({ rows: [...dayRows, image] });
  assert(out.reply.error);
  assert.equal(out.download, undefined);
});
await check("Tampered observationcount fails closed", async () => {
  const out = await backgroundDownload({ review: { ...observation, observedImages: 8 } });
  assert(out.reply.error);
  assert.equal(out.download, undefined);
});
await check(
  "Synthetic input contains15 unique exactIDs,review contains9acceptedIDs,no minute-based selection",
  async () => {
    const src = dayRows.filter((r) => r.type === "image");
    assert.equal(new Set(src.map((r) => r.id)).size, 15);
    assert.equal(observation.records.filter((r) => r.observedInChat).length, 9);
    assert(src.every((r) => observation.records.some((o) => o.id === r.id)));
  },
);
