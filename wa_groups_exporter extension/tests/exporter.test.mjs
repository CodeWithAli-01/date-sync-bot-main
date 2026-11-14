import test from "node:test";
import fs from "node:fs";
import vm from "node:vm";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
const root = new URL("../", import.meta.url);
const bridge = fs.readFileSync(new URL("page-bridge.js", root), "utf8");
const background = fs.readFileSync(new URL("background.js", root), "utf8");
const writer = fs.readFileSync(new URL("xlsx.js", root), "utf8");
const ORIGIN = "https://web.whatsapp.com",
  GROUP = "1203634@g.us";
const from = "2026-11-13",
  to = from;
const timestamp = (date = "2026-11-13T10:00:00+05:00") => Date.parse(date) / 1000;
const msg = (id, type = "image", extra = {}) => ({
  id: { _serialized: id },
  t: timestamp(),
  type,
  from: { _serialized: GROUP },
  author: { _serialized: "923001234567@c.us" },
  ...extra,
});
async function request(messages, history = [], opts = {}) {
  let listener,
    response,
    calls = 0;
  const chat = { id: { _serialized: GROUP }, name: "3885 - Test", msgs: { models: messages } };
  const contacts = opts.contacts ?? [
    { id: { _serialized: "923001234567@c.us" }, name: "Actual Alice", pushname: "Alice Display" },
  ];
  const store = { Chat: { models: [chat] }, Contact: { models: contacts } };
  const win = {
    require: (name) => {
      if (name === "WAWebCollections") return store;
      if (name === "WAWebChatLoadMessages" && opts.loader !== false)
        return {
          loadEarlierMsgs: async () => {
            calls++;
            return opts.customLoader ? opts.customLoader(chat) : (history.shift() ?? []);
          },
        };
      throw Error("Unavailable");
    },
    addEventListener: (type, fn) => {
      listener = fn;
    },
    postMessage: (r) => {
      response = r;
    },
  };
  const ctx = vm.createContext({
    window: win,
    location: { origin: ORIGIN },
    document: { getElementById: () => ({}) },
    console,
    Map,
    Set,
    WeakSet,
    Date,
  });
  vm.runInContext(fs.readFileSync(new URL('media-identity.js',root),'utf8'),ctx);
  vm.runInContext(bridge, ctx);
  await listener({
    source: win,
    origin: ORIGIN,
    data: {
      channel: "WA_GROUP_XLSX_V11",
      kind: "request",
      id: "t1",
      action: "EXPORT",
      args: {
        id: GROUP,
        from,
        to,
        types: { image: true, location: !!opts.location, text: !!opts.text },
      },
    },
  });
  assert(response?.ok, JSON.stringify(response));
  return { ...response, calls };
}
async function xlsx(rows, profile = {}) {
  let listener, download;
  const ctx = vm.createContext({
    Blob,
    TextEncoder,
    Uint8Array,
    btoa,
    console,
    chrome: {
      runtime: {
        onMessage: {
          addListener: (fn) => {
            listener = fn;
          },
        },
      },
      storage: {
        local: {
          get: async () => ({ wa_group_xlsx_v11: { profiles: { "3885 - Test": profile } } }),
        },
      },
      downloads: {
        download: async (value) => {
          download = value;
          return 1;
        },
      },
    },
    importScripts: (file) => vm.runInContext(fs.readFileSync(new URL(file, root), 'utf8'), ctx),
  });
  vm.runInContext(background, ctx);
  const reply = await new Promise((resolve) =>
    listener({ type: "CREATE_XLSX", name: "3885 - Test", complete: true, rows, rawArchive: true }, {}, resolve),
  );
  assert(reply.ok, JSON.stringify(reply));
  const bytes = Buffer.from(download.url.split(",")[1], "base64");
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes);
  return { reply, wb, download, bytes };
}
const run = test;
await run('Bridge reads native pairedMediaType including model attributes without inferring from invis or size',async()=>{
 const result=await request([
   msg('parent','image',{pairedMediaType:'SD_IMAGE_PARENT',invis:true}),
   msg('child','image',{attributes:{pairedMediaType:'HD_IMAGE_CHILD'},invis:true}),
   msg('ordinary','image',{width:2160,height:3840,invis:true}),
 ]);
 assert.equal(result.mediaProtocolVersion,1);
 assert.deepEqual(Array.from(result.rows,r=>r.mediaIdentity),['sd-image-parent','hd-image-child','unknown']);
});
await run(
  "15 distinct image IDs remain 15; exact cloned IDs deduplicate; same-second IDs are not collapsed",
  async () => {
    const unique = Array.from({ length: 15 }, (_, i) => msg("message_" + i));
    const repeated = unique.slice(0, 5).map((m) => structuredClone(m));
    const result = await request([
      ...unique,
      ...repeated,
      msg("before", "image", { t: timestamp("2026-11-12T23:59:00+05:00") }),
      msg("txt", "chat", { body: "image please" }),
      msg("loc", "location"),
    ]);
    assert.equal(result.rows.length, 15);
    assert.equal(result.identityAudit.uniqueMessageIds, 15);
    assert.equal(result.identityAudit.repeatedMessageIds, 5);
    assert(result.rows.every((r) => r.type === "image"));
    assert.equal(result.complete, true);
    const out = await xlsx(result.rows);
    assert.equal(out.wb.worksheets.length, 1);
    assert.equal(out.wb.worksheets[0].name, "sheet1");
    assert.equal(out.wb.worksheets[0].rowCount, 16);
    assert.equal(out.wb.worksheets[0].getCell("G2").text, "\u3010IMAGE\u3011");
  },
);
await run("cached and historical repeated IDs yield one row per exact ID", async () => {
  const a = msg("A"),
    b = msg("B"),
    c = msg("C", "image", { t: timestamp("2026-11-13T09:00:00+05:00") });
  const result = await request(
    [a, b],
    [
      [structuredClone(a), c],
      [msg("older", "image", { t: timestamp("2026-11-12T23:00:00+05:00") })],
    ],
  );
  assert.equal(result.rows.length, 3);
  assert.equal(result.identityAudit.repeatedMessageIds >= 1, true);
  assert.equal(result.complete, true);
});
await run(
  "missing-ID records are retained and flagged; repeated same object is skipped",
  async () => {
    const a = msg("A");
    delete a.id;
    const clone = structuredClone(a);
    const result = await request([a, a, clone], [], { loader: false });
    assert.equal(result.rows.length, 2);
    assert.equal(result.identityAudit.missingMessageIds, 2);
    assert.equal(result.complete, false);
  },
);
await run(
  "LID sender has no fabricated phone; profile cannot overwrite unrelated participant",
  async () => {
    const rows = (
      await request([
        msg("lid", "image", { author: { _serialized: "123456789012345@lid" } }),
        msg("normal"),
        msg("before", "image", { t: timestamp("2026-11-12T23:59:00+05:00") }),
      ])
    ).rows;
    const out = await xlsx(rows, {
      phone: "+923009999999",
      formatted: "WRONG employee",
      display: "WRONG display",
      country: "WRONG country",
    });
    const sheet = out.wb.worksheets[0];
    const values = [sheet.getRow(2), sheet.getRow(3)].map((r) => r.values);
    const lid = values.find((v) => v[8] === "lid"),
      actual = values.find((v) => v[8] === "normal");
    assert.equal(lid[2] ?? "", "");
    assert.equal(lid[3] ?? "", "");
    assert.equal(actual[2], "+923001234567");
    assert.equal(actual[3], "Actual Alice");
    assert.equal(actual[4], "Alice Display");
  },
);
await run(
  "verified profile phone can fill missing sender name without replacing existing contact name",
  async () => {
    const result = await request([
      msg("named"),
      msg("before", "image", { t: timestamp("2026-11-12T23:59:00+05:00") }),
    ]);
    const out = await xlsx(result.rows, {
      phone: "923001234567",
      formatted: "Profile name",
      display: "Profile display",
    });
    assert.equal(out.wb.worksheets[0].getCell("C2").text, "Actual Alice");
    const blank = await xlsx([{ ...result.rows[0], formatted: "", display: "" }], {
      phone: "+92 300 1234567",
      formatted: "Profile name",
      display: "Profile display",
    });
    assert.equal(blank.wb.worksheets[0].getCell("C2").text, "Profile name");
  },
);
await run(
  "history unavailable is marked incomplete, never presented as verified complete",
  async () => {
    const result = await request([msg("A")], [], { loader: false });
    assert.equal(result.complete, false);
    assert.match(result.reason, /loader unavailable/);
    assert.equal(result.rows.length, 1);
  },
);
await run(
  "XLSX text remains literal and exact eight-column schema survives special characters",
  async () => {
    const out = await xlsx([
      {
        id: "id_1",
        dateTime: "2026-11-13 10:00:00",
        type: "text",
        body: '=HYPERLINK("x") & <test>',
        phone: "",
        formatted: "Name <A> & B",
        display: 'quote " name',
      },
    ]);
    const s = out.wb.worksheets[0];
    assert.equal(s.columnCount, 8);
    assert.deepEqual(s.getRow(1).values.slice(1), [
      "Country",
      "Phone Number",
      "Formatted Name",
      "Display Name",
      "Message Time",
      "Message Type",
      "Message Body",
      "Message Id",
    ]);
    assert.equal(s.getCell("G2").type, ExcelJS.ValueType.String);
    assert.equal(s.getCell("G2").text, '=HYPERLINK("x") & <test>');
    assert.equal(s.getCell("C2").text, "Name <A> & B");
  },
);
await run("unexpected non-array history response cannot prove complete history", async () => {
  const result = await request([msg("new")], [], {
    customLoader: () => ({
      messages: [msg("older", "image", { t: timestamp("2026-11-13T09:00:00+05:00") })],
    }),
  });
  assert.equal(
    result.complete,
    false,
    "Unknown history response shape must be incomplete, not proven empty",
  );
});
await run("XLSX export tolerates XML-illegal control characters in message text", async () => {
  const out = await xlsx([
    {
      id: "control",
      dateTime: "2026-11-13 10:00:00",
      type: "text",
      body: "hello" + String.fromCharCode(1) + "world",
      phone: "",
      formatted: "Control text",
    },
  ]);
  assert.equal(out.wb.worksheets[0].getCell("G2").text, "helloworld");
});

await run("history appended to cache is collected even when loader returns undefined", async () => {
  const result = await request([msg("new")], [], {
    customLoader: (chat) => {
      chat.msgs.models.push(
        msg("cached-old", "image", { t: timestamp("2026-11-13T09:00:00+05:00") }),
        msg("boundary", "image", { t: timestamp("2026-11-12T23:59:00+05:00") }),
      );
      return undefined;
    },
  });
  assert.equal(result.rows.length, 2);
  assert.equal(result.complete, true);
  assert.match(result.reason, /boundary/);
});
await run(
  "XLSX removes disallowed controls while keeping emoji, line breaks and tabs",
  async () => {
    const body =
      "a" +
      String.fromCharCode(0, 1, 11, 12, 31) +
      "b\n\t" +
      String.fromCharCode(65534, 65535) +
      "\u{1f600}";
    const out = await xlsx([
      { id: "unicode", dateTime: "2026-11-13 10:00:00", type: "text", body },
    ]);
    assert.equal(out.wb.worksheets[0].getCell("G2").text, "ab\n\t\u{1f600}");
  },
);
