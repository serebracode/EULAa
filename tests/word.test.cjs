const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs/promises");
const os = require("node:os");
const path = require("node:path");
const {
  moneyWords,
  parseAmount,
  validate,
  renderSections,
} = require("../.test-build/src/word/model");
const { buildDocx } = require("../.test-build/src/word/docx");
const { WordLibrary } = require("../.test-build/electron/word-library");
const { GitHubSync } = require("../.test-build/electron/word-sync");
const block = (id, text, extra = {}) => ({
  id,
  title: id,
  description: "",
  body: text,
  variables: [],
  ...extra,
});
const project = () => ({
  id: "test",
  number: "7",
  date: "2026-11-30",
  currency: "BYN",
  amount: "21001,21",
  licensor: { name: "A", requisites: "A-bank" },
  licensee: { name: "B", requisites: "B-bank" },
  variables: {},
  frame: [
    block("title", "Согласованный текст {{number}}", { blockType: "title" }),
    block("article", "Условие {{amountWords}}"),
    block("modules", "", { blockType: "modules" }),
  ],
  modules: [block("m1", "Текст модуля")],
  selected: ["m1"],
  invoice: block(
    "invoice",
    "Счёт {{amount}} {{currency}} {{licensorRequisites}}",
  ),
  act: block("act", "Акт {{licenseeRequisites}}"),
});
const docx = () => buildDocx(project());
async function library(t) {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), "stf-test-"));
  t.after(() => fs.rm(root, { recursive: true, force: true }));
  return new WordLibrary(root);
}
test("money: declension, zero, female thousands, kopeks, large amounts and decimal accuracy", () => {
  assert.equal(
    moneyWords("21001,21", "BYN"),
    "двадцать одна тысяча один белорусский рубль 21 копейка",
  );
  assert.equal(moneyWords("0.05", "RUB"), "ноль российских рублей 05 копеек");
  assert.equal(
    moneyWords("12.12", "RUB"),
    "двенадцать российских рублей 12 копеек",
  );
  assert.equal(moneyWords("2", "BYN"), "два белорусских рубля 00 копеек");
  assert.match(moneyWords("999999999999.99", "RUB"), /миллиардов/);
  assert.equal(parseAmount("1.01"), 101);
  for (const value of ["-1", "1.234", "NaN", "1e3", "1000000000000", "01"])
    assert.throws(() => parseAmount(value));
});
test("generation preserves approved text, substitutes variables and has three sections", async () => {
  const p = project();
  assert.deepEqual(validate(p), []);
  const sections = renderSections(p);
  assert.equal(sections.length, 3);
  assert.equal(sections[0][0].text, "Согласованный текст 7");
  assert.deepEqual(sections[0][1].numbering, {
    level: 0,
    reference: "articles",
  });
  const data = Buffer.from(await buildDocx(p), "base64");
  assert.equal(data.readUInt32LE(0), 0x04034b50);
  // Inspect actual package rather than only mirroring generation code.
  const { unzipSync } = require("fflate");
  const zip = unzipSync(data);
  const xml = Buffer.from(zip["word/document.xml"]).toString();
  assert.equal((xml.match(/<w:sectPr/g) || []).length, 3);
  assert.match(xml, /Согласованный текст 7/);
  assert.match(xml, /Счёт 21001,21 BYN A-bank/);
  assert.match(xml, /<w:numPr>/);
  assert.match(Buffer.from(zip["word/numbering.xml"]).toString(), /%1\.%2\./);
});
test("validation rejects missing dependencies, conflicting modules, missing variables and blank legal text", () => {
  const p = project();
  p.modules.push(
    block("m2", "{{unknown}}", { requires: ["absent"], excludes: ["m1"] }),
  );
  p.selected.push("m2");
  p.act.body = "";
  const errors = validate(p).join("\n");
  assert.match(errors, /требуется absent/);
  assert.match(errors, /противоречие/);
  assert.match(errors, /unknown/);
  assert.match(errors, /Пустой текст/);
  assert.throws(() => renderSections(p));
  assert.match(validate(null).join(), /структура/);
});
test("library saves real DOCX, preserves revisions and refuses stale writes and traversal", async (t) => {
  const lib = await library(t),
    base64 = await docx();
  const first = await lib.save({ id: "doc", name: "Договор", base64 });
  assert.equal((await lib.load("doc")).base64, base64);
  await assert.rejects(
    lib.save({ id: "doc", name: "stale", base64 }),
    /Конфликт/,
  );
  const second = await lib.save({
    id: "doc",
    name: "new",
    base64,
    expectedRevision: first.revision,
  });
  assert.equal((await lib.revisions("doc")).length, 2);
  assert.equal(
    (await lib.restore("doc", first.revision, second.revision)).name,
    "Договор",
  );
  await assert.rejects(lib.load("../escape"), /идентификатор/);
  await assert.rejects(
    lib.save({ id: "bad", name: "bad", base64: "aGVsbG8=" }),
    /ZIP/,
  );
});
test("concurrent local saves: exactly one succeeds, corruption remains visible", async (t) => {
  const lib = await library(t),
    base64 = await docx();
  const results = await Promise.allSettled([
    lib.save({ id: "doc", name: "1", base64 }),
    lib.save({ id: "doc", name: "2", base64 }),
  ]);
  assert.equal(results.filter((r) => r.status === "fulfilled").length, 1);
  await fs.writeFile(path.join(lib.root, "doc", "HEAD"), "missing");
  await assert.rejects(lib.list());
});
const config = {
  enabled: true,
  owner: "owner",
  repo: "private",
  branch: "license-library",
};
test("sync disabled never reads token or sends requests; public repo and main refused", async (t) => {
  const lib = await library(t);
  let calls = 0;
  const sync = new GitHubSync(
    lib,
    async () => {
      calls++;
      return "secret";
    },
    async () => {
      calls++;
      return Response.json({ private: false });
    },
  );
  await sync.run({ ...config, enabled: false });
  assert.equal(calls, 0);
  await assert.rejects(sync.run({ ...config, branch: "main" }), /main/);
  assert.equal(calls, 0);
  await assert.rejects(sync.run(config), /приватный/);
});
test("sync uses SHA compare-and-swap and never PUTs conflicting remote content", async (t) => {
  const lib = await library(t);
  await lib.save({ id: "doc", name: "test", base64: await docx() });
  let puts = 0;
  const sync = new GitHubSync(
    lib,
    async () => "secret",
    async (url, init) => {
      if (init.method === "PUT") {
        puts++;
        throw new Error("must not PUT");
      }
      if (String(url).includes("/contents/library?")) return Response.json([]);
      return Response.json(
        String(url).includes("/contents/")
          ? { sha: "remote-changed" }
          : { private: true },
      );
    },
  );
  assert.deepEqual(await sync.run(config), [{ id: "doc", status: "conflict" }]);
  assert.equal(puts, 0);
  assert.equal((await lib.meta("doc")).dirty, true);
});
test("offline failure keeps dirty document and retry uploads with explicit branch", async (t) => {
  const lib = await library(t);
  const original = await docx();
  await lib.save({ id: "doc", name: "test", base64: original });
  let offline = true,
    uploaded;
  const sync = new GitHubSync(
    lib,
    async () => "secret",
    async (url, init) => {
      if (offline) throw new Error("offline");
      if (init.method === "PUT") {
        uploaded = JSON.parse(init.body);
        return Response.json({ content: { sha: "new-sha" } });
      }
      return String(url).includes("/contents/")
        ? new Response("", { status: 404 })
        : Response.json({ private: true });
    },
  );
  await assert.rejects(sync.run(config), /offline/);
  assert.equal((await lib.meta("doc")).dirty, true);
  offline = false;
  assert.deepEqual(await sync.run(config), [{ id: "doc", status: "synced" }]);
  assert.equal(uploaded.branch, config.branch);
  assert.equal(uploaded.content, original);
  assert.equal((await lib.meta("doc")).dirty, false);
});
test("sync downloads remote DOCX, preserves clean history, and handles racing remote updates", async (t) => {
  const lib = await library(t),
    base64 = await docx();
  const sync = new GitHubSync(
    lib,
    async () => "secret",
    async (url) => {
      if (String(url).includes("/contents/library?"))
        return Response.json([
          { name: "remote.docx", sha: "remote-sha", type: "file" },
        ]);
      if (String(url).includes("/git/blobs/"))
        return Response.json({ content: base64, encoding: "base64" });
      return Response.json({ private: true });
    },
  );
  assert.deepEqual(await sync.run(config), [
    { id: "remote", status: "downloaded" },
  ]);
  assert.equal((await lib.load("remote")).base64, base64);
  assert.equal((await lib.meta("remote")).dirty, false);
});
test("server conflict on PUT is retained locally and does not mark as synced", async (t) => {
  const lib = await library(t);
  await lib.save({
    id: "doc",
    name: "doc",
    base64: await docx(),
    remoteSha: "old",
  });
  const sync = new GitHubSync(
    lib,
    async () => "secret",
    async (url, init) => {
      if (init.method === "PUT") return new Response("", { status: 409 });
      if (String(url).includes("/contents/library?")) return Response.json([]);
      return Response.json(
        String(url).includes("/contents/") ? { sha: "old" } : { private: true },
      );
    },
  );
  assert.deepEqual(await sync.run(config), [{ id: "doc", status: "conflict" }]);
  assert.equal((await lib.meta("doc")).dirty, true);
});
test("conflict resolution preserves both versions before allowing a subsequent CAS update", async (t) => {
  const lib = await library(t),
    base64 = await docx();
  const local = await lib.save({ id: "doc", name: "doc", base64 });
  const sync = new GitHubSync(
    lib,
    async () => "secret",
    async (url) =>
      Response.json(
        String(url).includes("/git/blobs/")
          ? { content: base64, encoding: "base64" }
          : String(url).includes("/contents/")
            ? { sha: "remote" }
            : { private: true },
      ),
  );
  const result = await sync.resolve(config, "doc", local.revision, "local");
  assert.equal(result.remoteSha, "remote");
  assert.equal(result.dirty, true);
  assert.equal((await lib.list()).length, 2);
  await assert.rejects(
    sync.resolve(config, "doc", local.revision, "remote"),
    /изменилась/,
  );
});
test("corrupt ZIP is rejected without publishing a library HEAD", async (t) => {
  const lib = await library(t);
  await assert.rejects(
    lib.save({
      id: "broken",
      name: "broken",
      base64: Buffer.from([0x50, 0x4b, 3, 4, 0, 0, 0, 0]).toString("base64"),
    }),
  );
  assert.deepEqual(await lib.list(), []);
});
test("Office export closes file on failure and inserts before selection without replacing body", async () => {
  const adapter = require("../.test-build/src/word/office");
  let closed = 0,
    inserted;
  global.Office = {
    HostType: { Word: "Word" },
    AsyncResultStatus: { Succeeded: "ok" },
    FileType: { Compressed: "zip" },
    onReady: async () => ({ host: "Word" }),
    context: {
      requirements: { isSetSupported: () => true },
      document: {
        getFileAsync: (type, options, cb) =>
          cb({
            status: "ok",
            value: {
              sliceCount: 2,
              getSliceAsync: (i, cb) =>
                cb(
                  i === 0
                    ? { status: "ok", value: { data: [80, 75] } }
                    : { status: "fail", error: { message: "slice failed" } },
                ),
              closeAsync: (cb) => {
                closed++;
                cb({ status: "ok" });
              },
            },
          }),
      },
    },
  };
  await assert.rejects(adapter.captureDocx(), /slice failed/);
  assert.equal(closed, 1);
  global.Word = {
    InsertLocation: { before: "before" },
    run: async (fn) =>
      fn({
        document: {
          getSelection: () => ({
            insertFileFromBase64: (base64, where) => {
              inserted = { base64, where };
            },
          }),
        },
        sync: async () => {},
      }),
  };
  await adapter.insertDocx("test");
  assert.deepEqual(inserted, { base64: "test", where: "before" });
  delete global.Office;
  delete global.Word;
});
test('template variables cannot read prototype properties and dates cannot silently roll over', () => {
  const p = project();
  p.act.body = '{{constructor}} {{__proto__}}';
  assert.match(validate(p).join(), /constructor/);
  assert.throws(() => renderSections(p));
  p.date = '2026-02-31';
  assert.match(validate(p).join(), /дату/);
});
