// A folder SharePoint refused to create must not leave a link on the record.
// On 2026-11-17 every create answered 403, the pane carried on, and two
// submittals were saved pointing at folders that never existed.
//
//   node --test spFolderRefused.test.mjs
import { strict as assert } from "node:assert";
import test from "node:test";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
function fn(name) {
  const i = src.indexOf("function " + name + "(");
  assert.ok(i > 0, name + " not found in taskpane.js");
  const start = src.lastIndexOf("\n", i) + 1;
  return src.slice(start, src.indexOf("\n}", i) + 2);
}

// The real helpers, with the one Graph call replaced by a scripted answer.
async function load(answer) {
  const calls = [];
  globalThis.__spTest = { answer, calls };
  const code = [
    "const _spFolderKnown = new Map();",
    "function _spFolderKey(d, p) { return d + '|' + String(p).toLowerCase(); }",
    "async function _createSpFolder(driveId, token, parentPath, name) { const p = parentPath + '/' + name; globalThis.__spTest.calls.push(p); return globalThis.__spTest.answer(p); }",
    fn("spFolderNameSafe"), fn("spFolderRefusal"), fn("ensureSpFolder"), fn("ensureSpFolderChain"),
    "export { spFolderNameSafe, spFolderRefusal, ensureSpFolder, ensureSpFolderChain };",
    "// " + Math.random(),
  ].join("\n");
  const m = await import("data:text/javascript;base64," + Buffer.from(code, "utf8").toString("base64"));
  return { ...m, calls };
}

test("a refused create throws, with wording the pane turns into the permission message", async () => {
  const { ensureSpFolderChain } = await load(() => 403);
  await assert.rejects(
    ensureSpFolderChain("d", "t", "P", ["Submittals", "E", "260533-021-0"]),
    /Graph 403/);
});

test("a created or already-present folder returns its path", async () => {
  for (const status of [201, 409, 0]) {
    const { ensureSpFolderChain, calls } = await load(() => status);
    assert.equal(await ensureSpFolderChain("d", "t", "P", ["Submittals", "E", "1"]), "P/Submittals/E/1");
    assert.equal(calls.length, 1, "deepest folder first: one call");
  }
});

test("a missing parent (404) still builds the chain top down", async () => {
  const made = new Set(["P"]);
  const { ensureSpFolderChain } = await load(p => {
    if (!made.has(p.slice(0, p.lastIndexOf("/")))) return 404;
    made.add(p); return 201;
  });
  assert.equal(await ensureSpFolderChain("d", "t", "P", ["RFIs", "M", "RFI-1"]), "P/RFIs/M/RFI-1");
});

test("a project folder that is not there throws instead of returning a path", async () => {
  const { ensureSpFolderChain } = await load(() => 404);
  await assert.rejects(ensureSpFolderChain("d", "t", "Gone", ["RFIs", "M", "RFI-1"]), /not found in SharePoint/);
});

test("a call that never reached SharePoint throws", async () => {
  const { ensureSpFolder } = await load(() => -1);
  await assert.rejects(ensureSpFolder("d", "t", "P", "IN"), /Could not reach SharePoint/);
});

test("a name ending in a full stop or space is trimmed, and the returned path matches", async () => {
  const { spFolderNameSafe, ensureSpFolder, calls } = await load(() => 201);
  assert.equal(spFolderNameSafe("2026-12-14 RFI Forwarded- Test - 1018037."), "2026-12-14 RFI Forwarded- Test - 1018037");
  assert.equal(spFolderNameSafe("name. . "), "name");
  assert.equal(spFolderNameSafe("23.05.29"), "23.05.29");
  assert.equal(spFolderNameSafe("..."), "_");
  assert.equal(await ensureSpFolder("d", "t", "P/IN", "Subject cut."), "P/IN/Subject cut");
  assert.deepEqual(calls, ["P/IN/Subject cut"]);
});

test("the saved email link comes from the folder that was made, not from the typed name", () => {
  assert.match(src, /const spFolderUrl = spLibUrl \+ "\/" \+ targetPath\.split\("\/"\)\.map\(encodeURIComponent\)\.join\("\/"\);/);
});

test("logging a response survives a refused OUT folder, and says so", () => {
  assert.equal(src.split("outFolderError = humanizeError(e);\n        docxUploaded = false;").length - 1, 2);
  assert.equal(src.split('" · ⚠ Not filed to SharePoint: " + outFolderError').length - 1, 2);
});
