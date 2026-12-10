// Attach from SharePoint (compose mode): the pure helpers that decide what the
// list shows and how a file goes into the email.
//
//   node --test spAttach.test.mjs
import { strict as assert } from "node:assert";
import test from "node:test";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
const html = readFileSync(new URL("./taskpane.html", import.meta.url), "utf8");
function fn(name) {
  const i = src.indexOf("function " + name + "(");
  assert.ok(i > 0, name + " not found in taskpane.js");
  return src.slice(i, src.indexOf("\n}", i) + 2);
}
const names = ["spAttachEntries", "spAttachFilter", "spAttachSizeLabel", "spAttachPlan", "spAttachBase64"];
const code = names.map(fn).join("\n") + "\nexport { " + names.join(", ") + " };";
const { spAttachEntries, spAttachFilter, spAttachSizeLabel, spAttachPlan, spAttachBase64 } =
  await import("data:text/javascript;base64," + Buffer.from(code, "utf8").toString("base64"));

const MB = 1024 * 1024;

test("folders come first, names sort the way people read numbers", () => {
  const rows = spAttachEntries([
    { id: "1", name: "M-10.pdf", file: {}, size: 5 },
    { id: "2", name: "M-2.pdf", file: {}, size: 5 },
    { id: "3", name: "Outgoing", folder: { childCount: 3 } },
    { id: "4", name: "emails", folder: {} },
  ]);
  assert.deepEqual(rows.map(r => r.name), ["emails", "Outgoing", "M-2.pdf", "M-10.pdf"]);
  assert.equal(rows[0].isFolder, true);
  assert.equal(rows[2].isFolder, false);
});

test("the PMS sidecar file and anything Graph did not describe are left out", () => {
  const rows = spAttachEntries([
    { id: "1", name: "_pms-metadata.json", file: {} },
    { id: "2", name: "note", package: { type: "oneNote" } },   // neither file nor folder
    { name: "no id.pdf", file: {} },
    null,
    { id: "5", name: "keep.pdf", file: {}, size: 10, webUrl: "https://x/keep.pdf" },
  ]);
  assert.deepEqual(rows.map(r => r.name), ["keep.pdf"]);
  assert.equal(rows[0].webUrl, "https://x/keep.pdf");
  assert.deepEqual(spAttachEntries(null), []);
});

test("the filter needs every word, in any order, ignoring case", () => {
  const rows = spAttachEntries([
    { id: "1", name: "100% CD Mechanical Set.pdf", file: {} },
    { id: "2", name: "100% CD Electrical Set.pdf", file: {} },
    { id: "3", name: "Mechanical narrative.docx", file: {} },
  ]);
  assert.deepEqual(spAttachFilter(rows, "mech set").map(r => r.id), ["1"]);
  assert.deepEqual(spAttachFilter(rows, "  ").length, 3);
  assert.deepEqual(spAttachFilter(rows, "zzz"), []);
});

test("sizes read as B, KB and MB", () => {
  assert.equal(spAttachSizeLabel(0), "0 B");
  assert.equal(spAttachSizeLabel(900), "900 B");
  assert.equal(spAttachSizeLabel(2048), "2 KB");
  assert.equal(spAttachSizeLabel(1.5 * MB), "1.5 MB");
  assert.equal(spAttachSizeLabel(20 * MB), "20 MB");
});

test("a file over the limit becomes a link; otherwise bytes when Outlook can take them", () => {
  assert.equal(spAttachPlan(1 * MB, true, 20 * MB), "base64");
  assert.equal(spAttachPlan(1 * MB, false, 20 * MB), "url");
  assert.equal(spAttachPlan(20 * MB, true, 20 * MB), "base64");
  assert.equal(spAttachPlan(20 * MB + 1, true, 20 * MB), "link");
  assert.equal(spAttachPlan(undefined, true, 20 * MB), "base64");
});

test("base64 matches Node's for bytes that span more than one chunk", () => {
  const bytes = new Uint8Array(100000);
  for (let i = 0; i < bytes.length; i++) bytes[i] = (i * 31 + 7) & 255;
  assert.equal(spAttachBase64(bytes), Buffer.from(bytes).toString("base64"));
  assert.equal(spAttachBase64(new Uint8Array(0)), "");
});

test("the page has every element the code looks up, inside the compose-only section", () => {
  const start = html.indexOf('<div id="quickTemplatesSection"');
  const end = html.indexOf('<div id="accoladeBlock">');
  const section = html.slice(start, end);
  for (const id of ["spAttachSection", "spAttachCrumbs", "spAttachRefresh", "spAttachFilter", "spAttachList", "spAttachStatus"]) {
    assert.ok(section.includes('id="' + id + '"'), id + " missing from the compose section");
    assert.ok(src.includes('"' + id + '"'), id + " not used in taskpane.js");
  }
});
