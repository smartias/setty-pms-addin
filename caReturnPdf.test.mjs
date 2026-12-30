// "Log response" / "Log review" as one PDF (caReturnPdf.js): the order of the
// Graph calls, nothing replaced, and a ticked file that cannot be read stops it.
//
//   node --test caReturnPdf.test.mjs
import { strict as assert } from "node:assert";
import test from "node:test";
import { readFileSync } from "node:fs";

await import("./caReturnPdf.js");
const P = globalThis.CaReturnPdf;
const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");
const html = readFileSync(new URL("./taskpane.html", import.meta.url), "utf8");

const reply = (status, body) => ({ ok: status < 300, status, json: async () => body, arrayBuffer: async () => new Uint8Array([9]).buffer });

function fake({ taken = [] } = {}) {
  const calls = [], seen = {};
  let n = 0;
  return {
    calls, seen,
    D: {
      returnFileName: (item, type, rev) => item.number + " Response" + (rev > 1 ? " -r" + rev : "") + ".docx",
      buildReturnDocx: async input => { seen.form = input; return new Uint8Array([1]); },
    },
    R: { mergePdfs: async (lib, cover, files, opts) => { seen.files = files; seen.opts = opts; return { bytes: new Uint8Array([1, 2, 3]), stamped: !!opts }; } },
    pdfLib: async () => ({}), logo: async () => null, status() {}, getToken: async () => "t", encodePath: p => p,
    fetch: async (url, init = {}) => {
      calls.push((init.method || "GET") + " " + url);
      if (init.method === "PUT") {
        const name = decodeURIComponent(url.split("/OUT/")[1].split(":/")[0]);
        return taken.includes(name) ? reply(409) : reply(201, { id: "id" + ++n, webUrl: "https://sp/" + name });
      }
      return reply(200, {});
    },
  };
}
const input = over => ({
  type: "rfi", item: { number: "RFI-020", response: "Use < 2 in pipe > not larger", assignedTo: ["r1"] },
  project: { teamMembers: [{ id: "r1", name: "Christian" }], proposalEntity: "sai-dc" },
  date: "2026-12-30", me: { name: "Pat", email: "pat@setty.com" },
  staff: [{ email: "PAT@setty.com", title: "CA Coordinator" }],
  driveId: "d", outPath: "Proj/OUT", picks: [], stamp: null, ...over,
});

test("the cover alone: docx up, converted by Word, PDF saved, nothing replaced", async () => {
  const f = fake();
  const out = await P.build(f, input());
  assert.equal(out.fileName, "RFI-020 Response.pdf");
  assert.deepEqual(out.attached, []);
  assert.equal(f.calls.length, 3);
  assert.match(f.calls[0], /^PUT .*Response\.docx:\/content\?@microsoft\.graph\.conflictBehavior=fail$/);
  assert.match(f.calls[1], /^GET .*\/items\/id1\/content\?format=pdf$/);
  assert.match(f.calls[2], /^PUT .*Response\.pdf:\/content\?@microsoft\.graph\.conflictBehavior=fail$/);
  assert.equal(f.seen.form.byTitle, "CA Coordinator");
  assert.equal(f.seen.form.reviewer, "Christian");
  assert.equal(f.seen.form.entity.legalName, "Setty & Associates International, PLLC");
  assert.equal(f.seen.form.item.response, "Use &lt; 2 in pipe &gt; not larger");
});

test("an existing file is kept and the next name taken", async () => {
  const out = await P.build(fake({ taken: ["RFI-020 Response.pdf"] }), input());
  assert.equal(out.fileName, "RFI-020 Response -r2.pdf");
});

test("ticked files go behind in order; a Word one is converted and its copy removed", async () => {
  const f = fake();
  const bytes = async () => new Uint8Array([5]);
  const out = await P.build(f, input({ picks: [{ name: "b.docx", kind: "word", bytes }, { name: "a.pdf", kind: "pdf", bytes }] }));
  assert.deepEqual(out.attached, ["b.docx", "a.pdf"]);
  assert.equal(f.calls.filter(c => c.startsWith("DELETE ")).length, 1);
  assert.match(f.calls.find(c => c.startsWith("DELETE ")), /\/items\/id1$/, "only the copy just made");
  assert.equal(f.seen.opts, undefined, "an RFI is never stamped");
});

test("a submittal carries the stamp where the person asked", async () => {
  const f = fake();
  const out = await P.build(f, input({ type: "submittal", item: { number: "S-1", stamp: "Approved", comments: "" },
    picks: [{ name: "a.pdf", kind: "pdf", bytes: async () => new Uint8Array([5]) }], stamp: { page: 2, place: "lower-left" } }));
  assert.equal(out.stampedOn, 2);
  assert.equal(f.seen.opts.stamp.place, "lower-left");
});

test("a ticked file that cannot be read stops before anything is uploaded", async () => {
  const f = fake();
  await assert.rejects(P.build(f, input({ picks: [{ name: "x.pdf", kind: "pdf", bytes: async () => { throw new Error("no"); } }] })));
  assert.equal(f.calls.length, 0);
});

test("only PDF and Word files can be ticked, and earlier returns are not offered", () => {
  const list = P.choices([{ name: "sketch.png" }], [{ name: "RFI.pdf" }, { name: "RFI-1 Response 12302026.pdf" }, { name: "n.xlsx" }],
    n => /Response \d{8}\.pdf$/.test(n));
  assert.deepEqual(list.map(f => [f.name, f.kind]), [["sketch.png", ""], ["RFI.pdf", "pdf"]]);
});

test("the pane loads the files it needs and uses them on both buttons", () => {
  for (const s of ["setty-pms/portalReturnDoc.js", "setty-pms/responsePdf.js", "caReturnPdf.js?v="]) assert.ok(html.includes(s), s);
  for (const s of ['id="rfiPdfPanel"', 'id="subPdfPanel"']) assert.ok(html.includes(s), s);
  for (const s of ['caPdfChoice("rfi"', 'caPdfChoice("sub"', 'caBuildReturnPdf("rfi"', 'caBuildReturnPdf("sub"']) assert.ok(src.includes(s), s);
});

test("a saved PDF is offered in the draft for a day, then not", () => {
  const fn = n => { const a = src.indexOf("function " + n + "("); return src.slice(a, src.indexOf("\n}", a) + 2); };
  const store = {};
  const localStorage = { getItem: k => store[k] ?? null, setItem: (k, v) => { store[k] = v; } };
  const { save, read } = new Function("localStorage", 'const CA_PDF_PENDING_KEY = "k";' + fn("caPendingPdfRead") + fn("caPendingPdfSave") +
    "return { save: caPendingPdfSave, read: caPendingPdfRead };")(localStorage);
  assert.equal(read(), null);
  save({ driveId: "d", itemId: "i", fileName: "RFI-020 Response.pdf" });
  assert.equal(read().name, "RFI-020 Response.pdf");
  store.k = JSON.stringify({ ...JSON.parse(store.k), at: Date.now() - 25 * 3600 * 1000 });
  assert.equal(read(), null);
  assert.ok(html.includes('id="returnPdfAttachBtn"'));
});

test("a sent response or review is recognised by the subject the pane writes", () => {
  const a = src.indexOf("function sentReturnProjectNumber(");
  const read = new Function(src.slice(a, src.indexOf("\n}", a) + 2) + "return sentReturnProjectNumber;")();
  assert.equal(read("RFI-020 Response · SAPX256009.03 · Fwd: Bush Terminal HVAC Upgrades"), "SAPX256009.03");
  assert.equal(read("221316-009-2 Review · SAPX196006.00 · Pipe"), "SAPX196006.00");
  assert.equal(read("011 Response · SAPX1.00 ·"), "SAPX1.00");
  assert.equal(read("[RFI-020] For your input · SAPX256009.03 · Title"), "SAPX256009.03");
  assert.equal(read("RE: RFI-020 Response · SAPX256009.03 · Title"), "", "replies belong to the conversation sweep");
  assert.equal(read("Lunch · Friday"), "");
  // The subjects are still the ones the two buttons write.
  assert.ok(src.includes("`${rfi.number} Response · ${selectedProject.projectNumber"));
  assert.ok(src.includes("`${sub.number} Review · ${selectedProject.projectNumber"));
});
