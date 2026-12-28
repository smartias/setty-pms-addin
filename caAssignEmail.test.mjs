// The assignment email the pane opens, the "emailed" record, and the GC / sub
// fields: kept in step with the PMS item window and the Tracker.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");
const html = readFileSync(new URL("./taskpane.html", import.meta.url), "utf8");
function fn(name) {
  const i = src.indexOf("function " + name + "(");
  assert.ok(i >= 0, name + " not found");
  return src.slice(i, src.indexOf("\n}", i) + 2);
}
const build = new Function("PMS_PROJECT_BASE_URL", "msalAccount",
  ["caIssueGuide", "caEmailCaption", "caQuestionHtml", "caAssignmentSteps", "caAiEmailHtml", "caAssignmentEmailHtml"].map(fn).join("\n") + "\nreturn caAssignmentEmailHtml;")
  ("https://pms.test/#project:", { name: "Sender" });

test("the email leads with the item, then links, question, review, how-to", () => {
  const h = build({ kind: "rfi", project: { id: "p1", name: "Hall", projectNumber: "X1" }, assignee: { first: "Paul" }, folderUrl: "https://sp.test/f",
    item: { number: "RFI-331", title: "Mag lock <conduit>", description: "No conduit shown.- T701 Det. 1: lock.- Please confirm.", dueDate: "2026-12-18", from: "Prime", fromGc: "Builder", fromSub: "Sparks",
      aiReview: { suggestedResponse: "Provide conduit.", redFlags: [{ title: "Conflict", sheets: ["T701"] }] } } });
  assert.ok(!h.includes("RFI RFI-331") && h.includes("RFI-331 &middot; Mag lock &lt;conduit&gt;"));
  assert.ok(!h.includes("WHAT TO DO") && !h.includes("#C00000"));
  const order = ["Assigned to you for review", "Open in the PMS", "Contractor's question", "Claude's review", "How to answer"].map(t => h.indexOf(t));
  assert.ok(order.every((v, i) => v >= 0 && (i === 0 || v > order[i - 1])), "order: " + order);
  assert.ok(h.includes("GC Builder") && h.includes("sub Sparks"));
  assert.ok(h.includes("shown.<br>&bull; T701 Det. 1: lock.<br>&bull; Please confirm."), "glued list items get their own lines");
  assert.ok(h.includes("<p>Hi Paul,</p>"));
});

test("a bare number gets the word in front; no review means the folder step", () => {
  const h = build({ kind: "sub", project: { name: "Hall" }, assignee: {}, folderUrl: "", item: { number: "042", description: "Fixtures" } });
  assert.ok(h.includes("Submittal 042 &middot; Fixtures") && h.includes("<p>Hi,</p>"));
  assert.ok(h.includes("Read the submittal and its attachments") && !h.includes("Claude's review"));
});

test("making the email is recorded, and the chip row reads it", () => {
  const st = new Function(fn("caAssignEmailState") + "\nreturn caAssignEmailState;")();
  assert.equal(st({ assignedTo: ["a"] }).state, "none");
  assert.deepEqual(st({ assignedTo: ["a"], assignEmailed: { at: "2026-12-11T20:00:00Z", to: ["a"] } }), { state: "sent", date: "12/11" });
  assert.equal(st({ assignedTo: ["a", "b"], assignEmailed: { at: "2026-12-11T20:00:00Z", to: ["a"] } }).state, "partial");
  assert.match(src, /if \(ok && !\(await caMarkAssignEmailed\(kind, id, ids\)\)\) setStatus\("actionStatus", "error", CA_MARK_NOT_SAVED\);/);
  assert.equal(src.split("assignEmailed: ").length - 1 >= 3, true);
});

test("GC and subcontractor are on both forms and saved on the item", () => {
  for (const id of ["rfiFromGc", "rfiFromSub", "subFromGc", "subFromSub"]) {
    assert.ok(html.includes('id="' + id + '" list="caCompanyList"'), id + " input");
    assert.ok(src.includes('document.getElementById("' + id + '")'), id + " saved");
  }
  const gc = new Function(fn("caDefaultGc") + "\nreturn caDefaultGc;")();
  assert.equal(gc({ rfis: [{ fromGc: "A" }, { fromGc: "B" }], submittals: [{ fromGc: "B" }] }), "B");
  assert.equal(gc({ directory: [{ company: "Owner Co", type: "Owner/Agency" }, { company: "Builder", type: "General Contractor" }] }), "Builder");
  assert.equal(gc({}), "");
});

test("a tab in a title cannot reach a SharePoint name", () => {
  assert.ok(!/(?<!\.replace\(\/\[\\u0000-\\u001f\\u007f\]\+\/g, " "\))\.replace\(\/\[\\\\\/:\*\?"<>\|\]\/g, "-"\)/.test(src));
});

test("a refused save of the emailed mark is retried, then the person is told", async () => {
  const run = async (failures) => {
    let calls = 0; const waits = [];
    const mark = new Function("selectedProject", "msalAccount", "_caListKey", "applyLocalChangeAndSave", "setTimeout", "console",
      src.slice(src.indexOf("const CA_MARK_RETRY_MS"), src.indexOf("const CA_MARK_NOT_SAVED")) + "async " + fn("caMarkAssignEmailed") + "\nreturn caMarkAssignEmailed;")
      ({ id: "p1" }, { name: "Sender" }, () => "submittals",
       async () => { calls++; if (calls <= failures) throw new Error("Supabase 500"); },
       (f, ms) => { waits.push(ms); f(); }, { warn() {} });
    return { saved: await mark("sub", "i1", ["a"]), calls, waits };
  };
  assert.deepEqual(await run(0), { saved: true, calls: 1, waits: [] });
  assert.deepEqual(await run(2), { saved: true, calls: 3, waits: [3000, 15000] });
  assert.deepEqual(await run(9), { saved: false, calls: 3, waits: [3000, 15000] });
  // Both places that make the email tell the person when it was not saved.
  assert.equal(src.split("CA_MARK_NOT_SAVED").length - 1, 3);
  assert.match(src, /could not record that it was made/);
});

test("making the email moves a Received submittal to Under Review, and nothing else", async () => {
  const run = async (kind, key, items) => {
    let out = null;
    const mark = new Function("selectedProject", "msalAccount", "_caListKey", "applyLocalChangeAndSave", "setTimeout", "console",
      src.slice(src.indexOf("const CA_MARK_RETRY_MS"), src.indexOf("const CA_MARK_NOT_SAVED")) + "async " + fn("caMarkAssignEmailed") + "\nreturn caMarkAssignEmailed;")
      ({ id: "p1" }, { name: "Sender" }, () => key, async (_id, change) => { out = change({ [key]: items }); }, () => {}, { warn() {} });
    await mark(kind, "i1", ["a"]);
    return out[key];
  };
  const subs = await run("sub", "submittals", [{ id: "i1", status: "Received" }, { id: "i2", status: "Received" }]);
  assert.equal(subs[0].status, "Under Review");
  assert.deepEqual(subs[0].assignEmailed.to, ["a"]);
  assert.deepEqual(subs[1], { id: "i2", status: "Received" }, "other items are untouched");
  for (const status of ["Under Review", "Pending Sub Review", "Returned", "Resubmittal Required", "Void"])
    assert.equal((await run("sub", "submittals", [{ id: "i1", status }]))[0].status, status);
  const rfis = await run("rfi", "rfis", [{ id: "i1", status: "Open" }, { id: "i1b", status: "Received" }]);
  assert.equal(rfis[0].status, "Open", "an RFI stays Open");
  assert.equal((await run("rfi", "rfis", [{ id: "i1", status: "Received" }]))[0].status, "Received", "never an RFI, whatever its status says");
});
