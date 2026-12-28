// The pane's assignment email is the one the PMS and the Tracker make
// (caReviewEmail.js in setty-pms, loaded by taskpane.html). The pane keeps
// only its greeting line, and its own older layout for when that file is
// missing.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");
const html = readFileSync(new URL("./taskpane.html", import.meta.url), "utf8");
const fn = name => { const a = src.indexOf("function " + name + "("); assert.ok(a >= 0, name); return src.slice(a, src.indexOf("\n}\n", a) + 2); };
const build = win => new Function("window", "PMS_PROJECT_BASE_URL", "msalAccount",
  ["caIssueGuide", "caEmailCaption", "caQuestionHtml", "caAssignmentSteps", "caAiEmailHtml", "caAssignmentEmailHtml"].map(fn).join("\n") + "\nreturn caAssignmentEmailHtml;")(win, "https://pms.example/#project:", { name: "Sender" });

const item = { number: "260553-143-1", description: "Identification", specSection: "26 05 53", discipline: "Electrical", from: "GC Co",
  dueDate: "2026-12-30", dateReceived: "2026-12-21",
  aiReview: { suggestedResponse: "1. Fix.", docLinks: [{ label: "E-602", kind: "sheet", url: "https://sp.example/e" }, { label: "26 05 53", kind: "spec", drive: "n", path: "/SAP/spec.pdf" }, { label: "bad", url: "http://x" }] } };
const project = { id: "p1", name: "Courthouse", projectNumber: "SAPX1", settyPm: " Pat ", caPortal: { platform: "Procore" } };

test("with the shared file loaded the pane hands it the item and keeps only the greeting", () => {
  let got = null;
  const out = build({ CaReviewEmail: { assignEmail: o => { got = o; return { subject: "s", html: "<div>SHARED</div>" }; } } })(
    { kind: "sub", item, project, assignee: { first: "Paul <b>" }, folderUrl: "https://sp.example/f" });
  assert.match(out, /^<p [^>]*>Hi Paul &lt;b&gt;,<\/p><div>SHARED<\/div>$/);
  assert.equal(got.isRFI, false);
  assert.equal(got.number, "260553-143-1");
  assert.equal(got.subject, "Identification");
  assert.equal(got.question, "", "only an RFI carries the contractor's question");
  assert.equal(got.discipline, "Spec 26 05 53 \u00b7 Electrical");
  assert.equal(got.dueText, "December 30, 2026");
  assert.equal(got.receivedText, "December 21, 2026");
  assert.equal(got.deepLink, "https://pms.example/#project:p1:submittal:260553-143-1");
  assert.equal(got.spFolderUrl, "https://sp.example/f");
  assert.equal(got.pmName, "Pat");
  assert.ok(got.issueWhere, "says where this job's returns are issued");
  assert.deepEqual(got.links, [{ label: "E-602", kind: "sheet", url: "https://sp.example/e" }, { label: "26 05 53", kind: "spec", path: "N:\\SAP\\spec.pdf" }]);
  assert.equal(got.ai, item.aiReview);
});

test("without it the pane still makes its own email", () => {
  for (const win of [undefined, {}]) {
    const out = build(win)({ kind: "rfi", item: { number: "RFI-1", title: "T", description: "Q?" }, project, assignee: { first: "Paul" }, folderUrl: "" });
    assert.ok(out.includes("<p>Hi Paul,</p>") && out.includes("Assigned to you for review") && out.includes("How to answer"));
  }
});

test("taskpane.html loads the shared file from the PMS site", () => {
  assert.match(html, /<script src="https:\/\/smartias\.github\.io\/setty-pms\/caReviewEmail\.js\?v=[^"]+"><\/script>/);
  assert.ok(html.indexOf("caReviewEmail.js") < html.indexOf('<script src="taskpane.js'), "loaded before taskpane.js");
});

test("the subject line is the PMS one, in all three places the pane makes this email", () => {
  const caAssignSubject = new Function(fn("caAssignSubject") + "\nreturn caAssignSubject;")();
  assert.equal(caAssignSubject(false, "260553-143-1", "Identification", { name: "Courthouse", projectNumber: "SAPX1" }), "Submittal Assignment: 260553-143-1 \u2014 Identification \u00b7 Courthouse");
  assert.equal(caAssignSubject(true, "RFI-12", "Panel", {}), "RFI Assignment: RFI-12 \u2014 Panel \u00b7 Project");
  assert.equal((src.match(/= caAssignSubject\(/g) || []).length, 3);
});
