// "New opportunity from this email" (More actions): one flow that creates the
// pipeline record and its Proposals folder, saves the email and its
// attachments, then hands it to Claude (runNewOpportunity in taskpane.js).
import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");
const html = readFileSync(new URL("./taskpane.html", import.meta.url), "utf8");
function grab(name) {
  const a = src.indexOf("\nfunction " + name + "(");
  assert.ok(a >= 0, name + " not found");
  return src.slice(a, src.indexOf("\n}\n", a) + 3);
}
const ctx = { escHtml: s => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;") };
vm.runInNewContext(["companySquashName", "cleanOpportunityName", "proposalFolderNameFor", "findOpportunityDuplicate", "newOpportunityRecord", "newOppStepsHtml"].map(grab).join("\n") +
  "\nthis.clean = cleanOpportunityName; this.folder = proposalFolderNameFor; this.dup = findOpportunityDuplicate; this.record = newOpportunityRecord; this.stepsHtml = newOppStepsHtml;", ctx);

test("the name starts as the subject without reply and forward marks", () => {
  assert.equal(ctx.clean("RE: [EXTERNAL] FW: RFQ - Res Hall Master Plan"), "RFQ - Res Hall Master Plan");
  assert.equal(ctx.clean("Fwd:  EXTERNAL: Stony Brook\tGreenhouse "), "Stony Brook Greenhouse");
  assert.equal(ctx.clean("Request for proposal"), "Request for proposal");
  assert.equal(ctx.clean(""), "");
  assert.equal(ctx.clean("Re: " + "x".repeat(300)).length, 140);
});

test("the folder is named the way the PMS names a proposal folder", () => {
  assert.equal(ctx.folder("Res Hall Master Plan", 2026), "2026 \u2014 Res Hall Master Plan");
  assert.equal(ctx.folder('A/B: "C" plan.', 2027), "2027 \u2014 A-B- -C- plan");
  assert.equal(ctx.folder("", 2026), "2026 \u2014 Unnamed");
});

test("a job already in the PMS is spotted whatever the spelling", () => {
  const list = [{ id: "1", name: "Stony Brook Greenhouse" }, { id: "2", name: "280 Broadway" }];
  assert.equal(ctx.dup(list, "stony brook  green-house").id, "1");
  assert.equal(ctx.dup(list, "Stony Brook Greenhouse Addition"), null);
  assert.equal(ctx.dup(list, ""), null);
});

test("the record is a pipeline project the PMS completes on load", () => {
  let n = 0;
  const p = ctx.record({ id: "addin-1", name: "Res Hall Master Plan", prime: "LiRo", dueDate: "2027-01-15", today: "2026-12-27", by: "a@setty.com", mkId: () => "m" + (++n) });
  assert.equal(p.id, "addin-1");
  assert.equal(p.status, "Proposal Due");
  assert.equal(p.prime, "LiRo");
  assert.equal(p.proposalDueDate, "2027-01-15");
  assert.equal(p.projectNumber, "");
  assert.equal(p.archived, false);
  assert.equal(p.createdVia, "outlook");
  assert.equal(p.phases.length, 0, "the PMS builds the schedule (withOutlookPursuitDefaults)");
  assert.equal(p.teamMembers.length, 2);
  assert.notEqual(p.teamMembers[0].id, p.teamMembers[1].id);
  for (const k of ["rfis", "submittals", "milestones", "changeOrders", "invoices", "notes", "checklists", "externalLinks", "reimbursables", "feeCalculatorSubs"]) {
    assert.ok(Array.isArray(p[k]), k + " is a list");
  }
  assert.equal(Object.keys(p.projectContacts).join(","), "proposal,pm,contract,accounting");
});

test("the checklist shows each step's state and note", () => {
  const out = ctx.stepsHtml([{ label: "Create the PMS record", state: "ok", note: "Res <Hall>" }, { label: "Create the Proposals folder", state: "run", note: "" }, { label: "Save this email", state: "todo", note: "" }]);
  assert.match(out, /✓<\/span><span><b>1\. Create the PMS record<\/b><br\/><span[^>]*>Res &lt;Hall><\/span>/);
  assert.match(out, /⏳<\/span><span><b>2\. Create the Proposals folder<\/b><\/span>/);
  assert.match(out, /○<\/span><span><b>3\. Save this email<\/b>/);
});

test("the button is in More actions and opens the form", () => {
  const more = html.slice(html.indexOf('id="moreActions"'), html.indexOf("</details>", html.indexOf('id="moreActions"')));
  assert.match(more, /id="newOpportunityBtn"/);
  assert.match(html, /<div id="newOppView">/);
  assert.match(html, /#followupsView, #newOppView \{ display: none; \}/);
  assert.ok(src.includes('"followupsView","newOppView"]'));
  assert.ok(src.includes('g("newOpportunityBtn").onclick = openNewOpportunity;'));
});

test("the flow runs in order and one failed step does not undo the others", () => {
  const a = src.indexOf("async function runNewOpportunity()");
  const body = src.slice(a, src.indexOf("\n}\n", a));
  const order = ['method: "POST"', "/root/children", "proposalFolderUrl: made.webUrl", "_doSaveToProjectRecordOnly(true)", "fileRequestAttachments(project, item)"].map(t => body.indexOf(t));
  assert.ok(order.every(i => i > 0), "every step is there");
  assert.deepEqual([...order].sort((x, y) => x - y), order, "record, folder, email, attachments");
  assert.match(body, /maxAttempts: 1/, "a new record is never posted twice");
  assert.match(body, /itemContextGeneration !== genAtStart \|\| emailItem !== item/, "another email opened meanwhile is not filed");
  assert.ok(src.includes('g("newOppClaudeBtn").onclick = openProposalIntakeChat;'), "Claude opens on a click");
});

test("New opportunity is offered only while the open email is not saved to the selected project", () => {
  const src2 = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
  const at = src2.indexOf("function newOpportunityOffered(");
  const body = src2.slice(at, src2.indexOf("\n}\n", at) + 3);
  const newOpportunityOffered = new Function(body + "; return newOpportunityOffered;")();
  assert.equal(newOpportunityOffered(null, null), true, "no project picked");
  assert.equal(newOpportunityOffered({ id: "p" }, null), true, "not saved yet");
  assert.equal(newOpportunityOffered({ id: "p" }, { msgId: "m" }), false, "already saved to the project");
  assert.ok(src2.includes("try { refreshNewOpportunityBtn(); }"));
});
