// Proposal step 1 in the Outlook pane: the "Have Claude set up the proposal"
// row on a pipeline project. Slices the two pure functions out of taskpane.js.
//
//   node --test proposalIntakeButton.test.mjs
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
const names = ["proposalIntakeState", "buildProposalIntakeUrl"];
const code = names.map(fn).join("\n") + "\nexport { " + names.join(", ") + " };";
const { proposalIntakeState, buildProposalIntakeUrl } =
  await import("data:text/javascript;base64," + Buffer.from(code, "utf8").toString("base64"));

const project = { id: "p1", name: "SUNY Stony Brook Greenhouse", projectNumber: "" };

test("hidden unless a pipeline project is selected", () => {
  assert.equal(proposalIntakeState(null, false, null, 0).show, false);
  assert.equal(proposalIntakeState(project, false, { msgId: "m" }, 0).show, false);
});

test("an email not filed yet shows the row but cannot run", () => {
  const st = proposalIntakeState(project, true, null, 2);
  assert.equal(st.show, true);
  assert.equal(st.canRun, false);
  assert.match(st.text, /Save to Project/);
  assert.equal(st.note, "");
});

test("a filed email can run; attachments that were not filed are said plainly", () => {
  const none = proposalIntakeState(project, true, { msgId: "m", attachmentNames: [], hasAttachments: false, spFolderUrl: "" }, 0);
  assert.equal(none.canRun, true);
  assert.equal(none.note, "");
  const two = proposalIntakeState(project, true, { msgId: "m", attachmentNames: ["a.pdf", "b.pdf"], hasAttachments: true, spFolderUrl: "" }, 3);
  assert.match(two.note, /attachments were not filed/);
  assert.match(two.note, /Proposals folder/);
  const one = proposalIntakeState(project, true, { msgId: "m", hasAttachments: true, spFolderUrl: "" }, null);
  assert.match(one.note, /attachment was not filed/);
  // Filed to SharePoint: nothing to warn about.
  const filed = proposalIntakeState(project, true, { msgId: "m", attachmentNames: ["a.pdf"], hasAttachments: true, spFolderUrl: "https://x/Emails/a" }, 1);
  assert.equal(filed.note, "");
});

test("a project already set up offers a second read and says nothing changes by itself", () => {
  const st = proposalIntakeState({ ...project, rfpIntake: { appliedAt: "2026-12-27T18:00:00Z" } }, true, { msgId: "m" }, 0);
  assert.match(st.label, /again/);
  assert.match(st.text, /2026-12-27/);
  assert.match(st.text, /tick and Apply/);
});

test("the prompt names the project, the email and the staging tool", () => {
  const url = buildProposalIntakeUrl(project, { subject: "SUNY Stony Brook Greenhouse Assessment", from: "Rhoads, Mark", date: "2026-12-18" });
  assert.ok(url.startsWith("https://claude.ai/new?q="));
  const text = decodeURIComponent(url.slice("https://claude.ai/new?q=".length));
  assert.match(text, /SUNY Stony Brook Greenhouse in the Setty PMS/);
  assert.match(text, /"SUNY Stony Brook Greenhouse Assessment" from Rhoads, Mark, dated 2026-12-18/);
  assert.match(text, /save_proposal_intake \(projectNumber: "SUNY Stony Brook Greenhouse"\)/);
  assert.match(text, /read_email/);
  assert.match(text, /library "Proposals"/);
  assert.match(text, /Never estimate/);
  assert.match(text, /does not change the record/);
  assert.ok(!/[\u2013\u2014]/.test(text), "no dashes in the prompt");
  assert.ok(url.length < 6000, "fits in a link: " + url.length);
});

test("a numbered project is referred to by number; no email still gives a prompt", () => {
  const text = decodeURIComponent(buildProposalIntakeUrl({ name: "Lab Fit-out", projectNumber: "SAPX270001.00" }, {}).split("?q=")[1]);
  assert.match(text, /SAPX270001\.00 Lab Fit-out/);
  assert.match(text, /projectNumber: "SAPX270001\.00"/);
  assert.match(text, /I just saved the request email to the project/);
});

test("the page carries the row and the code keeps it fresh", () => {
  for (const id of ["proposalIntakeRow", "proposalIntakeText", "proposalIntakeBtn", "proposalIntakeNote", "proposalIntakeOpenPms"]) {
    assert.ok(html.includes('id="' + id + '"'), id + " missing from taskpane.html");
  }
  assert.ok(src.includes('b.onclick = openProposalIntakeChat'), "button not wired");
  // Refreshed on a project change and after a save / email change.
  const pipe = fn("applyPipelineUiRules"), ind = fn("refreshEmailSavedIndicator");
  assert.ok(pipe.includes("refreshProposalIntakeRow()"));
  assert.ok(ind.includes("refreshProposalIntakeRow()"));
});
