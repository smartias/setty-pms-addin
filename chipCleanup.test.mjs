// An email that carries an RFI or submittal chip: no Re-review button on the
// chip once the review is saved, and no "Logged to project record" card.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");
const fn = name => { const a = src.indexOf("function " + name + "("); assert.ok(a >= 0, name); return src.slice(a, src.indexOf("\n}\n", a) + 2); };

test("the chip's Claude button goes once the review is saved", () => {
  const chips = fn("refreshLoggedArtifactChips");
  assert.match(chips, /\(a\.aiState === "ready" \? "" : `<button data-action="claude-ca-review"/);
  assert.ok(!chips.includes("🤖 Re-review"), "no Re-review on the chip");
  for (const label of ["🤖 Send to Claude", "🤖 Claude is reviewing…", "⏳ Waiting for Claude · re-send"]) assert.ok(chips.includes(label), label);
  // Re-review is still offered on the review itself.
  assert.ok(fn("renderCaAiReviewPanel").includes('data-ca="rereview"'));
});

test("the logged card is hidden under a chip unless it carries the Claude read links", () => {
  const run = (links, hasChips) => {
    const el = d => ({ style: { display: d } });
    const card = { style: { display: "flex" }, querySelector: id => links[id] === undefined ? null : el(links[id]) };
    const document = { getElementById: id => id === "saveConfirmation" ? card : null, querySelector: () => null };
    new Function("document", fn("_applyChipPresenceUiToggles") + "\nreturn _applyChipPresenceUiToggles;")(document)(hasChips);
    return card.style.display;
  };
  assert.equal(run({ "#scReadAttachmentsLink": "none", "#scClaudeReadLink": "none" }, true), "none");
  assert.equal(run({}, true), "none");
  assert.equal(run({ "#scReadAttachmentsLink": "flex", "#scClaudeReadLink": "none" }, true), "flex", "kept while it offers the read");
  assert.equal(run({ "#scReadAttachmentsLink": "none", "#scClaudeReadLink": "inline-flex" }, true), "flex", "kept while it links the saved read");
  assert.equal(run({ "#scReadAttachmentsLink": "none", "#scClaudeReadLink": "none" }, false), "flex", "emails with no chip keep the card");
});

test("a finished item's chip drops review waiting and opens the item in the PMS", () => {
  const draw = (items) => {
    const container = { style: {}, innerHTML: "", querySelectorAll: () => [], addEventListener() {}, onclick: null };
    const document = { getElementById: id => id === "loggedAsArtifactChips" ? container : null, querySelector: () => null, querySelectorAll: () => [] };
    try {
      new Function("document", "selectedProject", "emailItem", "getLoggedRfiSubArtifacts", "refreshOpenActionItemChips", "RFI_OPEN_STATUSES", "SUB_OPEN_STATUSES",
        "PMS_PROJECT_BASE_URL", "staffFaceHtml", "escHtml", "caAssignEmailState", "isProjectInCA", "currentPhaseIsCA", "console",
        fn("_applyChipPresenceUiToggles") + fn("logAnotherRowHtml") + fn("refreshLoggedArtifactChips") + "\nrefreshLoggedArtifactChips();")
        (document, { id: "p 1", teamMembers: [] }, { itemId: "e1" }, () => items, () => {}, new Set(["Open", "Pending Sub Response"]), new Set(["Received", "Under Review"]),
         "https://pms.example/#project:", () => "", s => String(s), () => ({ state: "none", date: "" }), () => true, () => true, { warn() {} });
    } catch (e) { if (!container.innerHTML) throw e; }
    return container.innerHTML;
  };
  const done = draw([{ kind: "rfi", id: "r1", number: "144", title: "Lighting", status: "Responded", aiReview: true, aiState: "ready", spFolderUrl: "https://sp.example/f", assignedTo: [] }]);
  assert.ok(done.includes("Responded") && !done.includes("review waiting"));
  assert.ok(done.includes('href="https://pms.example/#project:p%201:rfi:144"'), "the chip opens the RFI in the PMS");
  assert.ok(done.includes('<a href="https://sp.example/f"') && done.includes("📁 Folder"), "a small folder link sits beside the chip");
  const open = draw([{ kind: "sub", id: "s1", number: "27-1", title: "Pathways", status: "Under Review", aiReview: true, aiState: "ready", spFolderUrl: "https://sp.example/f", assignedTo: [] }]);
  assert.ok(open.includes("review waiting"), "an open item still says a review is waiting");
  assert.ok(open.includes('href="https://pms.example/#project:p%201:submittal:27-1"'), "every chip opens the item in the PMS");
  assert.ok(!open.includes("Open in PMS"), "no separate PMS link");
  assert.ok(open.includes('<a href="https://sp.example/f"') && open.includes("📁 Folder"), "the folder link is on open items too");
  const bare = draw([{ kind: "rfi", id: "r2", number: "9", title: "T", status: "Open", assignedTo: [] }]);
  assert.ok(!bare.includes("📁 Folder"), "no folder link when the item has no folder");
  assert.ok(open.includes('data-action="assign-ca"'), "the assign button stays");
});
