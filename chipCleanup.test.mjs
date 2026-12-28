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
