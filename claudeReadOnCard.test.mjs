// The saved-email card shows a read Claude saved beside the attachments.
//
//   node --test claudeReadOnCard.test.mjs
import { strict as assert } from "node:assert";
import test from "node:test";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
const html = readFileSync(new URL("./taskpane.html", import.meta.url), "utf8");
function fn(name) {
  let i = src.indexOf("\nasync function " + name + "(");
  if (i < 0) i = src.indexOf("\nfunction " + name + "(");
  assert.ok(i >= 0, name + " not found in taskpane.js");
  return src.slice(i + 1, src.indexOf("\n}", i) + 2);
}
const { claudeReadFiles, claudeReadLabel } = new Function(fn("claudeReadFiles") + fn("claudeReadLabel") + "return { claudeReadFiles, claudeReadLabel };")();

test("only Claude's read files count, newest first", () => {
  const files = claudeReadFiles([
    { name: "email.html" }, { name: "Bulletin 4.pdf" }, { name: "_pms-metadata.json" },
    { name: "Claude read - 2026-12-20.md", webUrl: "u1", lastModifiedDateTime: "2026-12-20T10:00:00Z" },
    { name: "claude read - 2026-12-27 (2).md", webUrl: "u2", lastModifiedDateTime: "2026-12-27T09:00:00Z" },
    { name: "Claude read", folder: {} }, { name: "Claude reading list.md" }, { name: "Claude read - notes.docx" },
  ]);
  assert.deepEqual(files.map(f => f.webUrl), ["u2", "u1"]);
  assert.deepEqual(claudeReadFiles(null), []);
});

test("the card's words", () => {
  assert.equal(claudeReadLabel([]), "");
  assert.match(claudeReadLabel([{ name: "x", at: "2026-12-27T15:00:00Z" }]), /^📝 Claude's read is saved Dec 2[67], 2026: open it →$/);
  assert.match(claudeReadLabel([{ at: "2026-12-27T15:00:00Z" }, { at: "2026-12-20T15:00:00Z" }]), /\(2 reads\): open it →$/);
  assert.equal(claudeReadLabel([{ name: "x", at: "" }]), "📝 Claude's read is saved: open it →");
});

test("the card looks once drawn and when the pane gets focus back, and only reads", () => {
  assert.ok(html.includes('id="scClaudeReadLink"'));
  assert.ok(html.indexOf('id="scClaudeReadLink"') > html.indexOf('id="scReadAttachmentsLink"'));
  const card = fn("refreshEmailSavedIndicator");
  assert.ok(card.includes("_claudeReadCard = { key, project: projAtDraw, spFolderUrl: existing.spFolderUrl };"));
  assert.ok(card.includes("void refreshClaudeReadLink(false);"));
  assert.ok(src.includes('window.addEventListener("focus", () => { if (_claudeReadCard) void refreshClaudeReadLink(false); });'), "re-checked on focus");
  const load = fn("loadClaudeReads");
  assert.ok(load.includes('graphFetch("GET",'), "a look, never a write");
  assert.ok(!/"(PUT|POST|PATCH|DELETE)"/.test(load));
  assert.ok(fn("refreshClaudeReadLink").includes("if (_claudeReadCard !== card) return;"), "a late answer for another email is dropped");
});

// ── Filing a read the connector saved in the PMS ────────────────────────────
const { claudeReadFileName } = new Function(fn("claudeReadFileName") + "return { claudeReadFileName };")();

test("a saved read becomes a dated file and never takes a name that is in the folder", () => {
  const at = new Date(2026, 11, 27, 9, 30); // the person's own date
  assert.equal(claudeReadFileName(at.toISOString(), []), "Claude read - 2026-12-27.md");
  assert.equal(claudeReadFileName(at.toISOString(), ["claude READ - 2026-12-27.md"]), "Claude read - 2026-12-27 (2).md");
  assert.equal(claudeReadFileName(at.toISOString(), ["Claude read - 2026-12-27.md", "Claude read - 2026-12-27 (2).md"]), "Claude read - 2026-12-27 (3).md");
  assert.match(claudeReadFileName("not a date", []), /^Claude read - \d{4}-\d{2}-\d{2}\.md$/);
  assert.ok(claudeReadFiles([{ name: claudeReadFileName(at.toISOString(), ["Claude read - 2026-12-27.md"]) }]).length === 1, "the card recognises the name it writes");
});

test("the pane files a saved read with the person's access and never replaces a file", () => {
  const body = fn("fileSavedClaudeReads") + src.slice(src.indexOf("\nfunction fileSavedClaudeReads("), src.indexOf("\n// Draws (or hides) the card's"));
  assert.match(body, /pms_email_reads\?sp_folder_url=eq\./);
  assert.match(body, /filed_at=is\.null/, "only reads not filed yet");
  assert.match(body, /conflictBehavior=fail/, "never over a file");
  assert.doesNotMatch(body, /conflictBehavior=replace/);
  assert.match(body, /method: "PATCH"[\s\S]*filed_at:/, "marks the row filed");
  assert.match(body, /_claudeReadFiling\.get\(card\.spFolderUrl\)/, "one filing at a time per folder");
  assert.match(src, /Claude's read is saved in the PMS, but could not be filed to SharePoint/);
});
