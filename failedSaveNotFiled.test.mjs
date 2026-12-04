// A save where nothing reached SharePoint must not mark the email as filed.
// The pane reads a folder link as "already filed" and ignores Save, so the
// "Save again to retry" warning would do nothing (Paul, 2026-12-02).
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");

test("filedNothing is true when no file landed", () => {
  assert.match(src, /const filedNothing = !\(attCount > 0\) &&\s+\(_up\.emailHtmlOk === false \|\| \(_up\.attempted \|\| 0\) > 0\);/);
});

test("filedNothing blanks the folder link on the record", () => {
  assert.match(src, /if \(filedNothing\) emailRecord\.spFolderUrl = "";/);
});

test("every write of the SharePoint flag respects filedNothing", () => {
  assert.doesNotMatch(src, /saved_to_sharepoint: true,\s+attachment_names/);
  assert.doesNotMatch(src, /savedToSharePoint: true,\s+\}\);/);
  assert.match(src, /saved_to_sharepoint: !filedNothing/);
  assert.match(src, /saveProjectEmailRow\(selectedProject\.id, emailRecord, !filedNothing\)/);
});

test("the early return on a filed email still keys on the folder link", () => {
  assert.match(src, /if \(existingRecord\.spFolderUrl\) \{ refreshEmailSavedIndicator\(\); return; \}/);
});
