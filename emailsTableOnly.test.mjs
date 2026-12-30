// The project row no longer carries an emails[] list (retired 2026-12-01):
// a filed email is one row in pms_project_emails. The add-in used to write
// both, and each extra write re-sent the whole list (up to 1.4 MB) with every
// save. These checks fail if a dual-write creeps back in.
//
//   node --test emailsTableOnly.test.mjs

import { readFileSync } from "node:fs";
import { test } from "node:test";
import assert from "node:assert/strict";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");
const code = src.split(/\r?\n/).filter(l => !/^\s*\/\//.test(l)).join("\n");

test("no save writes an emails list into the project", () => {
  assert.doesNotMatch(code, /\bemails:\s*\[/, "a mutator builds project.emails");
  assert.doesNotMatch(code, /fresh\.emails/, "a mutator reads the fresh project's emails list");
});

test("the project save strips any emails key before sending", () => {
  const a = code.indexOf("async function saveProjectRowV2(");
  const body = code.slice(a, code.indexOf("\nasync function ", a + 10));
  assert.match(body, /project:\s*_projectMinusEmails\(project\)/);
});

test("fresh project reads use the slim view", () => {
  const a = code.indexOf("async function fetchFreshProjectV2(");
  const body = code.slice(a, code.indexOf("\n}", a));
  assert.match(body, /\/rest\/v1\/pms_projects_slim\?id=eq\./);
});

test("the email insert refuses a record with no message id and accepts a duplicate", () => {
  const a = code.indexOf("async function saveProjectEmailRow(");
  const body = code.slice(a, code.indexOf("\nasync function ", a + 10) > 0 ? code.indexOf("\nasync function ", a + 10) : a + 6000);
  assert.match(body, /throw new Error\("This email has no message id/);
  assert.match(body, /pms_project_emails_project_msg_uniq/);
  assert.match(body, /return \{ duplicate: true \}/);
});

test("after an insert the pane can find the email even when the cache was cold", () => {
  const a = code.indexOf("async function saveProjectEmailRow(");
  const body = code.slice(a, code.indexOf("\nasync function ", a + 10) > 0 ? code.indexOf("\nasync function ", a + 10) : a + 6000);
  const cold = body.indexOf("if (!_metaCache || !_metaCache.rows)");
  assert.ok(cold > 0, "no cold-cache branch");
  assert.match(body.slice(cold, cold + 200), /ensureProjectEmailMeta\(projectId, \{ force: true \}\)/);
});

test("every path that files an email with attachments records their names", () => {
  // The sweep and the sent-replies backfill used to save attachmentNames: []
  // next to hasAttachments: true, which hid those emails from attachment-name search.
  assert.doesNotMatch(code, /hasAttachments:[^\n]*attachmentNames:\s*\[\]/, "a filing path saves an empty attachment list");
  assert.equal((code.match(/attachmentNamesForMessageId\(/g) || []).length, 3, "the helper and its two callers");
});

test("the record-only save pins the email and project before its first wait", () => {
  // Reading emailItem / selectedProject after the body fetch crashed on null
  // when the user had clicked another email (29 auto-logs lost, Nov 13 to Dec 1).
  const a = code.indexOf("async function _doSaveToProjectRecordOnly(");
  const body = code.slice(a, code.indexOf("const MEETING_NOTE_CATEGORIES", a));
  const firstAwait = body.indexOf("await ");
  assert.ok(body.indexOf("const snapItem = emailItem;") > 0 && body.indexOf("const snapItem = emailItem;") < firstAwait);
  assert.ok(body.indexOf("const projAtSave = selectedProject;") > 0 && body.indexOf("const projAtSave = selectedProject;") < firstAwait);
  assert.match(body, /if \(itemContextGeneration !== genAtStart\) return;\s*\n\s*const msgId = getCurrentMessageRecordId\(\);/);
  const afterPins = body.slice(body.indexOf("const projAtSave = selectedProject;") + 40);
  assert.doesNotMatch(afterPins, /\bemailItem\.|selectedProject\./, "no live read of the email or project after the pins");
  assert.match(body, /getEmailBodyHtml\(token, snapItem\)/);
  assert.match(body, /getAttachmentNamesOnly\(snapItem, token\)/);
  assert.match(body, /getEmailDateReliable\(snapItem\)/);
});

test("the attachment-name backfill only writes what it read, and never skips a refused write", () => {
  const a = code.indexOf("async function backfillAttachmentNames(");
  const body = code.slice(a, code.indexOf("\nasync function getOfficeFileAttachments(", a));
  assert.match(body, /await settyAuthReady;\s*\n\s*if \(!_settyAuth\.isSignedIn\(\)\) return;/, "skips when signed out of the PMS");
  assert.match(body, /saved_by=ilike\./, "only the rows this person filed");
  assert.match(body, /Prefer: "return=representation"/);
  assert.match(body, /if \(!Array\.isArray\(back\) \|\| !back\.length\) throw new Error/, "a write that changed nothing stops the run");
  // The cursor moves only after a confirmed write, or for an email the mailbox no longer has.
  const confirmed = body.indexOf("tel.detail.updated++;");
  assert.ok(confirmed > 0 && body.indexOf("st.cursor = r.record_id;", confirmed) > confirmed);
  // The facts helper throws on a failed Graph read (no catch turning it into "no attachments").
  const f = code.indexOf("async function _attachmentFactsForGraphId(");
  assert.doesNotMatch(code.slice(f, code.indexOf("\n}", f)), /catch/);
  assert.match(code, /void renderResponseWatchlist\(\);\s*\n\s*scheduleAttachmentNameBackfill\(\);/);
});

test("signature pictures are left out of recorded attachment names, not out of uploads", () => {
  const re = new RegExp(code.match(/const SIGNATURE_IMAGE_NAME_RE = \/(.+)\/i;/)[1], "i");
  for (const n of ["image001.png", "image003.jpg", "image.png", "image12.gif", "Outlook-hlg1gezs.png", "Outlook-LinkedIn.png", "image001 (2).png", "image (3).jpg", "~WRD0000.jpg", "~WRD3314.jpg", "~WRD0000 (2).jpg"]) {
    assert.ok(re.test(n), n + " is a signature picture");
  }
  for (const n of ["M-101.pdf", "image of site.png", "Site photo.jpg", "image001.pdf", "Outlook-export.xlsx", "images.zip", "Fan schedule image001.png", "image001 (draft).png", "~WRD0000.docx", "WRD0000.jpg", "~WRL0001.tmp"]) {
    assert.ok(!re.test(n), n + " is a real attachment");
  }
  assert.match(code, /if \(officeNames\.length > 0\) return withoutSignatureImages\(officeNames\);/);
  assert.match(code, /return withoutSignatureImages\(\(data\?\.value \|\| \[\]\)\s*\n\s*\.filter\(a => a\["@odata\.type"\] === "#microsoft\.graph\.fileAttachment" && !a\.isInline\)/);
  assert.match(code, /const real = \(data\?\.value \|\| \[\]\)\.filter\(a => !a\.isInline && !isSignatureImageName\(a\.name\)\);/);
  assert.match(code, /const attachmentNames = withoutSignatureImages\(lastAttachmentUploadStats\?\.attemptedNames \|\| \[\]\);/);
  // The upload list itself is untouched: every file still goes to SharePoint.
  assert.match(code, /lastAttachmentUploadStats\.attemptedNames = uniqueGraphNames;/);
});

test("Word's ~WRD placeholder is kept out of the awarded-project save and the attachment count", () => {
  const re = new RegExp(code.match(/const WORD_PLACEHOLDER_NAME_RE = \/(.+)\/i;/)[1], "i");
  for (const n of ["~WRD0000.jpg", "~WRD3314.jpg", "~wrd0001.png", "~WRD0000 (2).jpg"]) assert.ok(re.test(n), n + " is the placeholder");
  // Signature pictures are still uploaded by that save; only the placeholder is dropped.
  for (const n of ["image001.png", "Outlook-hlg1gezs.png", "~WRD0000.docx", "WRD0000.jpg", "Site photo.jpg"]) assert.ok(!re.test(n), n + " is still saved");
  // Both readers of the email's files (Outlook, then the mailbox fallback), both counters
  // and the list of files for a response PDF skip it.
  assert.match(code, /const fileAtts = atts\.filter\(att => att\.attachmentType === Office\.MailboxEnums\.AttachmentType\.File && !isWordPlaceholderName\(att\.name\)\);/);
  assert.match(code, /att\["@odata\.type"\] === "#microsoft\.graph\.fileAttachment" && !isWordPlaceholderName\(att\.name\) &&/);
  assert.equal(code.split("AttachmentType.File && !a.isInline && !isWordPlaceholderName(a.name)").length - 1, 3);
});
