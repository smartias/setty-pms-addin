// "Have Claude read the attachments" on the saved-email card (awarded projects).
//
//   node --test askClaudeAttachments.test.mjs
import { strict as assert } from "node:assert";
import test from "node:test";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
function fn(name) {
  const i = src.indexOf("function " + name + "(");
  assert.ok(i > 0, name + " not found in taskpane.js");
  return src.slice(i, src.indexOf("\n}", i) + 2);
}
const { attachmentReadPromptLines } = await import("data:text/javascript;base64," +
  Buffer.from(fn("attachmentReadPromptLines") + "\nexport { attachmentReadPromptLines };", "utf8").toString("base64"));

const lead = 'The email is "Bulletin 4" from Dana, dated 2026-12-20.';

test("the prompt names the project, the email and its files, and reads through the connector", () => {
  const text = attachmentReadPromptLines("SAPX256010.00 Lab Fit-out", lead, ["Bulletin 4.pdf", "M-201 rev C.pdf", ""]).join("\n");
  assert.match(text, /for SAPX256010\.00 Lab Fit-out/);
  assert.ok(text.includes(lead));
  assert.match(text, /Its attachments: Bulletin 4\.pdf; M-201 rev C\.pdf\./);
  for (const tool of ["search_emails", "read_email", "read_document", "view_drawing"]) assert.ok(text.includes(tool), tool);
  assert.match(text, /Save to SharePoint/);
  assert.match(text, /do not guess at its contents/);
  assert.ok(!/[\u2013\u2014]/.test(text), "no dashes in the prompt");
});

test("it saves the read as one dated file, never over another, and writes nothing else", () => {
  const text = attachmentReadPromptLines("this project", lead, [], "2026-12-27").join("\n");
  assert.match(text, /upload_document with the itemId of one of the attachments you read, name "Claude read - 2026-12-27\.md"/);
  assert.match(text, /Never overwrite/);
  assert.match(text, /If the upload is refused, say so and give me the read here/);
  assert.match(text, /Save that one file and nothing else: do not log or change anything in the PMS/);
  assert.match(text, /already holds a "Claude read" file, read it first/);
  assert.match(attachmentReadPromptLines("p", lead, [], "27/12/2026").join("\n"), /name "Claude read - \d{4}-\d{2}-\d{2}\.md"/, "a bad date falls back to today");
  assert.match(text, /scope, fee, schedule or construction cost/);
  assert.ok(!text.includes("Its attachments:"), "no names, no list");
  assert.ok(!/\n\n\n/.test(text), "no doubled blank lines");
  assert.ok(encodeURIComponent(text).length < 7000);
});

test("the action is on the saved-email card, not in the menu", () => {
  const html = readFileSync(new URL("./taskpane.html", import.meta.url), "utf8");
  assert.ok(html.includes('id="scReadAttachmentsLink"'));
  assert.ok(html.indexOf('id="scReadAttachmentsLink"') > html.indexOf('id="saveConfirmation"'));
  const card = fn("refreshEmailSavedIndicator");
  // Only once the files are in SharePoint, and only on an awarded project.
  assert.ok(card.includes("if (wasFiledToSharePoint && attCount && attCount > 0 && isProjectAwarded(projAtDraw)) {"));
  assert.ok(card.includes("openExternalUrl(attachmentsReadUrl(projAtDraw))"));
  assert.ok(fn("attachmentsReadUrl").includes("attachmentReadPromptLines(label, openEmailLead(), names, today)"));
  assert.ok(!fn("buildAskClaudeMenuEntries").includes("attachments"), "one place only");
});
