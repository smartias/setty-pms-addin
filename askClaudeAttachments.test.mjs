// Ask Claude menu: "Read this email's attachments" (awarded projects).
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

test("it is a read only, and flags scope, fee, schedule and cost for the person", () => {
  const text = attachmentReadPromptLines("this project", lead, []).join("\n");
  assert.match(text, /do not save, log or change anything in the PMS/);
  assert.match(text, /scope, fee, schedule or construction cost/);
  assert.ok(!text.includes("Its attachments:"), "no names, no list");
  assert.ok(!/\n\n\n/.test(text), "no doubled blank lines");
  assert.ok(encodeURIComponent(text).length < 6000);
});

test("the menu carries the entry", () => {
  const menu = fn("buildAskClaudeMenuEntries");
  assert.ok(menu.includes(`title: "Read this email's attachments"`));
  assert.ok(menu.includes("url: attachmentsUrl"));
  assert.ok(menu.includes("attachmentReadPromptLines(label, emailLead, names)"));
});
