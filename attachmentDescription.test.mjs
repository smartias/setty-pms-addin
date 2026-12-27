// The description the pane writes on an attachment it files in SharePoint.
//
//   node --test attachmentDescription.test.mjs
import { strict as assert } from "node:assert";
import test from "node:test";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
function fn(name) {
  let i = src.indexOf("\nasync function " + name + "(");
  if (i < 0) i = src.indexOf("\nfunction " + name + "(");
  assert.ok(i >= 0, name + " not found in taskpane.js");
  return src.slice(i + 1, src.indexOf("\n}", i) + 2);
}
const build = env => new Function("env", `
  const { fetchWithRetry } = env;
  const encodeDrivePath = p => p.split("/").filter(Boolean).map(encodeURIComponent).join("/");
  ${fn("attachmentDescription")}
  ${fn("stampAttachmentDescriptions")}
  return { attachmentDescription, stampAttachmentDescriptions };`)(env);
const { attachmentDescription } = build({});

test("names the email, the project and who filed it", () => {
  const text = attachmentDescription({ projectNumber: "SAPX256010.00", name: "Lab Fit-out" },
    { subject: "  Bulletin 4\n issued ", fromName: "Dana Owner", fromAddr: "dana@example.org", date: "2026-12-20T14:05:00Z" }, "Pat Reviewer");
  assert.equal(text, 'Attachment to the email "Bulletin 4 issued" from Dana Owner <dana@example.org>, 2026-12-20. Project: SAPX256010.00 Lab Fit-out. Filed from Outlook by Pat Reviewer.');
});

test("leaves out what it does not know, and stays short", () => {
  assert.equal(attachmentDescription({ name: "Greenhouse" }, {}, ""), "Attachment to the email (no subject). Project: Greenhouse. Filed from Outlook.");
  assert.equal(attachmentDescription(null, { subject: "x", fromName: "a@b.org", fromAddr: "A@B.org", date: "not a date" }),
    'Attachment to the email "x" from a@b.org. Filed from Outlook.');
  const long = attachmentDescription({ projectNumber: "1", name: "n".repeat(300) }, { subject: "s".repeat(900), fromName: "f".repeat(300) }, "p".repeat(300));
  assert.ok(long.length <= 400);
  assert.ok(!long.includes("\n"));
});

test("stamping writes the description by path and names what it could not write", async () => {
  const calls = [];
  const { stampAttachmentDescriptions } = build({
    fetchWithRetry: async (url, init) => {
      calls.push({ url, init });
      if (url.includes("Locked")) return { ok: false, status: 403 };
      if (url.includes("Gone")) throw new Error("offline");
      return { ok: true, status: 200 };
    },
  });
  const warn = console.warn; console.warn = () => {};
  let failed;
  try { failed = await stampAttachmentDescriptions("D1", "tok", "Emails/2026-12-20 Bulletin 4", ["A b.pdf", "Locked.pdf", "Gone.pdf"], "the text"); }
  finally { console.warn = warn; }
  assert.equal(calls.length, 3);
  assert.equal(calls[0].url, "https://graph.microsoft.com/v1.0/drives/D1/root:/Emails/2026-12-20%20Bulletin%204/A%20b.pdf");
  assert.equal(calls[0].init.method, "PATCH");
  assert.deepEqual(JSON.parse(calls[0].init.body), { description: "the text" }, "the description and nothing else");
  assert.deepEqual(failed, ["Locked.pdf (no permission to edit file details)", "Gone.pdf (offline)"]);
});

test("the email save stamps what it filed without waiting, and the folder JSON names the email", () => {
  assert.ok(src.includes("void stampSavedEmailAttachments(driveId, token, targetPath,"));
  assert.ok(src.includes("(lastAttachmentUploadStats?.uploadedFiles || []).map(f => f.name).filter(Boolean),"));
  assert.ok(fn("stampSavedEmailAttachments").includes('telemetryBegin("attachment-descriptions"'));
  assert.ok(src.includes("email: { subject: snapSubject || \"\", from: snapFromName || \"\", fromAddress: snapFromAddr || \"\","));
});
