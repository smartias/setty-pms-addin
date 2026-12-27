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
  const from = src.slice(i - 6, i) === "async " ? i - 6 : i;
  return src.slice(from, src.indexOf("\n}", i) + 2);
}
const names = ["proposalIntakeState", "buildProposalIntakeUrl", "spSafeFileName", "proposalAttachmentPlan", "proposalAttachmentStatus", "driveItemRootPath", "proposalFolderNameFromUrl"];
const code = names.map(fn).join("\n") + "\nexport { " + names.join(", ") + " };";
const { proposalIntakeState, buildProposalIntakeUrl, proposalAttachmentPlan, proposalAttachmentStatus, driveItemRootPath, proposalFolderNameFromUrl } =
  await import("data:text/javascript;base64," + Buffer.from(code, "utf8").toString("base64"));

const project = { id: "p1", name: "SUNY Stony Brook Greenhouse", projectNumber: "" };

test("hidden unless a pipeline project is selected", () => {
  assert.equal(proposalIntakeState(null, false, null, 0).show, false);
  assert.equal(proposalIntakeState(project, false, { msgId: "m" }, 0).show, false);
});

test("an email not filed yet shows the row but cannot run", () => {
  const st = proposalIntakeState(project, true, null, { status: "missing", missing: 2 });
  assert.equal(st.show, true);
  assert.equal(st.canRun, false);
  assert.match(st.text, /Save to Project/);
  assert.equal(st.note, "");
  assert.equal(st.fileLabel, "");
});

test("a filed email can run; where its attachments stand is said plainly", () => {
  const saved = { msgId: "m" };
  const none = proposalIntakeState(project, true, saved, { status: "none", missing: 0 });
  assert.equal(none.canRun, true);
  assert.equal(none.note, "");
  const two = proposalIntakeState(project, true, saved, { status: "missing", missing: 2 });
  assert.match(two.note, /2 attachments are not in the project's Proposals folder/);
  assert.equal(two.fileLabel, "📎 File 2 attachments to the Proposals folder");
  const one = proposalIntakeState(project, true, saved, { status: "missing", missing: 1 });
  assert.match(one.note, /1 attachment is not/);
  const nofolder = proposalIntakeState(project, true, saved, { status: "nofolder", missing: 0 });
  assert.match(nofolder.note, /no proposal folder yet/);
  assert.equal(nofolder.fileLabel, "");
  const filed = proposalIntakeState(project, true, saved, { status: "filed", missing: 0 });
  assert.equal(filed.noteKind, "ok");
  assert.equal(filed.fileLabel, "");
});

test("a project already set up offers a second read and says nothing changes by itself", () => {
  const st = proposalIntakeState({ ...project, rfpIntake: { appliedAt: "2026-12-27T18:00:00Z" } }, true, { msgId: "m" }, null);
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
  for (const id of ["proposalIntakeRow", "proposalIntakeText", "proposalIntakeBtn", "proposalIntakeNote", "proposalFileBtn", "proposalIntakeOpenPms"]) {
    assert.ok(html.includes('id="' + id + '"'), id + " missing from taskpane.html");
  }
  assert.ok(src.includes('b.onclick = openProposalIntakeChat'), "button not wired");
  // Refreshed on a project change and after a save / email change.
  const pipe = fn("applyPipelineUiRules"), ind = fn("refreshEmailSavedIndicator");
  assert.ok(pipe.includes("refreshProposalIntakeRow()"));
  assert.ok(ind.includes("refreshProposalIntakeRow()"));
});

const SIG = /^(image\d{0,4}|outlook-[a-z0-9]{6,12})( \(\d+\))?\.(png|jpe?g|gif|bmp)$/i;

test("the plan files what is missing, once, and leaves signature pictures and files already there", () => {
  const plan = proposalAttachmentPlan(["RFQ.pdf", "image001.png", "Scope: A/B.pdf", "rfq.PDF", ""], ["scope- a-b.pdf"], SIG);
  assert.deepEqual(plan.toUpload, ["RFQ.pdf"]);
  assert.deepEqual(plan.already, ["Scope: A/B.pdf"]);
});

test("attachment status: none, filed with the email, no folder, checking, missing, all there", () => {
  const p = { id: "p1", proposalFolderUrl: "https://setty.sharepoint.com/sites/x/Proposals/2026" };
  assert.equal(proposalAttachmentStatus(p, {}, ["image001.png"], null, SIG).status, "none");
  assert.equal(proposalAttachmentStatus(p, { spFolderUrl: "https://x" }, ["a.pdf"], null, SIG).status, "filed");
  assert.equal(proposalAttachmentStatus({ id: "p1" }, {}, ["a.pdf"], null, SIG).status, "nofolder");
  assert.equal(proposalAttachmentStatus(p, {}, ["a.pdf"], null, SIG).status, "checking");
  assert.deepEqual(proposalAttachmentStatus(p, {}, ["a.pdf", "b.pdf"], ["A.PDF"], SIG), { status: "missing", missing: 1 });
  assert.equal(proposalAttachmentStatus(p, {}, ["a.pdf"], ["a.pdf", "z.docx"], SIG).status, "filed");
  // A folder that could not be read counts as missing, so the File button shows and retries.
  assert.deepEqual(proposalAttachmentStatus(p, {}, ["a.pdf"], { error: "Graph 403" }, SIG), { status: "missing", missing: 1 });
});

test("the folder's path comes from what Graph returned, not from the link", () => {
  assert.equal(driveItemRootPath({ name: "2026 — SUNY Stony Brook Greenhouse", parentReference: { path: "/drives/b!x/root:" } }), "2026 — SUNY Stony Brook Greenhouse");
  assert.equal(driveItemRootPath({ name: "RFQ", parentReference: { path: "/drive/root:/2026%20Job/In" } }), "2026 Job/In/RFQ");
  assert.equal(driveItemRootPath({ name: "x", parentReference: {} }), "");
});

// The filing run against a fake SharePoint: the real functions, stubbed network.
function filing(env) {
  const body = ["spSafeFileName", "proposalAttachmentPlan", "driveItemRootPath", "proposalFolderNameFromUrl", "openEmailAttachmentNames", "mailboxFileAttachments", "loadProposalFolder", "attachmentDescription", "stampAttachmentDescriptions", "uploadToProposalFolder", "fileRequestAttachments"].map(fn).join("\n");
  const says = [];
  const run = new Function("env", "says", `
    const Office = { MailboxEnums: { AttachmentType: { File: "file" }, RestVersion: { v2_0: "v2" } }, context: { mailbox: { convertToRestId: id => "rest-" + id } } };
    const SIGNATURE_IMAGE_NAME_RE = ${SIG.toString()};
    const SP_SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024, PROPOSAL_FOLDER_MS = 600000, SP_PROPOSALS_DRIVE_ID = "PD";
    const _proposalFolders = new Map();
    let _proposalFiling = false, _proposalFileMsg = null, emailItem = null;
    const msalAccount = { name: "Pat Reviewer" };
    const refreshProposalIntakeRow = () => { if (_proposalFileMsg) says.push(_proposalFileMsg.kind + ": " + _proposalFileMsg.text); };
    const telemetryBegin = () => ({ detail: {} }), telemetryEnd = () => {};
    const humanizeError = e => e.message, getToken = async () => "tok";
    const encodeDrivePath = p => p.split("/").filter(Boolean).map(encodeURIComponent).join("/");
    const { graphFetch, fetchWithRetry, getOfficeFileAttachments, uploadLargeAttachmentToSharePoint } = env;
    ${body}
    return fileRequestAttachments;`)(env, says);
  return { run, says };
}
const att = name => ({ name, attachmentType: "file", isInline: false });
const bytes = n => new Uint8Array(n);

test("filing: uploads only what is missing, never over a file, and names a refusal", async () => {
  const puts = [], stamps = [];
  const env = {
    graphFetch: async (m, path) => path.includes("$select=id,name")
      ? { id: "F1", name: "2026 — Greenhouse", folder: {}, webUrl: "https://sp/f", parentReference: { driveId: "D1", path: "/drives/D1/root:" } }
      : { value: [{ name: "Scope.pdf" }] },
    fetchWithRetry: async (url, init) => { (init.method === "PATCH" ? stamps : puts).push({ url, method: init.method, body: init.body }); return url.includes("Locked") ? { ok: false, status: 403 } : { ok: true, status: 201 }; },
    getOfficeFileAttachments: async () => [
      { name: "RFQ.pdf", contentType: "application/pdf", bytes: bytes(10) },
      { name: "Scope.pdf", contentType: "application/pdf", bytes: bytes(10) },
      { name: "Locked.pdf", contentType: "application/pdf", bytes: bytes(10) },
    ],
    uploadLargeAttachmentToSharePoint: async () => { throw new Error("not expected"); },
  };
  const { run, says } = filing(env);
  const project = { id: "p1", proposalFolderUrl: "https://setty.sharepoint.com/sites/x/Proposals/2026" };
  await run(project, { itemId: "i1", subject: "RFQ for MEP design", from: { displayName: "Dana Owner", emailAddress: "dana@example.org" }, dateTimeCreated: "2026-12-18T15:00:00Z",
    attachments: [att("RFQ.pdf"), att("Scope.pdf"), att("Locked.pdf"), att("image001.png")] });
  // Only the file this run uploaded gets a description: not the one already
  // there, not the one SharePoint refused.
  assert.equal(stamps.length, 1);
  assert.ok(stamps[0].url.endsWith("/drives/D1/root:/2026%20%E2%80%94%20Greenhouse/RFQ.pdf"));
  assert.match(JSON.parse(stamps[0].body).description, /^Attachment to the email "RFQ for MEP design" from Dana Owner <dana@example\.org>, 2026-12-18\. .*Filed from Outlook by Pat Reviewer\.$/);
  assert.equal(puts.length, 2, "Scope.pdf is already there and the signature picture is skipped");
  assert.ok(puts.every(p => p.method === "PUT" && p.url.includes("conflictBehavior=fail")), "never replaces");
  assert.ok(puts[0].url.includes("/drives/D1/root:/2026%20%E2%80%94%20Greenhouse/RFQ.pdf:/content"));
  const last = says[says.length - 1];
  assert.match(last, /^warn: /);
  assert.match(last, /1 filed/);
  assert.match(last, /Locked\.pdf \(you do not have permission/);
});

test("filing: all filed says so; a link that is not a folder is refused; no folder is said", async () => {
  const ok = filing({
    graphFetch: async (m, path) => path.includes("$select=id,name") ? { id: "F1", name: "P", folder: {}, parentReference: { driveId: "D1", path: "/drives/D1/root:" } } : { value: [] },
    fetchWithRetry: async () => ({ ok: true, status: 201 }),
    getOfficeFileAttachments: async () => [{ name: "RFQ.pdf", contentType: "application/pdf", bytes: bytes(5) }],
    uploadLargeAttachmentToSharePoint: async () => true,
  });
  await ok.run({ id: "p1", proposalFolderUrl: "https://x/y" }, { itemId: "i", attachments: [att("RFQ.pdf")] });
  assert.match(ok.says[ok.says.length - 1], /^ok: ✓ 1 attachment filed/);

  let wrote = 0;
  const bad = filing({
    graphFetch: async () => ({ id: "X", name: "file.pdf", parentReference: { driveId: "D1", path: "/drives/D1/root:" } }),
    fetchWithRetry: async () => { wrote++; return { ok: true, status: 201 }; },
    getOfficeFileAttachments: async () => [], uploadLargeAttachmentToSharePoint: async () => true,
  });
  await bad.run({ id: "p1", proposalFolderUrl: "https://x/y" }, { itemId: "i", attachments: [att("RFQ.pdf")] });
  assert.match(bad.says[bad.says.length - 1], /does not open a SharePoint folder/);
  await bad.run({ id: "p2" }, { itemId: "i", attachments: [att("RFQ.pdf")] });
  assert.match(bad.says[bad.says.length - 1], /no proposal folder yet/);
  assert.equal(wrote, 0);
});

test("filing: a file Outlook does not hand over is named, not dropped", async () => {
  const t = filing({
    graphFetch: async (m, path) => path.includes("$select=id,name") ? { id: "F1", name: "P", folder: {}, parentReference: { driveId: "D1", path: "/drives/D1/root:" } } : { value: [] },
    fetchWithRetry: async () => ({ ok: true, status: 201 }),
    getOfficeFileAttachments: async () => [], uploadLargeAttachmentToSharePoint: async () => true,
  });
  await t.run({ id: "p1", proposalFolderUrl: "https://x/y" }, { itemId: "i", attachments: [att("RFQ.pdf")] });
  assert.match(t.says[t.says.length - 1], /RFQ\.pdf \(could not get the file from Outlook or the mailbox\)/);
});

test("filing: a file Outlook does not hand over is fetched from the mailbox", async () => {
  const puts = [], gets = [];
  const t = filing({
    graphFetch: async (m, path) => path.includes("/me/messages/")
      ? { value: [
          { "@odata.type": "#microsoft.graph.fileAttachment", id: "A1", name: "RFQ Document.pdf", contentType: "application/pdf", isInline: false },
          { "@odata.type": "#microsoft.graph.fileAttachment", id: "A2", name: "Other.pdf", contentType: "application/pdf", isInline: false },
          { "@odata.type": "#microsoft.graph.fileAttachment", id: "A3", name: "Small.pdf", contentType: "application/pdf", isInline: false } ] }
      : path.includes("$select=id,name") ? { id: "F1", name: "P", folder: {}, parentReference: { driveId: "D1", path: "/drives/D1/root:" } } : { value: [] },
    fetchWithRetry: async (url, init) => {
      if (url.includes("/$value")) { gets.push(url); return { ok: true, status: 200, arrayBuffer: async () => new ArrayBuffer(7) }; }
      if (init.method === "PUT") puts.push(url);
      return { ok: true, status: 201 };
    },
    // Outlook hands over the small file only.
    getOfficeFileAttachments: async () => [{ name: "Small.pdf", contentType: "application/pdf", bytes: bytes(5) }],
    uploadLargeAttachmentToSharePoint: async () => true,
  });
  await t.run({ id: "p1", proposalFolderUrl: "https://x/y" }, { itemId: "i9", attachments: [att("RFQ Document.pdf"), att("Small.pdf")] });
  assert.deepEqual(gets, ["https://graph.microsoft.com/v1.0/me/messages/rest-i9/attachments/A1/$value"], "only the missing, wanted file is downloaded");
  assert.equal(puts.length, 2);
  assert.ok(puts.some(u => u.includes("RFQ%20Document.pdf")));
  assert.match(t.says[t.says.length - 1], /^ok: ✓ 2 attachments filed/);
});

test("the save hook files only on a hand save to a pipeline project with a folder", () => {
  const save = fn("_doSaveToProjectRecordOnly");
  assert.ok(save.includes("if (!quiet && attachmentNames.length > 0 && !isProjectAwarded(projAtSave) && projAtSave.proposalFolderUrl) {"));
  assert.ok(save.includes("void fileRequestAttachments(projAtSave, snapItem);"));
});

test("the folder's name is the last part of its link, decoded", () => {
  assert.equal(proposalFolderNameFromUrl("https://setty.sharepoint.com/sites/NYCProjects/Proposals/2026%20%E2%80%94%20SUNY%20Stony%20Brook%20Greenhouse"), "2026 — SUNY Stony Brook Greenhouse");
  assert.equal(proposalFolderNameFromUrl("https://setty.sharepoint.com/sites/NYCProjects/Proposals/2026%20Job/?web=1"), "2026 Job");
  assert.equal(proposalFolderNameFromUrl("https://x/Proposals/100% CD job"), "100% CD job");
  assert.equal(proposalFolderNameFromUrl("not a link"), "");
  assert.equal(proposalFolderNameFromUrl(""), "");
});
