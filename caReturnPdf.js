// caReturnPdf.js — "Log response" / "Log review" as ONE PDF, attached to the draft.
//
// The cover page is the office's own form, the same one the PMS page makes
// (portalReturnDoc.js in setty-pms). It is uploaded to the item's OUT folder as
// a .docx, turned into a PDF by Word (Graph), and the files the person ticks go
// behind it (responsePdf.js): attachments of the open email, files in the
// item's SharePoint folder, or files from the computer. Nothing is ticked to
// start, no source file is changed, and no existing file is replaced.
//
// A plain script (window.CaReturnPdf). taskpane.js passes in everything that
// touches Office, Graph or the shared modules, so the rules here run in node
// (caReturnPdf.test.mjs).
(function (root) {
  "use strict";

  // The office printed in the form's header and footer, by the project's own
  // Setty entity. A copy of PROPOSAL_ENTITIES in setty-pms (SettyPMS.html):
  // change both.
  const ENTITIES = {
    "sa-ny": { legalName: "Setty & Associates, Ltd. PC", addressLines: ["149 W 36th Street, 8th Floor", "New York, NY 10018"], phone: "646-253-9000", fax: "646-224-8497" },
    "sa-va": { legalName: "Setty & Associates, Ltd. PC", addressLines: ["3040 Williams Drive, Suite 600", "Fairfax, VA 22031"], phone: "703-691-2115", fax: "703-691-8084" },
    "sai-dc": { legalName: "Setty & Associates International, PLLC", addressLines: ["1415 Elliot Place, NW", "Washington, DC 20007"], phone: "202-393-1523", fax: "" },
  };
  const entityFor = project => ENTITIES[project && project.proposalEntity] || ENTITIES["sa-ny"];

  // An attachment from a download link is refused by Outlook above about 25 MB.
  const ATTACH_MAX_BYTES = 20 * 1024 * 1024;

  const fileKind = name => /\.pdf$/i.test(name || "") ? "pdf" : /\.docx?$/i.test(name || "") ? "word" : "";

  // The form's text goes through htmlToText, which drops anything shaped like
  // a tag. Escape what the person typed so "< 2 in ... >" survives.
  const plainToHtml = s => String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

  // REVIEWER on a submittal: the people assigned to the item, else whoever
  // issues it. assignedTo holds TEAM ROW ids.
  function reviewerName(item, project, me) {
    const ids = (item && item.assignedTo) || [];
    const names = ((project && project.teamMembers) || []).filter(m => m && ids.includes(m.id) && m.name).map(m => m.name);
    return names.length ? names.join(" / ") : (me && me.name) || "";
  }

  // The job title after "By:": the signed-in person's own, from the staff
  // directory (by email, then by name). None on record: "".
  function issuerTitle(staff, me) {
    const low = v => String(v || "").trim().toLowerCase();
    const list = Array.isArray(staff) ? staff : [];
    const hit = (me && me.email && list.find(s => s && low(s.email) === low(me.email)))
      || (me && me.name && list.find(s => s && low(s.name) === low(me.name)));
    return String((hit && hit.title) || "").trim();
  }

  // The list the person ticks from. A file type that cannot go into a PDF is
  // shown but cannot be ticked, so nobody wonders where it went. Earlier
  // returns this page made are left out of the SharePoint ones.
  function choices(emailFiles, spFiles, isOwnReturnName) {
    const own = n => (isOwnReturnName ? isOwnReturnName(n) : false);
    const row = f => ({ ...f, kind: fileKind(f.name) });
    return (emailFiles || []).map(row)
      .concat((spFiles || []).filter(f => fileKind(f.name) && !own(f.name)).map(row));
  }

  // Graph upload that never replaces: the caller takes the next name on a clash.
  async function putNew(deps, driveId, folderPath, name, bytes, contentType) {
    const base = "https://graph.microsoft.com/v1.0/drives/" + driveId + "/root:/" + deps.encodePath(folderPath + "/" + name);
    const token = await deps.getToken();
    let res;
    if (bytes.length <= 4 * 1024 * 1024) {
      res = await deps.fetch(base + ":/content?@microsoft.graph.conflictBehavior=fail",
        { method: "PUT", headers: { Authorization: "Bearer " + token, "Content-Type": contentType }, body: bytes });
    } else {
      const s = await deps.fetch(base + ":/createUploadSession",
        { method: "POST", headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" },
          body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "fail" } }) });
      if (s.status === 409) return null;
      if (!s.ok) throw new Error("SharePoint refused the upload of " + name + " (" + s.status + ")");
      const url = (await s.json()).uploadUrl;
      const step = 32 * 320 * 1024;
      for (let at = 0; at < bytes.length; at += step) {
        const end = Math.min(at + step, bytes.length);
        res = await deps.fetch(url, { method: "PUT", headers: { "Content-Range": "bytes " + at + "-" + (end - 1) + "/" + bytes.length }, body: bytes.subarray(at, end) });
        if (!res.ok) break;
      }
    }
    if (res.status === 409) return null;
    if (!res.ok) throw new Error("SharePoint refused the upload of " + name + " (" + res.status + ")");
    const item = await res.json();
    if (!item || !item.id) throw new Error("SharePoint did not confirm " + name);
    return item;
  }

  // Save under nameOf(1), nameOf(2), ... : the first one not taken.
  async function saveNew(deps, driveId, folderPath, nameOf, bytes, contentType) {
    for (let rev = 1; rev <= 9; rev++) {
      const name = nameOf(rev);
      const item = await putNew(deps, driveId, folderPath, name, bytes, contentType);
      if (item) return { item, name, rev };
    }
    throw new Error("nine earlier copies already exist in the OUT folder");
  }

  async function driveItemPdf(deps, driveId, itemId, name) {
    const res = await deps.fetch("https://graph.microsoft.com/v1.0/drives/" + driveId + "/items/" + itemId + "/content?format=pdf",
      { headers: { Authorization: "Bearer " + await deps.getToken() } });
    if (!res.ok) throw new Error(name + " could not be turned into a PDF (" + res.status + ")");
    return new Uint8Array(await res.arrayBuffer());
  }

  // A Word file ticked to go behind the cover: put a copy in OUT, let Word
  // render it, remove that copy (only the item just made here).
  async function wordToPdf(deps, driveId, folderPath, name, bytes) {
    const temp = "_converting " + Date.now().toString(36) + " " + name.replace(/[\\/:*?"<>|#%]/g, "-");
    const item = await putNew(deps, driveId, folderPath, temp, bytes, "application/octet-stream");
    if (!item) throw new Error("Could not stage " + name + " for the PDF conversion. Try again.");
    try { return await driveItemPdf(deps, driveId, item.id, name); }
    finally {
      try {
        await deps.fetch("https://graph.microsoft.com/v1.0/drives/" + driveId + "/items/" + item.id,
          { method: "DELETE", headers: { Authorization: "Bearer " + await deps.getToken() } });
      } catch (e) { deps.report && deps.report(e, "removing a converted copy from OUT"); }
    }
  }

  // Build and save the PDF. Throws before anything is recorded if a ticked
  // file cannot be read: a return that silently lacks one is worse than none.
  //   type "rfi" | "submittal"; item carries the text being sent;
  //   picks [{ name, kind, bytes() }] in the order ticked; stamp: null or
  //   { page, place }.
  async function build(deps, input) {
    const { type, item, project, date, me, staff, driveId, outPath, picks, stamp } = input;
    const D = deps.D, R = deps.R;
    const reviewer = reviewerName(item, project, me);
    const nameFor = (rev, ext) => D.returnFileName(item, type, rev, date).replace(/\.docx$/, ext);

    const files = [];
    for (const p of picks || []) {
      deps.status("Reading " + p.name + "\u2026");
      let bytes = await p.bytes();
      let name = p.name;
      if (p.kind === "word") {
        deps.status("Turning " + name + " into a PDF\u2026");
        bytes = await wordToPdf(deps, driveId, outPath, name, bytes);
      }
      files.push({ name, bytes });
    }

    deps.status("Building the cover page\u2026");
    const itemForForm = type === "rfi"
      ? { ...item, response: plainToHtml(item.response) }
      : { ...item, comments: plainToHtml(item.comments) };
    const docx = await D.buildReturnDocx({
      entity: entityFor(project), project, item: itemForForm, type, date,
      reviewer, by: me.name, byTitle: issuerTitle(staff, me), logo: await deps.logo(),
    });
    const word = await saveNew(deps, driveId, outPath, rev => nameFor(rev, ".docx"), docx,
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    let pdf = await driveItemPdf(deps, driveId, word.item.id, word.name);

    let stampedOn = 0;
    if (files.length) {
      deps.status("Putting the files behind the cover page\u2026");
      const useStamp = type !== "rfi" && stamp;
      const merged = await R.mergePdfs(await deps.pdfLib(), pdf, files, useStamp
        ? { stamp: { fields: { stamp: item.stamp, reviewer, date }, page: stamp.page, place: stamp.place } } : undefined);
      pdf = merged.bytes;
      if (merged.stamped) stampedOn = stamp.page;
    }

    deps.status("Saving the PDF\u2026");
    const saved = await saveNew(deps, driveId, outPath, rev => nameFor(rev, ".pdf"), pdf, "application/pdf");
    return {
      fileName: saved.name, fileUrl: saved.item.webUrl || "", itemId: saved.item.id,
      size: pdf.length, attached: files.map(f => f.name), stampedOn,
    };
  }

  root.CaReturnPdf = { ENTITIES, ATTACH_MAX_BYTES, entityFor, fileKind, plainToHtml, reviewerName, issuerTitle, choices, saveNew, build };
})(typeof window !== "undefined" ? window : globalThis);
