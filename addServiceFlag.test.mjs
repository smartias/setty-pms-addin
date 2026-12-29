// "Flag possible add service" in the Outlook pane: the pure rules, sliced out
// of taskpane.js, and the wiring the page needs.
//
//   node --test addServiceFlag.test.mjs
import { strict as assert } from "node:assert";
import test from "node:test";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
const html = readFileSync(new URL("./taskpane.html", import.meta.url), "utf8");
function fn(name) {
  const i = src.indexOf("function " + name + "(");
  assert.ok(i > 0, name + " not found in taskpane.js");
  return src.slice(i, src.indexOf("\n}", i) + 2);
}
const names = ["addServiceSubject", "addServiceLeadForEmail", "addServiceFlagState", "addServiceLeadFromEmail"];
const code = "const ADD_SERVICE_TITLE_MAX = 160, ADD_SERVICE_NOTE_MAX = 2000;\n" + names.map(fn).join("\n") + "\nexport { " + names.join(", ") + " };";
const { addServiceSubject, addServiceLeadForEmail, addServiceFlagState, addServiceLeadFromEmail } =
  await import("data:text/javascript;base64," + Buffer.from(code, "utf8").toString("base64"));

test("the title starts from the subject without RE: / FW:", () => {
  assert.equal(addServiceSubject("RE: FW: re:Added generator"), "Added generator");
  assert.equal(addServiceSubject("Review of drawings"), "Review of drawings");
  assert.equal(addServiceSubject(null), "");
});

test("shown only for an awarded project with an email open", () => {
  const p = { id: "p1" };
  assert.equal(addServiceFlagState(null, false, true, ["m"]).show, false);
  assert.equal(addServiceFlagState(p, false, true, ["m"]).show, false, "a pursuit has no contract to add to");
  assert.equal(addServiceFlagState(p, true, false, []).show, false);
  assert.deepEqual(addServiceFlagState(p, true, true, ["m"]), { show: true, flagged: null });
});

test("an email already flagged says so; a dismissed or started lead does not block", () => {
  const p = { addServiceLeads: [{ id: "a", title: "x", emailId: "m1", status: "dismissed" }, { id: "b", title: "y", emailId: "m2", status: "open" }, { id: "c", title: "z", status: "open" }] };
  assert.equal(addServiceLeadForEmail(p, ["m1"]), null);
  assert.equal(addServiceLeadForEmail(p, ["zzz", "m2"]).id, "b");
  assert.equal(addServiceLeadForEmail(p, []), null);
  assert.equal(addServiceFlagState(p, true, true, ["m2"]).flagged.id, "b");
});

test("the stored lead has the fields the PMS Add Services list reads", () => {
  const email = { subject: "s", from: "Dana Reyes", date: "2026-12-05", id: "m9" };
  const ctx = { id: "addin-1", at: "2026-12-28T15:00:00.000Z", by: "pm@setty.com" };
  assert.ok(addServiceLeadFromEmail({ title: "  " }, email, ctx).error);
  const { lead } = addServiceLeadFromEmail({ title: " Added generator ", note: "after DD", estFee: "8000" }, email, ctx);
  assert.deepEqual(lead, {
    id: "addin-1", title: "Added generator", note: "after DD", source: "email", ref: "Dana Reyes, 12/05/2026",
    estFee: 8000, status: "open", at: "2026-12-28T15:00:00.000Z", by: "pm@setty.com", emailId: "m9",
  });
  assert.equal(addServiceLeadFromEmail({ title: "x", estFee: "abc" }, email, ctx).lead.estFee, 0);
});

test("the page has the row and the pane wires it", () => {
  for (const id of ["addServiceFlagRow", "addServiceFlagBtn", "addServiceFlagForm", "addServiceFlagTitle", "addServiceFlagNote", "addServiceFlagFee", "addServiceFlagSave", "addServiceFlagCancel", "addServiceFlagMsg", "addServiceFlagOpenPms"])
    assert.ok(html.includes('id="' + id + '"'), id + " missing from taskpane.html");
  assert.ok(src.includes('getElementById("addServiceFlagBtn"); if (b) b.onclick = openAddServiceFlagForm'));
  assert.ok(/applyLocalChangeAndSave\(projectId, \(p\) => \{\s*\/\/[^\n]*\n\s*if \(addServiceLeadForEmail\(p, ids\)\) return p;/.test(src), "the save re-checks the fresh project before adding");
  assert.ok(src.includes("SettyPMS.html#pendingcos"));
});

test("the flag button sits under More actions, not at the top of the pane", () => {
  const html = readFileSync(new URL("./taskpane.html", import.meta.url), "utf8");
  const open = html.indexOf('<details class="more-expander" id="moreActions">');
  const row = html.indexOf('id="addServiceFlagRow"');
  assert.ok(open > 0 && row > open && row < html.indexOf("</details>", open));
  assert.equal(html.split('id="addServiceFlagRow"').length, 2, "one copy");
});
