// The pane re-reads the tagged project's team when it regains focus and when
// the assign picker opens; teamRosterChanged decides whether anything repaints.
//
//   node --test teamRosterSync.test.mjs
import { strict as assert } from "node:assert";
import test from "node:test";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
function fn(name) {
  const i = src.indexOf("function " + name + "(");
  assert.ok(i > 0, name + " not found in taskpane.js");
  return src.slice(i, src.indexOf("\n}", i) + 2);
}
const code = fn("teamRosterChanged") + "\nexport { teamRosterChanged };";
const { teamRosterChanged } =
  await import("data:text/javascript;base64," + Buffer.from(code, "utf8").toString("base64"));

const ana = { id: "a1", name: "Ana", role: "Engineer", email: "ana@setty.com" };
const ben = { id: "b2", name: "Ben", role: "Director", email: "ben@setty.com" };

test("same roster, any order or email case, is not a change", () => {
  assert.equal(teamRosterChanged([ana, ben], [ben, { ...ana, email: "ANA@setty.com" }]), false);
  assert.equal(teamRosterChanged([], undefined), false);
  assert.equal(teamRosterChanged(null, []), false);
});

test("a person added or removed in the PMS is a change", () => {
  assert.equal(teamRosterChanged([ana], [ana, ben]), true);
  assert.equal(teamRosterChanged([ana, ben], [ben]), true);
});

test("a role, name or email edit is a change; fields the pane does not show are not", () => {
  assert.equal(teamRosterChanged([ana], [{ ...ana, role: "Director" }]), true);
  assert.equal(teamRosterChanged([ana], [{ ...ana, email: "" }]), true);
  assert.equal(teamRosterChanged([ana], [{ ...ana, rate: 250 }]), false);
});

test("rows without an id are ignored, as the assign picker ignores them", () => {
  assert.equal(teamRosterChanged([ana], [ana, { name: "No Id" }, null]), false);
});

test("the pane wires the sync to focus, visibility and the assign picker", () => {
  assert.ok(src.includes('window.addEventListener("focus", () => { syncSelectedProjectTeam(); })'));
  assert.ok(src.includes('document.addEventListener("visibilitychange"'));
  assert.ok(fn("openChipAssignPanel").includes("syncSelectedProjectTeam()"));
});
