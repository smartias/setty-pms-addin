// The small line that tells pursuits of one job apart in the pane: a pipeline
// project shows its prime, an awarded project keeps its number.
//
//   node --test pipelinePrimeLabel.test.mjs
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");
const grab = name => {
  const m = src.match(new RegExp("\\nfunction " + name + "\\([\\s\\S]*?\\n\\}\\n"));
  assert.ok(m, name + " not found");
  return m[0];
};
const ctx = {};
vm.runInNewContext(
  "function isProjectAwarded(p){ return !/^Proposal/.test(p.status || ''); }\n" +
  ["isSettyFirm", "pipelinePrimeOf", "projectSmallLabel", "selectedProjectBadgeLabel", "spFolderHintWanted"].map(grab).join("\n") +
  "\nthis.small = projectSmallLabel; this.badge = selectedProjectBadgeLabel; this.prime = pipelinePrimeOf; this.hint = spFolderHintWanted;", ctx);

const awarded = { status: "In Progress", projectNumber: "SAPX256010.00", name: "Lab Fit-out", prime: "Arch Partners" };
const pursuit = { status: "Proposal Due", projectNumber: "", name: "Greenhouse (BuildCo)", prime: "BuildCo" };

test("an awarded project is unchanged: its number, no prime", () => {
  assert.equal(ctx.small(awarded), "SAPX256010.00");
  assert.equal(ctx.badge(awarded), "✓ SAPX256010.00 — Lab Fit-out");
  assert.equal(ctx.prime(awarded), "");
});

test("a pipeline project shows who it is with", () => {
  assert.equal(ctx.small(pursuit), "with BuildCo");
  assert.equal(ctx.badge(pursuit), "✓ Greenhouse (BuildCo) (Pipeline · with BuildCo)");
  assert.equal(ctx.small({ ...pursuit, projectNumber: "P-2601" }), "with BuildCo", "the prime, not the number");
});

test("fallbacks: the client, then the number, then nothing", () => {
  assert.equal(ctx.small({ status: "Proposal Due", prime: "Setty", clientName: "State University" }), "with State University");
  assert.equal(ctx.small({ status: "Proposal Due", prime: "", projectNumber: "P-2601" }), "P-2601");
  assert.equal(ctx.badge({ status: "Proposal Due", prime: "", projectNumber: "P-2601", name: "X" }), "✓ P-2601 — X (Pipeline)");
  assert.equal(ctx.small({ status: "Proposal Due" }), "");
});

test("the picker, the suggestions and the badge all use it, and the picker searches the prime", () => {
  assert.ok(src.includes('<div class="proj-num">${escHtml(projectSmallLabel(p))}</div>'));
  assert.ok(src.includes('<div class="sc-num">${escHtml(projectSmallLabel(r.project))}${teamTag}</div>'));
  assert.equal(src.split("selectedProjectBadgeLabel(selectedProject)").length - 1, 2);
  assert.ok(src.includes("pipelinePrimeOf(p).toLowerCase().includes(q)"));
});

test("the 'SharePoint folder not set up' hint is for awarded projects only", () => {
  assert.equal(ctx.hint({ status: "In Progress", projectFolderUrl: "" }), true);
  assert.equal(ctx.hint({ status: "In Progress", projectFolderUrl: "https://example.org/f" }), false);
  assert.equal(ctx.hint({ status: "Proposal Due", projectFolderUrl: "" }), false, "a pursuit gets its folder at award");
  assert.equal(ctx.hint({ status: "Proposal Submitted" }), false);
  assert.equal(ctx.hint(null), false);
  assert.ok(src.includes('spHint.style.display = spFolderHintWanted(selectedProject) ? "block" : "none";'));
});
