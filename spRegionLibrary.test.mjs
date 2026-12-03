// The Outlook pane files into the library the project's folder is in (the
// regional-sites rollout, 2026-12): the rule is spRegionDrive.js, served by the
// PMS site and loaded by taskpane.html; taskpane.js asks it via resolveSpIdsFor.
//
//   node --test spRegionLibrary.test.mjs
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const JS = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
// A function's text: up to the next top-level function (some bodies have an
// unindented "}" before their end).
const fnBody = (name) => {
  const i = JS.indexOf("async function " + name + "(");
  assert.ok(i > 0, name + " not found");
  const next = JS.slice(i + 1).search(/\n(async )?function /);
  return JS.slice(i, next === -1 ? undefined : i + 1 + next);
};
const HTML = readFileSync(new URL("./taskpane.html", import.meta.url), "utf8").replace(/\r\n/g, "\n");

test("taskpane.html loads spRegionDrive.js before taskpane.js", () => {
  const tag = HTML.indexOf('<script src="https://smartias.github.io/setty-pms/spRegionDrive.js"></script>');
  assert.ok(tag > 0, "script tag missing");
  assert.ok(tag < HTML.indexOf('<script src="taskpane.js'), "must load before taskpane.js");
});

test("every SharePoint filing asks for the project's library", () => {
  assert.equal([...JS.matchAll(/await resolveSpIds\(\)/g)].length, 0, "a filing still uses the fixed NY library");
  for (const name of ["linkEmailToArtifact", "_doSaveToSharePoint", "doSaveRfi", "submitRfiResponse",
    "doFileToExistingRfi", "doSaveSub", "submitSubReview", "doFileToExistingSub"]) {
    const body = fnBody(name);
    assert.match(body, /const \{ driveId, libraryUrl: spLibUrl \} = await resolveSpIdsFor\((selectedProject|freshProject)\)/, name);
    // Links stored on records are built from the same library, never the NY constant.
    assert.ok(!body.includes("SP_BASE_URL"), name + " builds a link from the NY library");
  }
});

test("folder links and drive paths take the library", () => {
  assert.match(JS, /function spDrivePath\(spFolderUrl, libraryUrl\)/);
  assert.equal([...JS.matchAll(/spDrivePath\(\w+\.spFolderUrl\)/g)].length, 0, "spDrivePath called without the library");
  const body = fnBody("uploadEmailToArtifactInFolder");
  assert.ok(body.includes("libraryUrl") && !/SP_BASE_URL \+ "\/" \+/.test(body));
});

test("resolveSpIdsFor reads the team from the row, not the project blob", () => {
  const body = fnBody("resolveSpIdsFor");
  assert.ok(body.includes("projectTeamOf(project)"));
  assert.ok(body.includes("projectSpDriveChecked("));
});
