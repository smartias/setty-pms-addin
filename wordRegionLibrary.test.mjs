// The Word pane saves into the library the project's folder is in (regional
// SharePoint sites, 2026-12). Templates stay on the NY library.
//
//   node --test wordRegionLibrary.test.mjs
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const JS = readFileSync(new URL("./word/taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
const HTML = readFileSync(new URL("./word/taskpane.html", import.meta.url), "utf8").replace(/\r\n/g, "\n");
const fnBody = (name) => {
  const m = new RegExp("\\n(async )?function " + name + "\\(").exec(JS);
  assert.ok(m, name + " not found");
  const rest = JS.slice(m.index + 1);
  const next = rest.slice(10).search(/\n(async )?function /);
  return next === -1 ? rest : rest.slice(0, next + 10);
};

test("word/taskpane.html loads spRegionDrive.js before taskpane.js", () => {
  const tag = HTML.indexOf('<script src="https://smartias.github.io/setty-pms/spRegionDrive.js"></script>');
  assert.ok(tag > 0, "script tag missing");
  assert.ok(tag < HTML.indexOf('<script src="taskpane.js'), "must load before taskpane.js");
});

test("no project action uses a fixed library", () => {
  assert.ok(!/\bSP_DRIVE_ID\b/.test(JS), "a bare SP_DRIVE_ID is still used");
  // NY_DRIVE_ID is only for the default and for templates.
  const uses = [...JS.matchAll(/NY_DRIVE_ID/g)].length;
  assert.equal(uses, 5, "NY_DRIVE_ID should be the constant, the default (twice) and the two template calls");
  assert.ok(fnBody("loadTemplates").includes("NY_DRIVE_ID"));
});

test("saving and browsing use the project's library", () => {
  const up = fnBody("uploadFileToSharePoint");
  assert.ok(up.includes("await resolveSpLibFor(project)") && up.includes("lib.driveId"));
  assert.ok(up.includes("spDrivePath(project.projectFolderUrl, lib.libraryUrl)"));
  assert.ok(fnBody("fetchAllChildFolders").includes("spLibDriveId()"));
  assert.ok(fnBody("spFileExists").includes("spLibDriveId()"));
  assert.ok(fnBody("refreshSpPickerForProject").includes("resolveSpLibFor("));
  assert.match(JS, /function spDrivePath\(spFolderUrl, libraryUrl\)/);
});

test("the team comes from the row's column", () => {
  assert.ok(JS.includes("pms_projects?select=id,team,project,version"));
  assert.ok(fnBody("resolveSpLibFor").includes("_projectTeamById.get(project.id)"));
  assert.ok(fnBody("resolveSpLibFor").includes("projectSpDriveChecked("));
});
