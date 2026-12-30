// Opening a log form on a record whose CA log lives elsewhere switches first.
import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
const at = src.indexOf("function goToCaLogProject()");
const fnSrc = src.slice(at, src.indexOf("\n}\n", at) + 3);
const projects = [
  { id: "up", projectNumber: "X.00" },
  { id: "wh", projectNumber: "X.01", caLogProjectId: "up" },
  { id: "lost", projectNumber: "Y", caLogProjectId: "gone" },
];
function open(id) {
  let picked = null;
  const run = new Function("selectedProject", "getProjectById", "setSelectedProject", fnSrc + "return goToCaLogProject();");
  const note = run(projects.find(p => p.id === id), i => projects.find(p => p.id === i), p => { picked = p.id; });
  return { note, picked };
}

test("switches to the record that holds the log and says so", () => {
  assert.deepEqual(open("wh"), { note: "Switched to X.00: RFIs and submittals for X.01 are logged there.", picked: "up" });
});
test("stays put with no setting, or one that names a missing project", () => {
  assert.deepEqual(open("up"), { note: "", picked: null });
  assert.deepEqual(open("lost"), { note: "", picked: null });
});
