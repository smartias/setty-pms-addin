// The Outlook pane's new-version check: read the version the live taskpane.html
// carries, and build a reload URL that keeps Office's own query string.
//
//   node --test paneUpdate.test.mjs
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
const names = ["servedPaneVersion", "paneReloadUrl"];
const code = names.map(fn).join("\n") + "\nexport { " + names.join(", ") + " };";
const { servedPaneVersion, paneReloadUrl } =
  await import("data:text/javascript;base64," + Buffer.from(code, "utf8").toString("base64"));

test("reads the version from the real taskpane.html, matching its script tag", () => {
  const v = servedPaneVersion(html);
  assert.ok(v && /^\d{4}-\d{2}-\d{2}-/.test(v), "version not found: " + v);
  assert.ok(html.includes('taskpane.js?v=' + v + '"'), "taskpane.js ?v= does not match __appVersion");
});

test("no version in the page means no banner", () => {
  assert.equal(servedPaneVersion(""), null);
  assert.equal(servedPaneVersion(null), null);
  assert.equal(servedPaneVersion("<html>404</html>"), null);
});

test("the reload keeps Office's _host_Info and adds the new version", () => {
  const href = "https://smartias.github.io/setty-pms-addin/taskpane.html?_host_Info=Outlook$Win32$16.02$en-US$$$$0";
  const u = new URL(paneReloadUrl(href, "2026-12-04-x"));
  assert.equal(u.pathname, "/setty-pms-addin/taskpane.html");
  assert.equal(u.searchParams.get("_host_Info"), "Outlook$Win32$16.02$en-US$$$$0");
  assert.equal(u.searchParams.get("pmsv"), "2026-12-04-x");
  // A second reload replaces the value rather than piling up.
  const again = new URL(paneReloadUrl(u.toString(), "2026-12-05-y"));
  assert.deepEqual(again.searchParams.getAll("pmsv"), ["2026-12-05-y"]);
});

test("the check runs on pane open and on every email switch", () => {
  assert.equal((src.match(/void checkForPaneUpdate\(\);/g) || []).length, 2);
  assert.ok(html.includes('id="paneUpdateBanner"') && html.includes('id="paneUpdateBannerBtn"'));
});
