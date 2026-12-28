// An assignment email names its own item: the pane reads the "Open in the
// PMS" link in the body, picks the project and shows the item's chip.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");
function fn(name) {
  const i = src.indexOf("function " + name + "(");
  assert.ok(i >= 0, name + " not found");
  return src.slice(i, src.indexOf("\n}", i) + 2);
}
const link = new Function(fn("caLinkFromBody") + "\nreturn caLinkFromBody;")();
const BASE = "https://smartias.github.io/setty-pms/SettyPMS.html#project:";

test("reads the project, kind and number from the link", () => {
  assert.deepEqual(link("<a href='" + BASE + "bxesxpi3:rfi:RFI-331'>Open in the PMS</a>"), { projectId: "bxesxpi3", kind: "rfi", number: "RFI-331" });
  assert.deepEqual(link('<a href="' + BASE + 'p1:submittal:232116-003-0">x</a>'), { projectId: "p1", kind: "sub", number: "232116-003-0" });
  assert.deepEqual(link("<a href='" + BASE + "p1:rfi:" + encodeURIComponent("BID RFI/337") + "'>x</a>"), { projectId: "p1", kind: "rfi", number: "BID RFI/337" });
});

test("reads a link Outlook wrapped (Safe Links), with &amp; in the HTML", () => {
  const wrapped = "https://nam02.safelinks.protection.outlook.com/?url=" + encodeURIComponent(BASE + "p1:submittal:" + encodeURIComponent("23 05 93-002")) + "&amp;data=05%7C02&amp;reserved=0";
  assert.deepEqual(link('<a href="' + wrapped + '">Open in the PMS</a>'), { projectId: "p1", kind: "sub", number: "23 05 93-002" });
});

test("the first link wins; a plain project link or no link is nothing", () => {
  assert.equal(link("<a href='" + BASE + "p1:rfi:7'>new</a> ... <a href='" + BASE + "p1:rfi:3'>quoted</a>").number, "7");
  assert.equal(link("<a href='" + BASE + "p1'>Open the project</a>"), null);
  assert.equal(link("<p>Hello</p>"), null);
  assert.equal(link(""), null);
  assert.equal(link(null), null);
});

test("the chip matches the named item on the same project only", () => {
  const names = (state, project, kind, record) => new Function("currentCaBodyLink", "currentCaBodyLinkGen", "itemContextGeneration",
    fn("caLinkNumberKey") + fn("caBodyLinkNames") + "\nreturn caBodyLinkNames;")(state.link, state.gen, 5)(project, kind, record);
  const l = { projectId: "p1", kind: "rfi", number: "RFI-331" };
  assert.equal(names({ link: l, gen: 5 }, { id: "p1" }, "rfi", { number: "rfi-331 " }), true);
  assert.equal(names({ link: l, gen: 5 }, { id: "p2" }, "rfi", { number: "RFI-331" }), false, "another project");
  assert.equal(names({ link: l, gen: 5 }, { id: "p1" }, "sub", { number: "RFI-331" }), false, "the other log");
  assert.equal(names({ link: l, gen: 5 }, { id: "p1" }, "rfi", { number: "RFI-332" }), false);
  assert.equal(names({ link: l, gen: 4 }, { id: "p1" }, "rfi", { number: "RFI-331" }), false, "a link read for the previous email");
  assert.equal(names({ link: null, gen: 5 }, { id: "p1" }, "rfi", { number: "" }), false);
});

test("the item list and the project pick both use it", () => {
  assert.ok(src.includes('caBodyLinkNames(project, "rfi", r)') && src.includes('caBodyLinkNames(project, "sub", s)'));
  assert.ok(src.includes('restoredVia = "assignment-link"'));
  assert.ok(/if \(!projectId && link\)/.test(src), "the link never overrides a project found another way");
});
