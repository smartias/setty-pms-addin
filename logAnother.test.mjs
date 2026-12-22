// One email can carry several submittals or RFIs. Once the first is logged the
// chip row hides the "Log as RFI / Submittal" buttons, so the chip row itself
// must offer "Log another": without it there was no way back to the form.
//
//   node --test logAnother.test.mjs
import { strict as assert } from "node:assert";
import test from "node:test";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
function fn(name) {
  const i = src.indexOf("function " + name + "(");
  assert.ok(i > 0, name + " not found in taskpane.js");
  const start = src.lastIndexOf("\n", i) + 1;
  return src.slice(start, src.indexOf("\n}", i) + 2);
}
const { logAnotherRowHtml } = await import("data:text/javascript;base64," +
  Buffer.from(fn("logAnotherRowHtml") + "\nexport { logAnotherRowHtml };", "utf8").toString("base64"));

const order = html => [...html.matchAll(/data-action="(log-another-\w+)"/g)].map(m => m[1]);

test("an email with a logged submittal offers another submittal first, then an RFI", () => {
  assert.deepEqual(order(logAnotherRowHtml([{ kind: "sub" }], true)), ["log-another-sub", "log-another-rfi"]);
});

test("an email with a logged RFI offers another RFI first", () => {
  assert.deepEqual(order(logAnotherRowHtml([{ kind: "rfi" }], true)), ["log-another-rfi", "log-another-sub"]);
});

test("nothing is offered with no logged item, or outside construction administration", () => {
  assert.equal(logAnotherRowHtml([], true), "");
  assert.equal(logAnotherRowHtml([{ kind: "sub" }], false), "");
});

test("the chip row renders the buttons and opens the forms", () => {
  const body = fn("refreshLoggedArtifactChips");
  assert.match(body, /logAnotherRowHtml\(artifacts,/);
  assert.match(body, /"log-another-sub"\) \{ prefillSub\(\); showView\("subView"\); \}/);
  assert.match(body, /"log-another-rfi"\) \{ prefillRfi\(\); showView\("rfiView"\); \}/);
});
