// "Answer ready - hand to CA" in the Log Response / Log Review views: saves the
// answer and sets answerReady on the item without issuing it. The database
// emails the CA group when that field appears; the pane sends nothing itself.
//
//   node --test answerReady.test.mjs
import { strict as assert } from "node:assert";
import test from "node:test";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8").replace(/\r\n/g, "\n");
const html = readFileSync(new URL("./taskpane.html", import.meta.url), "utf8");
function fn(name) {
  const i = src.indexOf("function " + name + "(");
  assert.ok(i > 0, name + " not found in taskpane.js");
  const start = src.lastIndexOf("\n", i) + 1;
  return src.slice(start, src.indexOf("\n}", i) + 2);
}
const line = re => { const m = src.match(re); assert.ok(m, String(re)); return m[0]; };
const { caAnswerReadyPatch, caAnswerReadyNote } = await import("data:text/javascript;base64," + Buffer.from([
  line(/^const RFI_OPEN_STATUSES = .*$/m), line(/^const SUB_OPEN_STATUSES = .*$/m),
  line(/^function caAgoLabel\(m\).*$/m),
  fn("caAnswerReadyPatch"), fn("caAnswerReadyNote"),
  "export { caAnswerReadyPatch, caAnswerReadyNote };",
].join("\n"), "utf8").toString("base64"));

const now = "2026-12-23T18:00:00.000Z";

test("an open RFI with a response is handed over; status and dates are not touched", () => {
  const r = caAnswerReadyPatch("rfi", { id: "1", status: "Open" }, "  Use detail 5/M501.  ", "", "Ana Diaz", now);
  assert.deepEqual(r, { patch: { response: "Use detail 5/M501.", answerReady: { at: now, by: "Ana Diaz" } } });
  assert.ok(!("status" in r.patch) && !("dateResponded" in r.patch));
});

test("a submittal keeps its stamp and comments; a stamp alone is enough", () => {
  assert.deepEqual(caAnswerReadyPatch("sub", { status: "Under Review" }, "See notes", "Approved as Noted", "", now).patch,
    { stamp: "Approved as Noted", comments: "See notes", answerReady: { at: now, by: "(unknown)" } });
  assert.ok(caAnswerReadyPatch("sub", { status: "Received" }, "", "Approved", "A", now).patch);
});

test("nothing to hand over: no text, an item already issued, or no item", () => {
  assert.match(caAnswerReadyPatch("rfi", { status: "Open" }, "   ", "", "A", now).error, /response text/);
  assert.match(caAnswerReadyPatch("sub", { status: "Received" }, "", "\u2014", "A", now).error, /stamp or enter/);
  assert.match(caAnswerReadyPatch("rfi", { status: "Responded" }, "x", "", "A", now).error, /already Responded/);
  assert.match(caAnswerReadyPatch("sub", { status: "Returned" }, "x", "Approved", "A", now).error, /already Returned/);
  assert.match(caAnswerReadyPatch("rfi", null, "x", "", "A", now).error, /not found/);
});

test("the note shows who handed it over, only while the item is open", () => {
  const ar = { at: new Date(Date.now() - 5 * 60000).toISOString(), by: "Ana Diaz" };
  assert.match(caAnswerReadyNote("rfi", { status: "Open", answerReady: ar }), /handed to CA by Ana Diaz 5 min ago/);
  assert.equal(caAnswerReadyNote("rfi", { status: "Responded", answerReady: ar }), "");
  assert.equal(caAnswerReadyNote("sub", { status: "Received" }), "");
});

test("both views have the button, and it is wired to the save", () => {
  for (const id of ["rfiAnswerReadyBtn", "subAnswerReadyBtn", "rfiAnswerReadyNote", "subAnswerReadyNote"]) assert.ok(html.includes(`id="${id}"`), id);
  assert.match(src, /rfiReadyBtn\.onclick = \(\) => handCaAnswerToCa\("rfi"\)/);
  assert.match(src, /subReadyBtn\.onclick = \(\) => handCaAnswerToCa\("sub"\)/);
  const save = fn("handCaAnswerToCa");
  assert.match(save, /applyLocalChangeAndSave\(/);
  assert.ok(!/openComposeDraft|buildRfiResponseDocx|uploadAttachmentToSharePoint/.test(save), "handing over must not issue anything");
});

test("issuing from the pane clears the hand-off flag", () => {
  assert.match(fn("submitRfiResponse"), /RFI_OPEN_STATUSES\.has\(newStatus\) \? \{\} : \{ answerReady: undefined \}/);
  assert.match(fn("submitSubReview"), /SUB_OPEN_STATUSES\.has\(newStatus\) \? \{\} : \{ answerReady: undefined \}/);
});
