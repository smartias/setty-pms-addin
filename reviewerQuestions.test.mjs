// Claude's questions for the reviewer are saved on the review
// (aiReview.reviewerQuestions): the reviewer reads this pane and the
// assignment email, not the Claude chat.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");
const fn = name => { const a = src.indexOf("function " + name + "("); assert.ok(a >= 0, name); return src.slice(a, src.indexOf("\n}\n", a) + 2); };

test("the assignment email leads Claude's section with the questions", () => {
  const caAiEmailHtml = new Function("caEmailCaption", fn("caAiEmailHtml") + "\nreturn caAiEmailHtml;")(t => "<i>" + t + "</i>");
  const html = caAiEmailHtml("submittal", { suggestedResponse: "1. Fix it.", redFlags: ["Flag one"], reviewerQuestions: ["Is <Revise> right?", "  ", null, "Second one"] });
  assert.match(html, /Questions for you/);
  assert.match(html, /<li[^>]*>Is &lt;Revise&gt; right\?<\/li><li[^>]*>Second one<\/li><\/ol>/);
  assert.ok(html.indexOf("Questions for you") < html.indexOf("Red flags"));
  assert.ok(html.indexOf("Questions for you") < html.indexOf("Suggested review comments"));
  assert.ok(!caAiEmailHtml("rfi", { suggestedResponse: "x" }).includes("Questions for you"), "no box without questions");
  assert.ok(!caAiEmailHtml("rfi", { suggestedResponse: "x", reviewerQuestions: [" "] }).includes("Questions for you"));
});

test("the pane's review panel shows the questions before the red flags", () => {
  const panel = fn("renderCaAiReviewPanel");
  const q = panel.indexOf('data-ca="questions"');
  assert.ok(q > 0, "questions box in the panel");
  assert.ok(q < panel.indexOf("Red flags"));
  assert.ok(panel.slice(q, q + 900).includes("${esc(q)}"), "each question is escaped");
});

test("the Send to Claude request says the reviewer does not read the chat", () => {
  assert.match(src, /const CA_REVIEWER_QUESTIONS_ASK = " The reviewing engineer will usually not read this chat, only what you save: put every question they have to answer in save_ca_review's reviewerQuestions/);
  assert.ok(src.includes('backload_ca_item." + CA_REVIEWER_QUESTIONS_ASK,'));
});
