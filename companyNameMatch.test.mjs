// A contact saved from Outlook goes under the directory company its firm name
// refers to, however the email spells it: "Perkins&Will" is the directory's
// "Perkins and Will", not a second company.
//
//   node --test companyNameMatch.test.mjs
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
vm.runInNewContext(["companySquashName", "companyLookupPattern"].map(grab).join("\n") +
  "\nthis.squash = companySquashName; this.pattern = companyLookupPattern;", ctx);

test("& and + read as and; punctuation and legal suffixes are ignored", () => {
  const want = ctx.squash("Perkins and Will");
  for (const v of ["Perkins&Will", "Perkins & Will", "PERKINS + WILL", "Perkins and Will, Inc."]) assert.equal(ctx.squash(v), want, v);
  assert.notEqual(ctx.squash("Perkins Eastman"), want);
});

test("the directory read asks for the first real word, so another spelling is still returned", () => {
  assert.equal(ctx.pattern("Perkins&Will"), "*Perkins*");
  assert.equal(ctx.pattern("Perkins and Will"), "*Perkins*");
  assert.equal(ctx.pattern("OGS"), "*OGS*");
  assert.equal(ctx.pattern("The Code Green Solutions LLC"), "*Code*", "so the shorter directory name \"Code Green\" is returned too");
  assert.equal(ctx.pattern("AB"), "*AB*", "no long word: the whole name");
  assert.equal(ctx.pattern("50%_Off Co"), "*Off*");
  assert.equal(ctx.pattern("A_B"), "*A\\_B*", "LIKE wildcards in the fallback are escaped");
});

test("the contact save uses both", () => {
  assert.ok(src.includes('encodeURIComponent(companyLookupPattern(targetCompany))'));
  assert.ok(src.includes("const squashName = companySquashName;"));
});
