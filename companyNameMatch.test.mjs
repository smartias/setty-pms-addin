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
vm.runInNewContext(["companySquashName", "companyLookupPattern", "companyLookupFilter", "pickDirectoryCompany"].map(grab).join("\n") +
  "\nthis.squash = companySquashName; this.pattern = companyLookupPattern; this.filter = companyLookupFilter; this.pick = pickDirectoryCompany;", ctx);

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

test("the read looks in the name, the legal name and the AKA list, and falls back to the name alone", () => {
  assert.equal(decodeURIComponent(ctx.filter("*SCA*")), 'or=(client->>name.ilike."*SCA*",client->>legalName.ilike."*SCA*",client->>aka.ilike."*SCA*")');
  assert.ok(src.includes('let all = await fetch(base + companyLookupFilter(pat), { headers: SB_HEADERS });'));
  assert.ok(src.includes('if (!all.ok) all = await fetch(base + "client->>name=ilike." + encodeURIComponent(pat), { headers: SB_HEADERS });'));
  assert.ok(src.includes("const existing = pickDirectoryCompany(rows, targetCompany);"));
});

test("a name picks the directory company by exact name, spelling, other name, then prefix", () => {
  const row = (name, extra) => ({ id: name, client: Object.assign({ name }, extra) });
  const rows = [row("Scalable Design"), row("School Construction Authority - New York City", { aka: ["SCA", "NYC SCA"] }),
    row("Ayon Studio", { legalName: "AYON Studio Architecture . Preservation, P.C." }), row("Perkins and Will"), row("OGS - New York State")];
  assert.equal(ctx.pick(rows, "SCA").id, "School Construction Authority - New York City");
  assert.equal(ctx.pick(rows, "nyc sca").id, "School Construction Authority - New York City");
  assert.equal(ctx.pick(rows, "Ayon Studio Architecture Preservation PC").id, "Ayon Studio");
  assert.equal(ctx.pick(rows, "Perkins&Will").id, "Perkins and Will");
  assert.equal(ctx.pick(rows, "OGS").id, "OGS - New York State");
  assert.equal(ctx.pick(rows, "scalable design").id, "Scalable Design");
  assert.equal(ctx.pick(rows, "Brand New Firm"), undefined);
  assert.equal(ctx.pick(rows, ""), undefined);
});
