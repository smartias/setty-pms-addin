// Which Microsoft sign-in the Outlook and Word panes use (paneAuth.js): the
// account Office is already signed in with when the host offers it, the pane's
// own popup otherwise. The Microsoft library and the Office host are faked.
//
//   node --test paneAuth.test.mjs
import { strict as assert } from "node:assert";
import test from "node:test";
import { readFileSync } from "node:fs";
import vm from "node:vm";

const SRC = readFileSync(new URL("./paneAuth.js", import.meta.url), "utf8");
const SCOPES = ["User.Read", "Mail.Read"];
const HOST_ACCOUNT = { homeAccountId: "host", username: "pm@example.com" };
const SAVED_ACCOUNT = { homeAccountId: "saved", username: "pm@example.com" };

function makeStorage(seed = {}) {
  const data = new Map(Object.entries(seed));
  return {
    getItem: (k) => (data.has(k) ? data.get(k) : null),
    setItem: (k, v) => { data.set(k, String(v)); },
    removeItem: (k) => { data.delete(k); },
  };
}
function load(storage = makeStorage()) {
  const sandbox = { console: { warn() {}, log() {} }, localStorage: storage, Date, Number, String };
  sandbox.window = sandbox;
  vm.createContext(sandbox);
  vm.runInContext(SRC, sandbox);
  return sandbox.SettyPaneAuth;
}
const office = (supported) => ({ context: { requirements: { isSetSupported: (n, v) => supported && n === "NestedAppAuth" && v === "1.1" } } });

// host: "ok" | "needs-click" | "broken" | "absent". saved: accounts the popup client has cached.
function makeMsal({ host = "ok", saved = [] } = {}) {
  const log = [];
  const nestedApp = {
    getTokenCache() { throw new Error("unsupported"); },
    getAllAccounts: () => saved,
    async acquireTokenSilent(req) {
      log.push("host-silent");
      if (host !== "ok") throw Object.assign(new Error("no"), { errorCode: host === "broken" ? "invalid_request" : "interaction_required" });
      return { account: HOST_ACCOUNT, accessToken: "host-token", scopes: req.scopes };
    },
    async acquireTokenPopup() {
      log.push("host-prompt");
      if (host === "broken") throw Object.assign(new Error("redirect uri not registered"), { errorCode: "invalid_request" });
      if (host === "cancel") throw Object.assign(new Error("User cancelled the flow."), { errorCode: "user_cancelled" });
      return { account: HOST_ACCOUNT, accessToken: "host-token" };
    },
    logoutPopup() { throw new Error("unsupported"); },
  };
  class PublicClientApplication {
    async initialize() { log.push("popup-client"); }
    getTokenCache() { return {}; }
    getAllAccounts() { return saved; }
    async loginPopup() { log.push("popup"); return { account: SAVED_ACCOUNT, accessToken: "popup-token" }; }
    async logoutPopup() { log.push("popup-logout"); }
  }
  return {
    log,
    PublicClientApplication,
    async createNestablePublicClientApplication() {
      if (host === "absent") { const a = new PublicClientApplication(); await a.initialize(); return a; }
      return nestedApp;
    },
  };
}

test("an Office that offers its account signs the pane in with no prompt", async () => {
  const auth = load();
  const msal = makeMsal();
  const state = await auth.create(msal, {}, office(true));
  assert.equal(state.nested, true);
  assert.equal((await auth.restore(state, SCOPES, null)).homeAccountId, "host");
  assert.deepEqual(msal.log, ["host-silent"], "no popup client, no popup");
});

test("an older Office keeps the popup sign-in and the saved account", async () => {
  const auth = load();
  const msal = makeMsal({ saved: [{ homeAccountId: "other" }, SAVED_ACCOUNT] });
  const state = await auth.create(msal, {}, office(false));
  assert.equal(state.nested, false);
  assert.equal((await auth.restore(state, SCOPES, "saved")).homeAccountId, "saved");
  assert.equal((await auth.restore(state, SCOPES, "gone")).homeAccountId, "other", "falls back to the first account");
  assert.equal((await auth.signIn(state, SCOPES)).accessToken, "popup-token");
  assert.deepEqual(msal.log, ["popup-client", "popup"]);
});

test("a cached copy of the old Microsoft library still works", async () => {
  const auth = load();
  const msal = makeMsal();
  delete msal.createNestablePublicClientApplication;
  const state = await auth.create(msal, {}, office(true));
  assert.equal(state.nested, false);
});

test("a host that says it supports this but does not answer is treated as an older Office", async () => {
  const auth = load();
  const state = await auth.create(makeMsal({ host: "absent" }), {}, office(true));
  assert.equal(state.nested, false);
  assert.equal(await auth.restore(state, SCOPES, null), null);
});

test("when the host wants a click, the sign-in view shows and the button asks the host", async () => {
  const auth = load();
  const msal = makeMsal({ host: "needs-click" });
  const state = await auth.create(msal, {}, office(true));
  assert.equal(await auth.restore(state, SCOPES, null), null);
  assert.equal((await auth.signIn(state, SCOPES)).accessToken, "host-token");
  assert.equal(state.nested, true);
  assert.deepEqual(msal.log, ["host-silent", "host-prompt"]);
});

test("a host that cannot sign in at all hands over to the popup, and is not asked again for a week", async () => {
  const storage = makeStorage();
  const auth = load(storage);
  const msal = makeMsal({ host: "broken", saved: [SAVED_ACCOUNT] });
  const state = await auth.create(msal, {}, office(true));
  // The silent attempt failed, but an account saved by the popup still opens the pane.
  assert.equal((await auth.restore(state, SCOPES, "saved")).homeAccountId, "saved");
  const before = state.app;
  assert.equal((await auth.signIn(state, SCOPES)).accessToken, "popup-token");
  assert.equal(state.nested, false);
  assert.notEqual(state.app, before, "the pane must switch to the popup client");

  const next = await auth.create(makeMsal({ host: "ok" }), {}, office(true));
  assert.equal(next.nested, false, "the next open goes straight to the popup client");
  storage.setItem(auth.NESTED_OFF_KEY, String(Date.now() - 8 * 24 * 60 * 60 * 1000));
  const later = await auth.create(makeMsal({ host: "ok" }), {}, office(true));
  assert.equal(later.nested, true, "after a week the host is tried again");
});

test("cancelling the host's prompt is not a failure of the host", async () => {
  const auth = load();
  const msal = makeMsal({ host: "cancel" });
  const state = await auth.create(msal, {}, office(true));
  await assert.rejects(() => auth.signIn(state, SCOPES), /cancel/i);
  assert.equal(state.nested, true);
  assert.equal(auth.nestedSwitchedOff(), false);
});

test("Sign out sticks: the host does not sign the person straight back in", async () => {
  const storage = makeStorage();
  const auth = load(storage);
  const msal = makeMsal({ saved: [SAVED_ACCOUNT] });
  const state = await auth.create(msal, {}, office(true));
  await auth.signOut(state, HOST_ACCOUNT);   // must not call the nested client's logoutPopup, which throws

  const reopened = await auth.create(msal, {}, office(true));
  assert.equal(await auth.restore(reopened, SCOPES, "saved"), null, "the next open shows the sign-in view");
  await auth.signIn(reopened, SCOPES);
  assert.equal((await auth.restore(reopened, SCOPES, null)).homeAccountId, "host", "signing in clears it");
});

test("Sign out with the popup client still logs out of Microsoft", async () => {
  const auth = load();
  const msal = makeMsal();
  const state = await auth.create(msal, {}, office(false));
  await auth.signOut(state, SAVED_ACCOUNT);
  assert.deepEqual(msal.log, ["popup-client", "popup-logout"]);
});

test("both panes load paneAuth.js and the new library, before their own script", () => {
  for (const [file, prefix] of [["taskpane.html", ""], ["word/taskpane.html", "../"]]) {
    const html = readFileSync(new URL("./" + file, import.meta.url), "utf8");
    const lib = html.indexOf('src="' + prefix + 'msal-browser-4.30.0.min.js"');
    const helper = html.indexOf('src="' + prefix + 'paneAuth.js?v=');
    const pane = html.indexOf('src="taskpane.js?v=');
    assert.ok(lib > 0 && helper > lib && pane > helper, file + ": script order");
    const js = readFileSync(new URL("./" + file.replace(".html", ".js"), import.meta.url), "utf8");
    assert.ok(!/msalApp\.(loginPopup|logoutPopup)\(/.test(js), file + ": sign-in and sign-out go through SettyPaneAuth");
  }
});
