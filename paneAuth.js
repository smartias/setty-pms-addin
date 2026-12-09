// Microsoft sign-in for the Outlook and Word panes (plain script, hung on
// window.SettyPaneAuth; paneAuth.test.mjs).
//
// A browser app's Microsoft sign-in lasts 24 hours, and inside an Office pane
// it cannot be renewed quietly, so people were asked to sign in again every
// day. Current Outlook and Word can hand the pane a token for the account the
// person is already signed in to Office with (Microsoft calls this nested app
// authentication). When the host offers that, the pane uses it and never shows
// its own sign-in. When it does not (older Office, a refusal from the host),
// the pane signs in with its own popup exactly as before.
//
// Azure: the app registration needs the SPA redirect URI
// brk-multihub://smartias.github.io for the host to answer.
(function (root) {
  "use strict";

  // Set when the person pressed Sign out while the host was supplying the
  // account: the host would sign them straight back in on the next open.
  const SIGNED_OUT_KEY = "settyPms:paneSignedOut";
  // Set when the host's sign-in failed and the pane fell back to its own popup.
  // The host is not asked again for a week, so a broken host does not cost a
  // failed attempt on every open.
  const NESTED_OFF_KEY = "settyPms:nestedAuthOffAt";
  const NESTED_OFF_MS = 7 * 24 * 60 * 60 * 1000;

  function store() { try { return root.localStorage || null; } catch (_) { return null; } }
  function getFlag(k) { try { const s = store(); return s ? s.getItem(k) : null; } catch (_) { return null; } }
  function setFlag(k, v) { try { const s = store(); if (s) { if (v == null) s.removeItem(k); else s.setItem(k, String(v)); } } catch (_) {} }

  function hostSupportsNested(Office) {
    try { return !!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1"); }
    catch (_) { return false; }
  }
  function nestedSwitchedOff(now) {
    const at = Number(getFlag(NESTED_OFF_KEY)) || 0;
    return at > 0 && (now || Date.now()) - at < NESTED_OFF_MS;
  }
  // createNestablePublicClientApplication quietly returns an ordinary client
  // when the host does not answer. The nested client refuses getTokenCache();
  // the ordinary one returns it. That is the public difference between them.
  function isNestedApp(app) {
    try { app.getTokenCache(); return false; } catch (_) { return true; }
  }
  function isCancel(e) {
    const s = String((e && (e.errorCode || e.code)) || "") + " " + String((e && e.message) || "");
    return /user_cancel/i.test(s);
  }

  async function standardApp(msal, config) {
    const app = new msal.PublicClientApplication(config);
    await app.initialize();
    return app;
  }

  // -> { app, nested, msal, config }. Never throws for want of the host.
  async function create(msal, config, Office) {
    const state = { app: null, nested: false, msal, config };
    if (typeof msal.createNestablePublicClientApplication === "function" &&
        hostSupportsNested(Office) && !nestedSwitchedOff()) {
      try {
        state.app = await msal.createNestablePublicClientApplication(config);
        state.nested = isNestedApp(state.app);
      } catch (e) {
        console.warn("[pane-auth] host sign-in not available, using the pane's own:", e && e.message);
        state.app = null;
      }
    }
    if (!state.app) state.app = await standardApp(msal, config);
    return state;
  }

  // The account to open the pane with, or null to show the sign-in view.
  async function restore(state, scopes, lastAccountId) {
    if (state.nested) {
      if (getFlag(SIGNED_OUT_KEY)) return null;
      try {
        // No account named: the host answers for whoever is signed in to Office.
        const r = await state.app.acquireTokenSilent({ scopes });
        if (r && r.account) return r.account;
      } catch (e) {
        console.warn("[pane-auth] host could not sign in silently:", e && (e.errorCode || e.message));
      }
    }
    const accounts = state.app.getAllAccounts();
    return accounts.find(a => a.homeAccountId === lastAccountId) || accounts[0] || null;
  }

  // The Sign in button. Asks the host first; if the host fails for any reason
  // but the person cancelling, switches this pane to its own popup for good.
  async function signIn(state, scopes) {
    setFlag(SIGNED_OUT_KEY, null);
    if (state.nested) {
      try { return await state.app.acquireTokenPopup({ scopes }); }
      catch (e) {
        if (isCancel(e)) throw e;
        console.warn("[pane-auth] host sign-in failed, falling back to the pane's own:", e && (e.errorCode || e.message));
        setFlag(NESTED_OFF_KEY, Date.now());
        state.app = await standardApp(state.msal, state.config);
        state.nested = false;
      }
    }
    return state.app.loginPopup({ scopes });
  }

  async function signOut(state, account) {
    if (state.nested) { setFlag(SIGNED_OUT_KEY, "1"); return; }   // the host owns the account; nothing to log out of
    await state.app.logoutPopup({ account });
  }

  const api = { create, restore, signIn, signOut, hostSupportsNested, nestedSwitchedOff, isNestedApp, isCancel,
                SIGNED_OUT_KEY, NESTED_OFF_KEY };
  root.SettyPaneAuth = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
