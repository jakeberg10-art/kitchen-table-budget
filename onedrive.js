/* Kitchen Table Budget — OneDrive storage layer.
 * Gives the app the same small document-store API it used inside Claude (doc/collection, get/set/update/delete, onSnapshot),
 * but keeps the data as JSON files in the app's own OneDrive folder (OneDrive > Apps > Kitchen Table Budget).
 *
 * File layout (one JSON file per group, each holding a map of document keys):
 *   settings.json          categories, rules, plan, sync
 *   funds.json             one key per sinking fund
 *   debts.json             one key per debt
 *   months~YYYY-MM.json    ""  = that month's budget doc, "txns/<id>" = transactions
 *
 * Writes are applied on screen at once, queued (and kept in localStorage so nothing is lost if the app closes or
 * the sign-in expires), then saved with If-Match on the file's eTag. If someone else saved first, the file is
 * re-read and the queued changes are re-applied on top, so two people editing at once don't overwrite each other.
 */
(function () {
  "use strict";
  const CFG = window.KTB_CONFIG || {};
  const SCOPES = ["Files.ReadWrite.AppFolder"];
  const ROOT = "https://graph.microsoft.com/v1.0/me/drive/special/approot";
  const LS = "ktb:";
  const lsGet = k => { try { const v = localStorage.getItem(LS + k); return v ? JSON.parse(v) : null } catch (e) { return null } };
  const lsSet = (k, v) => { try { if (v == null) localStorage.removeItem(LS + k); else localStorage.setItem(LS + k, JSON.stringify(v)) } catch (e) { } };
  const clone = o => o == null ? o : JSON.parse(JSON.stringify(o));
  const rid = () => Math.random().toString(36).slice(2, 10) + Math.random().toString(36).slice(2, 6);

  /* ---------------- drive backends ---------------- */
  // Each backend: list() -> {name: eTag}, read(name) -> {data, etag} | null, write(name, data, etag|null) -> etag | throws {conflict:true}
  function graphDrive(getToken) {
    async function g(url, opt) {
      opt = opt || {};
      const t = await getToken();
      return fetch(url, Object.assign({}, opt, { headers: Object.assign({}, opt.headers || {}, { Authorization: "Bearer " + t }) }));
    }
    const enc = n => encodeURIComponent(n);
    return {
      async list() {
        const out = {}; let url = ROOT + "/children?$select=name,eTag&$top=999";
        while (url) { const r = await g(url); if (!r.ok) throw httpErr(r); const j = await r.json(); (j.value || []).forEach(i => out[i.name] = i.eTag); url = j["@odata.nextLink"] || null }
        return out;
      },
      async read(name) {
        // No $select here: on personal OneDrive, $select drops the download link from the reply.
        const r = await g(ROOT + ":/" + enc(name), { cache: "no-store" });
        if (r.status === 404) return null; if (!r.ok) throw httpErr(r);
        const m = await r.json(), dl = m["@microsoft.graph.downloadUrl"];
        const c = dl ? await fetch(dl, { cache: "no-store" }) : await g(ROOT + ":/" + enc(name) + ":/content", { cache: "no-store" });
        if (!c.ok) throw httpErr(c);
        const text = await c.text();
        return { data: text ? JSON.parse(text) : {}, etag: m.eTag };
      },
      async write(name, data, etag) {
        const h = { "Content-Type": "application/json" }; if (etag) h["If-Match"] = etag;
        const r = await g(ROOT + ":/" + enc(name) + ":/content" + (etag ? "" : "?@microsoft.graph.conflictBehavior=fail"), { method: "PUT", headers: h, body: JSON.stringify(data) });
        if (r.status === 412 || r.status === 409) throw { conflict: true };
        if (!r.ok) throw httpErr(r);
        return (await r.json()).eTag;
      }
    };
  }
  function httpErr(r) { const e = new Error("HTTP " + r.status); e.status = r.status; if (r.status === 507) e.code = "quota_exceeded"; return e }
  // In-memory drive for testing (shared between store instances to simulate two devices)
  function memoryDrive(shared) {
    shared = shared || {}; let n = 1;
    return {
      shared, async list() { const o = {}; for (const k in shared) o[k] = shared[k].etag; return o },
      async read(name) { const f = shared[name]; return f ? { data: clone(f.data), etag: f.etag } : null },
      async write(name, data, etag) { const f = shared[name]; if ((f && f.etag !== etag) || (!f && etag)) throw { conflict: true }; const e = "e" + (n++) + rid(); shared[name] = { data: clone(data), etag: e }; return e }
    };
  }

  /* ---------------- document store on top of a drive ---------------- */
  function createStore(drive) {
    const files = {};      // name -> {server:{data,etag}|null, view:{}, loaded, loading}
    const pend = {};       // name -> [mutation]  (persisted)
    const subs = new Set();
    const waiters = {};    // name -> [resolve]
    let online = true;

    const fileOf = path => { const s = path.split("/"); return s[0] === "months" ? { f: "months~" + s[1] + ".json", k: s.slice(2).join("/") } : { f: s[0] + ".json", k: s.slice(1).join("/") } };
    const applyOne = (map, m) => {
      if (m.op === "set") map[m.k] = clone(m.data);
      else if (m.op === "delete") delete map[m.k];
      else if (m.op === "update") map[m.k] = deepMerge(map[m.k] || {}, m.data);
      return map;
    };
    function deepMerge(a, b) { const o = Object.assign({}, a); for (const k in b) { const v = b[k]; o[k] = (v && typeof v === "object" && !Array.isArray(v) && a[k] && typeof a[k] === "object" && !Array.isArray(a[k])) ? deepMerge(a[k], v) : clone(v) } return o }
    const rebuild = f => { const F = files[f]; let map = clone(F.server ? F.server.data : {}) || {}; (pend[f] || []).forEach(m => applyOne(map, m)); F.view = map };
    const notify = f => subs.forEach(s => { if (s.f === f) s.fire() });
    const ensure = f => files[f] || (files[f] = { server: lsGet("file:" + f), view: {}, loaded: false, loading: null });

    // restore anything queued before the app closed
    try { for (let i = 0; i < localStorage.length; i++) { const k = localStorage.key(i); if (k && k.startsWith(LS + "pend:")) { const f = k.slice((LS + "pend:").length); pend[f] = lsGet("pend:" + f) || []; ensure(f); rebuild(f) } } } catch (e) { }

    async function load(f, force) {
      const F = ensure(f);
      if (F.loaded && !force) return F;
      if (F.loading) return F.loading;
      F.loading = (async () => {
        try { const r = await drive.read(f); F.server = r || { data: {}, etag: null }; lsSet("file:" + f, F.server); F.loaded = true; online = true; rebuild(f); notify(f) }
        catch (e) { online = false; if (!F.server) F.server = null; rebuild(f); status("Couldn't load " + f.replace(/\.json$/, "") + " from OneDrive (" + (e && (e.message || e.errorCode) || e) + "). Showing what this device saved last."); throw e }
        finally { F.loading = null }
        if ((pend[f] || []).length) schedule(f, 50);
        return F;
      })();
      return F.loading;
    }

    const timers = {}, flushing = {};
    function schedule(f, ms) { clearTimeout(timers[f]); timers[f] = setTimeout(() => flush(f), ms == null ? 350 : ms) }
    async function flush(f) {
      if (flushing[f] || !(pend[f] || []).length) return;
      flushing[f] = true; const F = ensure(f);
      try {
        for (let attempt = 0; attempt < 6; attempt++) {
          if (!F.loaded) await load(f);
          const batch = pend[f].slice();
          const next = batch.reduce((map, m) => applyOne(map, m), clone(F.server.data) || {});
          try {
            const etag = await drive.write(f, next, F.server.etag);
            F.server = { data: next, etag }; lsSet("file:" + f, F.server); online = true;
            pend[f] = pend[f].slice(batch.length); lsSet("pend:" + f, pend[f].length ? pend[f] : null);
            rebuild(f); notify(f); (waiters[f] || []).splice(0).forEach(w => w.ok());
            if (pend[f].length) continue;
            return;
          } catch (e) {
            if (e && e.conflict) { F.loaded = false; await load(f, true); continue }  // someone else saved: re-read and re-apply
            throw e;
          }
        }
      } catch (e) {
        online = false; status("Saved on this device. It will sync to OneDrive when the connection is back.");
        (waiters[f] || []).splice(0).forEach(w => w.ok());  // the change is kept locally; don't surface as a failure
        setTimeout(() => flush(f), 15000);
      } finally { flushing[f] = false; if ((pend[f] || []).length && online) schedule(f) }
    }
    function mutate(path, m) {
      const { f, k } = fileOf(path); ensure(f); m.k = k;
      (pend[f] = pend[f] || []).push(m); lsSet("pend:" + f, pend[f]);
      rebuild(f); notify(f); schedule(f);
      return new Promise(ok => (waiters[f] = waiters[f] || []).push({ ok }));
    }

    const meta = f => ({ fromCache: !ensure(f).loaded, hasPendingWrites: !!(pend[f] || []).length });
    function docSnap(path) { const { f, k } = fileOf(path); const v = ensure(f).view[k]; return { id: path.split("/").pop(), exists: v !== undefined, data: () => v, metadata: meta(f) } }
    function colSnap(path, n) {
      const { f, k } = fileOf(path + "/x"); const prefix = k.slice(0, -1), F = ensure(f);
      const docs = Object.keys(F.view).filter(key => key.startsWith(prefix) && key.length > prefix.length && !key.slice(prefix.length).includes("/")).sort().slice(0, n || 1000)
        .map(key => ({ id: key.slice(prefix.length), exists: true, data: () => F.view[key], metadata: meta(f) }));
      return { docs, size: docs.length, empty: !docs.length, metadata: meta(f), docChanges: () => [] };
    }
    function subscribe(f, fire) { const s = { f, fire }; subs.add(s); setTimeout(fire, 0); load(f).catch(() => { }); return () => subs.delete(s) }

    function doc(path) {
      return {
        id: path.split("/").pop(), path,
        get: async () => { await load(fileOf(path).f).catch(() => { }); return docSnap(path) },
        set: data => mutate(path, { op: "set", data }),
        update: data => mutate(path, { op: "update", data }),
        delete: () => mutate(path, { op: "delete" }),
        onSnapshot: (next) => subscribe(fileOf(path).f, () => next(docSnap(path))),
        collection: c => collection(path + "/" + c)
      };
    }
    function collection(path, n) {
      const q = {
        path, limit: x => collection(path, x), where: () => q, orderBy: () => q,
        get: async () => { await load(fileOf(path + "/x").f).catch(() => { }); return colSnap(path, n) },
        onSnapshot: (next) => subscribe(fileOf(path + "/x").f, () => next(colSnap(path, n))),
        doc: id => doc(path + "/" + (id || rid())),
        add: async data => { const d = doc(path + "/" + rid()); await d.set(data); return d }
      };
      return q;
    }

    // pick up the other person's changes
    async function poll() {
      if (document.visibilityState === "hidden") return;
      try {
        const remote = await drive.list(); online = true; let failed = false;
        for (const f in files) { const F = files[f]; if (flushing[f]) continue; if (!F.loaded || (remote[f] || null) !== (F.server && F.server.etag || null)) { F.loaded = false; await load(f, true).catch(() => { failed = true }) } }
        if (!failed) status("");
        for (const f in pend) if (pend[f].length) schedule(f, 10);
      } catch (e) { online = false }
    }

    async function exportAll() {
      const names = Object.keys(await drive.list()).filter(n => n.endsWith(".json"));
      const out = { app: "kitchen-table-budget", version: 1, exported: new Date().toISOString(), files: {} };
      for (const n of names) { const r = await drive.read(n); if (r) out.files[n.replace(/\.json$/, "")] = r.data }
      return out;
    }
    async function importAll(backup) {
      if (!backup || !backup.files) throw new Error("That file isn't a Kitchen Table Budget backup.");
      const remote = await drive.list();
      for (const name in backup.files) { const f = name + ".json"; let etag = remote[f] || null;
        for (let a = 0; a < 3; a++) { try { const e = await drive.write(f, backup.files[name], etag); files[f] = { server: { data: clone(backup.files[name]), etag: e }, view: {}, loaded: true }; lsSet("file:" + f, files[f].server); delete pend[f]; lsSet("pend:" + f, null); rebuild(f); notify(f); break } catch (e) { if (e && e.conflict) { etag = (await drive.list())[f] || null; continue } throw e } } }
    }
    async function isEmpty() { const r = await drive.list(); return !Object.keys(r).some(n => n.endsWith(".json")) }

    return { db: { doc, collection }, poll, exportAll, importAll, isEmpty, _files: files, _pend: pend, flushAll: () => Promise.all(Object.keys(pend).map(f => flush(f))) };
  }

  /* ---------------- people on this device ---------------- */
  const COLORS = ["#2F6FB0", "#C7703A", "#17694A", "#7A5AB5", "#B23A30", "#2A8A8A"];
  const avatar = (name, color) => "data:image/svg+xml," + encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64"><rect width="64" height="64" rx="32" fill="' + color + '"/><text x="32" y="42" font-family="Segoe UI,Arial,sans-serif" font-size="28" font-weight="700" fill="#fff" text-anchor="middle">' + ((name || "?").trim()[0] || "?").toUpperCase().replace(/[<&]/g, "") + '</text></svg>');
  const colorFor = s => { let h = 0; for (const c of String(s)) h = (h * 31 + c.charCodeAt(0)) >>> 0; return COLORS[h % COLORS.length] };
  function userShim() {
    const nm = () => lsGet("name") || "";
    const idOf = n => n ? "n:" + n.trim().toLowerCase() : null;
    const prof = id => { const n = String(id || "").startsWith("n:") ? String(id).slice(2) : ""; const name = n ? n.replace(/\b\w/g, c => c.toUpperCase()) : ""; return { id, name, avatarUrl: avatar(name, colorFor(id)), color: colorFor(id), email: null, isMe: id === idOf(nm()), guest: false } };
    return {
      id: async () => idOf(nm()), isOwner: async () => true, canEdit: async () => true, can: async () => true,
      me: async () => { const id = idOf(nm()); return Object.assign(prof(id), { isOwner: true, canEdit: true }) },
      profiles: async ids => { const o = {}; [].concat(ids).forEach(i => o[i] = prof(i)); return o },
      name: async () => nm(), search: async () => []
    };
  }

  /* ---------------- status line ---------------- */
  function status(msg) { const b = document.getElementById("syncnote"); if (!b) return; b.textContent = msg; b.hidden = !msg }

  /* ---------------- sign-in gate ---------------- */
  let resolveReady; const ready = new Promise(r => resolveReady = r);
  let store = null, pca = null, account = null;

  async function getToken() {
    try { return (await pca.acquireTokenSilent({ scopes: SCOPES, account })).accessToken }
    catch (e) { await pca.acquireTokenRedirect({ scopes: SCOPES, account }); throw e }
  }
  function gate(html) {
    let g = document.getElementById("gate");
    if (!g) { g = document.createElement("div"); g.id = "gate"; document.body.appendChild(g) }
    g.innerHTML = html; g.hidden = !html;
  }
  const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const logo = '<img src="icon-192.png" alt="" width="72" height="72" style="border-radius:18px">';

  function signInScreen(err) {
    gate('<div class="gate-card">' + logo + '<h1>Kitchen Table Budget</h1><p>Your budget is saved in your OneDrive. Sign in with the Microsoft account that has that OneDrive.</p>' +
      '<label>Your first name<input type="text" id="g-name" autocomplete="given-name" value="' + esc(lsGet("name") || "") + '" placeholder="Shows who added each transaction"></label>' +
      '<button class="btn primary" id="g-signin">Sign in with Microsoft</button>' + (err ? '<p class="gate-err">' + esc(err) + '</p>' : "") + '</div>');
    document.getElementById("g-signin").onclick = async () => {
      const n = document.getElementById("g-name").value.trim(); if (n) lsSet("name", n);
      try { await pca.loginRedirect({ scopes: SCOPES, prompt: "select_account" }) } catch (e) { signInScreen("Sign-in didn't start: " + (e.message || e)) }
    };
  }
  function firstRunScreen() {
    return new Promise(done => {
      gate('<div class="gate-card">' + logo + '<h1>Set up your budget</h1><p>Your OneDrive folder for this app is empty. Bring over your budget from a backup file, or start with a blank budget.</p>' +
        '<label class="btn primary" for="g-file" style="text-align:center">Import a backup file<input type="file" id="g-file" accept=".json,application/json" hidden></label>' +
        '<button class="btn" id="g-blank">Start a blank budget</button><p class="gate-err" id="g-msg" hidden></p></div>');
      document.getElementById("g-file").onchange = e => {
        const file = e.target.files[0]; if (!file) return; const rd = new FileReader();
        rd.onload = async () => { const m = document.getElementById("g-msg"); m.hidden = false; m.textContent = "Importing…";
          try { await store.importAll(JSON.parse(rd.result)); done() } catch (er) { m.textContent = er.message || "That file couldn't be imported." } };
        rd.readAsText(file);
      };
      document.getElementById("g-blank").onclick = async () => {
        await store.db.doc("settings/categories").set({ list: DEFAULT_CATS }); await store.db.doc("settings/rules").set({ list: [] }); done();
      };
    });
  }
  const DEFAULT_CATS = [
    { id: "paycheck", name: "Paychecks", kind: "income", budget: 0 }, { id: "otherinc", name: "Other income", kind: "income", budget: 0 },
    { id: "housing", name: "Mortgage / Rent", kind: "expense", bucket: "needs", budget: 0 }, { id: "utilities", name: "Utilities", kind: "expense", bucket: "needs", budget: 0 },
    { id: "groceries", name: "Groceries", kind: "expense", bucket: "needs", budget: 0 }, { id: "gas", name: "Gas & car", kind: "expense", bucket: "needs", budget: 0 },
    { id: "dining", name: "Restaurants & takeout", kind: "expense", bucket: "wants", budget: 0 }, { id: "shopping", name: "Shopping", kind: "expense", bucket: "wants", budget: 0 },
    { id: "loans", name: "Loan payments", kind: "expense", bucket: "savings", budget: 0 }, { id: "savings", name: "Savings deposits", kind: "expense", bucket: "savings", budget: 0 },
    { id: "transfer", name: "Card payments & transfers", kind: "transfer", budget: 0 }];

  async function start() {
    if (CFG.mock) { store = createStore(memoryDrive(CFG.mockShared)); window.KTB.store = store; gate(""); resolveReady(); return }
    if (!CFG.clientId || /PASTE/.test(CFG.clientId)) { gate('<div class="gate-card">' + logo + '<h1>Almost ready</h1><p>This copy of the app isn\'t connected to Microsoft yet. Add your app\'s client ID to <code>config.js</code> (see SETUP.md).</p></div>'); return }
    if (!window.msal) { gate('<div class="gate-card">' + logo + '<h1>Can\'t load sign-in</h1><p>Check your internet connection and reopen the app.</p></div>'); return }
    const redirectUri = location.origin + location.pathname.replace(/index\.html$/, "");
    pca = new msal.PublicClientApplication({ auth: { clientId: CFG.clientId, authority: CFG.authority || "https://login.microsoftonline.com/consumers", redirectUri, navigateToLoginRequestUrl: false }, cache: { cacheLocation: "localStorage" } });
    if (pca.initialize) await pca.initialize();
    try { const r = await pca.handleRedirectPromise(); if (r && r.account) account = r.account } catch (e) { signInScreen("Sign-in didn't finish: " + (e.errorMessage || e.message || e)); return }
    account = account || pca.getAllAccounts()[0] || null;
    if (!account) { signInScreen(); return }
    pca.setActiveAccount && pca.setActiveAccount(account);
    if (!lsGet("name")) lsSet("name", (account.name || "").split(" ")[0] || "Me");
    store = createStore(graphDrive(getToken)); window.KTB.store = store;
    try { if (await store.isEmpty()) await firstRunScreen() } catch (e) { /* offline: carry on from what this device has */ }
    gate(""); resolveReady();
    setInterval(() => store.poll(), 20000);
    document.addEventListener("visibilitychange", () => { if (document.visibilityState === "visible") store.poll() });
    window.addEventListener("online", () => store.poll());
  }

  async function download(obj, filename) {
    const blob = new Blob([JSON.stringify(obj, null, 1)], { type: "application/json" });
    const file = new File([blob], filename, { type: "application/json" });
    if (navigator.canShare && navigator.canShare({ files: [file] })) { try { await navigator.share({ files: [file], title: filename }); return } catch (e) { if (e && e.name === "AbortError") return } }
    const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = filename; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove() }, 1000);
  }

  window.KTB = {
    createStore, memoryDrive, graphDrive,
    account: () => account ? { name: account.name, username: account.username } : null,
    deviceName: () => lsGet("name") || "", setDeviceName: n => lsSet("name", n),
    exportBackup: async () => download(await store.exportAll(), "kitchen-table-budget-backup-" + new Date().toISOString().slice(0, 10) + ".json"),
    importBackup: async obj => store.importAll(obj),
    syncNow: () => store && store.poll(),
    signOut: async () => { if (pca && account) { lsSet("name", null); await pca.logoutRedirect({ account }) } }
  };
  window.claude = { use: async n => { if (n === "db") { await ready; return store.db } if (n === "user") return userShim(); return null } };
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", start); else start();
})();
