/* Tourenbuch – liest und schreibt die Tabelle "tblTouren" in einer Excel-Datei auf OneDrive. */
(function () {
  "use strict";

  const VERSION = "1.1";
  const CFG = Object.assign({ clientId: "", tableName: "tblTouren", authority: "https://login.microsoftonline.com/consumers" },
    window.TOURENBUCH_CONFIG || {});
  const SCOPES = ["User.Read", "Files.ReadWrite"];
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const DEMO = new URLSearchParams(location.search).has("demo");

  // ---------- Fachliche Definitionen ----------
  const SAC = ["L", "L+", "WS", "WS+", "ZS", "ZS+", "S", "S+", "SS", "SS+", "AS", "AS+"];
  const FR = [];
  for (let n = 3; n <= 8; n++) for (const l of ["a", "b", "c"]) FR.push(n + l, n + l + "+");

  const TYPES = [
    { key: "Skitour", short: "Ski", color: "#3b82c4", scale: SAC, scaleName: "SAC", amount: "Höhenmeter", amountUnit: "HM", place: "Gipfel", route: "Route" },
    { key: "Bergtour", short: "Berg", color: "#5a8f3c", scale: SAC, scaleName: "SAC", amount: "Höhenmeter", amountUnit: "HM", place: "Gipfel", route: "Route" },
    { key: "MSL", short: "MSL", color: "#c0742b", scale: FR, scaleName: "frz.", amount: "Länge (m)", amountUnit: "m", place: "Gipfel", route: "Route" },
    { key: "Felsklettern", short: "Fels", color: "#8e5bb5", scale: FR, scaleName: "frz.", amount: "Länge (m)", amountUnit: "m", place: "Klettergarten", route: "Top-Route" }
  ];
  const typeOf = (k) => TYPES.find((t) => t.key === k);

  // Spalten der Excel-Tabelle (Kopfzeile) -> Feldname in der App
  const COLS = [
    ["Datum", "datum"], ["Tourenart", "art"], ["Gebiet", "gebiet"], ["Gipfel / Klettergarten", "gipfel"], ["Höhe (m ü. M.)", "hoehe"],
    ["Route", "route"], ["Schwierigkeit", "grad"], ["HM / Länge (m)", "hm"], ["Partner/in", "partner"],
    ["Bemerkungen", "bem"], ["ID", "id"]
  ];

  // ---------- Hilfsfunktionen ----------
  const $ = (id) => document.getElementById(id);
  const norm = (s) => String(s == null ? "" : s).trim().toLowerCase().replace(/\s+/g, " ");
  const EXCEL_EPOCH = Date.UTC(1899, 11, 30);

  function toIso(v) {
    if (v === "" || v == null) return "";
    if (typeof v === "number") return new Date(EXCEL_EPOCH + Math.round(v) * 86400000).toISOString().slice(0, 10);
    const s = String(v).trim();
    let m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
    if (m) return `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
    m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return `${m[1]}-${m[2]}-${m[3]}`;
    return s;
  }
  function toSerial(iso) {
    const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return iso || "";
    return (Date.UTC(+m[1], +m[2] - 1, +m[3]) - EXCEL_EPOCH) / 86400000;
  }
  function fmtDate(iso) {
    const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    return m ? `${m[3]}.${m[2]}.${m[1]}` : String(iso || "");
  }
  const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`; };
  const newId = () => Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 7);
  function el(tag, props, ...kids) {
    const e = document.createElement(tag);
    if (props) for (const [k, v] of Object.entries(props)) {
      if (k === "class") e.className = v; else if (k === "style") e.style.cssText = v;
      else if (k.startsWith("on")) e.addEventListener(k.slice(2), v); else e.setAttribute(k, v);
    }
    for (const k of kids) if (k != null) e.append(k);
    return e;
  }
  function status(box, text, kind) {
    const b = $(box);
    if (!text) { b.hidden = true; return; }
    b.hidden = false; b.textContent = text; b.className = "status" + (kind ? " " + kind : "");
  }
  let busyCount = 0;
  function busy(on) { busyCount += on ? 1 : -1; $("busy").hidden = busyCount <= 0; }

  // ---------- Speicher: Demo ----------
  const DemoStore = {
    key: "tb-demo-data",
    data() {
      const raw = localStorage.getItem(this.key);
      if (raw) return JSON.parse(raw);
      const y = new Date().getFullYear();
      const d = [
        { datum: `${y}-02-08`, art: "Skitour", gebiet: "Berner Oberland", gipfel: "Wildstrubel", hoehe: 3244, route: "Normalroute", grad: "ZS", hm: 1450, partner: "Anna, Marco", bem: "Pulver bis ins Tal", id: "d1" },
        { datum: `${y}-07-21`, art: "Bergtour", gebiet: "Bernina", gipfel: "Piz Palü", hoehe: 3900, route: "Normalroute", grad: "WS+", hm: 1600, partner: "Anna", bem: "", id: "d2" },
        { datum: `${y}-09-18`, art: "MSL", gebiet: "Furka", gipfel: "Gross Bielenhorn", hoehe: 3210, route: "Südgrat", grad: "6c", hm: 320, partner: "Marco", bem: "", id: "d3" },
        { datum: `${y - 1}-10-02`, art: "Felsklettern", gebiet: "Lauterbrunnental", gipfel: "Gimmelwald", hoehe: 1360, route: "Top-Route", grad: "7a", hm: 25, partner: "Lea", bem: "", id: "d4" }
      ];
      localStorage.setItem(this.key, JSON.stringify(d));
      return d;
    },
    save(d) { localStorage.setItem(this.key, JSON.stringify(d)); },
    async load() { return this.data(); },
    async add(t) { const d = this.data(); d.push(t); this.save(d); },
    async update(t) { const d = this.data().map((x) => (x.id === t.id ? t : x)); this.save(d); },
    async remove(id) { this.save(this.data().filter((x) => x.id !== id)); }
  };

  // ---------- Anmeldung bei Microsoft ----------
  let msalApp = null;
  let account = null;

  async function initAuth() {
    if (DEMO || !CFG.clientId || !window.msal) return;
    msalApp = new msal.PublicClientApplication({
      auth: { clientId: CFG.clientId, authority: CFG.authority, redirectUri: location.origin + location.pathname },
      cache: { cacheLocation: "localStorage" }
    });
    await msalApp.initialize();
    const res = await msalApp.handleRedirectPromise();
    account = (res && res.account) || msalApp.getAllAccounts()[0] || null;
  }
  function login() { return msalApp.loginRedirect({ scopes: SCOPES, prompt: "select_account" }); }
  function logout() { return msalApp.logoutRedirect({ account, postLogoutRedirectUri: location.origin + location.pathname }); }
  async function token() {
    if (!account) throw new Error("Bitte zuerst anmelden (Einstellungen).");
    try {
      return (await msalApp.acquireTokenSilent({ scopes: SCOPES, account })).accessToken;
    } catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) { await msalApp.acquireTokenRedirect({ scopes: SCOPES, account }); }
      throw e;
    }
  }

  // ---------- Speicher: Excel auf OneDrive (Microsoft Graph) ----------
  async function gfetch(path, opts, retry) {
    const res = await fetch(GRAPH + path, Object.assign({}, opts, {
      headers: Object.assign({ Authorization: "Bearer " + (await token()), "Content-Type": "application/json" }, (opts && opts.headers) || {})
    }));
    if ((res.status === 429 || res.status === 503 || res.status === 504) && !retry) {
      await new Promise((r) => setTimeout(r, 1500));
      return gfetch(path, opts, true);
    }
    if (!res.ok) {
      let msg = res.status + " " + res.statusText;
      try { const j = await res.json(); if (j.error) msg = j.error.code + ": " + j.error.message; } catch (_) { /* leer */ }
      if (res.status === 404) msg = "Datei oder Tabelle nicht gefunden. Pfad prüfen. (" + msg + ")";
      const err = new Error(msg); err.status = res.status; throw err;
    }
    if (res.status === 204) return null;
    const txt = await res.text();
    return txt ? JSON.parse(txt) : null;
  }

  const ExcelStore = {
    baseCache: null,
    filePath() { return (localStorage.getItem("tb-path") || "").trim(); },
    async base() {
      const p = this.filePath();
      if (!p) throw new Error("Bitte in den Einstellungen den Pfad zur Excel-Datei eintragen.");
      if (this.baseCache && this.baseCache.p === p) return this.baseCache.b;
      let b;
      if (/^https?:\/\//i.test(p)) {
        const enc = "u!" + btoa(unescape(encodeURIComponent(p))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
        const item = await gfetch(`/shares/${enc}/driveItem?$select=id,name,parentReference`);
        b = `/drives/${item.parentReference.driveId}/items/${item.id}`;
      } else {
        const clean = p.replace(/^\/+/, "").split("/").map(encodeURIComponent).join("/");
        b = `/me/drive/root:/${clean}:`;
      }
      this.baseCache = { p, b };
      return b;
    },
    async tbl() { return (await this.base()) + `/workbook/tables/${encodeURIComponent(CFG.tableName)}`; },

    // Liest die ganze Tabelle; merkt sich Spaltenreihenfolge und Zeilennummern
    async read() {
      const r = await gfetch((await this.tbl()) + "/range?$select=values");
      const values = r.values || [];
      const header = (values[0] || []).map(norm);
      const idx = {};
      const missing = [];
      for (const [name, key] of COLS) {
        const i = header.indexOf(norm(name));
        if (i < 0) missing.push(name); else idx[key] = i;
      }
      if (missing.length) throw new Error("In der Tabelle fehlen Spalten: " + missing.join(", "));
      const rows = []; let emptyRow = -1;
      for (let i = 1; i < values.length; i++) {
        const v = values[i];
        const t = {};
        for (const [, key] of COLS) t[key] = v[idx[key]];
        const isEmpty = v.every((c) => c === "" || c == null);
        if (isEmpty) { if (emptyRow < 0) emptyRow = i - 1; continue; }
        t.datum = toIso(t.datum);
        for (const k of ["art", "gebiet", "gipfel", "route", "grad", "partner", "bem", "id"]) t[k] = t[k] == null ? "" : String(t[k]);
        for (const k of ["hoehe", "hm"]) t[k] = t[k] === "" || t[k] == null ? "" : Number(t[k]);
        t._row = i - 1;
        rows.push(t);
      }
      return { rows, idx, width: header.length, emptyRow, dataRows: values.length - 1 };
    },
    toValues(t, meta) {
      const arr = new Array(meta.width).fill("");
      const out = Object.assign({}, t, { datum: toSerial(t.datum), hoehe: t.hoehe === "" || t.hoehe == null ? "" : Number(t.hoehe), hm: t.hm === "" || t.hm == null ? "" : Number(t.hm) });
      for (const [, key] of COLS) arr[meta.idx[key]] = out[key] == null ? "" : out[key];
      return [arr];
    },
    async findRow(id) {
      const meta = await this.read();
      const row = meta.rows.find((x) => x.id === id);
      if (!row) throw new Error("Eintrag nicht mehr in der Excel-Datei gefunden. Bitte neu laden.");
      return { meta, row };
    },
    async load() { return (await this.read()).rows; },
    async add(t) {
      const meta = await this.read();
      const values = this.toValues(t, meta);
      if (meta.emptyRow >= 0) {
        await gfetch((await this.tbl()) + `/rows/itemAt(index=${meta.emptyRow})`, { method: "PATCH", body: JSON.stringify({ values }) });
      } else {
        await gfetch((await this.tbl()) + "/rows", { method: "POST", body: JSON.stringify({ index: null, values }) });
      }
    },
    async update(t) {
      const { meta, row } = await this.findRow(t.id);
      await gfetch((await this.tbl()) + `/rows/itemAt(index=${row._row})`, { method: "PATCH", body: JSON.stringify({ values: this.toValues(t, meta) }) });
    },
    async remove(id) {
      const { meta, row } = await this.findRow(id);
      if (meta.dataRows <= 1) {
        // Eine Excel-Tabelle braucht mindestens eine Zeile: leeren statt löschen
        const empty = [new Array(meta.width).fill("")];
        await gfetch((await this.tbl()) + `/rows/itemAt(index=${row._row})`, { method: "PATCH", body: JSON.stringify({ values: empty }) });
      } else {
        await gfetch((await this.tbl()) + `/rows/itemAt(index=${row._row})`, { method: "DELETE" });
      }
    }
  };

  const store = DEMO ? DemoStore : ExcelStore;

  // ---------- Zustand ----------
  const state = { tours: [], loaded: false, filter: "Alle", search: "", editing: null, art: "Skitour", view: "home" };

  async function reload() {
    busy(true);
    try {
      state.tours = await store.load();
      state.loaded = true;
      status("status-home"); status("status-list");
      if (DEMO) status("status-home", "Demo-Modus: Daten nur auf diesem Gerät, nicht in Excel.");
    } catch (e) {
      status("status-home", "Laden fehlgeschlagen: " + e.message, "err");
      status("status-list", "Laden fehlgeschlagen: " + e.message, "err");
    } finally {
      busy(false);
      renderHome(); renderList();
    }
  }

  // ---------- Ansichten ----------
  function show(view) {
    state.view = view;
    for (const v of ["home", "list", "form", "settings"]) $("view-" + v).hidden = v !== view;
    document.body.classList.toggle("form-open", view === "form");
    document.querySelectorAll(".tabbar button").forEach((b) => b.classList.toggle("on", b.dataset.view === view));
    window.scrollTo(0, 0);
  }

  function renderHome() {
    const year = String(new Date().getFullYear());
    $("th-year").textContent = year;
    $("lbl-year").textContent = "Total " + year;
    const body = $("counts-body");
    body.replaceChildren();
    let ty = 0, ta = 0;
    for (const t of TYPES) {
      const all = state.tours.filter((x) => x.art === t.key);
      const yr = all.filter((x) => String(x.datum).startsWith(year));
      ty += yr.length; ta += all.length;
      body.append(el("tr", { class: "tap", onclick: () => { state.filter = t.key; renderList(); show("list"); } },
        el("td", null, el("span", { class: "dot", style: "background:" + t.color }), t.key),
        el("td", null, String(yr.length)), el("td", null, String(all.length))));
    }
    $("total-year").textContent = state.loaded ? ty : "–";
    $("total-all").textContent = state.loaded ? ta : "–";
  }

  function renderPills() {
    const box = $("filter-pills");
    box.replaceChildren();
    for (const k of ["Alle", ...TYPES.map((t) => t.key)]) {
      box.append(el("button", { class: state.filter === k ? "on" : "", onclick: () => { state.filter = k; renderList(); } }, k));
    }
  }

  function renderList() {
    renderPills();
    const q = norm(state.search);
    const list = state.tours
      .filter((t) => state.filter === "Alle" || t.art === state.filter)
      .filter((t) => !q || norm([t.gipfel, t.gebiet, t.route, t.partner, t.bem, t.grad].join(" ")).includes(q))
      .sort((a, b) => (b.datum > a.datum ? 1 : b.datum < a.datum ? -1 : String(b.id).localeCompare(String(a.id))));
    const ul = $("entries");
    ul.replaceChildren();
    if (!list.length) {
      ul.append(el("li", { class: "empty" }, state.loaded ? "Keine Touren gefunden." : "Noch nichts geladen."));
      return;
    }
    for (const t of list) {
      const ty = typeOf(t.art);
      const amount = t.hm !== "" && t.hm != null ? `${t.hm} ${ty ? ty.amountUnit : ""}` : "";
      const right = [t.grad, amount].filter(Boolean).join(" · ");
      const sub = [t.route, t.partner ? "mit " + t.partner : ""].filter(Boolean).join(" · ");
      ul.append(el("li", { onclick: () => openForm(t) },
        el("div", { class: "meta" },
          el("span", null, el("span", { class: "dot", style: "background:" + (ty ? ty.color : "#999") }), `${fmtDate(t.datum)} · ${t.art}`),
          el("span", null, right)),
        el("p", { class: "title" }, [[t.gipfel, t.hoehe !== "" && t.hoehe != null ? t.hoehe + " m" : ""].filter(Boolean).join(", "), t.gebiet ? "(" + t.gebiet + ")" : ""].filter(Boolean).join(" ")),
        sub ? el("p", { class: "sub" }, sub) : null));
    }
  }

  // ---------- Formular ----------
  function uniq(arr) { return [...new Set(arr.map((s) => String(s || "").trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b, "de")); }
  function fillDatalist(id, items) { $(id).replaceChildren(...items.map((v) => el("option", { value: v }))); }

  function renderArt() {
    const box = $("f-art");
    box.replaceChildren();
    for (const t of TYPES) {
      box.append(el("button", { type: "button", role: "radio", "aria-checked": String(state.art === t.key), class: state.art === t.key ? "on" : "",
        onclick: () => { state.art = t.key; renderArt(); applyArt(); } }, t.short));
    }
  }
  function applyArt(keepGrade) {
    const t = typeOf(state.art);
    $("lbl-gipfel").textContent = t.place;
    $("lbl-route").textContent = t.route;
    $("lbl-grad").textContent = "Schwierigkeit (" + t.scaleName + ")";
    $("lbl-hm").textContent = t.amount;
    const sel = $("f-grad");
    const cur = keepGrade != null ? keepGrade : sel.value;
    const opts = ["", ...t.scale];
    if (cur && !opts.includes(cur)) opts.push(cur);
    sel.replaceChildren(...opts.map((g) => el("option", { value: g }, g || "–")));
    sel.value = opts.includes(cur) ? cur : "";
    fillDatalist("dl-gipfel", uniq(state.tours.filter((x) => x.art === state.art || (t.key !== "Felsklettern" && x.art !== "Felsklettern")).map((x) => x.gipfel)));
  }

  function partnerNames() { return uniq(state.tours.flatMap((x) => String(x.partner || "").split(","))); }
  function updatePartnerSuggestions() {
    const v = $("f-partner").value;
    const cut = v.lastIndexOf(",");
    const prefix = cut >= 0 ? v.slice(0, cut + 1) + " " : "";
    const already = v.split(",").map((s) => norm(s));
    const last = norm(cut >= 0 ? v.slice(cut + 1) : v);
    const names = partnerNames().filter((n) => !already.slice(0, -1).includes(norm(n)) && norm(n).startsWith(last));
    fillDatalist("dl-partner", names.map((n) => prefix + n));
  }

  function openForm(t) {
    state.editing = t || null;
    $("form-title").textContent = t ? "Tour bearbeiten" : "Neue Tour";
    $("btn-delete").hidden = !t;
    $("form-error").hidden = true;
    state.art = t && typeOf(t.art) ? t.art : (state.filter !== "Alle" ? state.filter : "Skitour");
    $("f-datum").value = t ? t.datum : today();
    $("f-gebiet").value = t ? t.gebiet : "";
    $("f-gipfel").value = t ? t.gipfel : "";
    $("f-hoehe").value = t && t.hoehe !== "" && t.hoehe != null ? t.hoehe : "";
    $("f-route").value = t ? t.route : "";
    $("f-hm").value = t && t.hm !== "" && t.hm != null ? t.hm : "";
    $("f-partner").value = t ? t.partner : "";
    $("f-bem").value = t ? t.bem : "";
    renderArt();
    applyArt(t ? t.grad : "");
    fillDatalist("dl-gebiet", uniq(state.tours.map((x) => x.gebiet)));
    updatePartnerSuggestions();
    show("form");
  }

  function formError(msg) { const e = $("form-error"); e.textContent = msg; e.hidden = !msg; }

  async function saveForm() {
    const t = typeOf(state.art);
    const tour = {
      datum: $("f-datum").value,
      art: state.art,
      gebiet: $("f-gebiet").value.trim(),
      gipfel: $("f-gipfel").value.trim(),
      hoehe: $("f-hoehe").value === "" ? "" : Math.round(Number($("f-hoehe").value)),
      route: $("f-route").value.trim(),
      grad: $("f-grad").value,
      hm: $("f-hm").value === "" ? "" : Math.round(Number($("f-hm").value)),
      partner: $("f-partner").value.split(",").map((s) => s.trim()).filter(Boolean).join(", "),
      bem: $("f-bem").value.trim(),
      id: state.editing ? state.editing.id : newId()
    };
    if (!/^\d{4}-\d{2}-\d{2}$/.test(tour.datum)) return formError("Bitte ein Datum wählen.");
    if (!tour.gipfel) return formError(t.place + " fehlt.");
    if (tour.hoehe !== "" && (isNaN(tour.hoehe) || tour.hoehe < 0)) return formError("Höhe muss eine positive Zahl sein.");
    if (tour.hm !== "" && (isNaN(tour.hm) || tour.hm < 0)) return formError(t.amount + " muss eine positive Zahl sein.");
    formError("");
    busy(true);
    try {
      if (state.editing) await store.update(tour); else await store.add(tour);
      busy(false);
      await reload();
      show("list");
    } catch (e) {
      busy(false);
      formError("Speichern fehlgeschlagen: " + e.message);
    }
  }

  async function deleteTour() {
    const t = state.editing;
    if (!t) return;
    if (!confirm(`Tour «${t.gipfel}» vom ${fmtDate(t.datum)} wirklich löschen?`)) return;
    busy(true);
    try {
      await store.remove(t.id);
      busy(false);
      await reload();
      show("list");
    } catch (e) {
      busy(false);
      formError("Löschen fehlgeschlagen: " + e.message);
    }
  }

  // ---------- Einstellungen ----------
  function renderSettings() {
    $("s-path").value = localStorage.getItem("tb-path") || "";
    $("app-version").textContent = "Tourenbuch " + VERSION + (DEMO ? " · Demo-Modus" : "");
    const btn = $("btn-login");
    if (DEMO) { $("account-name").textContent = "Demo-Modus (keine Anmeldung)"; btn.hidden = true; return; }
    if (!CFG.clientId) { $("account-name").textContent = "App noch nicht eingerichtet"; btn.hidden = true;
      status("status-settings", "Die Client-ID fehlt in config.js. Siehe Anleitung, Schritt Microsoft-Registrierung.", "err"); return; }
    btn.hidden = false;
    $("account-name").textContent = account ? (account.name || account.username) : "Nicht angemeldet";
    btn.textContent = account ? "Abmelden" : "Anmelden";
  }

  async function testConnection() {
    localStorage.setItem("tb-path", $("s-path").value.trim());
    ExcelStore.baseCache = null;
    if (DEMO) { status("status-settings", "Demo-Modus: keine Verbindung nötig.", "ok"); return; }
    if (!account) { status("status-settings", "Bitte zuerst anmelden.", "err"); return; }
    busy(true);
    try {
      const meta = await ExcelStore.read();
      state.tours = meta.rows; state.loaded = true;
      renderHome(); renderList();
      status("status-settings", `Verbunden: Tabelle «${CFG.tableName}» gefunden, ${meta.rows.length} Einträge.`, "ok");
    } catch (e) {
      status("status-settings", "Keine Verbindung: " + e.message, "err");
    } finally { busy(false); }
  }

  // ---------- Start ----------
  function wire() {
    document.querySelectorAll(".tabbar button").forEach((b) => b.addEventListener("click", () => {
      if (b.dataset.view === "settings") renderSettings();
      show(b.dataset.view);
    }));
    $("btn-reload").addEventListener("click", reload);
    $("btn-new-home").addEventListener("click", () => openForm(null));
    $("btn-new-list").addEventListener("click", () => openForm(null));
    $("btn-cancel").addEventListener("click", () => show(state.editing ? "list" : "home"));
    $("btn-save").addEventListener("click", saveForm);
    $("btn-delete").addEventListener("click", deleteTour);
    $("tour-form").addEventListener("submit", (e) => { e.preventDefault(); saveForm(); });
    $("f-partner").addEventListener("input", updatePartnerSuggestions);
    $("search").addEventListener("input", (e) => { state.search = e.target.value; renderList(); });
    $("btn-test").addEventListener("click", testConnection);
    $("btn-login").addEventListener("click", () => (account ? logout() : login()));
  }

  async function start() {
    wire();
    renderHome(); renderList();
    try { await initAuth(); } catch (e) { status("status-settings", "Anmeldung fehlgeschlagen: " + e.message, "err"); }
    if (DEMO) { show("home"); return reload(); }
    if (!CFG.clientId || !account || !ExcelStore.filePath()) { renderSettings(); show("settings"); return; }
    show("home");
    reload();
  }

  start();
})();
