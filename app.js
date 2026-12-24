/* Tourenbuch – liest und schreibt die Tabellen "tblTouren" und "tblRouten" in einer Excel-Datei auf OneDrive. */
(function () {
  "use strict";

  const VERSION = "1.5";
  const CFG = Object.assign({ clientId: "", tableName: "tblTouren", routesTable: "tblRouten", authority: "https://login.microsoftonline.com/consumers" },
    window.TOURENBUCH_CONFIG || {});
  const SCOPES = ["User.Read", "Files.ReadWrite"];
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const DEMO = new URLSearchParams(location.search).has("demo");

  // ---------- Fachliche Definitionen ----------
  const SAC = ["L", "L+", "WS", "WS+", "ZS", "ZS+", "S", "S+", "SS", "SS+", "AS", "AS+"];
  const HIKE = ["T1", "T2", "T3", "T4", "T5", "T6"];
  const BIKE = ["S0", "S1", "S2", "S3", "S4", "S5"];
  const FR = [];
  for (let n = 3; n <= 8; n++) for (const l of ["a", "b", "c"]) FR.push(n + l, n + l + "+");

  const TYPES = [
    { key: "Skitour", short: "Ski", color: "#3b82c4", scale: SAC, scaleName: "SAC", amount: "Höhenmeter", amountUnit: "HM", place: "Gipfel", route: "Route" },
    { key: "Bergtour", short: "Berg", color: "#5a8f3c", scale: SAC, scaleName: "SAC", amount: "Höhenmeter", amountUnit: "HM", place: "Gipfel", route: "Route" },
    { key: "MSL", short: "MSL", color: "#c0742b", scale: FR, scaleName: "frz.", amount: "Länge (m)", amountUnit: "m", place: "Gipfel", route: "Route" },
    { key: "Felsklettern", short: "Fels", color: "#8e5bb5", scale: FR, scaleName: "frz.", amount: "Länge (m)", amountUnit: "m", place: "Klettergarten", route: "Route", multi: true },
    { key: "Berglauf", short: "Lauf", color: "#2a9d8f", scale: SAC, scaleName: "SAC", amount: "Höhenmeter", amountUnit: "HM", place: "Gipfel", route: "Route" },
    { key: "Wanderung", short: "Wandern", color: "#8a6a45", scale: HIKE, scaleName: "SAC", amount: "Höhenmeter", amountUnit: "HM", place: "Gipfel / Ziel", route: "Route" },
    { key: "Biketour", short: "Bike", color: "#d6457a", scale: BIKE, scaleName: "S-Skala", amount: "Höhenmeter", amountUnit: "HM", place: "Gipfel / Ziel", route: "Route" }
  ];
  const MAX_ROUTES = 12;
  const typeOf = (k) => TYPES.find((t) => t.key === k);

  // Spalten der Excel-Tabelle (Kopfzeile) -> Feldname in der App
  const COLS = [
    ["Datum", "datum"], ["Tourenart", "art"], ["Gebiet", "gebiet"], ["Gipfel / Klettergarten", "gipfel"], ["Höhe (m ü. M.)", "hoehe"],
    ["Route", "route"], ["Schwierigkeit", "grad"], ["HM / Länge (m)", "hm"], ["Partner/in", "partner"],
    ["Bemerkungen", "bem"], ["ID", "id"]
  ];
  // Blatt «Routen»: eine Zeile pro Kletterroute, über die Tour-ID mit der Tour verbunden
  const ROUTE_COLS = [
    ["Datum", "datum"], ["Klettergarten", "ort"], ["Nr.", "nr"], ["Route", "name"], ["Schwierigkeit", "grad"],
    ["Länge (m)", "laenge"], ["Absicherung", "abs"], ["Schönheit", "schoen"], ["Tour-ID", "tour"]
  ];

  // Die schwierigste Route steht zusammengefasst bei der Tour
  function hardest(routen) {
    return routen.reduce((a, b) => (FR.indexOf(b.grad) > FR.indexOf(a.grad) ? b : a), routen[0]);
  }
  function summarize(t) {
    if (!t.routen || !t.routen.length) return t;
    const h = hardest(t.routen);
    return Object.assign(t, { route: h.name, grad: h.grad, hm: h.laenge });
  }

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
        { datum: `${y - 1}-10-02`, art: "Felsklettern", gebiet: "Lauterbrunnental", gipfel: "Gimmelwald", hoehe: 1360, route: "Kante links", grad: "6c", hm: 25, partner: "Lea", bem: "", id: "d4",
          routen: [
            { name: "Morgensonne", grad: "6a+", laenge: 22, abs: 4, schoen: 3 },
            { name: "Plattentanz", grad: "6b", laenge: 28, abs: 3, schoen: 5 },
            { name: "Kante links", grad: "6c", laenge: 25, abs: 5, schoen: 4 }
          ] }
      ];
      localStorage.setItem(this.key, JSON.stringify(d));
      return d;
    },
    save(d) { localStorage.setItem(this.key, JSON.stringify(d)); },
    async load() { return this.data(); },
    async add(t) { const d = this.data(); d.push(t); this.save(d); },
    async update(t) { const d = this.data().map((x) => (x.id === t.id ? t : x)); this.save(d); },
    async remove(t) { this.save(this.data().filter((x) => x.id !== t.id)); }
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
      if (res.status === 404) msg = "Datei nicht gefunden. Pfad prüfen. (" + msg + ")";
      const err = new Error(msg); err.status = res.status; throw err;
    }
    if (res.status === 204) return null;
    const txt = await res.text();
    return txt ? JSON.parse(txt) : null;
  }

  // Privates OneDrive unterstützt die Excel-Schnittstelle von Microsoft nicht. Deshalb wird die
  // Datei geladen, in der App geändert (excel.js) und als Ganzes zurückgespeichert.
  const SAME = ["datum", "art", "gebiet", "gipfel", "hoehe", "route", "grad", "hm", "partner", "bem"];
  const toNum = (v) => (v === "" || v == null ? "" : Number.isFinite(Number(v)) ? Number(v) : String(v));

  const ExcelStore = {
    filePath() { return (localStorage.getItem("tb-path") || "").trim(); },
    itemUrl() {
      const p = this.filePath();
      if (!p) throw new Error("Bitte in den Einstellungen den Pfad zur Excel-Datei eintragen.");
      if (/^https?:\/\//i.test(p)) {
        const enc = "u!" + btoa(unescape(encodeURIComponent(p))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
        return `/shares/${enc}/driveItem`;
      }
      return "/me/drive/root:/" + p.replace(/^\/+/, "").split("/").map(encodeURIComponent).join("/");
    },
    // Lädt immer den aktuellen Stand der Datei
    async read() {
      const item = await gfetch(this.itemUrl(), { cache: "no-store" });
      const url = item["@microsoft.graph.downloadUrl"];
      if (!url) throw new Error("Der Pfad zeigt nicht auf eine Datei.");
      const res = await fetch(url, { cache: "no-store" });
      if (!res.ok) throw new Error("Die Excel-Datei konnte nicht geladen werden (" + res.status + ").");
      const file = await ExcelFile.open(await res.arrayBuffer(), [CFG.tableName, CFG.routesTable]);
      const tours = file.table(CFG.tableName);
      const idx = this.columns(tours, COLS, CFG.tableName);
      const routes = file.table(CFG.routesTable);
      const ridx = routes && this.columns(routes, ROUTE_COLS, CFG.routesTable);
      const routeRows = [];
      if (routes) routes.rows().forEach((v, i) => {
        const id = String(v[ridx.tour]);
        if (!id) return;
        const stars = (x) => Math.min(5, Math.max(0, Math.round(Number(x)) || 0));
        routeRows.push({ _row: i, tour: id, nr: Number(v[ridx.nr]) || 99, name: String(v[ridx.name]), grad: String(v[ridx.grad]),
          laenge: toNum(v[ridx.laenge]), abs: stars(v[ridx.abs]), schoen: stars(v[ridx.schoen]) });
      });
      const rows = [];
      tours.rows().forEach((v, i) => {
        if (v.every((c) => c === "")) return;
        const t = { _row: i };
        for (const [, key] of COLS) t[key] = String(v[idx[key]]);
        t.datum = toIso(v[idx.datum]);
        t.hoehe = toNum(v[idx.hoehe]);
        t.hm = toNum(v[idx.hm]);
        if (t.art === "Felsklettern" && t.id) {
          t.routen = routeRows.filter((r) => r.tour === t.id).sort((a, b) => a.nr - b.nr);
          summarize(t);
        }
        rows.push(t);
      });
      return { item, file, tours, routes, idx, ridx, rows, routeRows };
    },
    columns(table, cols, name) {
      const header = table.header().map(norm);
      const idx = {};
      const missing = [];
      for (const [col, key] of cols) {
        const i = header.indexOf(norm(col));
        if (i < 0) missing.push(col); else idx[key] = i;
      }
      if (missing.length) throw new Error(`In der Tabelle «${name}» fehlen Spalten: ` + missing.join(", "));
      return idx;
    },
    // Schreibt die Routen einer Tour: vorhandene Zeilen überschreiben, überzählige löschen, fehlende anfügen
    writeRoutes(f, id, t) {
      const routen = (t && t.routen) || [];
      if (!f.routes) {
        if (routen.length) throw new Error("In der Excel-Datei fehlt das Blatt «Routen» (Tabelle «" + CFG.routesTable + "»).");
        return;
      }
      const have = id ? f.routeRows.filter((r) => r.tour === id).map((r) => r._row).sort((a, b) => a - b) : [];
      const values = routen.map((r, i) => {
        const o = { datum: toSerial(t.datum), ort: t.gipfel, nr: i + 1, name: r.name, grad: r.grad, laenge: r.laenge, abs: r.abs || "", schoen: r.schoen || "", tour: t.id };
        const out = {};
        for (const [, key] of ROUTE_COLS) out[f.ridx[key]] = o[key];
        return out;
      });
      values.slice(0, have.length).forEach((v, i) => f.routes.update(have[i], v));
      have.slice(values.length).reverse().forEach((r) => f.routes.remove(r));
      values.slice(have.length).forEach((v) => f.routes.add(v));
    },
    toValues(t, idx) {
      const out = {};
      for (const [, key] of COLS) out[idx[key]] = key === "datum" ? toSerial(t.datum) : t[key];
      return out;
    },
    // Direkt in Excel erfasste Touren haben keine ID: dann über den Inhalt suchen
    findRow(rows, orig) {
      const row = rows.find((x) => (orig.id ? x.id === orig.id : !x.id && SAME.every((k) => x[k] === orig[k])));
      if (!row) throw new Error("Die Tour wurde in der Excel-Datei inzwischen geändert oder gelöscht. Bitte neu laden.");
      return row._row;
    },
    async change(fn, retry) {
      const f = await this.read();
      fn(f);
      const body = await f.file.save();
      try {
        await gfetch(`/drives/${f.item.parentReference.driveId}/items/${f.item.id}/content`, {
          method: "PUT", body,
          headers: { "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "If-Match": f.item.eTag }
        });
      } catch (e) {
        if (e.status === 412 && !retry) return this.change(fn, true);
        if (e.status === 412) throw new Error("Die Datei wurde gleichzeitig geändert. Bitte nochmals versuchen.");
        if (e.status === 423) throw new Error("Die Datei ist gerade in Excel geöffnet. Bitte dort schliessen und nochmals versuchen.");
        throw e;
      }
    },
    async load() { return (await this.read()).rows; },
    add(t) { return this.change((f) => { f.tours.add(this.toValues(t, f.idx)); this.writeRoutes(f, null, t); }); },
    update(t, orig) { return this.change((f) => { f.tours.update(this.findRow(f.rows, orig), this.toValues(t, f.idx)); this.writeRoutes(f, orig.id, t); }); },
    remove(orig) { return this.change((f) => { f.tours.remove(this.findRow(f.rows, orig)); this.writeRoutes(f, orig.id, null); }); }
  };

  const store = DEMO ? DemoStore : ExcelStore;

  // ---------- Zustand ----------
  const PAGE = 200;
  const noFilter = () => ({ jahrVon: "", jahrBis: "", art: "", gebiet: "", gipfel: "", route: "", gradVon: "", gradBis: "",
    hoeheVon: "", hoeheBis: "", hmVon: "", hmBis: "", partner: "", abs: 0, schoen: 0 });
  const state = { tours: [], loaded: false, filter: noFilter(), search: "", limit: PAGE, year: String(new Date().getFullYear()),
    editing: null, back: "home", routen: [], art: "Skitour", view: "home" };

  // ---------- Suche und Filter ----------
  const yearOf = (t) => (/^\d{4}/.test(t.datum) ? String(t.datum).slice(0, 4) : "");
  const splitNames = (s) => String(s || "").split(/[,&]|\s+und\s+/).map((x) => x.trim()).filter(Boolean);
  function years() {
    return [...new Set([String(new Date().getFullYear()), ...state.tours.map(yearOf).filter(Boolean)])].sort().reverse();
  }
  // Grenzen dürfen leer oder vertauscht sein; Einträge ohne Wert passen nur ohne Grenze
  function inRange(v, a, b) {
    if (a === "" && b === "") return true;
    if (v === "" || v == null || v < 0 || isNaN(v)) return false;
    let lo = a === "" ? -Infinity : Number(a), hi = b === "" ? Infinity : Number(b);
    if (lo > hi) [lo, hi] = [hi, lo];
    return Number(v) >= lo && Number(v) <= hi;
  }
  const routesOf = (t) => (t.routen && t.routen.length ? t.routen : [{ name: t.route, grad: t.grad, laenge: t.hm, abs: 0, schoen: 0 }]);
  const hasRouteFilter = (f) => !!(f.route || f.gradVon || f.gradBis || f.hmVon !== "" || f.hmBis !== "" || f.abs || f.schoen);
  // Beim Felsklettern muss dieselbe Route alle Angaben erfüllen
  function matchingRoutes(t, f) {
    const ty = typeOf(t.art);
    const pos = (g) => (g === "" ? "" : ty ? ty.scale.indexOf(g) : -1);
    return routesOf(t).filter((r) => (!f.route || norm(r.name) === norm(f.route))
      && inRange(pos(r.grad || ""), pos(f.gradVon), pos(f.gradBis)) && inRange(r.laenge, f.hmVon, f.hmBis)
      && (r.abs || 0) >= f.abs && (r.schoen || 0) >= f.schoen);
  }
  function matches(t, f) {
    return inRange(yearOf(t), f.jahrVon, f.jahrBis) && (!f.art || t.art === f.art)
      && (!f.gebiet || norm(t.gebiet) === norm(f.gebiet)) && (!f.gipfel || norm(t.gipfel) === norm(f.gipfel))
      && inRange(t.hoehe, f.hoeheVon, f.hoeheBis)
      && (!f.partner || splitNames(t.partner).some((p) => norm(p) === norm(f.partner)))
      && (!hasRouteFilter(f) || matchingRoutes(t, f).length > 0);
  }
  const words = () => norm(state.search).split(" ").filter(Boolean);
  function matchesText(t, ws) {
    if (!ws.length) return true;
    const text = norm([fmtDate(t.datum), t.art, t.gebiet, t.gipfel, t.hoehe, t.route, t.grad, t.hm, t.partner, t.bem,
      ...(t.routen || []).flatMap((r) => [r.name, r.grad])].join(" "));
    return ws.every((w) => text.includes(w));
  }
  const results = () => { const ws = words(); return state.tours.filter((t) => matches(t, state.filter) && matchesText(t, ws)); };

  function setArt(f, art) {
    const a = typeOf(f.art), b = typeOf(art);
    f.art = art;
    if (!b || !a || a.scale !== b.scale) { f.gradVon = ""; f.gradBis = ""; }
    if (!b || !a || a.amountUnit !== b.amountUnit) { f.hmVon = ""; f.hmBis = ""; }
    if (b && !b.multi) { f.abs = 0; f.schoen = 0; }
  }
  const span = (a, b, unit) => { const u = unit ? " " + unit : "";
    return a !== "" && b !== "" ? (String(a) === String(b) ? a + u : `${a}–${b}${u}`) : a !== "" ? `ab ${a}${u}` : `bis ${b}${u}`; };
  // Aktive Filter als Text, mit Funktion zum Entfernen
  function activeFilters() {
    const f = state.filter, out = [], ty = typeOf(f.art);
    const add = (on, text, clear) => { if (on) out.push({ text, clear }); };
    const range = (a, b, pre, unit) => add(f[a] !== "" || f[b] !== "", pre + span(f[a], f[b], unit), () => { f[a] = ""; f[b] = ""; });
    range("jahrVon", "jahrBis", "", "");
    add(f.art, f.art, () => setArt(f, ""));
    for (const k of ["gebiet", "gipfel", "route"]) add(f[k], f[k], () => { f[k] = ""; });
    range("gradVon", "gradBis", "", "");
    range("hoeheVon", "hoeheBis", "Höhe ", "m");
    range("hmVon", "hmBis", ty && ty.amountUnit === "m" ? "Länge " : "", ty ? ty.amountUnit : "");
    add(f.partner, "mit " + f.partner, () => { f.partner = ""; });
    add(f.abs, "Absicherung ab " + f.abs + " ★", () => { f.abs = 0; });
    add(f.schoen, "Schönheit ab " + f.schoen + " ★", () => { f.schoen = 0; });
    return out;
  }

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
    for (const v of ["home", "list", "filter", "form", "settings"]) $("view-" + v).hidden = v !== view;
    document.body.classList.toggle("form-open", view === "form" || view === "filter");
    document.querySelectorAll(".tabbar button").forEach((b) => b.classList.toggle("on", b.dataset.view === view));
    window.scrollTo(0, 0);
  }

  function renderHome() {
    const ys = years();
    if (!ys.includes(state.year)) state.year = ys[0];
    const year = state.year, at = ys.indexOf(year);
    $("year-select").replaceChildren(...ys.map((y) => el("option", { value: y }, y)));
    $("year-select").value = year;
    $("year-prev").disabled = at === ys.length - 1;
    $("year-next").disabled = at === 0;
    $("th-year").textContent = year;
    $("lbl-year").textContent = "Total " + year;
    const body = $("counts-body");
    body.replaceChildren();
    let ty = 0, ta = 0;
    for (const t of TYPES) {
      const all = state.tours.filter((x) => x.art === t.key);
      const yr = all.filter((x) => yearOf(x) === year);
      ty += yr.length; ta += all.length;
      body.append(el("tr", { class: "tap", onclick: () => {
        state.filter = Object.assign(noFilter(), { art: t.key, jahrVon: year, jahrBis: year });
        clearSearch(); renderList(); show("list"); } },
        el("td", null, el("span", { class: "dot", style: "background:" + t.color }), t.key),
        el("td", null, String(yr.length)), el("td", null, String(all.length))));
    }
    $("total-year").textContent = state.loaded ? ty : "–";
    $("total-all").textContent = state.loaded ? ta : "–";
  }

  function stepYear(d) {
    const ys = years();
    state.year = ys[Math.min(ys.length - 1, Math.max(0, ys.indexOf(state.year) + d))];
    renderHome();
  }
  function clearSearch() { state.search = ""; $("search").value = ""; }

  function renderChips() {
    const act = activeFilters();
    $("btn-filter").textContent = act.length ? `Filter (${act.length})` : "Filter";
    $("btn-filter").classList.toggle("on", act.length > 0);
    $("chips").replaceChildren(...act.map((a) => el("button", { type: "button", "aria-label": "Filter entfernen: " + a.text,
      onclick: () => { a.clear(); renderList(); } }, a.text + " ✕")));
    if (act.length > 1) $("chips").append(el("button", { type: "button", class: "plain", onclick: () => { state.filter = noFilter(); renderList(); } }, "Alle löschen"));
    $("chips").hidden = !act.length;
  }

  function renderList(more) {
    if (!more) state.limit = PAGE;
    renderChips();
    const ws = words();
    const list = results()
      .sort((a, b) => (b.datum > a.datum ? 1 : b.datum < a.datum ? -1 : String(b.id).localeCompare(String(a.id))));
    $("hits").textContent = !state.loaded ? "" : list.length === state.tours.length ? `${list.length} Touren` : `${list.length} von ${state.tours.length} Touren`;
    $("btn-more").hidden = list.length <= state.limit;
    const ul = $("entries");
    ul.replaceChildren();
    if (!list.length) {
      ul.append(el("li", { class: "empty" }, state.loaded ? "Keine Touren gefunden." : "Noch nichts geladen."));
      return;
    }
    const byRoute = hasRouteFilter(state.filter);
    for (const t of list.slice(0, state.limit)) {
      const ty = typeOf(t.art);
      const hit = (t.routen || []).length < 2 ? [] : byRoute ? matchingRoutes(t, state.filter)
        : ws.length ? t.routen.filter((r) => ws.some((w) => w.length > 1 && norm(r.name).includes(w))) : [];
      const amount = t.hm !== "" && t.hm != null ? `${t.hm} ${ty ? ty.amountUnit : ""}` : "";
      const right = [t.grad, amount].filter(Boolean).join(" · ");
      const n = (t.routen || []).length;
      const sub = [n > 1 ? `${n} Routen, schwierigste: ${t.route}` : t.route, t.partner ? "mit " + t.partner : ""].filter(Boolean).join(" · ");
      ul.append(el("li", { onclick: () => openForm(t) },
        el("div", { class: "meta" },
          el("span", null, el("span", { class: "dot", style: "background:" + (ty ? ty.color : "#999") }), `${fmtDate(t.datum)} · ${t.art}`),
          el("span", null, right)),
        el("p", { class: "title" }, [[t.gipfel, t.hoehe !== "" && t.hoehe != null ? t.hoehe + " m" : ""].filter(Boolean).join(", "), t.gebiet ? "(" + t.gebiet + ")" : ""].filter(Boolean).join(" ")),
        sub ? el("p", { class: "sub" }, sub) : null,
        hit.length ? el("p", { class: "match" }, (hit.length > 1 ? "Passende Routen: " : "Passende Route: ") + hit.map((r) => [r.name, r.grad].filter(Boolean).join(" ")).join(", ")) : null));
    }
  }

  // ---------- Filterseite ----------
  const GROUPS = { gebiet: ["gebiet"], gipfel: ["gipfel"], route: ["route"], partner: ["partner"] };
  // Auswahl nur mit Werten, die zu den übrigen Filtern passen
  function choices(key) {
    const f = Object.assign({}, state.filter);
    for (const k of GROUPS[key]) f[k] = "";
    const ws = words();
    const tours = state.tours.filter((t) => matches(t, f) && matchesText(t, ws));
    const vals = tours.flatMap((t) => key === "partner" ? splitNames(t.partner) : key === "route" ? matchingRoutes(t, f).map((r) => r.name) : [t[key]]);
    const seen = new Map();
    for (const v of uniq([...vals, state.filter[key]])) if (!seen.has(norm(v))) seen.set(norm(v), v);
    return [...seen.values()];
  }
  function fillSelect(id, items, value, empty) {
    $(id).replaceChildren(el("option", { value: "" }, empty), ...items.map((v) => el("option", { value: v }, v)));
    const same = items.find((v) => norm(v) === norm(value));
    $(id).value = same == null ? "" : same;
  }
  function renderFilter() {
    const f = state.filter, ty = typeOf(f.art);
    fillSelect("flt-jahrVon", years(), f.jahrVon, "–");
    fillSelect("flt-jahrBis", years(), f.jahrBis, "–");
    fillSelect("flt-art", TYPES.map((t) => t.key), f.art, "Alle");
    for (const k of Object.keys(GROUPS)) fillSelect("flt-" + k, choices(k), f[k], "Alle");
    $("flt-lbl-gipfel").textContent = ty ? ty.place : "Gipfel / Klettergarten";
    for (const k of ["gradVon", "gradBis"]) { fillSelect("flt-" + k, ty ? ty.scale : [], f[k], "–"); $("flt-" + k).disabled = !ty; }
    const unit = ty ? (ty.amountUnit === "m" ? "Länge" : "Höhenmeter") : "HM / Länge";
    $("flt-lbl-hmVon").textContent = unit + " von";
    $("flt-lbl-hmBis").textContent = unit + " bis";
    for (const k of ["hmVon", "hmBis"]) $("flt-" + k).disabled = !ty;
    for (const k of ["hoeheVon", "hoeheBis", "hmVon", "hmBis"]) if (document.activeElement !== $("flt-" + k)) $("flt-" + k).value = f[k];
    $("flt-hint").hidden = !!ty;
    $("flt-stars").hidden = !!ty && !ty.multi;
    $("flt-stars").replaceChildren(starsInput("Absicherung mind.", f, "abs", filterCount), starsInput("Schönheit mind.", f, "schoen", filterCount));
    filterCount();
  }
  function filterCount() {
    const n = results().length;
    $("btn-apply").textContent = n === 1 ? "1 Tour anzeigen" : `${n} Touren anzeigen`;
  }
  function openFilter() { renderFilter(); show("filter"); }
  function closeFilter() { renderList(); show("list"); }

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
    $("single-route").hidden = !!t.multi;
    $("routes").hidden = !t.multi;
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

  // ---------- Routen beim Felsklettern ----------
  const emptyRoute = () => ({ name: "", grad: "", laenge: "", abs: 0, schoen: 0, open: true });
  const isBlank = (r) => !r.name.trim() && !r.grad && r.laenge === "" && !r.abs && !r.schoen;

  function star(on) {
    const NS = "http://www.w3.org/2000/svg";
    const s = document.createElementNS(NS, "svg");
    s.setAttribute("viewBox", "0 0 24 24"); s.setAttribute("aria-hidden", "true"); s.setAttribute("class", on ? "star on" : "star");
    const p = document.createElementNS(NS, "path");
    p.setAttribute("d", "M12 2.5l2.9 6.2 6.8.8-5 4.6 1.3 6.7-6-3.4-6 3.4 1.3-6.7-5-4.6 6.8-.8z");
    s.append(p);
    return s;
  }
  function starsView(n) {
    return el("span", { class: "stars small", role: "img", "aria-label": n ? n + " von 5 Sternen" : "keine Bewertung" }, ...[1, 2, 3, 4, 5].map((i) => star(i <= n)));
  }
  // Gleichen Stern nochmals antippen löscht die Bewertung
  function starsInput(label, r, key, changed) {
    const box = el("span", { class: "stars", role: "group", "aria-label": label });
    const draw = () => box.replaceChildren(...[1, 2, 3, 4, 5].map((i) => el("button", {
      type: "button", "aria-label": `${label}: ${i} von 5 Sternen`, "aria-pressed": String(r[key] === i),
      onclick: () => { r[key] = r[key] === i ? 0 : i; draw(); box.children[i - 1].focus({ preventScroll: true }); if (changed) changed(); }
    }, star(i <= r[key]))));
    draw();
    return el("div", { class: "rate" }, el("span", null, label), box);
  }

  function addRoute() {
    if (state.routen.length >= MAX_ROUTES) return;
    const last = state.routen[state.routen.length - 1];
    if (!last.name.trim()) {
      last.open = true;
      renderRoutes(true);
      return formError(`Route ${state.routen.length}: Bitte zuerst den Namen eintragen.`);
    }
    formError("");
    state.routen.push(emptyRoute());
    renderRoutes(true);
  }
  function chevron(up) {
    const NS = "http://www.w3.org/2000/svg";
    const s = document.createElementNS(NS, "svg");
    s.setAttribute("viewBox", "0 0 24 24"); s.setAttribute("aria-hidden", "true"); s.setAttribute("class", up ? "chev up" : "chev");
    const p = document.createElementNS(NS, "path");
    p.setAttribute("d", "M6 9l6 6 6-6");
    s.append(p);
    return s;
  }
  // «+» steht immer bei der letzten Route
  function plusButton(i) {
    return i === state.routen.length - 1 && i < MAX_ROUTES - 1
      ? el("button", { type: "button", class: "plus", "aria-label": "Weitere Route", onclick: addRoute }, "+") : null;
  }
  function arrowButton(r, i) {
    return el("button", { type: "button", class: "arrow", "aria-label": `Route ${i + 1} ${r.open ? "zuklappen" : "aufklappen"}`, onclick: () => toggleRoute(r) }, chevron(r.open));
  }
  function toggleRoute(r) { r.open = !r.open; renderRoutes(); }
  function toggleAll() { const open = !state.routen.every((r) => r.open); state.routen.forEach((r) => { r.open = open; }); renderRoutes(); }

  function routeCard(r, i) {
    const name = el("input", { type: "text", placeholder: "Name der Route", autocomplete: "off", oninput: (e) => { r.name = e.target.value; } });
    name.value = r.name;
    const opts = ["", ...FR];
    if (r.grad && !opts.includes(r.grad)) opts.push(r.grad);
    const grad = el("select", { onchange: (e) => { r.grad = e.target.value; } }, ...opts.map((g) => el("option", { value: g }, g || "–")));
    grad.value = r.grad;
    const len = el("input", { type: "number", inputmode: "numeric", min: "0", step: "1",
      oninput: (e) => { r.laenge = e.target.value === "" ? "" : Math.round(Number(e.target.value)); } });
    len.value = r.laenge;
    return el("div", { class: "route open" },
      el("div", { class: "route-top" },
        el("button", { type: "button", class: "toggle", "aria-expanded": "true", onclick: () => toggleRoute(r) }, el("b", null, "Route " + (i + 1))),
        plusButton(i), arrowButton(r, i)),
      el("label", null, "Name", name),
      el("div", { class: "two" }, el("label", null, "Schwierigkeit (frz.)", grad), el("label", null, "Länge (m)", len)),
      starsInput("Absicherung", r, "abs"), starsInput("Schönheit", r, "schoen"),
      state.routen.length > 1 ? el("button", { type: "button", class: "link remove", onclick: () => {
        state.routen.splice(i, 1);
        formError("");
        renderRoutes();
      } }, "Route entfernen") : null);
  }
  function routeSummary(r, i) {
    const right = [r.grad, r.laenge !== "" ? r.laenge + " m" : ""].filter(Boolean).join(" · ");
    return el("div", { class: "route sum" },
      el("button", { type: "button", class: "toggle", "aria-expanded": "false", onclick: () => toggleRoute(r) },
        el("span", { class: "info" },
          el("span", { class: "l1" }, el("b", null, `${i + 1}. ${r.name || "(ohne Namen)"}`), el("span", null, right)),
          el("span", { class: "l2" }, el("span", null, "Absicherung ", starsView(r.abs)), el("span", null, "Schönheit ", starsView(r.schoen))))),
      plusButton(i), arrowButton(r, i));
  }
  function renderRoutes(focus) {
    $("routes-count").textContent = `${state.routen.length} von ${MAX_ROUTES}`;
    $("routes-list").replaceChildren(...state.routen.map((r, i) => (r.open ? routeCard(r, i) : routeSummary(r, i))));
    $("btn-all-routes").hidden = state.routen.length < 2;
    $("btn-all-routes").textContent = state.routen.every((r) => r.open) ? "Alle zuklappen" : "Alle aufklappen";
    if (focus) {
      const card = $("routes-list").lastElementChild;
      card.querySelector("input").focus({ preventScroll: true });
      card.scrollIntoView({ block: "center" });
    }
  }
  function initRoutes(t) {
    let list = t && t.routen && t.routen.length ? t.routen : null;
    // Ältere Einträge ohne Blatt «Routen»: bisherige Angaben als Route 1 übernehmen
    if (!list && t && t.art === "Felsklettern" && (t.route || t.grad || t.hm !== "")) list = [{ name: t.route, grad: t.grad, laenge: t.hm, abs: 0, schoen: 0 }];
    state.routen = (list || [emptyRoute()]).map((r) => ({ name: r.name, grad: r.grad, laenge: r.laenge, abs: r.abs, schoen: r.schoen }));
    if (state.routen.length === 1) state.routen[0].open = true;
    renderRoutes();
  }

  function partnerNames() { return uniq(state.tours.flatMap((x) => splitNames(x.partner))); }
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
    state.back = state.view === "list" ? "list" : "home";
    $("form-title").textContent = t ? "Tour bearbeiten" : "Neue Tour";
    $("btn-delete").hidden = !t;
    $("form-error").hidden = true;
    state.art = t && typeOf(t.art) ? t.art : (state.filter.art && state.view === "list" ? state.filter.art : "Skitour");
    $("f-datum").value = t ? t.datum : today();
    $("f-gebiet").value = t ? t.gebiet : "";
    $("f-gipfel").value = t ? t.gipfel : "";
    $("f-hoehe").value = t && t.hoehe !== "" && t.hoehe != null ? t.hoehe : "";
    initRoutes(t);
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
      id: (state.editing && state.editing.id) || newId()
    };
    if (!/^\d{4}-\d{2}-\d{2}$/.test(tour.datum)) return formError("Bitte ein Datum wählen.");
    if (!tour.gipfel) return formError(t.place + " fehlt.");
    if (tour.hoehe !== "" && (isNaN(tour.hoehe) || tour.hoehe < 0)) return formError("Höhe muss eine positive Zahl sein.");
    if (tour.hm !== "" && (isNaN(tour.hm) || tour.hm < 0)) return formError(t.amount + " muss eine positive Zahl sein.");
    if (t.multi) {
      const bad = state.routen.findIndex((r) => !isBlank(r) && (!r.name.trim() || (r.laenge !== "" && !(r.laenge >= 0))));
      if (bad >= 0) {
        state.routen[bad].open = true;
        renderRoutes();
        return formError(`Route ${bad + 1}: ` + (state.routen[bad].name.trim() ? "Länge muss eine positive Zahl sein." : "Name fehlt."));
      }
      tour.routen = state.routen.filter((r) => !isBlank(r)).map((r) => ({ name: r.name.trim(), grad: r.grad, laenge: r.laenge, abs: r.abs, schoen: r.schoen }));
      Object.assign(tour, { route: "", grad: "", hm: "" });
      summarize(tour);
    }
    formError("");
    busy(true);
    try {
      if (state.editing) await store.update(tour, state.editing); else await store.add(tour);
      busy(false);
      // Die gespeicherte Tour soll in der Liste sichtbar sein
      if (!matches(tour, state.filter) || !matchesText(tour, words())) { state.filter = noFilter(); clearSearch(); }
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
      await store.remove(t);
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
    if (DEMO) { status("status-settings", "Demo-Modus: keine Verbindung nötig.", "ok"); return; }
    if (!account) { status("status-settings", "Bitte zuerst anmelden.", "err"); return; }
    busy(true);
    try {
      const meta = await ExcelStore.read();
      state.tours = meta.rows; state.loaded = true;
      renderHome(); renderList();
      if (meta.routes) status("status-settings", `Verbunden: ${meta.rows.length} Touren und ${meta.routeRows.length} Kletterrouten gefunden.`, "ok");
      else status("status-settings", `Verbunden: ${meta.rows.length} Touren gefunden. Das Blatt «Routen» fehlt noch, Felsklettern kann nicht gespeichert werden.`, "err");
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
    $("btn-cancel").addEventListener("click", () => show(state.back));
    $("btn-save").addEventListener("click", saveForm);
    $("btn-delete").addEventListener("click", deleteTour);
    $("tour-form").addEventListener("submit", (e) => { e.preventDefault(); saveForm(); });
    $("f-partner").addEventListener("input", updatePartnerSuggestions);
    $("search").addEventListener("input", (e) => { state.search = e.target.value; renderList(); });
    $("btn-more").addEventListener("click", () => { state.limit += PAGE; renderList(true); });
    $("year-prev").addEventListener("click", () => stepYear(1));
    $("year-next").addEventListener("click", () => stepYear(-1));
    $("year-select").addEventListener("change", (e) => { state.year = e.target.value; renderHome(); });
    $("btn-all-routes").addEventListener("click", toggleAll);
    $("btn-filter").addEventListener("click", openFilter);
    $("btn-filter-close").addEventListener("click", closeFilter);
    $("btn-apply").addEventListener("click", closeFilter);
    $("btn-filter-reset").addEventListener("click", () => { state.filter = noFilter(); clearSearch(); renderFilter(); });
    $("filter-form").addEventListener("submit", (e) => { e.preventDefault(); closeFilter(); });
    for (const k of ["jahrVon", "jahrBis", "gebiet", "gipfel", "route", "gradVon", "gradBis", "partner"])
      $("flt-" + k).addEventListener("change", (e) => { state.filter[k] = e.target.value; renderFilter(); });
    $("flt-art").addEventListener("change", (e) => { setArt(state.filter, e.target.value); renderFilter(); });
    for (const k of ["hoeheVon", "hoeheBis", "hmVon", "hmBis"]) {
      $("flt-" + k).addEventListener("input", (e) => { state.filter[k] = e.target.value === "" ? "" : Number(e.target.value); filterCount(); });
      $("flt-" + k).addEventListener("change", renderFilter);
    }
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
