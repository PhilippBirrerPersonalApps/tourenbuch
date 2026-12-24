/* Liest und ändert Tabellen direkt in einer .xlsx-Datei.
   Nur die betroffenen Zellen werden angepasst; Formate, Auswahllisten und andere Blätter bleiben erhalten. */
window.ExcelFile = (function () {
  "use strict";
  const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const all = (node, name) => [...node.getElementsByTagNameNS("*", name)];
  const kids = (node, name) => [...node.children].filter((c) => c.localName === name);

  function colNum(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
  function colName(n) { let s = ""; while (n > 0) { s = String.fromCharCode(65 + (n - 1) % 26) + s; n = Math.floor((n - 1) / 26); } return s; }
  function parseRef(ref) {
    const m = ref.replace(/\$/g, "").match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
    if (!m) return null;
    return { c1: colNum(m[1]), r1: +m[2], c2: colNum(m[3] || m[1]), r2: +(m[4] || m[2]) };
  }
  const refStr = (r) => `${colName(r.c1)}${r.r1}:${colName(r.c2)}${r.r2}`;

  function parseXml(text) {
    const doc = new DOMParser().parseFromString(text, "application/xml");
    if (doc.getElementsByTagName("parsererror").length) throw new Error("Die Excel-Datei konnte nicht gelesen werden.");
    return doc;
  }
  function toXml(doc) {
    const s = new XMLSerializer().serializeToString(doc).replace(/^<\?xml[^>]*\?>\s*/, "");
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + s;
  }

  // tableNames: erste Tabelle ist Pflicht, weitere sind null, wenn sie fehlen
  async function open(buffer, tableNames) {
    let zip;
    try { zip = await JSZip.loadAsync(buffer); } catch (e) { throw new Error("Die Datei ist keine gültige Excel-Datei (.xlsx)."); }
    const readDoc = async (p) => parseXml(await zip.file(p).async("string"));
    const richText = (node) => all(node, "t").filter((t) => t.parentNode.localName !== "rPh").map((t) => t.textContent).join("");
    const shared = zip.file("xl/sharedStrings.xml")
      ? kids((await readDoc("xl/sharedStrings.xml")).documentElement, "si").map(richText) : [];
    const sheets = new Map(); // Pfad -> Blatt, damit zwei Tabellen im selben Blatt denselben Stand sehen
    const tables = {};
    for (const [i, name] of tableNames.entries()) {
      tables[name] = await openTable(name);
      if (!tables[name] && i === 0) throw new Error(`Tabelle «${name}» in der Excel-Datei nicht gefunden.`);
    }

    async function openTable(tableName) {

    // Tabelle und zugehöriges Blatt suchen
    let tablePath = null, table = null;
    for (const p of Object.keys(zip.files).filter((f) => /^xl\/tables\/[^/]+\.xml$/.test(f))) {
      const d = await readDoc(p);
      if (d.documentElement.getAttribute("displayName") === tableName) { tablePath = p; table = d; break; }
    }
    if (!table) return null;
    const tableFile = tablePath.split("/").pop();
    let sheetPath = null;
    for (const p of Object.keys(zip.files).filter((f) => /^xl\/worksheets\/_rels\/[^/]+\.rels$/.test(f))) {
      const d = await readDoc(p);
      if (all(d, "Relationship").some((r) => (r.getAttribute("Target") || "").endsWith("/tables/" + tableFile))) {
        sheetPath = "xl/worksheets/" + p.split("/").pop().replace(/\.rels$/, "");
        break;
      }
    }
    if (!sheetPath) throw new Error("Das Blatt zur Tabelle wurde nicht gefunden.");
    if (!sheets.has(sheetPath)) {
      const doc = await readDoc(sheetPath);
      sheets.set(sheetPath, { doc, rowMap: new Map(kids(all(doc, "sheetData")[0], "row").map((r) => [+r.getAttribute("r"), r])) });
    }
    const { doc: sheet, rowMap } = sheets.get(sheetPath);
    const sheetData = all(sheet, "sheetData")[0];
    const range = parseRef(table.documentElement.getAttribute("ref"));

    function findCell(r, c) {
      const row = rowMap.get(r);
      const ref = colName(c) + r;
      return row ? kids(row, "c").find((x) => x.getAttribute("r") === ref) || null : null;
    }
    function getValue(r, c) {
      const cell = findCell(r, c);
      if (!cell) return "";
      const t = cell.getAttribute("t");
      if (t === "inlineStr") return richText(cell);
      const v = kids(cell, "v")[0];
      if (!v || v.textContent === "") return "";
      if (t === "s") return shared[+v.textContent] || "";
      if (t === "str" || t === "e" || t === "d") return v.textContent;
      if (t === "b") return v.textContent === "1";
      return Number(v.textContent);
    }
    function ensureRow(r) {
      if (rowMap.has(r)) return rowMap.get(r);
      const row = sheet.createElementNS(NS, "row");
      row.setAttribute("r", r);
      const next = kids(sheetData, "row").find((x) => +x.getAttribute("r") > r) || null;
      sheetData.insertBefore(row, next);
      rowMap.set(r, row);
      return row;
    }
    function ensureCell(r, c) {
      const have = findCell(r, c);
      if (have) return have;
      const row = ensureRow(r);
      row.removeAttribute("spans");
      const cell = sheet.createElementNS(NS, "c");
      cell.setAttribute("r", colName(c) + r);
      const next = kids(row, "c").find((x) => parseRef(x.getAttribute("r")).c1 > c) || null;
      row.insertBefore(cell, next);
      return cell;
    }
    function setValue(r, c, value) {
      if ((value === "" || value == null) && !findCell(r, c)) return;
      const cell = ensureCell(r, c);
      cell.replaceChildren();
      cell.removeAttribute("t");
      if (value === "" || value == null) return;
      if (typeof value === "number") {
        const v = sheet.createElementNS(NS, "v");
        v.textContent = String(value);
        cell.append(v);
      } else {
        cell.setAttribute("t", "inlineStr");
        const is = sheet.createElementNS(NS, "is");
        const t = sheet.createElementNS(NS, "t");
        t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
        // In XML nicht erlaubte Steuerzeichen entfernen
        t.textContent = String(value).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "");
        is.append(t);
        cell.append(is);
      }
    }
    function copyStyle(fromRow, toRow) {
      for (let c = range.c1; c <= range.c2; c++) {
        const src = findCell(fromRow, c);
        if (src && src.getAttribute("s")) ensureCell(toRow, c).setAttribute("s", src.getAttribute("s"));
      }
    }
    function setLastRow(newLast) {
      const oldLast = range.r2;
      range.r2 = newLast;
      const ref = refStr(range);
      table.documentElement.setAttribute("ref", ref);
      for (const f of kids(table.documentElement, "autoFilter")) f.setAttribute("ref", ref);
      const dim = all(sheet, "dimension")[0];
      if (dim) {
        const d = parseRef(dim.getAttribute("ref"));
        if (d) { d.r2 = Math.max(d.r2, newLast); d.c2 = Math.max(d.c2, range.c2); dim.setAttribute("ref", refStr(d)); }
      }
      if (newLast <= oldLast) return;
      // Auswahllisten auf die neue Zeile ausdehnen
      const extend = (s) => s.trim().split(/\s+/).map((part) => {
        const x = parseRef(part);
        if (!x || x.r2 !== oldLast || x.c1 < range.c1 || x.c2 > range.c2) return part;
        x.r2 = newLast;
        return refStr(x);
      }).join(" ");
      for (const dv of all(sheet, "dataValidation")) {
        if (dv.hasAttribute("sqref")) dv.setAttribute("sqref", extend(dv.getAttribute("sqref")));
        for (const s of kids(dv, "sqref")) s.textContent = extend(s.textContent);
      }
    }

    const width = range.c2 - range.c1 + 1;
    const readRow = (r) => Array.from({ length: width }, (_, i) => getValue(r, range.c1 + i));
    const isEmpty = (vals) => vals.every((v) => v === "");

    return {
      store: () => zip.file(tablePath, toXml(table)),
      header: () => readRow(range.r1).map(String),
      // Datenzeilen: Index 0 = erste Zeile unter der Kopfzeile
      rows() {
        const out = [];
        for (let r = range.r1 + 1; r <= range.r2; r++) out.push(readRow(r));
        return out;
      },
      // values: { Spaltenindex: Wert }; andere Spalten bleiben unverändert
      update(index, values) {
        for (const [i, v] of Object.entries(values)) setValue(range.r1 + 1 + index, range.c1 + Number(i), v);
      },
      add(values) {
        let r = range.r1 + 1;
        while (r <= range.r2 && !isEmpty(readRow(r))) r++;
        if (r > range.r2) {
          if (!isEmpty(readRow(r))) throw new Error("Direkt unter der Tabelle stehen Daten in der Excel-Datei. Bitte diese Zeile leeren.");
          copyStyle(range.r2, r);
          setLastRow(r);
        }
        for (const [i, v] of Object.entries(values)) setValue(r, range.c1 + Number(i), v);
      },
      remove(index) {
        const first = range.r1 + 1 + index;
        for (let r = first; r <= range.r2; r++) for (let c = range.c1; c <= range.c2; c++) {
          const cell = findCell(r, c);
          if (cell && kids(cell, "f").length) throw new Error("Die Tabelle enthält Formeln. Bitte diese Zeile in Excel löschen.");
        }
        for (let r = first; r < range.r2; r++) {
          for (let c = range.c1; c <= range.c2; c++) setValue(r, c, getValue(r + 1, c));
        }
        for (let c = range.c1; c <= range.c2; c++) setValue(range.r2, c, "");
        // Eine Excel-Tabelle braucht mindestens eine Datenzeile
        if (range.r2 > range.r1 + 1) setLastRow(range.r2 - 1);
      }
    };
    }

    return {
      table: (name) => tables[name],
      async save() {
        for (const [p, s] of sheets) zip.file(p, toXml(s.doc));
        for (const t of Object.values(tables)) if (t) t.store();
        // Excel soll die Übersicht beim nächsten Öffnen neu rechnen
        const wb = await readDoc("xl/workbook.xml");
        const calc = all(wb, "calcPr")[0];
        if (calc) { calc.setAttribute("fullCalcOnLoad", "1"); zip.file("xl/workbook.xml", toXml(wb)); }
        return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
      }
    };
  }

  return { open };
})();
