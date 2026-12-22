"use strict";
// Lecture / écriture du fichier Excel (.xlsx) qui sert de base de données.
// Feuilles : « Produits », « Mouvements » (visibles) et « Parametres » (masquée).
const JSZip = require("jszip");

const PRODUCT_COLS = [
  ["id", "Identifiant", "s"], ["name", "Produit", "s"], ["unit", "Unité", "s"], ["cost", "Prix d'achat", "n"],
  ["price", "Prix de vente", "n"], ["currency", "Devise", "s"], ["threshold", "Seuil d'alerte", "n"], ["stock", "Stock", "n"]
];
const MOVEMENT_COLS = [
  ["id", "Identifiant", "s"], ["date", "Date (ISO)", "s"], ["type", "Type", "s"], ["productId", "Id produit", "s"],
  ["product", "Produit", "s"], ["qty", "Quantité", "n"], ["note", "Détail", "s"], ["user", "Utilisateur", "s"],
  ["total", "Total", "n"], ["currency", "Devise", "s"], ["payment", "Paiement", "s"], ["client", "Client", "s"],
  ["paid", "Payé", "b"], ["paidAt", "Date du paiement", "s"], ["paidBy", "Encaissé par", "s"],
  ["cost", "Prix d'achat unitaire", "n"], ["profit", "Bénéfice", "n"], ["loss", "Perte", "n"]
];
const MOVEMENT_EXTRA = ["Jour", "Heure"]; // colonnes de confort, ignorées au chargement
const SETTINGS_COLS = [["key", "Clé"], ["json", "Valeur (JSON)"]];

const esc = s => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const unesc = s => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replace(/&amp;/g, "&");
function colName(i) { let s = ""; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
function colIndex(ref) { const m = /^([A-Z]+)/.exec(ref); let n = 0; for (const ch of m[1]) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }

function cell(ref, v, style) {
  if (v === undefined || v === null || v === "") return "";
  const st = style ? ` s="${style}"` : "";
  if (typeof v === "number") return Number.isFinite(v) ? `<c r="${ref}"${st}><v>${v}</v></c>` : "";
  return `<c r="${ref}"${st} t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
}
function sheetXml(headers, rows, widths) {
  const n = headers.length;
  let x = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>`;
  widths.forEach((w, i) => { x += `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`; });
  x += `</cols><sheetData><row r="1">${headers.map((h, i) => cell(colName(i) + "1", h, 1)).join("")}</row>`;
  rows.forEach((r, ri) => { x += `<row r="${ri + 2}">${r.map((v, i) => cell(colName(i) + (ri + 2), v, 0)).join("")}</row>`; });
  x += `</sheetData><autoFilter ref="A1:${colName(n - 1)}${Math.max(1, rows.length + 1)}"/></worksheet>`;
  return x;
}
const pad = n => String(n).padStart(2, "0");
function localParts(iso) { const d = new Date(iso); if (isNaN(d)) return ["", ""]; return [`${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`, `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`]; }

async function buildWorkbook(data) {
  const products = (data.products || []).slice().sort((a, b) => String(a.name).localeCompare(String(b.name), "fr"));
  const movements = (data.movements || []).slice().sort((a, b) => String(a.date).localeCompare(String(b.date)));
  const settings = data.settings || [];
  const prow = products.map(p => PRODUCT_COLS.map(([k, , t]) => p[k]));
  const mrow = movements.map(m => {
    const base = MOVEMENT_COLS.map(([k, , t]) => t === "b" ? (m[k] === undefined ? undefined : (m[k] ? "oui" : "non")) : m[k]);
    const [day, time] = localParts(m.date); return base.concat([day, time]);
  });
  const srow = settings.map(s => [s.key, JSON.stringify(s)]);
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`);
  zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Produits" sheetId="1" r:id="rId1"/><sheet name="Mouvements" sheetId="2" r:id="rId2"/><sheet name="Parametres" sheetId="3" state="veryHidden" r:id="rId3"/></sheets></workbook>`);
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
  zip.file("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF123B32"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  zip.file("xl/worksheets/sheet1.xml", sheetXml(PRODUCT_COLS.map(c => c[1]), prow, [38, 24, 12, 14, 14, 9, 14, 10]));
  zip.file("xl/worksheets/sheet2.xml", sheetXml(MOVEMENT_COLS.map(c => c[1]).concat(MOVEMENT_EXTRA), mrow, [38, 26, 9, 38, 24, 10, 40, 16, 12, 9, 10, 20, 8, 26, 16, 14, 12, 12, 12, 10]));
  zip.file("xl/worksheets/sheet3.xml", sheetXml(SETTINGS_COLS.map(c => c[1]), srow, [24, 90]));
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE", compressionOptions: { level: 6 } });
}

function parseSheet(xml, shared) {
  const rows = [];
  const rowRe = /<row\b[^>]*?(?:\/>|>([\s\S]*?)<\/row>)/g; let rm;
  while ((rm = rowRe.exec(xml))) {
    const body = rm[1] || ""; const row = [];
    const cRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let cm;
    while ((cm = cRe.exec(body))) {
      const attrs = cm[1], inner = cm[2] || "";
      const ref = /\br="([A-Z]+\d+)"/.exec(attrs); if (!ref) continue;
      const t = (/\bt="([^"]+)"/.exec(attrs) || [])[1] || "n";
      let val;
      if (t === "inlineStr") { const ts = [...inner.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map(x => unesc(x[1])); val = ts.join(""); }
      else {
        const v = /<v>([\s\S]*?)<\/v>/.exec(inner); if (!v) { continue; }
        if (t === "s") val = shared[parseInt(v[1], 10)];
        else if (t === "str") val = unesc(v[1]);
        else if (t === "b") val = v[1] === "1";
        else if (t === "e") val = undefined;
        else { const num = Number(v[1]); val = Number.isFinite(num) ? num : undefined; }
      }
      if (val !== undefined && val !== "") row[colIndex(ref[1])] = val;
    }
    rows.push(row);
  }
  return rows;
}

async function readWorkbook(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const wbF = zip.file("xl/workbook.xml"); if (!wbF) throw new Error("Ce fichier n'est pas un classeur Excel (.xlsx) valide.");
  const wb = await wbF.async("string");
  const rels = await zip.file("xl/_rels/workbook.xml.rels").async("string");
  const relMap = {}; for (const m of rels.matchAll(/<Relationship\b([^>]*)\/?>/g)) { const id = /\bId="([^"]+)"/.exec(m[1]), tg = /\bTarget="([^"]+)"/.exec(m[1]); if (id && tg) relMap[id[1]] = tg[1]; }
  let shared = [];
  const ssF = zip.file("xl/sharedStrings.xml");
  if (ssF) { const ss = await ssF.async("string"); shared = [...ss.matchAll(/<si\b[^>]*>([\s\S]*?)<\/si>/g)].map(m => [...m[1].matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map(x => unesc(x[1])).join("")); }
  const sheets = {};
  for (const m of wb.matchAll(/<sheet\b([^>]*)\/?>/g)) {
    const name = /\bname="([^"]*)"/.exec(m[1]), rid = /\br:id="([^"]+)"/.exec(m[1]); if (!name || !rid) continue;
    let target = relMap[rid[1]]; if (!target) continue; target = target.replace(/^\//, ""); const path = target.startsWith("xl/") ? target : "xl/" + target;
    const f = zip.file(path); if (f) sheets[unesc(name[1])] = parseSheet(await f.async("string"), shared);
  }
  return sheets;
}

function rowsToObjects(rows, cols, label, warnings, required) {
  const out = []; if (!rows || !rows.length) return out;
  const header = rows[0]; const idx = {};
  cols.forEach(([k, lab]) => { const i = header.findIndex(h => typeof h === "string" && h.trim() === lab); if (i >= 0) idx[k] = i; });
  for (const r of required) if (idx[r] === undefined) throw new Error(`La feuille « ${label} » ne contient plus la colonne « ${cols.find(c => c[0] === r)[1]} ». Restaurez le fichier ou la copie automatique.`);
  for (let ri = 1; ri < rows.length; ri++) {
    const row = rows[ri]; if (!row || !row.some(v => v !== undefined && v !== "")) continue;
    const o = {}; let bad = null;
    for (const [k, , t] of cols) {
      if (idx[k] === undefined) continue; let v = row[idx[k]]; if (v === undefined || v === "") continue;
      if (t === "n") { v = typeof v === "number" ? v : Number(String(v).replace(/\s/g, "").replace(",", ".")); if (!Number.isFinite(v)) { bad = `${cols.find(c => c[0] === k)[1]} invalide`; break; } }
      else if (t === "b") { v = v === true || ["oui", "true", "1", "vrai"].includes(String(v).trim().toLowerCase()); }
      else v = String(v);
      o[k] = v;
    }
    if (!bad) for (const r of required) if (o[r] === undefined) { bad = `${cols.find(c => c[0] === r)[1]} manquant`; break; }
    if (bad) { warnings.push(`${label}, ligne ${ri + 1} ignorée : ${bad}.`); continue; }
    out.push(o);
  }
  return out;
}

async function parseData(buffer) {
  const sheets = await readWorkbook(buffer); const warnings = [];
  if (!sheets["Produits"] || !sheets["Mouvements"]) throw new Error("Le fichier ne contient pas les feuilles « Produits » et « Mouvements ».");
  const products = rowsToObjects(sheets["Produits"], PRODUCT_COLS, "Produits", warnings, ["id", "name", "price", "stock"]);
  const movements = rowsToObjects(sheets["Mouvements"], MOVEMENT_COLS, "Mouvements", warnings, ["id", "date", "type", "productId", "qty"]);
  const settings = [];
  for (const r of (sheets["Parametres"] || []).slice(1)) { if (!r || r[1] === undefined) continue; try { const o = JSON.parse(r[1]); if (o && typeof o.key === "string") settings.push(o); } catch (e) { warnings.push("Paramètres : une ligne illisible a été ignorée."); } }
  return { products, movements, settings, warnings };
}

module.exports = { buildWorkbook, parseData, readWorkbook };
