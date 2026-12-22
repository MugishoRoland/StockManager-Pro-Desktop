"use strict";
// Fichier Excel = base de données. Écritures en file d'attente, atomiques, avec reprise si Excel verrouille le fichier.
const fs = require("fs"), path = require("path");
const { buildWorkbook, parseData } = require("./xlsx-io");

class ExcelStore {
  constructor(file, onStatus) { this.file = file; this.onStatus = onStatus || (() => {}); this.pending = null; this.writing = false; this.timer = null; this.lastError = null; this.waiters = []; }
  async load() {
    fs.mkdirSync(path.dirname(this.file), { recursive: true });
    if (!fs.existsSync(this.file)) { await this._writeNow({ products: [], movements: [], settings: [] }); return { products: [], movements: [], settings: [], warnings: [], created: true }; }
    const buf = fs.readFileSync(this.file);
    const data = await parseData(buf); // lève une erreur si illisible : on n'écrase JAMAIS un fichier qu'on ne sait pas lire
    try { fs.copyFileSync(this.file, this.file.replace(/\.xlsx$/i, "") + " - copie automatique.xlsx"); } catch (e) {}
    return data;
  }
  async _writeNow(snap) {
    const buf = await buildWorkbook(snap); const tmp = this.file + ".tmp";
    fs.writeFileSync(tmp, buf); fs.renameSync(tmp, this.file);
  }
  save(snapshot) { this.pending = snapshot; this._kick(0); }
  _kick(delay) { if (this.writing || this.timer) return; this.timer = setTimeout(() => { this.timer = null; this._run(); }, delay); }
  async _run() {
    if (this.writing || !this.pending) return; this.writing = true;
    const snap = this.pending; this.pending = null; this.onStatus({ state: "saving" });
    try { await this._writeNow(snap); this.lastError = null; this.onStatus({ state: "saved", time: new Date().toISOString() }); }
    catch (e) {
      this.lastError = e; if (!this.pending) this.pending = snap;
      const locked = ["EBUSY", "EPERM", "EACCES", "EEXIST"].includes(e.code);
      this.onStatus({ state: locked ? "locked" : "error", message: locked ? "Le fichier Excel est ouvert dans Excel : fermez-le pour que les dernières données soient enregistrées." : "Enregistrement impossible : " + e.message });
      const w = this.waiters; this.waiters = []; w.forEach(f => f(false));
    }
    this.writing = false;
    if (this.pending) this._kick(this.lastError ? 4000 : 0); else { const w = this.waiters; this.waiters = []; w.forEach(f => f(!this.lastError)); }
  }
  // Attend que tout soit écrit (fermeture de la fenêtre). Résout false si l'écriture échoue encore.
  flush() { if (!this.pending && !this.writing && !this.timer) return Promise.resolve(!this.lastError); return new Promise(res => { this.waiters.push(res); if (this.timer) { clearTimeout(this.timer); this.timer = null; } this._run(); }); }
}
module.exports = { ExcelStore };
