"use strict";
const { app, BrowserWindow, Menu, dialog, ipcMain, shell } = require("electron");
const path = require("path"), fs = require("fs");
const { ExcelStore } = require("./storage");

if (!app.requestSingleInstanceLock()) { app.quit(); }
let win = null, store = null, initial = null, allowClose = false;
const cfgFile = () => path.join(app.getPath("userData"), "config.json");
function readCfg() { try { return JSON.parse(fs.readFileSync(cfgFile(), "utf8")); } catch (e) { return {}; } }
function writeCfg(c) { fs.mkdirSync(path.dirname(cfgFile()), { recursive: true }); fs.writeFileSync(cfgFile(), JSON.stringify(c)); }
const dataPath = () => readCfg().dataPath || path.join(app.getPath("documents"), "StockManager Pro", "StockManager.xlsx");

function send(s) { if (win && !win.isDestroyed()) win.webContents.send("db:status", s); }

async function openStore() {
  store = new ExcelStore(dataPath(), send);
  for (;;) {
    try { initial = await store.load(); break; }
    catch (e) {
      const r = dialog.showMessageBoxSync({ type: "error", title: "StockManager Pro", message: "Le fichier de données est illisible", detail: dataPath() + "\n\n" + e.message + "\n\nRien n'a été effacé. Vous pouvez réessayer (après avoir fermé Excel ou restauré le fichier), choisir un autre fichier, ou quitter.", buttons: ["Réessayer", "Choisir un autre fichier…", "Quitter"], defaultId: 0, cancelId: 2 });
      if (r === 2) { app.exit(0); return false; }
      if (r === 1) { const f = dialog.showOpenDialogSync({ title: "Choisir le fichier de données", filters: [{ name: "Classeur Excel", extensions: ["xlsx"] }], properties: ["openFile"] }); if (f && f[0]) { writeCfg({ ...readCfg(), dataPath: f[0] }); store = new ExcelStore(dataPath(), send); } }
    }
  }
  return true;
}

function createWindow() {
  win = new BrowserWindow({ width: 1200, height: 850, minWidth: 380, minHeight: 600, title: "StockManager Pro", backgroundColor: "#f2f5f3", webPreferences: { preload: path.join(__dirname, "preload.js"), contextIsolation: true, nodeIntegration: false, sandbox: true } });
  win.loadFile(path.join(__dirname, "renderer", "index.html"));
  const external = u => { if (/^(https?:|mailto:)/i.test(u)) shell.openExternal(u); };
  win.webContents.setWindowOpenHandler(({ url }) => { external(url); return { action: "deny" }; });
  win.webContents.on("will-navigate", (e, url) => { if (!url.startsWith("file:")) { e.preventDefault(); external(url); } });
  win.on("close", async e => {
    if (allowClose) return; e.preventDefault();
    for (;;) {
      const ok = await store.flush(); if (ok) break;
      const r = dialog.showMessageBoxSync(win, { type: "warning", title: "StockManager Pro", message: "Les dernières données ne sont pas encore enregistrées dans le fichier Excel.", detail: "Fermez le fichier dans Excel puis cliquez sur « Réessayer ».", buttons: ["Réessayer", "Quitter sans enregistrer"], defaultId: 0, cancelId: 0 });
      if (r === 1) break;
    }
    allowClose = true; win.close();
  });
}

function buildMenu() {
  Menu.setApplicationMenu(Menu.buildFromTemplate([
    { label: "Fichier", submenu: [
      { label: "Ouvrir le dossier du fichier Excel", click: () => shell.showItemInFolder(store.file) },
      { label: "Changer l'emplacement du fichier de données…", click: async () => {
        const r = await dialog.showSaveDialog(win, { title: "Fichier de données (existant ou nouveau)", defaultPath: store.file, filters: [{ name: "Classeur Excel", extensions: ["xlsx"] }], buttonLabel: "Utiliser ce fichier" });
        if (r.canceled || !r.filePath) return; await store.flush(); writeCfg({ ...readCfg(), dataPath: r.filePath }); allowClose = true; app.relaunch(); app.exit(0);
      } },
      { type: "separator" }, { role: "quit", label: "Quitter" } ] },
    { label: "Affichage", submenu: [{ role: "reload", label: "Actualiser" }, { role: "resetZoom", label: "Zoom normal" }, { role: "zoomIn", label: "Zoom +" }, { role: "zoomOut", label: "Zoom −" }, { role: "togglefullscreen", label: "Plein écran" }] }
  ]));
}

ipcMain.handle("db:load", () => ({ ...initial, path: store.file }));
ipcMain.on("db:save", (_e, snap) => store.save(snap));
const RECEIPT_CSS = "html,body{margin:0;padding:0;background:#fff;color:#000}body{width:72mm;padding:2mm;font:12px/1.35 'Courier New',monospace}h3,p{margin:0 0 4px}h3{text-align:center;font-size:14px}.c{text-align:center}hr{border:0;border-top:1px dashed #000;margin:5px 0}button{display:none}";
ipcMain.handle("print:receipt", async (_e, html) => {
  if (typeof html !== "string" || html.length > 20000) return { ok: false, reason: "reçu invalide" };
  const w = new BrowserWindow({ show: false, webPreferences: { sandbox: true, contextIsolation: true, nodeIntegration: false } });
  try {
    const doc = '<!doctype html><html><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\'"><style>' + RECEIPT_CSS + "</style></head><body>" + html + "</body></html>";
    await w.loadURL("data:text/html;charset=utf-8," + encodeURIComponent(doc));
    return await new Promise(res => w.webContents.print({ silent: false, printBackground: false, margins: { marginType: "none" } }, (ok, reason) => res({ ok, reason })));
  } catch (e) { return { ok: false, reason: e.message }; }
  finally { if (!w.isDestroyed()) w.destroy(); }
});
ipcMain.handle("db:showFolder", () => { shell.showItemInFolder(store.file); });

app.whenReady().then(async () => {
  if (!(await openStore())) return;
  if (initial.warnings && initial.warnings.length) dialog.showMessageBoxSync({ type: "warning", title: "StockManager Pro", message: "Certaines lignes du fichier Excel ont été ignorées", detail: initial.warnings.slice(0, 15).join("\n") + (initial.warnings.length > 15 ? "\n… (" + (initial.warnings.length - 15) + " autres)" : "") + "\n\nCorrigez-les dans Excel si besoin. Elles seront retirées du fichier au prochain enregistrement : une copie automatique de l'ancien fichier a été faite.", buttons: ["OK"] });
  buildMenu(); createWindow();
});
app.on("second-instance", () => { if (win) { if (win.isMinimized()) win.restore(); win.focus(); } });
app.on("window-all-closed", () => app.quit());
