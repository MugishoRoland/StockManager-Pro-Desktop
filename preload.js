"use strict";
const { contextBridge, ipcRenderer } = require("electron");
contextBridge.exposeInMainWorld("desktopDB", {
  load: () => ipcRenderer.invoke("db:load"),
  save: snapshot => ipcRenderer.send("db:save", snapshot),
  printReceipt: html => ipcRenderer.invoke("print:receipt", html),
  showFolder: () => ipcRenderer.invoke("db:showFolder"),
  onStatus: cb => ipcRenderer.on("db:status", (_e, s) => cb(s))
});
