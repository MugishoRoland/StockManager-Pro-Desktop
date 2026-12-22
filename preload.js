"use strict";
const { contextBridge, ipcRenderer } = require("electron");
contextBridge.exposeInMainWorld("desktopDB", {
  load: () => ipcRenderer.invoke("db:load"),
  save: snapshot => ipcRenderer.send("db:save", snapshot),
  showFolder: () => ipcRenderer.invoke("db:showFolder"),
  onStatus: cb => ipcRenderer.on("db:status", (_e, s) => cb(s))
});
