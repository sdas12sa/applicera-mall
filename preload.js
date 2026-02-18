// ============================================================================
// preload.js — Secure IPC bridge between renderer and main process
// ============================================================================

const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("api", {
  selectFile: () => ipcRenderer.invoke("select-file"),
  selectLogo: () => ipcRenderer.invoke("select-logo"),
  selectOutput: (defaultName) => ipcRenderer.invoke("select-output", defaultName),
  formatDocument: (opts) => ipcRenderer.invoke("format-document", opts),
});
