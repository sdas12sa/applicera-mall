// ============================================================================
// main.js — Electron main process for GBG Formatter
// ============================================================================

const { app, BrowserWindow, ipcMain, dialog } = require("electron");
const path = require("path");
const fs = require("fs");

let mainWindow;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 800,
    height: 600,
    minWidth: 600,
    minHeight: 450,
    icon: path.join(__dirname, "assets", "icon.png"),
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });

  mainWindow.loadFile("index.html");

  // Remove menu bar for a cleaner look
  mainWindow.setMenuBarVisibility(false);
}

app.whenReady().then(createWindow);

app.on("window-all-closed", () => {
  app.quit();
});

app.on("activate", () => {
  if (BrowserWindow.getAllWindows().length === 0) {
    createWindow();
  }
});

// ── IPC Handlers ──────────────────────────────────────────────────────────

ipcMain.handle("select-file", async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: "Välj dokument att formatera",
    filters: [
      {
        name: "Dokument",
        extensions: ["pptx", "docx"],
      },
    ],
    properties: ["openFile"],
  });

  if (result.canceled || result.filePaths.length === 0) {
    return null;
  }

  return result.filePaths[0];
});

ipcMain.handle("select-logo", async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: "Välj logotyp (valfritt)",
    filters: [
      { name: "Bilder", extensions: ["png", "jpg", "jpeg"] },
    ],
    properties: ["openFile"],
  });

  if (result.canceled || result.filePaths.length === 0) {
    return null;
  }

  return result.filePaths[0];
});

ipcMain.handle("select-output", async (_event, defaultName) => {
  const ext = path.extname(defaultName);
  const result = await dialog.showSaveDialog(mainWindow, {
    title: "Spara formaterat dokument",
    defaultPath: defaultName,
    filters: [
      {
        name: ext === ".pptx" ? "PowerPoint" : "Word",
        extensions: [ext.slice(1)],
      },
    ],
  });

  if (result.canceled) return null;
  return result.filePath;
});

ipcMain.handle(
  "format-document",
  async (_event, { inputPath, outputPath, logoPath }) => {
    try {
      const formatter = require("./formatter");
      const ext = path.extname(inputPath).toLowerCase();

      const logoData = logoPath && fs.existsSync(logoPath)
        ? fs.readFileSync(logoPath)
        : findDefaultLogo();

      if (ext === ".pptx") {
        await formatter.formatPptx(inputPath, outputPath, logoData);
      } else if (ext === ".docx") {
        await formatter.formatDocx(inputPath, outputPath, logoData);
      } else {
        throw new Error(`Filtypen ${ext} stöds inte. Använd .pptx eller .docx`);
      }

      return { success: true, outputPath };
    } catch (err) {
      return { success: false, error: err.message };
    }
  }
);

function findDefaultLogo() {
  const candidates = [
    path.join(__dirname, "assets", "goteborg_logo.png"),
    path.join(__dirname, "goteborg_logo.png"),
  ];
  for (const p of candidates) {
    if (fs.existsSync(p)) return fs.readFileSync(p);
  }
  return null;
}
