const { app, BrowserWindow, Menu, dialog, ipcMain } = require("electron");
const path = require("path");
const fs = require("fs");

let mainWindow = null;

function createWindow() {
  const win = new BrowserWindow({
    width: 1440,
    height: 900,
    minWidth: 920,
    minHeight: 600,
    title: "Excel 3D",
    backgroundColor: "#0d1117",
    icon: path.join(__dirname, "icon.png"),
    autoHideMenuBar: false,
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false
    }
  });

  win.loadFile(path.join(__dirname, "web", "index.html"));

  // Prevent Electron default Ctrl+R / Ctrl+W / F5 / Alt menu stealing when modeling
  win.webContents.on("before-input-event", (event, input) => {
    // Allow app's Windows Excel shortcuts (Ctrl+R, Ctrl+D, Ctrl+W, F1, F2, F4, F5, Alt+=)
    // straight into the page without Electron intercepting them
    if (input.key === "F12") {
      win.webContents.toggleDevTools();
      event.preventDefault();
    }
  });

  win.on("closed", () => {
    if (mainWindow === win) mainWindow = null;
  });

  mainWindow = win;
  return win;
}

function activeWebContents() {
  const focused = BrowserWindow.getFocusedWindow() || mainWindow;
  return focused ? focused.webContents : null;
}

function buildMenu() {
  const template = [
    {
      label: "File",
      submenu: [
        {
          label: "New Workbook Window",
          accelerator: "Ctrl+Shift+N",
          click: () => createWindow()
        },
        { type: "separator" },
        {
          label: "Import CSV...",
          accelerator: "Ctrl+O",
          click: () => activeWebContents()?.executeJavaScript("document.getElementById('csvInput')?.click()")
        },
        {
          label: "Export CSV...",
          accelerator: "Ctrl+Shift+S",
          click: () => activeWebContents()?.executeJavaScript("document.getElementById('btnExportCsv')?.click()")
        },
        { type: "separator" },
        { label: "Exit", accelerator: "Alt+F4", role: "quit" }
      ]
    },
    {
      label: "3D View",
      submenu: [
        { label: "3D Pillars", click: () => activeWebContents()?.executeJavaScript("document.querySelector('.mode-btn[data-mode=\"pillars\"]')?.click()") },
        { label: "3D Surface", click: () => activeWebContents()?.executeJavaScript("document.querySelector('.mode-btn[data-mode=\"surface\"]')?.click()") },
        { label: "3D Stacked Sheets", click: () => activeWebContents()?.executeJavaScript("document.querySelector('.mode-btn[data-mode=\"stacked\"]')?.click()") },
        { label: "3D Data Cube", click: () => activeWebContents()?.executeJavaScript("document.querySelector('.mode-btn[data-mode=\"cube\"]')?.click()") },
        { label: "Flat 2D", click: () => activeWebContents()?.executeJavaScript("document.querySelector('.mode-btn[data-mode=\"flat\"]')?.click()") },
        { type: "separator" },
        { label: "Reset Isometric View", click: () => activeWebContents()?.executeJavaScript("document.querySelector('.cam-btn[data-cam=\"iso\"]')?.click()") },
        { label: "Toggle Auto-Orbit", click: () => activeWebContents()?.executeJavaScript("document.getElementById('btnOrbit')?.click()") },
        { type: "separator" },
        { label: "Toggle Full Screen", accelerator: "F11", role: "togglefullscreen" },
        { label: "Reload App", accelerator: "Ctrl+Shift+R", role: "reload" }
      ]
    },
    {
      label: "Help",
      submenu: [
        {
          label: "Windows Excel Shortcuts",
          click: () => activeWebContents()?.executeJavaScript("document.getElementById('btnShortcuts')?.click()")
        },
        {
          label: "About Excel 3D",
          click: () => {
            dialog.showMessageBox({
              type: "info",
              title: "About Excel 3D",
              message: "Excel 3D v2.0",
              detail: "Interactive 3D Microsoft Excel desktop application with live formula engine, linked Wall Street financial models, and native Windows Excel shortcuts."
            });
          }
        }
      ]
    }
  ];

  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

// Native Windows Save File dialog for CSV exports
ipcMain.handle("native-save-csv", async (event, { filename, content }) => {
  const win = BrowserWindow.fromWebContents(event.sender);
  const { canceled, filePath } = await dialog.showSaveDialog(win, {
    title: "Export CSV from Excel 3D",
    defaultPath: filename || "export.csv",
    filters: [{ name: "CSV Spreadsheets", extensions: ["csv"] }]
  });
  if (!canceled && filePath) {
    fs.writeFileSync(filePath, content, "utf8");
    return { saved: true, filePath };
  }
  return { saved: false };
});

app.whenReady().then(() => {
  buildMenu();
  createWindow();

  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});
