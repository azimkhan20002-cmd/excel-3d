const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("excel3dDesktop", {
  platform: process.platform,
  saveCSV: (filename, content) => ipcRenderer.invoke("native-save-csv", { filename, content })
});

// Intercept blob CSV exports and route them to native Windows Save As dialog
window.addEventListener("DOMContentLoaded", () => {
  const origClick = HTMLAnchorElement.prototype.click;
  HTMLAnchorElement.prototype.click = function () {
    if (this.download && typeof this.href === "string" && this.href.startsWith("blob:")) {
      const filename = this.download || "export.csv";
      fetch(this.href)
        .then((r) => r.text())
        .then((content) => ipcRenderer.invoke("native-save-csv", { filename, content }))
        .catch(() => origClick.call(this));
      return;
    }
    return origClick.call(this);
  };
});
