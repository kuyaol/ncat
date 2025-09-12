const { app, BrowserWindow, ipcMain } = require("electron");
const path = require("path");
const { parseExcelFile } = require("./js/excel-parser");

function createWindow() {
  const mainWindow = new BrowserWindow({
    width: 1440,
    height: 720,
    // fullscreen: true,
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      nodeIntegration: false,
      contextIsolation: true,
    },
  });

  mainWindow.loadFile("index.html");
}

app.whenReady().then(() => {
  createWindow();

  ipcMain.handle("load-products", async () => {
    try {
      const dataPath = path.join(__dirname, "./data/products.xlsx");
      return await parseExcelFile(dataPath);
    } catch (error) {
      console.error("Ошибка загрузки данных:", error);
      throw error;
    }
  });

  app.on("activate", function () {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on("window-all-closed", function () {
  if (process.platform !== "darwin") app.quit();
});
