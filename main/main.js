const { app, BrowserWindow, ipcMain, dialog, shell } = require('electron');
const path = require('path');
const fs = require('fs');
const { readExcelInfo, generateLabels } = require('../lib/processor');

let mainWindow;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 980,
    height: 760,
    minWidth: 760,
    minHeight: 600,
    title: 'Etiket Oluşturucu',
    backgroundColor: '#f5f3ef',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });

  mainWindow.setMenuBarVisibility(false);
  mainWindow.loadFile(path.join(__dirname, '..', 'renderer', 'index.html'));
}

app.whenReady().then(createWindow);

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

app.on('activate', () => {
  if (BrowserWindow.getAllWindows().length === 0) createWindow();
});

// ---- IPC Handlers ----

ipcMain.handle('pick-excel', async () => {
  const res = await dialog.showOpenDialog(mainWindow, {
    title: 'Excel dosyasını seç',
    filters: [{ name: 'Excel', extensions: ['xlsx', 'xls'] }],
    properties: ['openFile'],
  });
  if (res.canceled || res.filePaths.length === 0) return null;
  return res.filePaths[0];
});

ipcMain.handle('pick-docx', async () => {
  const res = await dialog.showOpenDialog(mainWindow, {
    title: 'Word şablon dosyasını seç',
    filters: [{ name: 'Word', extensions: ['docx'] }],
    properties: ['openFile'],
  });
  if (res.canceled || res.filePaths.length === 0) return null;
  return res.filePaths[0];
});

ipcMain.handle('read-excel-info', async (event, filePath) => {
  const buf = fs.readFileSync(filePath);
  return readExcelInfo(buf);
});

ipcMain.handle('generate', async (event, payload) => {
  const { excelPath, docxPath, options } = payload;
  const xlsxBuffer = fs.readFileSync(excelPath);
  const docxBuffer = fs.readFileSync(docxPath);

  const result = await generateLabels(xlsxBuffer, docxBuffer, options, (msg) => {
    mainWindow.webContents.send('progress', msg);
  });

  const defaultName = path.basename(docxPath, '.docx') + '_Etiketler.docx';
  const saveRes = await dialog.showSaveDialog(mainWindow, {
    title: 'Oluşturulan Word dosyasını kaydet',
    defaultPath: defaultName,
    filters: [{ name: 'Word Belgesi', extensions: ['docx'] }],
  });

  if (saveRes.canceled || !saveRes.filePath) {
    return { saved: false, count: result.count, pageCount: result.pageCount };
  }

  fs.writeFileSync(saveRes.filePath, result.buffer);
  return {
    saved: true,
    filePath: saveRes.filePath,
    count: result.count,
    slotsPerRow: result.slotsPerRow,
    pageCount: result.pageCount,
  };
});

ipcMain.handle('open-file-location', async (event, filePath) => {
  shell.showItemInFolder(filePath);
});
