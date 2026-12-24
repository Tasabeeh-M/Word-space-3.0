const { app, BrowserWindow, ipcMain } = require('electron');
const path = require('path');
const fs = require('fs');

// Keep the data folder the same across versions so updates never lose notes.
app.setName('word-space');

// ---- notes live in a plain file in userData, which survives app updates ----
const storeDir = () => path.join(app.getPath('userData'), 'word-space-data');
const storeFile = (key) => path.join(storeDir(), String(key).replace(/[^a-zA-Z0-9._-]/g, '_') + '.json');

// A read error is thrown (not swallowed) on purpose: the app treats it differently from "nothing saved yet".
ipcMain.handle('ws-store:get', (_e, key) => {
  const file = storeFile(key);
  return fs.existsSync(file) ? fs.readFileSync(file, 'utf8') : null;
});

ipcMain.handle('ws-store:set', (_e, key, value) => {
  try {
    fs.mkdirSync(storeDir(), { recursive: true });
    const file = storeFile(key);
    const tmp = file + '.tmp';
    fs.writeFileSync(tmp, String(value), 'utf8'); // write fully first, then swap in, so a crash can't leave a half-written file
    fs.renameSync(tmp, file);
    return true;
  } catch {
    return false;
  }
});

function createWindow() {
  const win = new BrowserWindow({
    width: 1024,
    height: 768,
    webPreferences: {
      // The page never gets Node access: notes can hold imported/pasted HTML, so a stray script
      // there must not be able to reach the file system.
      preload: path.join(__dirname, 'preload.js'),
      nodeIntegration: false,
      contextIsolation: true,
      sandbox: true,
    },
  });

  // Vite uses port 5173 by default for development
  if (process.env.NODE_ENV === 'development') {
    win.loadURL('http://localhost:5173');
  } else {
    // Production uses Vite's 'dist' folder
    win.loadFile(path.join(__dirname, 'dist/index.html'));
  }
}

app.whenReady().then(createWindow);

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

app.on('activate', () => {
  if (BrowserWindow.getAllWindows().length === 0) createWindow();
});
