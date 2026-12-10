const { app, BrowserWindow, dialog, ipcMain, shell } = require('electron');
const fs = require('fs');
const path = require('path');

// Store ALL localStorage, workspace data & cache in a dedicated folder right next to
// the portable .exe so data persists across runs and moves cleanly with the PC/USB folder.
const exeBaseDir =
  process.env.PORTABLE_EXECUTABLE_DIR ||
  (app.isPackaged ? path.dirname(process.execPath) : __dirname);

const localDataDir = path.join(exeBaseDir, 'GaadiDispatch_EXE_Data');
try {
  if (!fs.existsSync(localDataDir)) {
    fs.mkdirSync(localDataDir, { recursive: true });
  }
  app.setPath('userData', localDataDir);
} catch {
  // Fallback to default Electron userData if directory is read-only
}

function createMainWindow() {
  const iconCandidate = path.join(__dirname, 'icon.png');
  const win = new BrowserWindow({
    width: 1440,
    height: 900,
    minWidth: 1024,
    minHeight: 680,
    title: 'GaadiDispatch — Vehicle Demand & SAP OBD Desk',
    backgroundColor: '#f8fafc',
    autoHideMenuBar: true,
    icon: fs.existsSync(iconCandidate) ? iconCandidate : undefined,
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });

  // Load bundled standalone single-file HTML
  const htmlPath = path.join(__dirname, 'app.html');
  if (fs.existsSync(htmlPath)) {
    void win.loadFile(htmlPath);
  } else {
    const repoOfflineHtml = path.resolve(__dirname, '..', 'public', 'gaadidispatch-offline.html');
    if (fs.existsSync(repoOfflineHtml)) {
      void win.loadFile(repoOfflineHtml);
    } else {
      void win.loadURL(
        'data:text/html;charset=utf-8,' +
          encodeURIComponent(
            '<h2>GaadiDispatch app.html not found</h2><p>Run BUILD_PORTABLE_EXE.cmd or build:offline first.</p>'
          )
      );
    }
  }

  // Handle Ctrl+P cleanly inside Electron desktop window
  win.webContents.on('before-input-event', (event, input) => {
    if ((input.control || input.meta) && !input.alt && input.key.toLowerCase() === 'p') {
      // Page already calls window.print() via App keyboard listener; allow default
      return;
    }
    if (input.key === 'F12' && !app.isPackaged) {
      win.webContents.toggleDevTools();
      event.preventDefault();
    }
  });

  // Guard external links cleanly
  win.webContents.setWindowOpenHandler(({ url }) => {
    if (url.startsWith('http://') || url.startsWith('https://')) {
      void shell.openExternal(url);
    }
    return { action: 'deny' };
  });

  // Clean Save As dialog or automatic download into Downloads for Excel/PDF/HTML/JSON exports
  win.webContents.session.on('will-download', (_event, item) => {
    const defaultName = item.getFilename() || 'GaadiDispatch_Export';
    const downloadsDir = app.getPath('downloads');
    const saveChoice = dialog.showSaveDialogSync(win, {
      title: 'Save GaadiDispatch Export',
      defaultPath: path.join(downloadsDir, defaultName),
    });
    if (saveChoice) {
      item.setSavePath(saveChoice);
    } else {
      item.cancel();
    }
  });
}

const WATCH_ALLOWED_EXTS = new Set(['.xlsx', '.xls', '.xlsm', '.csv']);
let watchIpcRegistered = false;

function registerWatchFolderIpcHandlers() {
  if (watchIpcRegistered) return;
  watchIpcRegistered = true;

  ipcMain.handle('gd-watch:pick-folder', async () => {
    try {
      const parentWin = BrowserWindow.getFocusedWindow() || BrowserWindow.getAllWindows()[0] || undefined;
      const result = await dialog.showOpenDialog(parentWin, {
        title: 'Select SAP Fiori Export Watch Folder',
        buttonLabel: 'Select Watch Folder',
        properties: ['openDirectory'],
      });
      if (result.canceled || !result.filePaths || result.filePaths.length === 0) {
        return { cancelled: true };
      }
      const folderPath = path.resolve(result.filePaths[0]);
      return {
        cancelled: false,
        folderPath,
        folderName: path.basename(folderPath) || folderPath,
      };
    } catch (err) {
      return {
        cancelled: true,
        error: err instanceof Error ? err.message : 'Unable to open folder dialog.',
      };
    }
  });

  ipcMain.handle('gd-watch:scan-folder', async (_event, folderPath) => {
    try {
      if (!folderPath || typeof folderPath !== 'string') {
        return { ok: false, error: 'Watch folder path is missing.' };
      }
      const resolvedDir = path.resolve(folderPath);
      if (!fs.existsSync(resolvedDir)) {
        return { ok: false, error: 'Selected watch folder does not exist on disk.' };
      }
      const dirStat = fs.statSync(resolvedDir);
      if (!dirStat.isDirectory()) {
        return { ok: false, error: 'Selected watch path is not a directory.' };
      }
      const entries = fs.readdirSync(resolvedDir, { withFileTypes: true });
      const files = [];
      for (const entry of entries) {
        if (!entry.isFile()) continue;
        const name = entry.name;
        if (!name || name.startsWith('.') || name.startsWith('~$')) continue;
        const ext = path.extname(name).toLowerCase();
        if (!WATCH_ALLOWED_EXTS.has(ext)) continue;
        const fullPath = path.join(resolvedDir, name);
        try {
          const stat = fs.statSync(fullPath);
          if (!stat.isFile() || stat.size <= 0) continue;
          files.push({
            name,
            size: stat.size,
            mtimeMs: Math.round(stat.mtimeMs),
          });
        } catch {
          // Skip transient locked/in-progress files safely
        }
      }
      files.sort((a, b) => a.mtimeMs - b.mtimeMs);
      return {
        ok: true,
        folderPath: resolvedDir,
        files,
      };
    } catch (err) {
      return {
        ok: false,
        error: err instanceof Error ? err.message : 'Unable to scan watch folder.',
      };
    }
  });

  ipcMain.handle('gd-watch:read-file', async (_event, payload) => {
    try {
      const folderPath = payload?.folderPath;
      const fileName = payload?.fileName;
      if (!folderPath || typeof folderPath !== 'string' || !fileName || typeof fileName !== 'string') {
        return { ok: false, error: 'Invalid folder or file name.' };
      }
      if (path.basename(fileName) !== fileName) {
        return { ok: false, error: 'Invalid relative file path.' };
      }
      const ext = path.extname(fileName).toLowerCase();
      if (!WATCH_ALLOWED_EXTS.has(ext)) {
        return { ok: false, error: 'Unsupported file extension.' };
      }
      const resolvedDir = path.resolve(folderPath);
      const resolvedFile = path.resolve(resolvedDir, fileName);
      if (!resolvedFile.startsWith(resolvedDir + path.sep)) {
        return { ok: false, error: 'File path escaped watch directory.' };
      }
      const stat = fs.statSync(resolvedFile);
      if (!stat.isFile()) {
        return { ok: false, error: 'Target is not a regular file.' };
      }
      const buf = fs.readFileSync(resolvedFile);
      return {
        ok: true,
        name: fileName,
        size: stat.size,
        mtimeMs: Math.round(stat.mtimeMs),
        data: new Uint8Array(buf),
      };
    } catch (err) {
      return {
        ok: false,
        error: err instanceof Error ? err.message : 'Unable to read watched file.',
      };
    }
  });

  ipcMain.handle('gd-watch:save-backup', async (_event, payload) => {
    try {
      const folderPath = payload?.folderPath;
      const fileName = payload?.fileName;
      const content = payload?.content;
      if (
        !folderPath ||
        typeof folderPath !== 'string' ||
        !fileName ||
        typeof fileName !== 'string' ||
        typeof content !== 'string'
      ) {
        return { ok: false, error: 'Invalid backup save payload.' };
      }
      const safeName = path.basename(fileName).replace(/[^a-zA-Z0-9._-]/g, '_');
      if (!safeName) {
        return { ok: false, error: 'Invalid backup filename.' };
      }
      const resolvedDir = path.resolve(folderPath);
      const backupDir = path.join(resolvedDir, 'GaadiDispatch_Backups');
      if (!fs.existsSync(backupDir)) {
        fs.mkdirSync(backupDir, { recursive: true });
      }
      const targetFile = path.resolve(backupDir, safeName);
      if (!targetFile.startsWith(backupDir + path.sep)) {
        return { ok: false, error: 'Backup path escaped backup directory.' };
      }
      fs.writeFileSync(targetFile, content, 'utf8');
      return { ok: true, savedPath: targetFile };
    } catch (err) {
      return {
        ok: false,
        error: err instanceof Error ? err.message : 'Unable to save backup inside watch folder.',
      };
    }
  });
}

app.whenReady().then(() => {
  registerWatchFolderIpcHandlers();
  createMainWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createMainWindow();
    }
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    app.quit();
  }
});
