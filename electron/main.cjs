const { app, BrowserWindow, shell, Menu, ipcMain, dialog, Notification, Tray, nativeImage } = require('electron');
const { autoUpdater } = require('electron-updater');
const { spawn } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const wifiShare = require('./wifi_share.cjs');
const diskCleaner = require('./disk_cleaner.cjs');
const patchUpdater = require('./patch_updater.cjs');
const pkgInfo = require('../package.json');

const CURRENT_ENGINE_VERSION = String(pkgInfo.engineVersion || '1');
let pendingPatch = null; // { manifest, downloadedPath, mode: 'patch' }
let updateMode = 'full'; // 'patch' | 'full'

let mainWindow = null;
let tray = null;
let isQuitting = false;

const isDev = process.env.ELECTRON_DEV === '1';

function getEngineCommand() {
  // Ưu tiên engine độc lập đã đóng gói bằng PyInstaller (không cần Python trên máy bố mẹ!)
  const bundledExe = path.join(process.resourcesPath, 'engine', 'converter_engine.exe');
  if (fs.existsSync(bundledExe)) {
    return { cmd: bundledExe, prefixArgs: [] };
  }
  const localDevExe = path.join(__dirname, '..', 'build', 'engine', 'converter_engine', 'converter_engine.exe');
  if (fs.existsSync(localDevExe)) {
    return { cmd: localDevExe, prefixArgs: [] };
  }
  const packagedPy = path.join(process.resourcesPath, 'converter_engine.py');
  const scriptPath = fs.existsSync(packagedPy) ? packagedPy : path.join(__dirname, 'converter_engine.py');
  const pythonCmd = process.platform === 'win32' ? 'python' : 'python3';
  return { cmd: pythonCmd, prefixArgs: [scriptPath] };
}

function runPythonEngine(payload) {
  return new Promise((resolve) => {
    const tmpFile = path.join(
      os.tmpdir(),
      `thuyloi-convert-${Date.now()}-${Math.random().toString(36).slice(2, 7)}.json`
    );
    try {
      fs.writeFileSync(tmpFile, JSON.stringify(payload), 'utf-8');
    } catch (err) {
      resolve({ ok: false, error: `Không tạo được file tạm: ${err.message}` });
      return;
    }

    const { cmd, prefixArgs } = getEngineCommand();
    const child = spawn(cmd, [...prefixArgs, tmpFile], {
      env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUTF8: '1' },
      windowsHide: true,
    });

    let stdout = '';
    let stderr = '';

    child.stdout.on('data', (chunk) => {
      stdout += chunk.toString('utf-8');
    });
    child.stderr.on('data', (chunk) => {
      stderr += chunk.toString('utf-8');
    });

    child.on('error', (err) => {
      try { fs.unlinkSync(tmpFile); } catch {}
      resolve({
        ok: false,
        error: `Không gọi được engine chuyển đổi (${cmd}): ${err.message}`,
      });
    });

    child.on('close', () => {
      try { fs.unlinkSync(tmpFile); } catch {}
      const lines = stdout.trim().split(/\r?\n/).filter(Boolean);
      const lastLine = lines[lines.length - 1] || '';
      try {
        const parsed = JSON.parse(lastLine);
        resolve(parsed);
      } catch {
        resolve({
          ok: false,
          error: stderr.trim() || stdout.trim() || 'Engine không trả về kết quả hợp lệ.',
        });
      }
    });
  });
}

function registerIpcHandlers() {
  ipcMain.handle('native-pick-files', async (_event, customFilters) => {
    const res = await dialog.showOpenDialog({
      title: 'Chọn tệp',
      properties: ['openFile', 'multiSelections'],
      filters:
        Array.isArray(customFilters) && customFilters.length > 0
          ? customFilters
          : [
              {
                name: 'Tất cả tệp hỗ trợ',
                extensions: ['pdf', 'doc', 'docx', 'xls', 'xlsx', 'csv', 'jpg', 'jpeg', 'png', 'webp', 'bmp', 'txt', 'dxf', 'dwg'],
              },
              { name: 'PDF', extensions: ['pdf'] },
              { name: 'Word', extensions: ['doc', 'docx', 'txt'] },
              { name: 'Excel / CSV', extensions: ['xls', 'xlsx', 'csv'] },
              { name: 'Hình ảnh', extensions: ['jpg', 'jpeg', 'png', 'webp', 'bmp'] },
              { name: 'Bản vẽ CAD', extensions: ['dxf', 'dwg'] },
            ],
    });
    if (res.canceled) return [];
    return res.filePaths.map((p) => {
      const stat = fs.statSync(p);
      return {
        path: p,
        name: path.basename(p),
        size: stat.size,
      };
    });
  });

  ipcMain.handle('native-pick-folder', async () => {
    const res = await dialog.showOpenDialog({
      title: 'Chọn thư mục lưu kết quả',
      properties: ['openDirectory', 'createDirectory'],
    });
    if (res.canceled || res.filePaths.length === 0) return null;
    return res.filePaths[0];
  });

  ipcMain.handle('native-convert', async (_event, payload) => {
    return runPythonEngine(payload);
  });

  ipcMain.handle('native-probe-engines', async () => {
    return runPythonEngine({ action: 'probe', files: ['__probe__'] });
  });

  ipcMain.handle('native-show-in-folder', async (_event, targetPath) => {
    if (!targetPath) return false;
    try {
      if (fs.existsSync(targetPath) && fs.statSync(targetPath).isDirectory()) {
        await shell.openPath(targetPath);
      } else {
        shell.showItemInFolder(targetPath);
      }
      return true;
    } catch {
      return false;
    }
  });

  ipcMain.handle('wifi-start', async (_event, saveDir) => {
    return wifiShare.startWifiShare(saveDir);
  });
  ipcMain.handle('wifi-stop', async () => {
    return wifiShare.stopWifiShare();
  });
  ipcMain.handle('wifi-status', async () => {
    return wifiShare.getWifiShareStatus();
  });
  ipcMain.handle('wifi-share-pc-files', async (_event, paths) => {
    return wifiShare.addPcSharedFiles(paths);
  });

  ipcMain.handle('native-notify', async (_event, { title, body, targetModule }) => {
    try {
      if (Notification.isSupported()) {
        const n = new Notification({
          title: String(title || 'ThủyLợi Desk — Nhắc việc'),
          body: String(body || ''),
          icon: path.join(__dirname, '..', 'build', 'icon.png'),
        });
        n.on('click', () => {
          if (mainWindow) {
            if (mainWindow.isMinimized()) mainWindow.restore();
            mainWindow.show();
            mainWindow.setAlwaysOnTop(true);
            mainWindow.focus();
            mainWindow.setAlwaysOnTop(false);
            if (targetModule) {
              mainWindow.webContents.send('navigate-module', String(targetModule));
            }
          } else {
            createMainWindow();
          }
        });
        n.show();
        return true;
      }
      return false;
    } catch {
      return false;
    }
  });

  ipcMain.handle('sys-get-settings', async () => {
    const login = app.getLoginItemSettings();
    return {
      autoStart: Boolean(login.openAtLogin),
      minimizeToTray: true,
    };
  });

  ipcMain.handle('sys-set-autostart', async (_event, enabled) => {
    app.setLoginItemSettings({
      openAtLogin: Boolean(enabled),
      args: ['--hidden'],
    });
    const login = app.getLoginItemSettings();
    return {
      autoStart: Boolean(login.openAtLogin),
      minimizeToTray: true,
    };
  });

  ipcMain.handle('disk-get-drives', async () => diskCleaner.getDrives());
  ipcMain.handle('disk-scan-junk', async () => diskCleaner.scanJunk());
  ipcMain.handle('disk-clean-junk', async (_event, ids) => diskCleaner.cleanJunk(ids));
  ipcMain.handle('disk-scan-large', async (_event, { driveLetter, minMB }) =>
    diskCleaner.scanLargeFiles(driveLetter, minMB)
  );

  ipcMain.handle('app-get-version', async () => app.getVersion());
  ipcMain.handle('updater-check', async () => {
    if (!app.isPackaged) {
      return { ok: false, error: 'Chế độ dev không tự kiểm tra cập nhật GitHub.' };
    }
    return runSmartUpdateCheck();
  });
  ipcMain.handle('updater-download', async () => {
    try {
      if (updateMode === 'patch' && pendingPatch?.manifest) {
        sendUpdateState({
          status: 'downloading',
          mode: 'patch',
          latestVersion: pendingPatch.manifest.version,
          percent: 0,
          transferred: 0,
          total: pendingPatch.manifest.asarSize || 0,
        });
        const downloadedPath = await patchUpdater.downloadPatchFile(
          pendingPatch.manifest,
          (p) => {
            sendUpdateState({
              status: 'downloading',
              mode: 'patch',
              latestVersion: pendingPatch.manifest.version,
              ...p,
            });
          }
        );
        pendingPatch.downloadedPath = downloadedPath;
        sendUpdateState({
          status: 'downloaded',
          mode: 'patch',
          latestVersion: pendingPatch.manifest.version,
          percent: 100,
          total: pendingPatch.manifest.asarSize || 0,
        });
        return { ok: true };
      }
      await autoUpdater.downloadUpdate();
      return { ok: true };
    } catch (err) {
      sendUpdateState({ status: 'error', message: err?.message || String(err) });
      return { ok: false, error: err?.message || String(err) };
    }
  });
  ipcMain.handle('updater-install', async () => {
    if (updateMode === 'patch' && pendingPatch?.downloadedPath) {
      try {
        const targetAsar = path.join(process.resourcesPath, 'app.asar');
        const exePath = app.getPath('exe');
        patchUpdater.applyPatchAndRestart(
          pendingPatch.downloadedPath,
          targetAsar,
          exePath,
          process.pid
        );
        isQuitting = true;
        wifiShare.stopWifiShare();
        app.quit();
        return;
      } catch (err) {
        sendUpdateState({ status: 'error', message: err?.message || String(err) });
        return;
      }
    }
    isQuitting = true;
    // isSilent = false -> hiện thanh tiến trình NSIS cài đặt nâng cấp khi cập nhật gói đầy đủ
    autoUpdater.quitAndInstall(false, true);
  });
}

function notifyUpdateAvailable(version, isPatch) {
  if (Notification.isSupported()) {
    const n = new Notification({
      title: `Có bản cập nhật mới v${version}!`,
      body: isPatch
        ? 'Bản cập nhật nhanh (~vài MB, không cần cài lại). Bấm để mở và cập nhật ngay.'
        : 'Bấm vào đây để mở ThủyLợi Desk và tải nâng cấp ngay.',
      icon: path.join(__dirname, '..', 'build', 'icon.png'),
    });
    n.on('click', () => {
      if (mainWindow) {
        if (mainWindow.isMinimized()) mainWindow.restore();
        mainWindow.show();
        mainWindow.setAlwaysOnTop(true);
        mainWindow.focus();
        mainWindow.setAlwaysOnTop(false);
      }
    });
    n.show();
  }
}

async function runSmartUpdateCheck() {
  sendUpdateState({ status: 'checking' });
  try {
    const manifest = await patchUpdater.fetchPatchManifest();
    const cmp = patchUpdater.compareVersions(manifest.version, app.getVersion());
    if (cmp <= 0) {
      pendingPatch = null;
      updateMode = 'full';
      sendUpdateState({ status: 'not-available' });
      return { ok: true };
    }
    // Chỉ dùng cập nhật nhanh app.asar khi engineVersion KHÔNG thay đổi
    const canPatch =
      String(manifest.engineVersion || '1') === CURRENT_ENGINE_VERSION &&
      Boolean(manifest.asarName) &&
      fs.existsSync(path.join(process.resourcesPath, 'app.asar'));

    if (canPatch) {
      pendingPatch = { manifest, downloadedPath: null, mode: 'patch' };
      updateMode = 'patch';
      sendUpdateState({
        status: 'available',
        mode: 'patch',
        latestVersion: manifest.version,
        total: manifest.asarSize || 0,
        notes: manifest.notes || '',
      });
      notifyUpdateAvailable(manifest.version, true);
      return { ok: true };
    }
  } catch {
    // Nếu chưa có app-patch.json hoặc lỗi mạng -> tự quay về electron-updater chuẩn
  }

  pendingPatch = null;
  updateMode = 'full';
  try {
    await autoUpdater.checkForUpdates();
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err?.message || String(err) };
  }
}

function sendUpdateState(payload) {
  if (mainWindow && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send('updater-state', {
      currentVersion: app.getVersion(),
      ...payload,
    });
  }
}

function setupAutoUpdater() {
  autoUpdater.autoDownload = false;
  autoUpdater.autoInstallOnAppQuit = false;

  autoUpdater.on('checking-for-update', () => {
    sendUpdateState({ status: 'checking' });
  });
  autoUpdater.on('update-available', (info) => {
    sendUpdateState({ status: 'available', mode: 'full', latestVersion: info.version });
    notifyUpdateAvailable(info.version, false);
  });
  autoUpdater.on('update-not-available', () => {
    sendUpdateState({ status: 'not-available' });
  });
  autoUpdater.on('download-progress', (p) => {
    sendUpdateState({
      status: 'downloading',
      mode: 'full',
      percent: p.percent,
      bytesPerSecond: p.bytesPerSecond,
      transferred: p.transferred,
      total: p.total,
    });
  });
  autoUpdater.on('update-downloaded', (info) => {
    sendUpdateState({ status: 'downloaded', mode: 'full', latestVersion: info.version, percent: 100 });
  });
  autoUpdater.on('error', (err) => {
    sendUpdateState({ status: 'error', message: err?.message || String(err) });
  });

  if (app.isPackaged) {
    setTimeout(() => {
      runSmartUpdateCheck().catch(() => {});
    }, 5000);
    // Tự kiểm tra lại mỗi 2 tiếng nếu app đang chạy ngầm ở khay đồng hồ
    setInterval(() => {
      runSmartUpdateCheck().catch(() => {});
    }, 2 * 60 * 60 * 1000);
  }
}

function createTray() {
  if (tray) return;
  const iconPath = path.join(__dirname, '..', 'build', 'icon.png');
  const icon = nativeImage.createFromPath(iconPath).resize({ width: 16, height: 16 });
  tray = new Tray(icon);
  tray.setToolTip('ThủyLợi Desk — Đang chạy ngầm để nhắc việc');

  const contextMenu = Menu.buildFromTemplate([
    {
      label: 'Mở ThủyLợi Desk',
      click: () => {
        if (mainWindow) {
          mainWindow.show();
          mainWindow.focus();
        } else {
          createMainWindow();
        }
      },
    },
    { type: 'separator' },
    {
      label: 'Thoát hẳn',
      click: () => {
        isQuitting = true;
        wifiShare.stopWifiShare();
        app.quit();
      },
    },
  ]);

  tray.setContextMenu(contextMenu);
  tray.on('double-click', () => {
    if (mainWindow) {
      mainWindow.show();
      mainWindow.focus();
    }
  });
}

function createMainWindow() {
  const startHidden = process.argv.includes('--hidden');
  const win = new BrowserWindow({
    width: 1280,
    height: 820,
    minWidth: 960,
    minHeight: 640,
    title: 'ThủyLợi Desk — Trợ Lý Công Việc Xây Dựng & Thủy Lợi',
    backgroundColor: '#f4f0e6',
    icon: path.join(__dirname, '..', 'build', 'icon.png'),
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
    show: false,
  });

  mainWindow = win;
  Menu.setApplicationMenu(null);

  win.once('ready-to-show', () => {
    if (!startHidden) {
      win.show();
      win.maximize();
    }
  });

  // Bấm nút X -> thu nhỏ xuống khay hệ thống (System Tray) để chuông nhắc việc luôn hoạt động!
  win.on('close', (event) => {
    if (!isQuitting) {
      event.preventDefault();
      win.hide();
      if (Notification.isSupported()) {
        new Notification({
          title: 'ThủyLợi Desk vẫn chạy ngầm',
          body: 'Ứng dụng đã thu nhỏ xuống khay đồng hồ để tiếp tục nhắc lịch hẹn. Chuột phải biểu tượng TBoyy để thoát hẳn.',
          icon: path.join(__dirname, '..', 'build', 'icon.png'),
        }).show();
      }
    }
  });

  win.webContents.setWindowOpenHandler(({ url }) => {
    if (url.startsWith('http://') || url.startsWith('https://')) {
      shell.openExternal(url);
      return { action: 'deny' };
    }
    return { action: 'allow' };
  });

  if (isDev) {
    win.loadURL('http://localhost:5173');
  } else {
    win.loadFile(path.join(__dirname, '..', 'dist', 'index.html'));
  }
}

app.whenReady().then(() => {
  registerIpcHandlers();
  createTray();
  createMainWindow();
  setupAutoUpdater();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createMainWindow();
    } else if (mainWindow) {
      mainWindow.show();
    }
  });
});

app.on('before-quit', () => {
  isQuitting = true;
});

app.on('window-all-closed', () => {
  if (isQuitting) {
    wifiShare.stopWifiShare();
    if (process.platform !== 'darwin') {
      app.quit();
    }
  }
});
