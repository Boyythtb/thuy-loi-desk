const { app, BrowserWindow, shell, Menu, ipcMain, dialog, Notification, Tray, nativeImage } = require('electron');
const { autoUpdater } = require('electron-updater');
const { spawn } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const wifiShare = require('./wifi_share.cjs');
const diskCleaner = require('./disk_cleaner.cjs');
const engineManager = require('./engine_manager.cjs');
const pkgInfo = require('../package.json');

const REQUIRED_ENGINE_VERSION = String(pkgInfo.requiredEngineVersion || '1');
let engineSetupPromise = null;

let mainWindow = null;
let tray = null;
let isQuitting = false;

const isDev = process.env.ELECTRON_DEV === '1';

function getEngineCommand() {
  // 1. Ưu tiên engine tách rời trong AppData (tải 1 lần duy nhất, không bị cài lại khi update app!)
  const runtimeExe = engineManager.getRuntimeExePath(app);
  if (fs.existsSync(runtimeExe)) {
    return { cmd: runtimeExe, prefixArgs: [] };
  }
  // 2. Fallback nếu gói Setup có nhúng sẵn trong resources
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

const TCVN3_MAP = {
  '¸': 'á', 'µ': 'à', '¶': 'ả', '·': 'ã', '¹': 'ạ',
  '¨': 'ă', '¾': 'ắ', '»': 'ằ', '¼': 'ẳ', '½': 'ẵ', 'Æ': 'ặ',
  '©': 'â', 'Ê': 'ấ', 'Ç': 'ầ', 'È': 'ẩ', 'É': 'ẫ', 'Ë': 'ậ',
  '®': 'đ', '§': 'Đ',
  'Ð': 'é', 'Ì': 'è', 'Î': 'ẻ', 'Ï': 'ẽ', 'Ñ': 'ẹ',
  'ª': 'ê', 'Õ': 'ế', 'Ò': 'ề', 'Ó': 'ể', 'Ô': 'ễ', 'Ö': 'ệ',
  'Ý': 'í', '×': 'ì', 'Ø': 'ỉ', 'Ü': 'ĩ', 'Þ': 'ị',
  'ã': 'ó', 'ß': 'ò', 'á': 'ỏ', 'â': 'õ', 'ä': 'ọ',
  '«': 'ô', 'è': 'ố', 'å': 'ồ', 'æ': 'ổ', 'ç': 'ỗ', 'é': 'ộ',
  '¬': 'ơ', 'í': 'ớ', 'ê': 'ờ', 'ë': 'ở', 'ì': 'ỡ', 'î': 'ợ',
  'ó': 'ú', 'ï': 'ù', 'ñ': 'ủ', 'ò': 'ũ', 'ô': 'ụ',
  '­': 'ư', 'ø': 'ứ', 'õ': 'ừ', 'ö': 'ử', '÷': 'ữ', 'ù': 'ự',
  'ý': 'ý', 'ú': 'ỳ', 'û': 'ỷ', 'ü': 'ỹ', 'þ': 'ỵ',
  '¡': 'Ă', '¢': 'Â', '£': 'Ê', '¤': 'Ô', '¥': 'Ơ', '¦': 'Ư',
};

function decodeTcvn3IfLikely(str) {
  if (!/[§®µ¶·¸¹»¼½¾ÆÇÈÉÊËÌÎÏÐÑÒÓÔÕÖ×ØÜÝÞßáâãäåæçéêëìîïñòóôõö÷øùúûüýþ¡¢£¤¥¦¨©ª«¬­]/.test(str)) {
    return str;
  }
  let out = '';
  for (const ch of str) {
    out += TCVN3_MAP[ch] || ch;
  }
  return out;
}

  ipcMain.handle('cad-extract-info', async (_event, { fileName, base64Data }) => {
    const os = require('os');
    const { execFile } = require('child_process');
    const ext = path.extname(String(fileName || '')).toLowerCase();
    const stamp = `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
    const tmpIn = path.join(os.tmpdir(), `tl_cad_in_${stamp}${ext || '.dwg'}`);
    const tmpOut = path.join(os.tmpdir(), `tl_cad_out_${stamp}.dxf`);
    try {
      const buf = Buffer.from(String(base64Data || ''), 'base64');
      fs.writeFileSync(tmpIn, buf);

      let dxfPath = tmpIn;
      if (ext === '.dwg') {
        const cand1 = path.join(app.getPath('userData'), 'engine-runtime', 'libredwg', 'dwg2dxf.exe');
        const cand2 = path.join(__dirname, '..', 'build', 'libredwg', 'dwg2dxf.exe');
        const dwg2dxf = fs.existsSync(cand1) ? cand1 : fs.existsSync(cand2) ? cand2 : null;
        if (!dwg2dxf) {
          return { ok: false, error: 'Chưa có LibreDWG (dwg2dxf.exe) để đọc file .DWG.' };
        }
        await new Promise((resolve, reject) => {
          execFile(
            dwg2dxf,
            ['-y', '-o', tmpOut, tmpIn],
            { cwd: path.dirname(dwg2dxf), timeout: 60000, windowsHide: true },
            (err) => {
              // LibreDWG thường trả exit code khác 0 khi có warning nhẹ dù đã xuất .dxf thành công
              if (fs.existsSync(tmpOut) && fs.statSync(tmpOut).size > 0) {
                resolve();
              } else {
                reject(err || new Error('dwg2dxf không tạo được file DXF'));
              }
            }
          );
        });
        if (!fs.existsSync(tmpOut) || fs.statSync(tmpOut).size === 0) {
          return { ok: false, error: 'Không chuyển đổi được file .DWG sang .DXF để đọc chữ.' };
        }
        dxfPath = tmpOut;
      }

      const rawUtf8 = fs.readFileSync(dxfPath, 'utf-8');
      const raw = rawUtf8.includes('\uFFFD') ? fs.readFileSync(dxfPath, 'latin1') : rawUtf8;
      const lines = raw.split(/\r?\n/);
      const texts = [];
      let inTextEntity = false;
      for (let i = 0; i + 1 < lines.length; i += 2) {
        const code = lines[i].trim();
        const val = lines[i + 1].trim();
        if (code === '0') {
          inTextEntity = val === 'TEXT' || val === 'MTEXT' || val === 'ATTRIB';
        } else if (inTextEntity && (code === '1' || code === '3')) {
          const cleaned = decodeTcvn3IfLikely(
            val
              .replace(/\\[A-Za-z][^;]*;/g, ' ')
              .replace(/\\P/g, ' ')
              .replace(/[{}]/g, '')
              .replace(/\s+/g, ' ')
              .trim()
          );
          if (cleaned) texts.push(cleaned);
        }
      }
      return { ok: true, texts };
    } catch (err) {
      return { ok: false, error: err?.message || String(err) };
    } finally {
      try { if (fs.existsSync(tmpIn)) fs.unlinkSync(tmpIn); } catch {}
      try { if (fs.existsSync(tmpOut)) fs.unlinkSync(tmpOut); } catch {}
    }
  });

  ipcMain.handle('app-get-version', async () => app.getVersion());
  ipcMain.handle('updater-check', async () => {
    if (!app.isPackaged) {
      return { ok: false, error: 'Chế độ dev không tự kiểm tra cập nhật GitHub.' };
    }
    try {
      await autoUpdater.checkForUpdates();
      return { ok: true };
    } catch (err) {
      return { ok: false, error: err?.message || String(err) };
    }
  });
  ipcMain.handle('updater-download', async () => {
    try {
      await autoUpdater.downloadUpdate();
      return { ok: true };
    } catch (err) {
      return { ok: false, error: err?.message || String(err) };
    }
  });
  ipcMain.handle('updater-install', async () => {
    isQuitting = true;
    // isSilent = false + perMachine: true -> bỏ qua bước chọn ổ/user khi update từ trong app, nhảy thẳng thanh Installing!
    autoUpdater.quitAndInstall(false, true);
  });
  ipcMain.handle('engine-retry-setup', async () => {
    return startEngineSetupIfNeeded();
  });
}

function sendEngineState(payload) {
  if (mainWindow && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send('engine-setup-state', payload);
  }
}

function startEngineSetupIfNeeded() {
  if (!app.isPackaged) {
    return Promise.resolve(true);
  }
  if (engineSetupPromise) return engineSetupPromise;
  engineSetupPromise = engineManager
    .ensureEngine(app, REQUIRED_ENGINE_VERSION, (state) => {
      sendEngineState(state);
    })
    .finally(() => {
      engineSetupPromise = null;
    });
  return engineSetupPromise;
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
    sendUpdateState({ status: 'available', latestVersion: info.version });
    if (Notification.isSupported()) {
      const n = new Notification({
        title: `Có bản cập nhật mới v${info.version}!`,
        body: 'Bấm vào đây để mở ThủyLợi Desk và tải nâng cấp ngay.',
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
  });
  autoUpdater.on('update-not-available', () => {
    sendUpdateState({ status: 'not-available' });
  });
  autoUpdater.on('download-progress', (p) => {
    sendUpdateState({
      status: 'downloading',
      percent: p.percent,
      bytesPerSecond: p.bytesPerSecond,
      transferred: p.transferred,
      total: p.total,
    });
  });
  autoUpdater.on('update-downloaded', (info) => {
    sendUpdateState({ status: 'downloaded', latestVersion: info.version, percent: 100 });
  });
  autoUpdater.on('error', (err) => {
    sendUpdateState({ status: 'error', message: err?.message || String(err) });
  });

  if (app.isPackaged) {
    setTimeout(() => {
      autoUpdater.checkForUpdates().catch(() => {});
    }, 5000);
    // Tự kiểm tra lại mỗi 2 tiếng nếu app đang chạy ngầm ở khay đồng hồ
    setInterval(() => {
      autoUpdater.checkForUpdates().catch(() => {});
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
  if (app.isPackaged) {
    setTimeout(() => {
      startEngineSetupIfNeeded().catch(() => {});
    }, 1200);
  }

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
