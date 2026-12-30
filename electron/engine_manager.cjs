const https = require('https');
const http = require('http');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { spawn } = require('child_process');

const GITHUB_OWNER = 'Boyythtb';
const GITHUB_REPO = 'thuy-loi-desk';

function getRuntimeDir(app) {
  return path.join(app.getPath('userData'), 'engine-runtime');
}

function getRuntimeExePath(app) {
  return path.join(getRuntimeDir(app), 'engine', 'converter_engine.exe');
}

function getRuntimeMetaPath(app) {
  return path.join(getRuntimeDir(app), 'engine-meta.json');
}

function isEngineReady(app, requiredVersion) {
  try {
    const exe = getRuntimeExePath(app);
    const dwg = path.join(getRuntimeDir(app), 'libredwg', 'dwg2dxf.exe');
    const metaPath = getRuntimeMetaPath(app);
    if (!fs.existsSync(exe) || !fs.existsSync(dwg) || !fs.existsSync(metaPath)) {
      return false;
    }
    const meta = JSON.parse(fs.readFileSync(metaPath, 'utf-8'));
    return String(meta.engineVersion || '') === String(requiredVersion);
  } catch {
    return false;
  }
}

function httpGetFollowRedirects(url, maxRedirects = 6, timeoutMs = 20000) {
  return new Promise((resolve, reject) => {
    const client = url.startsWith('https://') ? https : http;
    const req = client.get(
      url,
      {
        headers: { 'User-Agent': 'ThuyLoiDesk-EngineSetup' },
        timeout: timeoutMs,
      },
      (res) => {
        if (
          res.statusCode >= 300 &&
          res.statusCode < 400 &&
          res.headers.location &&
          maxRedirects > 0
        ) {
          res.resume();
          const nextUrl = new URL(res.headers.location, url).toString();
          resolve(httpGetFollowRedirects(nextUrl, maxRedirects - 1, timeoutMs));
          return;
        }
        resolve(res);
      }
    );
    req.on('timeout', () => req.destroy(new Error('Hết thời gian kết nối tải bộ công cụ.')));
    req.on('error', reject);
  });
}

function downloadZip(url, destZip, onProgress) {
  return new Promise(async (resolve, reject) => {
    try {
      const res = await httpGetFollowRedirects(url, 6, 30000);
      if (res.statusCode !== 200) {
        res.resume();
        reject(new Error(`Không tải được bộ công cụ (HTTP ${res.statusCode}).`));
        return;
      }
      const total = Number(res.headers['content-length']) || 0;
      let transferred = 0;
      const start = Date.now();
      let lastEmit = 0;
      const out = fs.createWriteStream(destZip);

      res.on('data', (chunk) => {
        transferred += chunk.length;
        const now = Date.now();
        if (now - lastEmit >= 150 || (total > 0 && transferred >= total)) {
          lastEmit = now;
          const elapsed = Math.max(0.1, (now - start) / 1000);
          onProgress?.({
            percent: total > 0 ? Math.min(100, (transferred / total) * 100) : 0,
            transferred,
            total,
            bytesPerSecond: transferred / elapsed,
          });
        }
      });
      res.on('error', (err) => {
        out.destroy();
        reject(err);
      });
      out.on('error', reject);
      out.on('finish', () => resolve());
      res.pipe(out);
    } catch (err) {
      reject(err);
    }
  });
}

function extractZip(zipPath, targetDir) {
  return new Promise((resolve, reject) => {
    fs.mkdirSync(targetDir, { recursive: true });
    const ps = spawn(
      'powershell.exe',
      [
        '-NoProfile',
        '-WindowStyle', 'Hidden',
        '-ExecutionPolicy', 'Bypass',
        '-Command',
        `Expand-Archive -LiteralPath '${zipPath.replace(/'/g, "''")}' -DestinationPath '${targetDir.replace(/'/g, "''")}' -Force`,
      ],
      { windowsHide: true }
    );
    let stderr = '';
    ps.stderr.on('data', (c) => {
      stderr += c.toString('utf-8');
    });
    ps.on('error', reject);
    ps.on('close', (code) => {
      if (code === 0) resolve();
      else reject(new Error(stderr.trim() || `Giải nén thất bại (mã ${code}).`));
    });
  });
}

async function ensureEngine(app, requiredVersion, onState) {
  const ver = String(requiredVersion || '1');
  if (isEngineReady(app, ver)) {
    onState?.({ status: 'ready', engineVersion: ver });
    return true;
  }

  const runtimeDir = getRuntimeDir(app);
  const stagingDir = path.join(os.tmpdir(), `thuyloi-engine-v${ver}`);
  const zipPath = path.join(os.tmpdir(), `engine-bundle-v${ver}.zip`);
  const url = `https://github.com/${GITHUB_OWNER}/${GITHUB_REPO}/releases/download/engine-v${ver}/engine-bundle-v${ver}.zip`;

  try {
    onState?.({ status: 'downloading', engineVersion: ver, percent: 0, transferred: 0, total: 0 });
    try { fs.rmSync(zipPath, { force: true }); } catch {}
    try { fs.rmSync(stagingDir, { recursive: true, force: true }); } catch {}

    await downloadZip(url, zipPath, (p) => {
      onState?.({ status: 'downloading', engineVersion: ver, ...p });
    });

    onState?.({ status: 'extracting', engineVersion: ver, percent: 100 });
    await extractZip(zipPath, stagingDir);

    // Thay thế sạch thư mục runtime
    try { fs.rmSync(runtimeDir, { recursive: true, force: true }); } catch {}
    fs.mkdirSync(path.dirname(runtimeDir), { recursive: true });
    fs.renameSync(stagingDir, runtimeDir);

    fs.writeFileSync(
      getRuntimeMetaPath(app),
      JSON.stringify({ engineVersion: ver, installedAt: new Date().toISOString() }, null, 2),
      'utf-8'
    );

    try { fs.rmSync(zipPath, { force: true }); } catch {}
    onState?.({ status: 'ready', engineVersion: ver });
    return true;
  } catch (err) {
    try { fs.rmSync(zipPath, { force: true }); } catch {}
    try { fs.rmSync(stagingDir, { recursive: true, force: true }); } catch {}
    onState?.({
      status: 'error',
      engineVersion: ver,
      message: err?.message || 'Không tải được bộ xử lý công cụ. Kiểm tra kết nối mạng rồi bấm Thử lại.',
    });
    return false;
  }
}

module.exports = {
  getRuntimeDir,
  getRuntimeExePath,
  isEngineReady,
  ensureEngine,
};
