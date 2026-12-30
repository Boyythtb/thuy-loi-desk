const http = require('http');
const os = require('os');
const fs = require('fs');
const path = require('path');
const QRCode = require('qrcode');

let server = null;
let serverState = {
  running: false,
  ip: '',
  port: 0,
  url: '',
  saveDir: '',
  qrDataUrl: '',
  files: [], // { name, size, path, direction: 'from_phone' | 'from_pc', time }
};

function getLocalLanIp() {
  const ifaces = os.networkInterfaces();
  const candidates = [];
  for (const name of Object.keys(ifaces)) {
    for (const info of ifaces[name] || []) {
      if (info.family === 'IPv4' && !info.internal) {
        // Ưu tiên dải LAN phổ biến 192.168.x.x hoặc 10.x.x.x
        const priority = info.address.startsWith('192.168.') ? 1 : info.address.startsWith('10.') ? 2 : 3;
        candidates.push({ address: info.address, priority });
      }
    }
  }
  candidates.sort((a, b) => a.priority - b.priority);
  return candidates[0]?.address || '127.0.0.1';
}

function nowTimeStr() {
  const d = new Date();
  return d.toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
}

function safeFilename(name) {
  const base = path.basename(name || 'file');
  return base.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_');
}

function uniqueDest(dir, filename) {
  const clean = safeFilename(filename);
  const ext = path.extname(clean);
  const stem = path.basename(clean, ext);
  let target = path.join(dir, clean);
  let idx = 1;
  while (fs.existsSync(target)) {
    target = path.join(dir, `${stem} (${idx})${ext}`);
    idx++;
  }
  return target;
}

function renderMobileHtml() {
  const pcFiles = serverState.files
    .map((f, idx) => ({ ...f, idx }))
    .filter((f) => f.direction === 'from_pc');

  const pcListHtml =
    pcFiles.length === 0
      ? '<p class="empty">Máy tính chưa gửi tệp nào.</p>'
      : pcFiles
          .map(
            (f) => `<a class="file-item" href="/download/${f.idx}">
              <span>📄 ${f.name.replace(/</g, '&lt;')}</span>
              <span class="badge">Tải về</span>
            </a>`
          )
          .join('');

  return `<!doctype html>
<html lang="vi">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>ThủyLợi Desk — Gửi file nhanh</title>
<style>
  * { box-sizing: border-box; font-family: system-ui, -apple-system, sans-serif; }
  body { margin: 0; padding: 18px; background: #f4f0e6; color: #1b2a2f; }
  .card { max-width: 520px; margin: 0 auto 14px; background: #fffdf8; border: 1px solid #d6cebe; border-radius: 20px; padding: 18px; box-shadow: 0 4px 16px rgba(27,42,47,.06); }
  h1 { margin: 0 0 6px; font-size: 20px; color: #0f5c6e; }
  h2 { margin: 0 0 10px; font-size: 16px; }
  p { margin: 0; font-size: 14px; color: #4e6268; }
  .upload-btn { display: block; width: 100%; text-align: center; padding: 16px; border-radius: 16px; background: #0f5c6e; color: #fff; font-weight: 700; font-size: 16px; border: none; margin-top: 12px; cursor: pointer; }
  .upload-btn.alt { background: #c87d20; }
  .file-item { display: flex; justify-content: space-between; align-items: center; gap: 8px; text-decoration: none; color: #1b2a2f; background: #f9f6ee; border: 1px solid #d6cebe; padding: 12px 14px; border-radius: 14px; margin-top: 8px; font-size: 14px; font-weight: 600; }
  .badge { background: #0f5c6e; color: #fff; padding: 4px 10px; border-radius: 999px; font-size: 12px; flex-shrink: 0; }
  .empty { font-size: 13px; color: #4e6268; }
  #status { margin-top: 12px; font-size: 14px; font-weight: 600; color: #246c4c; }
</style>
</head>
<body>
  <div class="card">
    <h1>ThủyLợi Desk · Wi-Fi</h1>
    <p>Gửi &amp; nhận ảnh, PDF, Word, Excel nhanh trong cùng mạng Wi-Fi.</p>
    <input id="fileInput" type="file" multiple style="display:none" />
    <button class="upload-btn" onclick="document.getElementById('fileInput').click()">📤 Chọn ảnh / tệp gửi lên máy tính</button>
    <div id="status"></div>
  </div>
  <div class="card">
    <h2>📥 Tệp từ máy tính gửi xuống</h2>
    ${pcListHtml}
    <button class="upload-btn alt" style="padding:11px;font-size:14px;" onclick="location.reload()">🔄 Làm mới danh sách</button>
  </div>
<script>
document.getElementById('fileInput').addEventListener('change', async (e) => {
  const files = Array.from(e.target.files || []);
  const status = document.getElementById('status');
  if (!files.length) return;
  for (let i = 0; i < files.length; i++) {
    const f = files[i];
    status.textContent = 'Đang gửi (' + (i + 1) + '/' + files.length + '): ' + f.name + '...';
    const res = await fetch('/upload?name=' + encodeURIComponent(f.name), {
      method: 'POST',
      body: f,
    });
    if (!res.ok) {
      status.style.color = '#b43e2d';
      status.textContent = 'Lỗi khi gửi: ' + f.name;
      return;
    }
  }
  status.style.color = '#246c4c';
  status.textContent = '✅ Đã gửi xong ' + files.length + ' tệp sang máy tính!';
  e.target.value = '';
});
</script>
</body>
</html>`;
}

async function startWifiShare(customSaveDir) {
  if (server && serverState.running) {
    return { ...serverState };
  }

  const defaultDir = path.join(os.homedir(), 'Downloads', 'ThuyLoiDesk-NhanFile');
  const saveDir = customSaveDir && fs.existsSync(customSaveDir) ? customSaveDir : defaultDir;
  fs.mkdirSync(saveDir, { recursive: true });

  const ip = getLocalLanIp();

  return new Promise((resolve, reject) => {
    server = http.createServer((req, res) => {
      const reqUrl = new URL(req.url || '/', `http://${ip}`);

      if (req.method === 'GET' && reqUrl.pathname === '/') {
        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        res.end(renderMobileHtml());
        return;
      }

      if (req.method === 'POST' && reqUrl.pathname === '/upload') {
        const rawName = reqUrl.searchParams.get('name') || `file-${Date.now()}`;
        const destPath = uniqueDest(saveDir, rawName);
        const ws = fs.createWriteStream(destPath);
        let size = 0;

        req.on('data', (chunk) => {
          size += chunk.length;
        });
        req.pipe(ws);
        ws.on('finish', () => {
          serverState.files.unshift({
            name: path.basename(destPath),
            size,
            path: destPath,
            direction: 'from_phone',
            time: nowTimeStr(),
          });
          res.writeHead(200, { 'Content-Type': 'application/json' });
          res.end(JSON.stringify({ ok: true, name: path.basename(destPath) }));
        });
        ws.on('error', (err) => {
          res.writeHead(500, { 'Content-Type': 'application/json' });
          res.end(JSON.stringify({ ok: false, error: err.message }));
        });
        return;
      }

      if (req.method === 'GET' && reqUrl.pathname.startsWith('/download/')) {
        const idx = parseInt(reqUrl.pathname.replace('/download/', ''), 10);
        const item = serverState.files[idx];
        if (!item || !fs.existsSync(item.path)) {
          res.writeHead(404);
          res.end('Not found');
          return;
        }
        const stat = fs.statSync(item.path);
        const encoded = encodeURIComponent(item.name);
        res.writeHead(200, {
          'Content-Type': 'application/octet-stream',
          'Content-Length': stat.size,
          'Content-Disposition': `attachment; filename*=UTF-8''${encoded}`,
        });
        fs.createReadStream(item.path).pipe(res);
        return;
      }

      res.writeHead(404);
      res.end('Not found');
    });

    server.listen(0, '0.0.0.0', async () => {
      const addr = server.address();
      const port = typeof addr === 'object' && addr ? addr.port : 0;
      const url = `http://${ip}:${port}`;
      const qrDataUrl = await QRCode.toDataURL(url, { width: 280, margin: 2 });
      serverState = {
        running: true,
        ip,
        port,
        url,
        saveDir,
        qrDataUrl,
        files: [],
      };
      resolve({ ...serverState });
    });

    server.on('error', (err) => {
      reject(err);
    });
  });
}

function stopWifiShare() {
  if (server) {
    try {
      server.close();
    } catch {}
    server = null;
  }
  serverState = {
    running: false,
    ip: '',
    port: 0,
    url: '',
    saveDir: serverState.saveDir,
    qrDataUrl: '',
    files: serverState.files,
  };
  return { ...serverState };
}

function getWifiShareStatus() {
  return { ...serverState };
}

function addPcSharedFiles(paths) {
  for (const p of paths || []) {
    if (!p || !fs.existsSync(p)) continue;
    const stat = fs.statSync(p);
    serverState.files.unshift({
      name: path.basename(p),
      size: stat.size,
      path: p,
      direction: 'from_pc',
      time: nowTimeStr(),
    });
  }
  return { ...serverState };
}

module.exports = {
  startWifiShare,
  stopWifiShare,
  getWifiShareStatus,
  addPcSharedFiles,
};
