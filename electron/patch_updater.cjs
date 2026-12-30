const https = require('https');
const http = require('http');
const fs = require('fs');
const os = require('os');
const path = require('path');
const crypto = require('crypto');
const { spawn } = require('child_process');

const GITHUB_OWNER = 'Boyythtb';
const GITHUB_REPO = 'thuy-loi-desk';
const PATCH_MANIFEST_URL = `https://github.com/${GITHUB_OWNER}/${GITHUB_REPO}/releases/latest/download/app-patch.json`;
const PATCH_BASE_URL = `https://github.com/${GITHUB_OWNER}/${GITHUB_REPO}/releases/latest/download/`;

function compareVersions(a, b) {
  const pa = String(a || '0.0.0').replace(/^v/, '').split('.').map((n) => parseInt(n, 10) || 0);
  const pb = String(b || '0.0.0').replace(/^v/, '').split('.').map((n) => parseInt(n, 10) || 0);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const na = pa[i] || 0;
    const nb = pb[i] || 0;
    if (na > nb) return 1;
    if (na < nb) return -1;
  }
  return 0;
}

function httpGetFollowRedirects(url, maxRedirects = 6, timeoutMs = 15000) {
  return new Promise((resolve, reject) => {
    const client = url.startsWith('https://') ? https : http;
    const req = client.get(
      url,
      {
        headers: {
          'User-Agent': 'ThuyLoiDesk-PatchUpdater',
          'Cache-Control': 'no-cache',
        },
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
    req.on('timeout', () => {
      req.destroy(new Error('Hết thời gian kết nối máy chủ cập nhật.'));
    });
    req.on('error', reject);
  });
}

async function fetchPatchManifest() {
  const url = `${PATCH_MANIFEST_URL}?t=${Date.now()}`;
  const res = await httpGetFollowRedirects(url, 6, 12000);
  if (res.statusCode !== 200) {
    res.resume();
    throw new Error(`HTTP ${res.statusCode}`);
  }
  const chunks = [];
  for await (const chunk of res) {
    chunks.push(chunk);
  }
  return JSON.parse(Buffer.concat(chunks).toString('utf-8'));
}

function getPatchDir() {
  const dir = path.join(os.tmpdir(), 'thuyloi-patch');
  fs.mkdirSync(dir, { recursive: true });
  // Dọn các tệp tạm cũ nếu lần trước bị hủy giữa chừng
  try {
    for (const entry of fs.readdirSync(dir)) {
      fs.rmSync(path.join(dir, entry), { recursive: true, force: true });
    }
  } catch {}
  return dir;
}

async function downloadPatchFile(manifest, onProgress) {
  if (!manifest?.asarName) {
    throw new Error('Thiếu tên gói cập nhật nhanh.');
  }
  const patchDir = getPatchDir();
  const destPath = path.join(patchDir, manifest.asarName);
  const url = `${PATCH_BASE_URL}${encodeURIComponent(manifest.asarName)}`;
  const res = await httpGetFollowRedirects(url, 6, 60000);

  if (res.statusCode !== 200) {
    res.resume();
    throw new Error(`Không tải được gói cập nhật (HTTP ${res.statusCode}).`);
  }

  const total = Number(res.headers['content-length']) || Number(manifest.asarSize) || 0;
  let transferred = 0;
  const startTime = Date.now();
  let lastEmit = 0;
  const hash = crypto.createHash('sha256');
  const out = fs.createWriteStream(destPath);

  await new Promise((resolve, reject) => {
    res.on('data', (chunk) => {
      transferred += chunk.length;
      hash.update(chunk);
      const now = Date.now();
      if (now - lastEmit >= 120 || (total > 0 && transferred >= total)) {
        lastEmit = now;
        const elapsedSec = Math.max(0.1, (now - startTime) / 1000);
        const bytesPerSecond = transferred / elapsedSec;
        const percent = total > 0 ? Math.min(100, (transferred / total) * 100) : 0;
        onProgress?.({ percent, transferred, total, bytesPerSecond });
      }
    });
    res.on('error', (err) => {
      out.destroy();
      reject(err);
    });
    out.on('error', reject);
    out.on('finish', resolve);
    res.pipe(out);
  });

  const digest = hash.digest('hex').toLowerCase();
  if (manifest.asarSha256 && digest !== String(manifest.asarSha256).toLowerCase()) {
    try { fs.unlinkSync(destPath); } catch {}
    throw new Error('Gói cập nhật bị lỗi tải xuống (sai mã kiểm tra SHA-256).');
  }

  return destPath;
}

function canWriteDir(dirPath) {
  const probe = path.join(dirPath, `._patch_write_${Date.now()}.tmp`);
  try {
    fs.writeFileSync(probe, 'ok');
    fs.unlinkSync(probe);
    return true;
  } catch {
    return false;
  }
}

function escapePsSingleQuoted(str) {
  return String(str).replace(/'/g, "''");
}

function applyPatchAndRestart(patchAsarPath, targetAsarPath, exePath, currentPid) {
  if (!fs.existsSync(patchAsarPath)) {
    throw new Error('Không tìm thấy tệp cập nhật đã tải.');
  }
  const patchDir = path.dirname(patchAsarPath);
  const psScriptPath = path.join(patchDir, 'apply-patch.ps1');
  const backupPath = `${targetAsarPath}.bak`;

  const script = `
$ErrorActionPreference = 'Stop'
$targetPid = ${Number(currentPid) || 0}
$patchFile = '${escapePsSingleQuoted(patchAsarPath)}'
$targetFile = '${escapePsSingleQuoted(targetAsarPath)}'
$backupFile = '${escapePsSingleQuoted(backupPath)}'
$exeFile = '${escapePsSingleQuoted(exePath)}'
$patchDir = '${escapePsSingleQuoted(patchDir)}'

for ($i = 0; $i -lt 50; $i++) {
  if ($targetPid -le 0 -or -not (Get-Process -Id $targetPid -ErrorAction SilentlyContinue)) { break }
  Start-Sleep -Milliseconds 200
}
Start-Sleep -Milliseconds 600

$copied = $false
for ($try = 0; $try -lt 25; $try++) {
  try {
    if (Test-Path -LiteralPath $backupFile) { Remove-Item -LiteralPath $backupFile -Force -ErrorAction SilentlyContinue }
    if (Test-Path -LiteralPath $targetFile) { Copy-Item -LiteralPath $targetFile -Destination $backupFile -Force }
    Copy-Item -LiteralPath $patchFile -Destination $targetFile -Force
    Remove-Item -LiteralPath $backupFile -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $patchFile -Force -ErrorAction SilentlyContinue
    $copied = $true
    break
  } catch {
    if (Test-Path -LiteralPath $backupFile) {
      Copy-Item -LiteralPath $backupFile -Destination $targetFile -Force -ErrorAction SilentlyContinue
    }
    Start-Sleep -Milliseconds 300
  }
}

if (Test-Path -LiteralPath $exeFile) {
  Start-Process -FilePath $exeFile
}
Set-Location $env:TEMP
Remove-Item -LiteralPath $patchDir -Recurse -Force -ErrorAction SilentlyContinue
`.trimStart();

  fs.writeFileSync(psScriptPath, script, 'utf-8');

  const writable = canWriteDir(path.dirname(targetAsarPath));
  if (writable) {
    const child = spawn(
      'powershell.exe',
      ['-NoProfile', '-WindowStyle', 'Hidden', '-ExecutionPolicy', 'Bypass', '-File', psScriptPath],
      { detached: true, stdio: 'ignore', windowsHide: true }
    );
    child.unref();
  } else {
    // Ứng dụng nằm trong Program Files: xin quyền UAC 1 lần duy nhất để ghi đè đúng 1 file app.asar
    const launcher = spawn(
      'powershell.exe',
      [
        '-NoProfile',
        '-WindowStyle', 'Hidden',
        '-Command',
        `Start-Process -FilePath 'powershell.exe' -ArgumentList '-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "${psScriptPath.replace(/"/g, '`"')}"' -Verb RunAs`,
      ],
      { detached: true, stdio: 'ignore', windowsHide: true }
    );
    launcher.unref();
  }
}

module.exports = {
  compareVersions,
  fetchPatchManifest,
  downloadPatchFile,
  applyPatchAndRestart,
};
