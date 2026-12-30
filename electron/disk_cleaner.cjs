const { execFile } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');

function runPowerShellJson(script) {
  return new Promise((resolve) => {
    execFile(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-Command', script],
      { windowsHide: true, timeout: 30000, maxBuffer: 8 * 1024 * 1024 },
      (err, stdout) => {
        if (err || !stdout || !stdout.trim()) {
          resolve(null);
          return;
        }
        try {
          resolve(JSON.parse(stdout.trim()));
        } catch {
          resolve(null);
        }
      }
    );
  });
}

function getDirStats(dirPath, maxDepth = 4, depth = 0) {
  let bytes = 0;
  let count = 0;
  if (depth > maxDepth) return { bytes, count };
  let entries;
  try {
    entries = fs.readdirSync(dirPath, { withFileTypes: true });
  } catch {
    return { bytes, count };
  }
  for (const ent of entries) {
    const full = path.join(dirPath, ent.name);
    try {
      if (ent.isDirectory()) {
        const sub = getDirStats(full, maxDepth, depth + 1);
        bytes += sub.bytes;
        count += sub.count;
      } else if (ent.isFile()) {
        const st = fs.statSync(full);
        bytes += st.size;
        count += 1;
      }
    } catch {
      // Bỏ qua file đang bị khóa
    }
  }
  return { bytes, count };
}

function deleteDirContentsSafe(dirPath) {
  let freedBytes = 0;
  const errors = [];
  let entries;
  try {
    entries = fs.readdirSync(dirPath, { withFileTypes: true });
  } catch {
    return { freedBytes, errors };
  }
  for (const ent of entries) {
    const full = path.join(dirPath, ent.name);
    try {
      if (ent.isDirectory()) {
        const st = getDirStats(full, 5);
        fs.rmSync(full, { recursive: true, force: true });
        freedBytes += st.bytes;
      } else if (ent.isFile()) {
        const st = fs.statSync(full);
        fs.unlinkSync(full);
        freedBytes += st.size;
      }
    } catch {
      // File đang sử dụng -> bỏ qua an toàn
    }
  }
  return { freedBytes, errors };
}

function getJunkTargets() {
  const localAppData = process.env.LOCALAPPDATA || path.join(os.homedir(), 'AppData', 'Local');
  return [
    {
      id: 'user_temp',
      label: 'Thư mục tạm người dùng (%TEMP%)',
      description: 'Gồm file giải nén tạm của phần mềm & bản Portable cũ.',
      dir: os.tmpdir(),
    },
    {
      id: 'win_temp',
      label: 'Thư mục tạm Windows (C:\\Windows\\Temp)',
      description: 'File tạm hệ thống có thể xóa an toàn.',
      dir: 'C:\\Windows\\Temp',
    },
    {
      id: 'chrome_cache',
      label: 'Bộ nhớ đệm Chrome (Cache)',
      description: 'Chỉ xóa cache web, KHÔNG xóa lịch sử hay mật khẩu đã lưu.',
      dir: path.join(localAppData, 'Google', 'Chrome', 'User Data', 'Default', 'Cache', 'Cache_Data'),
    },
    {
      id: 'edge_cache',
      label: 'Bộ nhớ đệm Microsoft Edge (Cache)',
      description: 'Chỉ xóa cache web, KHÔNG xóa lịch sử hay mật khẩu đã lưu.',
      dir: path.join(localAppData, 'Microsoft', 'Edge', 'User Data', 'Default', 'Cache', 'Cache_Data'),
    },
  ];
}

async function getDrives() {
  const script = `
    $drives = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3" | ForEach-Object {
      $total = [double]$_.Size
      $free = [double]$_.FreeSpace
      $used = $total - $free
      $pct = if ($total -gt 0) { [math]::Round(($used / $total) * 100, 1) } else { 0 }
      [PSCustomObject]@{
        letter = $_.DeviceID
        label = if ($_.VolumeName) { $_.VolumeName } else { "Ổ đĩa cục bộ" }
        totalBytes = [int64]$total
        freeBytes = [int64]$free
        usedBytes = [int64]$used
        usedPct = $pct
      }
    }
    @($drives) | ConvertTo-Json -Compress
  `;
  const res = await runPowerShellJson(script);
  if (!res) return [];
  return Array.isArray(res) ? res : [res];
}

async function getRecycleBinSizeAllDrives() {
  const script = `
    $drives = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3" | Select-Object -ExpandProperty DeviceID
    $total = 0; $count = 0
    foreach ($d in $drives) {
      $rb = "$d\\\`$Recycle.Bin"
      if (Test-Path $rb) {
        $items = Get-ChildItem -Path $rb -Recurse -Force -File -ErrorAction SilentlyContinue
        if ($items) {
          $sum = ($items | Measure-Object -Property Length -Sum).Sum
          if ($sum) { $total += [int64]$sum }
          $count += $items.Count
        }
      }
    }
    [PSCustomObject]@{ bytes = [int64]$total; count = [int]$count } | ConvertTo-Json -Compress
  `;
  const res = await runPowerShellJson(script);
  return res || { bytes: 0, count: 0 };
}

async function scanJunk() {
  const targets = getJunkTargets();
  const items = [];
  for (const t of targets) {
    if (!fs.existsSync(t.dir)) continue;
    const st = getDirStats(t.dir, 4);
    items.push({
      id: t.id,
      label: t.label,
      description: t.description,
      bytes: st.bytes,
      count: st.count,
      path: t.dir,
    });
  }

  const rb = await getRecycleBinSizeAllDrives();
  items.push({
    id: 'recycle_bin',
    label: 'Thùng rác (Recycle Bin — tất cả các ổ)',
    description: 'Làm trống thùng rác trên mọi ổ đĩa (C:, D:, E:...).',
    bytes: Number(rb.bytes) || 0,
    count: Number(rb.count) || 0,
  });

  return items;
}

async function cleanJunk(ids) {
  const idSet = new Set(Array.isArray(ids) ? ids : []);
  let freedBytes = 0;
  const errors = [];

  for (const t of getJunkTargets()) {
    if (!idSet.has(t.id) || !fs.existsSync(t.dir)) continue;
    const res = deleteDirContentsSafe(t.dir);
    freedBytes += res.freedBytes;
    errors.push(...res.errors);
  }

  if (idSet.has('recycle_bin')) {
    const rbBefore = await getRecycleBinSizeAllDrives();
    await new Promise((resolve) => {
      execFile(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-Command', 'Clear-RecycleBin -Force -ErrorAction SilentlyContinue'],
        { windowsHide: true, timeout: 30000 },
        () => resolve()
      );
    });
    const rbAfter = await getRecycleBinSizeAllDrives();
    freedBytes += Math.max(0, (Number(rbBefore.bytes) || 0) - (Number(rbAfter.bytes) || 0));
  }

  return { ok: true, freedBytes, errors };
}

async function scanLargeFiles(driveLetter, minMB = 150) {
  const safeLetter = String(driveLetter || 'C:').replace(/[^A-Za-z:]/g, '');
  const root = safeLetter.endsWith(':') ? `${safeLetter}\\` : `${safeLetter}:\\`;
  const minBytes = Math.max(20, Number(minMB) || 150) * 1024 * 1024;
  const skipNames = new Set([
    'windows',
    'program files',
    'program files (x86)',
    'programdata',
    '$recycle.bin',
    'system volume information',
    'node_modules',
  ]);

  const found = [];
  const stack = [{ dir: root, depth: 0 }];
  const startTime = Date.now();

  while (stack.length > 0 && Date.now() - startTime < 12000 && found.length < 300) {
    const { dir, depth } = stack.pop();
    if (depth > 5) continue;
    let entries;
    try {
      entries = fs.readdirSync(dir, { withFileTypes: true });
    } catch {
      continue;
    }
    for (const ent of entries) {
      const full = path.join(dir, ent.name);
      try {
        if (ent.isDirectory()) {
          if (depth === 0 && skipNames.has(ent.name.toLowerCase())) continue;
          if (skipNames.has(ent.name.toLowerCase())) continue;
          stack.push({ dir: full, depth: depth + 1 });
        } else if (ent.isFile()) {
          const st = fs.statSync(full);
          if (st.size >= minBytes) {
            found.push({
              name: ent.name,
              path: full,
              bytes: st.size,
              ext: path.extname(ent.name).toLowerCase() || 'file',
            });
          }
        }
      } catch {
        // Bỏ qua file hệ thống bị khóa
      }
    }
  }

  found.sort((a, b) => b.bytes - a.bytes);
  return found.slice(0, 20);
}

module.exports = {
  getDrives,
  scanJunk,
  cleanJunk,
  scanLargeFiles,
};
