import fs from 'fs';
import path from 'path';
import crypto from 'crypto';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const pkg = JSON.parse(fs.readFileSync(path.join(rootDir, 'package.json'), 'utf-8'));
const version = pkg.version;
const engineVersion = String(pkg.engineVersion || '1');

const srcAsar = path.join(rootDir, 'release', 'win-unpacked', 'resources', 'app.asar');
if (!fs.existsSync(srcAsar)) {
  console.error(`Khong tim thay ${srcAsar}. Hay chay electron-builder truoc!`);
  process.exit(1);
}

const asarName = `app-${version}.asar`;
const destAsar = path.join(rootDir, 'release', asarName);
fs.copyFileSync(srcAsar, destAsar);

const buf = fs.readFileSync(destAsar);
const sha256 = crypto.createHash('sha256').update(buf).digest('hex');
const size = buf.length;

const manifest = {
  version,
  engineVersion,
  asarName,
  asarSize: size,
  asarSha256: sha256,
  publishedAt: new Date().toISOString(),
  notes: process.argv.slice(2).join(' ') || `Cap nhat nhanh v${version}`,
};

const manifestPath = path.join(rootDir, 'release', 'app-patch.json');
fs.writeFileSync(manifestPath, JSON.stringify(manifest, null, 2), 'utf-8');

console.log(`Generated ${asarName} (${(size / (1024 * 1024)).toFixed(2)} MB)`);
console.log(`SHA-256: ${sha256}`);
console.log(`Manifest: ${manifestPath}`);
