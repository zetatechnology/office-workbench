// Zips the built Chrome extension (packages/chrome-extension/dist) for the Chrome Web Store and
// Edge Add-ons: packages/chrome-extension/office-workbench-chrome-<version>.zip. Source maps are
// left out. Run after `node scripts/build.mjs --production` (npm run package:chrome does both).
import JSZip from 'jszip';
import { readdir, readFile, rm, writeFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const chromeDir = path.join(root, 'packages/chrome-extension');
const dist = path.join(chromeDir, 'dist');

const { version } = JSON.parse(await readFile(path.join(dist, 'manifest.json'), 'utf8'));
const zip = new JSZip();
let count = 0;
for (const entry of await readdir(dist, { recursive: true, withFileTypes: true })) {
  if (!entry.isFile() || entry.name.endsWith('.map')) continue;
  const file = path.join(entry.parentPath, entry.name);
  zip.file(path.relative(dist, file).split(path.sep).join('/'), await readFile(file));
  count++;
}

for (const old of await readdir(chromeDir)) {
  if (/^office-workbench-chrome-.*\.zip$/.test(old)) await rm(path.join(chromeDir, old));
}
const target = path.join(chromeDir, `office-workbench-chrome-${version}.zip`);
await writeFile(target, await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 9 } }));
console.log(`Packaged: ${path.relative(root, target)} (${count} files)`);
