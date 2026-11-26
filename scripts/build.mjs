// Bundles the VS Code extension, the Chrome extension and the webview viewers they share with esbuild.
import * as esbuild from 'esbuild';
import { cp, mkdir, readdir, readFile, writeFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const outDir = path.join(root, 'packages/vscode-extension/dist');
const chromeDir = path.join(root, 'packages/chrome-extension');
const chromeOutDir = path.join(chromeDir, 'dist');
const watch = process.argv.includes('--watch');
const production = process.argv.includes('--production');

/** The viewers and the pdf.js worker, bundled into each extension's `webview` folder. */
function webviewConfigs(dir) {
  return [
    {
      entryPoints: {
        docx: path.join(root, 'packages/viewer/src/docx/main.ts'),
        xlsx: path.join(root, 'packages/viewer/src/xlsx/main.ts'),
        pptx: path.join(root, 'packages/viewer/src/pptx/main.ts'),
        pdf: path.join(root, 'packages/viewer/src/pdf/main.ts'),
      },
      outdir: path.join(dir, 'webview'),
      bundle: true,
      platform: 'browser',
      format: 'iife',
      target: 'es2022',
      loader: { '.css': 'css', '.svg': 'dataurl', '.png': 'dataurl', '.gif': 'dataurl' },
    },
    {
      // pdf.js worker as a classic script; VS Code loads it through a blob URL, Chrome directly.
      entryPoints: { 'pdf.worker': path.join(root, 'node_modules/pdfjs-dist/build/pdf.worker.mjs') },
      outdir: path.join(dir, 'webview'),
      bundle: true,
      platform: 'browser',
      format: 'iife',
      target: 'es2022',
    },
  ];
}

/** @type {esbuild.BuildOptions[]} */
const configs = [
  {
    entryPoints: [path.join(root, 'packages/vscode-extension/src/extension.ts')],
    outfile: path.join(outDir, 'extension.js'),
    bundle: true,
    platform: 'node',
    format: 'cjs',
    target: 'node20',
    external: ['vscode'],
  },
  ...webviewConfigs(outDir),
  {
    // Chrome extension: service worker, launcher and viewer pages.
    entryPoints: {
      background: path.join(chromeDir, 'src/background.ts'),
      launcher: path.join(chromeDir, 'src/launcher/main.ts'),
      viewer: path.join(chromeDir, 'src/viewer/main.ts'),
    },
    outdir: chromeOutDir,
    bundle: true,
    platform: 'browser',
    format: 'iife',
    target: 'es2022',
    loader: { '.css': 'css', '.svg': 'dataurl', '.png': 'dataurl' },
  },
  ...webviewConfigs(chromeOutDir),
];

// Data files pdf.js fetches at runtime: CJK character maps, standard fonts, image decoders, ICC profiles.
const pdfjsDir = path.join(root, 'node_modules/pdfjs-dist');
for (const dist of [outDir, chromeOutDir]) {
  for (const dir of ['cmaps', 'standard_fonts', 'wasm', 'iccs']) {
    await cp(path.join(pdfjsDir, dir), path.join(dist, 'webview/pdfjs', dir), { recursive: true });
  }
}
await copyChromeStatic();

const bundledPackages = new Set();
for (const config of configs) {
  const options = { ...config, sourcemap: !production, minify: production, logLevel: 'info', metafile: !watch };
  if (watch) {
    const ctx = await esbuild.context(options);
    await ctx.watch();
  } else {
    const result = await esbuild.build(options);
    for (const input of Object.keys(result.metafile.inputs)) {
      // Innermost node_modules entry, so nested copies (jszip/node_modules/...) are listed too.
      const match = /^(.*node_modules\/(?:@[^/]+\/)?[^/]+)\//.exec(input);
      if (match) bundledPackages.add(path.resolve(match[1]));
    }
  }
}

if (!watch) {
  // Both extensions bundle the same packages (the Chrome code adds none of its own).
  const notices = await thirdPartyNotices([...bundledPackages]);
  await writeFile(path.join(root, 'packages/vscode-extension/ThirdPartyNotices.txt'), notices);
  await writeFile(path.join(chromeOutDir, 'ThirdPartyNotices.txt'), notices);
  // vsce reads the license from the extension folder; the source of truth is the repository root.
  await cp(path.join(root, 'LICENSE'), path.join(root, 'packages/vscode-extension/LICENSE'));
  await cp(path.join(root, 'LICENSE'), path.join(chromeOutDir, 'LICENSE'));
}

/** Pages, icon and manifest of the Chrome extension; its version follows the VS Code extension's. */
async function copyChromeStatic() {
  await mkdir(chromeOutDir, { recursive: true });
  await cp(path.join(chromeDir, 'static'), chromeOutDir, { recursive: true });
  await cp(path.join(root, 'packages/vscode-extension/images/icon.png'), path.join(chromeOutDir, 'icon.png'));
  const { version } = JSON.parse(await readFile(path.join(root, 'packages/vscode-extension/package.json'), 'utf8'));
  const manifest = JSON.parse(await readFile(path.join(chromeDir, 'manifest.json'), 'utf8'));
  manifest.version = version;
  await writeFile(path.join(chromeOutDir, 'manifest.json'), JSON.stringify(manifest, null, 2) + '\n');
}

// The license texts of the npm packages bundled into dist, for ThirdPartyNotices.txt.
async function thirdPartyNotices(packageDirs) {
  const packages = [];
  for (const dir of packageDirs) {
    const pkg = JSON.parse(await readFile(path.join(dir, 'package.json'), 'utf8'));
    const files = await readdir(dir);
    const licenseFile = files.find((f) => /^(licen[cs]e|copying)(\.|$)/i.test(f));
    let text;
    if (licenseFile) {
      text = await readFile(path.join(dir, licenseFile), 'utf8');
    } else {
      // Some small packages (isarray) only carry the license in their README.
      const readme = files.find((f) => /^readme(\.|$)/i.test(f));
      const section = readme && /^#+\s*licen[cs]e\b[^\n]*\n([\s\S]*?)(?=^#+\s|(?![\s\S]))/im.exec(await readFile(path.join(dir, readme), 'utf8'));
      if (!section) throw new Error(`No license text found for bundled package ${dir}`);
      text = section[1].replace(/&lt;/g, '<').replace(/&gt;/g, '>');
    }
    text = text.replace(/\r\n/g, '\n').trim();
    packages.push({ id: `${pkg.name}@${pkg.version}`, pkg, text });
  }
  packages.sort((a, b) => a.id.localeCompare(b.id));
  const sections = packages.map(({ pkg, text }) => {
    const homepage = pkg.homepage ?? pkg.repository?.url ?? pkg.repository ?? '';
    return `${'-'.repeat(78)}\n${pkg.name} ${pkg.version} (${pkg.license})\n${homepage}\n\n${text}\n`;
  });
  const header =
    'Office Workbench includes the following third-party software.\n\n' +
    'The pdf.js data files in dist/webview/pdfjs (character maps, standard fonts, image\n' +
    'decoders and ICC profiles) carry their own license files in the same folders.\n\n';
  console.log(`ThirdPartyNotices.txt: ${packages.length} packages (${packages.map((p) => p.id).join(', ')})`);
  return header + sections.join('\n');
}
