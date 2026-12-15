// Portable build of HWP Universal Tool: a folder that runs in place (no installer, nothing written outside it) + a zip.
//   node tools/build-portable.js [--no-zip] [--out <folder>] [--build <scratch folder>]      (npm run build)
// Output: <project>/dist/HWPUniversalTool-<version>-win-x64-portable/  and  ...-portable.zip
//   HWPUniversalTool.exe   the program
//   README.md        manual
//   data/            settings + Electron profile, created on first run (never AppData)
// The data folder of an existing build survives a rebuild; a new version takes over the data folder of the
// newest older build in the output folder (also an HWPX2PDF-* build of 1.x, the old name) and replaces the older builds.
// Intermediate files and tool caches go to the scratch folder (D:\Temp\hwput_build when D:\Temp exists,
// else C:\Temp\hwput_build), never to %APPDATA% / %LOCALAPPDATA% / %TEMP%.
'use strict';
const { execFileSync } = require('child_process');
const fs = require('fs');
const path = require('path');

const PROJ = path.join(__dirname, '..');
const pkg = require(path.join(PROJ, 'package.json'));
const args = process.argv.slice(2);
const opt = (k, d) => { const i = args.indexOf(k); return i >= 0 ? args[i + 1] : d; };
const SCRATCH = fs.existsSync('D:\\Temp') ? 'D:\\Temp' : 'C:\\Temp';
const BUILD = opt('--build', process.env.HWPUT_BUILD_DIR || path.join(SCRATCH, 'hwput_build'));
const OUT = opt('--out', path.join(PROJ, 'dist'));
const NAME = `HWPUniversalTool-${pkg.version}-win-x64-portable`;
const CACHE = path.join(SCRATCH, 'build-cache');

const env = Object.assign({}, process.env, {
  npm_config_cache: path.join(CACHE, 'npm-cache'),
  ELECTRON_BUILDER_CACHE: path.join(CACHE, 'electron-builder'),
  ELECTRON_CACHE: path.join(CACHE, 'electron'),
  electron_config_cache: path.join(CACHE, 'electron'),
  TEMP: path.join(BUILD, 'tmp'), TMP: path.join(BUILD, 'tmp'),
});
fs.mkdirSync(env.TEMP, { recursive: true });
const log = (...a) => console.log('[build]', ...a);
const run = (cmd, a, o) => execFileSync(cmd, a, Object.assign({ stdio: 'inherit', env, cwd: PROJ }, o || {}));
const target = path.join(OUT, NAME);
const STAGE = path.join(BUILD, 'stage');

// Files of a build in the project folder can stay open for a while (OneDrive upload, Electron-based programs
// holding an .asar), so: no .asar (asar: false), the folder is assembled and zipped in the scratch folder,
// and dist/ is updated by copying over it; files that cannot be replaced are only reported.
function tryRm(p) {
  try { fs.rmSync(p, { recursive: true, force: true, maxRetries: 5, retryDelay: 400 }); return true; } catch (e) { log('in use, left in place:', p, '(' + e.code + ')'); return false; }
}
function sync(src, dst, keep) {   // make dst look like src (dst entries named in keep are left alone)
  fs.mkdirSync(dst, { recursive: true });
  const want = new Set(fs.readdirSync(src));
  for (const n of fs.readdirSync(dst)) if (!want.has(n) && !(keep || []).includes(n)) tryRm(path.join(dst, n));
  for (const n of want) {
    const a = path.join(src, n); const b = path.join(dst, n);
    if (fs.statSync(a).isDirectory()) {
      if (fs.existsSync(b) && !fs.statSync(b).isDirectory()) tryRm(b);
      sync(a, b);
    } else {
      try { fs.copyFileSync(a, b); } catch (e) { log('could not update', b, '(' + e.code + ')'); }
    }
  }
}

if (!fs.existsSync(path.join(PROJ, 'src', 'renderer', 'fonts', 'PretendardVariable.woff2'))) run(process.execPath, [path.join(PROJ, 'tools', 'copy-assets.js')]);
const electronDist = path.join(PROJ, 'node_modules', 'electron', 'dist');
if (!fs.existsSync(path.join(electronDist, 'electron.exe'))) run(process.execPath, [path.join(PROJ, 'node_modules', 'electron', 'install.js')]);

// 1. Electron shell (electron-builder, unpacked dir target, local Electron - no download)
const ebOut = path.join(BUILD, 'eb-out');
fs.rmSync(ebOut, { recursive: true, force: true });
const config = Object.assign({}, pkg.build, {
  directories: { output: ebOut },
  electronDist,
  electronVersion: require(path.join(PROJ, 'node_modules', 'electron', 'package.json')).version,
  electronDownload: { cache: path.join(CACHE, 'electron') },
  electronLanguages: ['ko', 'en-US'],
  asar: false,
  win: { target: [{ target: 'dir', arch: ['x64'] }], icon: path.join(PROJ, 'build', 'icon.ico'), signAndEditExecutable: true },
});
const cfgPath = path.join(BUILD, 'electron-builder.json');
fs.writeFileSync(cfgPath, JSON.stringify(config, null, 1));
log('electron-builder ->', ebOut);
run(process.execPath, [path.join(PROJ, 'node_modules', 'electron-builder', 'cli.js'), '--win', 'dir', '--x64', '--config', cfgPath,
  `-c.electronDownload.cache=${path.join(CACHE, 'electron')}`]);
const unpacked = fs.readdirSync(ebOut).map((d) => path.join(ebOut, d)).find((d) => d.endsWith('win-unpacked'));
if (!unpacked) throw new Error('electron-builder produced no win-unpacked folder');

// 2. final folder assembled in the scratch folder
const staged = path.join(STAGE, NAME);
fs.rmSync(STAGE, { recursive: true, force: true });
fs.mkdirSync(STAGE, { recursive: true });
fs.renameSync(unpacked, staged);
// the app folder carries only what runs: drop the dev tools; node_modules holds the production dependencies
// (mupdf, pdf-lib and theirs, picked by electron-builder from package.json "dependencies") and stays
for (const d of ['tools', 'dist', 'data']) tryRm(path.join(staged, 'resources', 'app', d));
for (const dep of Object.keys(pkg.dependencies || {})) {
  if (!fs.existsSync(path.join(staged, 'resources', 'app', 'node_modules', dep, 'package.json'))) throw new Error('dependency missing from the build: ' + dep);
}
for (const f of ['README.md', 'CHANGELOG.md', 'LICENSE']) if (fs.existsSync(path.join(PROJ, f))) fs.copyFileSync(path.join(PROJ, f), path.join(staged, f));
if (fs.existsSync(path.join(PROJ, 'docs'))) fs.cpSync(path.join(PROJ, 'docs'), path.join(staged, 'docs'), { recursive: true });

// 3. zip of the clean staged folder (Windows tar = bsdtar, writes zip with -a)
fs.mkdirSync(OUT, { recursive: true });
if (!args.includes('--no-zip')) {
  const zipPath = path.join(OUT, NAME + '.zip');
  const tmpZip = path.join(STAGE, NAME + '.zip');
  run(path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'tar.exe'), ['-a', '-c', '-f', tmpZip, '-C', STAGE, NAME]);
  try { fs.rmSync(zipPath, { force: true }); } catch (e) { /* replaced below */ }
  fs.copyFileSync(tmpZip, zipPath);
  log('zip:', zipPath, (fs.statSync(zipPath).size / 1048576).toFixed(1) + ' MB');
}

// 4. dist/<NAME>: a user's data folder survives; a new version takes over the newest older build's data
const older = fs.readdirSync(OUT).filter((d) => /^(HWPUniversalTool|HWPX2PDF)-.+-win-x64-portable$/.test(d) && d !== NAME && fs.statSync(path.join(OUT, d)).isDirectory())
  .map((d) => path.join(OUT, d));
if (!fs.existsSync(path.join(target, 'data', 'settings.json'))) {
  const from = older.filter((d) => fs.existsSync(path.join(d, 'data', 'settings.json')))
    .sort((a, b) => fs.statSync(path.join(b, 'data', 'settings.json')).mtimeMs - fs.statSync(path.join(a, 'data', 'settings.json')).mtimeMs)[0];
  if (from) { fs.cpSync(path.join(from, 'data'), path.join(target, 'data'), { recursive: true }); log('took over the data folder of', path.basename(from)); }
}
log('updating', target);
sync(staged, target, ['data']);
for (const d of older) { if (tryRm(d)) log('removed older build', path.basename(d)); tryRm(d + '.zip'); }
log('portable folder:', target);
fs.rmSync(path.join(BUILD, 'tmp'), { recursive: true, force: true });
