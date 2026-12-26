'use strict';
// Looks for a newer release of this app on GitHub and installs it.
//
//   1. GitHub API (public, read-only): newest release with an asset for this platform:
//        macOS     Johnny-Bravo-SharePoint-Cost-Management-<x.y.z>-arm64.dmg
//        Windows   Johnny-Bravo-SharePoint-Cost-Management-Setup-<x.y.z>-<x64|arm64>.exe
//        portable  Johnny-Bravo-SharePoint-Cost-Management-Portable-<x.y.z>-<x64|arm64>.exe
//   2. Download, then check the SHA-256 GitHub publishes for the asset ("digest"), or SHA256SUMS.txt.
//   3. macOS: mount the DMG read-only, copy the .app out, verify the code signature, swap after quit.
//      Windows installed: run the NSIS installer silently, it restarts the app.
//      Windows portable: replace the .exe after quit and start it again.
const https = require('https');
const fs = require('fs');
const os = require('os');
const path = require('path');
const crypto = require('crypto');
const { execFile, spawn } = require('child_process');

const REPO = 'johnverburg/Sharepoint_storage_cost_management';
const API = `https://api.github.com/repos/${REPO}/releases/latest`;
const PREFIX = 'Johnny-Bravo-SharePoint-Cost-Management';
const PRODUCT = 'Johnny Bravo SharePoint Cost Management';

function cmpVersion(a, b) {
  const pa = String(a).split('.').map((n) => parseInt(n, 10) || 0);
  const pb = String(b).split('.').map((n) => parseInt(n, 10) || 0);
  for (let i = 0; i < 3; i++) if ((pa[i] || 0) !== (pb[i] || 0)) return (pa[i] || 0) > (pb[i] || 0) ? 1 : -1;
  return 0;
}

/** How this copy of the app was installed: 'mac' | 'win-installer' | 'win-portable' | null (dev). */
function installKind(env = process.env, platform = process.platform, execPath = process.execPath) {
  if (platform === 'darwin') return currentBundle(execPath) ? 'mac' : null;
  if (platform === 'win32') {
    if (env.PORTABLE_EXECUTABLE_FILE) return 'win-portable';
    const dir = path.win32.dirname(execPath);
    try { if (fs.existsSync(path.win32.join(dir, `Uninstall ${PRODUCT}.exe`))) return 'win-installer'; } catch (_) {}
    return /electron\.exe$/i.test(execPath) ? null : 'win-portable-unknown';
  }
  return null;
}

function assetPattern(kind, arch = process.arch) {
  const a = arch === 'arm64' ? 'arm64' : 'x64';
  const v = '(\\d+)\\.(\\d+)\\.(\\d+)';
  if (kind === 'mac') return new RegExp(`^${PREFIX}-${v}-arm64\\.dmg(\\.zip)?$`, 'i');
  if (kind === 'win-installer') return new RegExp(`^${PREFIX}-Setup-${v}-${a}\\.exe$`, 'i');
  if (kind === 'win-portable') return new RegExp(`^${PREFIX}-Portable-${v}-${a}\\.exe$`, 'i');
  return null;
}

function get(url, { userAgent, json = false, file = null, onProgress = null, redirects = 0 } = {}) {
  return new Promise((resolve, reject) => {
    const req = https.get(url, {
      headers: { 'User-Agent': userAgent || 'JohnnyBravoSPCost', Accept: json ? 'application/vnd.github+json' : 'application/octet-stream' },
      timeout: 30000,
    }, (res) => {
      if ([301, 302, 303, 307, 308].includes(res.statusCode) && res.headers.location) {
        res.resume();
        if (redirects > 5) return reject(new Error('Too many redirects'));
        return resolve(get(new URL(res.headers.location, url).toString(), { userAgent, json, file, onProgress, redirects: redirects + 1 }));
      }
      if (res.statusCode !== 200) { res.resume(); return reject(new Error(`HTTP ${res.statusCode} for ${url}`)); }
      const total = parseInt(res.headers['content-length'] || '0', 10);
      let done = 0;
      if (file) {
        const out = fs.createWriteStream(file);
        res.on('data', (c) => { done += c.length; if (onProgress) onProgress(done, total); });
        res.pipe(out);
        out.on('finish', () => out.close(() => resolve(file)));
        out.on('error', reject);
        res.on('error', reject);
      } else {
        const chunks = [];
        res.on('data', (c) => chunks.push(c));
        res.on('end', () => {
          const buf = Buffer.concat(chunks);
          try { resolve(json ? JSON.parse(buf.toString('utf8')) : buf); } catch (e) { reject(e); }
        });
        res.on('error', reject);
      }
    });
    req.on('timeout', () => req.destroy(new Error('Timeout')));
    req.on('error', reject);
  });
}

/** Picks the asset for this installation and its version from a GitHub release object. */
function parseRelease(rel, kind, arch) {
  if (!rel || rel.draft || rel.prerelease || !Array.isArray(rel.assets)) return null;
  const re = assetPattern(kind === 'win-portable-unknown' ? 'win-portable' : kind, arch);
  let best = null;
  if (re) {
    for (const a of rel.assets) {
      const m = re.exec(a.name || '');
      if (!m) continue;
      const version = `${+m[1]}.${+m[2]}.${+m[3]}`;
      if (!best || cmpVersion(version, best.version) > 0 || (version === best.version && !m[4])) {
        best = { version, asset: { name: a.name, url: a.browser_download_url, size: a.size, digest: a.digest || null } };
      }
    }
  }
  if (!best) {
    // no asset for this platform: still report the version from the tag, so the user can open the page
    const m = /(\d+)\.(\d+)\.(\d+)/.exec(rel.tag_name || '');
    if (!m) return null;
    best = { version: `${+m[1]}.${+m[2]}.${+m[3]}`, asset: null };
  }
  const sums = rel.assets.find((a) => /^SHA256SUMS(\.txt)?$/i.test(a.name || ''));
  return { ...best, tag: rel.tag_name, notes: rel.body || '', page: rel.html_url, sumsUrl: sums ? sums.browser_download_url : null };
}

async function checkLatest(currentVersion, kind = installKind()) {
  const rel = await get(API, { json: true, userAgent: `JohnnyBravoSPCost/${currentVersion}` });
  const info = parseRelease(rel, kind, process.arch);
  if (!info) return { available: false, current: currentVersion };
  return { available: cmpVersion(info.version, currentVersion) > 0, current: currentVersion, kind, ...info };
}

function run(cmd, args) {
  return new Promise((resolve, reject) => {
    execFile(cmd, args, { maxBuffer: 16 * 1024 * 1024 }, (err, stdout, stderr) => {
      if (err) { err.message = `${cmd} ${args.join(' ')}: ${(stderr || err.message).toString().trim()}`; return reject(err); }
      resolve(stdout.toString());
    });
  });
}

function sha256(file) {
  return new Promise((resolve, reject) => {
    const h = crypto.createHash('sha256');
    fs.createReadStream(file).on('data', (c) => h.update(c)).on('end', () => resolve(h.digest('hex'))).on('error', reject);
  });
}

/** The .app bundle this process runs from, or null when running unpackaged (npm start). */
function currentBundle(execPath = process.execPath) {
  const i = execPath.indexOf('.app/Contents/MacOS/');
  return i < 0 ? null : execPath.slice(0, i + 4);
}

async function downloadVerified(info, { userAgent, onProgress, onStage }) {
  const work = fs.mkdtempSync(path.join(os.tmpdir(), 'jb-spcost-update-'));
  const file = path.join(work, info.asset.name);
  onStage && onStage('download');
  await get(info.asset.url, { file, userAgent, onProgress });
  onStage && onStage('verify');
  const actual = await sha256(file);
  let expected = null;
  if (info.asset.digest && /^sha256:/i.test(info.asset.digest)) expected = info.asset.digest.slice(7).toLowerCase();
  else if (info.sumsUrl) {
    const text = (await get(info.sumsUrl, { userAgent })).toString('utf8');
    const line = text.split(/\r?\n/).map((l) => l.trim().split(/\s+\*?/)).find((p) => p[1] === info.asset.name);
    if (line) expected = line[0].toLowerCase();
  }
  if (!expected) throw Object.assign(new Error('no_checksum'), { code: 'no_checksum' });
  if (actual !== expected) throw Object.assign(new Error('bad_checksum'), { code: 'bad_checksum' });
  return { work, file };
}

/**
 * Downloads, verifies and starts the installation. Returns { ok: true } (caller quits the app) or
 * { ok: false, manual: true } when the app can't replace itself (caller opens the release page).
 */
async function downloadAndInstall(info, opts = {}) {
  const kind = info.kind || installKind();
  if (!kind) throw Object.assign(new Error('not_packaged'), { code: 'not_packaged' });
  if (!info.asset || kind === 'win-portable-unknown') return { ok: false, manual: true };
  if (kind === 'mac') return installMac(info, opts);
  if (kind === 'win-installer') {
    const { file } = await downloadVerified(info, opts);
    opts.onStage && opts.onStage('install');
    // electron-builder NSIS: /S = silent, --force-run = start the app after installing
    spawn(file, ['/S', '--updated', '--force-run'], { detached: true, stdio: 'ignore', windowsHide: true }).unref();
    return { ok: true };
  }
  if (kind === 'win-portable') {
    const target = process.env.PORTABLE_EXECUTABLE_FILE;
    try { fs.accessSync(path.dirname(target), fs.constants.W_OK); } catch (_) { return { ok: false, manual: true }; }
    const { work, file } = await downloadVerified(info, opts);
    opts.onStage && opts.onStage('install');
    const script = path.join(work, 'swap.cmd');
    const q = (s) => `"${String(s).replace(/"/g, '')}"`;
    fs.writeFileSync(script, [
      '@echo off',
      `set PID=${process.pid}`,
      ':wait',
      'tasklist /FI "PID eq %PID%" 2>nul | find "%PID%" >nul && (timeout /t 1 /nobreak >nul & goto wait)',
      `move /Y ${q(file)} ${q(target)} >nul`,
      `start "" ${q(target)}`,
      '',
    ].join('\r\n'));
    spawn('cmd.exe', ['/d', '/c', script], { detached: true, stdio: 'ignore', windowsHide: true }).unref();
    return { ok: true };
  }
  return { ok: false, manual: true };
}

// Earlier names of this app; their bundles are removed when the app is updated in place.
const LEGACY_BUNDLES = ['stack42 SharePoint Cost Management.app'];

/**
 * In-place update on macOS: the new app replaces the running one at the same path (no copy is left
 * behind), then the app restarts. Needs write access to the app's folder; otherwise macOS asks for an
 * administrator password once.
 */
async function installMac(info, opts) {
  const target = currentBundle();
  const { work, file } = await downloadVerified(info, opts);
  opts.onStage && opts.onStage('unpack');
  let dmg = file;
  if (/\.zip$/i.test(file)) {
    const out = path.join(work, 'unzipped');
    fs.mkdirSync(out);
    await run('/usr/bin/ditto', ['-x', '-k', file, out]);
    dmg = fs.readdirSync(out).map((n) => path.join(out, n)).find((p) => /\.dmg$/i.test(p));
    if (!dmg) throw Object.assign(new Error('no_dmg'), { code: 'no_dmg' });
  }
  const mnt = path.join(work, 'mnt');
  fs.mkdirSync(mnt);
  await run('/usr/bin/hdiutil', ['attach', '-nobrowse', '-readonly', '-noautoopen', '-mountpoint', mnt, dmg]);
  const staged = path.join(work, 'new.app');
  try {
    const appName = fs.readdirSync(mnt).find((n) => /\.app$/i.test(n));
    if (!appName) throw Object.assign(new Error('no_app'), { code: 'no_app' });
    await run('/usr/bin/ditto', [path.join(mnt, appName), staged]);
  } finally {
    await run('/usr/bin/hdiutil', ['detach', mnt, '-force']).catch(() => {});
  }
  await run('/usr/bin/codesign', ['--verify', '--deep', '--strict', staged]);
  await run('/usr/bin/xattr', ['-dr', 'com.apple.quarantine', staged]).catch(() => {});
  opts.onStage && opts.onStage('install');

  const shq = (s2) => `'${String(s2).replace(/'/g, `'\\''`)}'`;
  const dir = path.dirname(target);
  const script = path.join(work, 'swap.sh');
  fs.writeFileSync(script, [
    '#!/bin/bash',
    'set -u',
    `TARGET=${shq(target)}`,
    `STAGED=${shq(staged)}`,
    'OLD="$TARGET.old-$$"',
    'mv "$TARGET" "$OLD" || exit 2',
    'if /usr/bin/ditto "$STAGED" "$TARGET"; then',
    '  rm -rf "$OLD"',
    'else',
    '  rm -rf "$TARGET"; mv "$OLD" "$TARGET"; exit 3',
    'fi',
    // leftovers of earlier updates and earlier app names
    'rm -rf "$TARGET".old-* 2>/dev/null',
    ...LEGACY_BUNDLES.map((n) => `[ -d ${shq(path.join(dir, n))} ] && rm -rf ${shq(path.join(dir, n))}`),
    'exit 0',
    '',
  ].join('\n'), { mode: 0o755 });

  let writable = true;
  try { fs.accessSync(dir, fs.constants.W_OK); fs.accessSync(target, fs.constants.W_OK); } catch (_) { writable = false; }
  try {
    if (writable) await run('/bin/bash', [script]);
    else {
      // asks for an administrator password (Touch ID where available)
      const cmd = `/bin/bash ${shq(script)}`;
      await run('/usr/bin/osascript', ['-e', `do shell script ${JSON.stringify(cmd)} with administrator privileges with prompt "Johnny Bravo SharePoint Cost Management wants to install an update."`]);
    }
  } catch (err) {
    if (/-128|User canceled|cancelled/i.test(err.message)) throw Object.assign(new Error('cancelled'), { code: 'install_cancelled' });
    throw err;
  } finally {
    fs.rmSync(work, { recursive: true, force: true });
  }
  return { ok: true, relaunch: true };
}

/**
 * Removes copies of the app that an earlier update or an earlier name left behind:
 * "<App>.app.old-*" next to this app and bundles with an old name (macOS), or the old-name
 * installation (Windows). Only touches folders the user can write to; never asks for a password.
 */
function cleanupLeftovers({ platform = process.platform, execPath = process.execPath, env = process.env, trash = null } = {}) {
  const removed = [];
  try {
    if (platform === 'darwin') {
      const bundle = currentBundle(execPath);
      if (!bundle) return removed;
      const dirs = [...new Set([path.dirname(bundle), '/Applications', path.join(os.homedir(), 'Applications')])];
      for (const d of dirs) {
        let names = [];
        try { names = fs.readdirSync(d); } catch (_) { continue; }
        for (const n of names) {
          const full = path.join(d, n);
          if (full === bundle) continue;
          if (/\.app\.old-\d+$/.test(n) && n.startsWith(path.basename(bundle)) || LEGACY_BUNDLES.includes(n)) {
            try {
              fs.accessSync(d, fs.constants.W_OK);
              if (trash) trash(full); else fs.rmSync(full, { recursive: true, force: true });
              removed.push(full);
            } catch (_) {}
          }
        }
      }
    } else if (platform === 'win32') {
      const local = env.LOCALAPPDATA;
      const candidates = [];
      if (local) candidates.push(path.win32.join(local, 'Programs', 'stack42-sharepoint-cost-management', 'Uninstall stack42 SharePoint Cost Management.exe'));
      for (const pf of [env.ProgramFiles, env['ProgramFiles(x86)']]) if (pf) candidates.push(path.win32.join(pf, 'stack42 SharePoint Cost Management', 'Uninstall stack42 SharePoint Cost Management.exe'));
      for (const u of candidates) {
        if (fs.existsSync(u)) {
          spawn(u, ['/S'], { detached: true, stdio: 'ignore', windowsHide: true }).unref();
          removed.push(u);
        }
      }
    }
  } catch (_) {}
  return removed;
}

module.exports = { REPO, PREFIX, LEGACY_BUNDLES, cleanupLeftovers, checkLatest, downloadAndInstall, parseRelease, cmpVersion, currentBundle, installKind, assetPattern };
