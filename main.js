'use strict';
const { app, BrowserWindow, ipcMain, nativeTheme, Menu, dialog, shell, safeStorage, Notification, Tray, nativeImage, net } = require('electron');
const path = require('path');
const fs = require('fs');
const { Store } = require('./lib/store');
const { Auth, AppOnlyAuth, parseTenantUrl, tokenInfo } = require('./lib/auth');
const certs = require('./lib/cert');
const { createClient, CancelToken } = require('./lib/http');
const { Engine, publicEntry } = require('./lib/engine');
const rules = require('./lib/rules');
const alerts = require('./lib/alerts');
const updater = require('./lib/updater');
const demo = require('./lib/demo');

const APP_NAME = 'Johnny Bravo SharePoint Cost Management';
app.setName(APP_NAME);
if (process.env.JB_USERDATA) app.setPath('userData', process.env.JB_USERDATA);
if (process.platform === 'win32') app.setAppUserModelId('nl.johnnybravo.spcostmanagement');
nativeTheme.themeSource = 'system';

const isMac = process.platform === 'darwin';
const startHidden = process.argv.includes('--hidden') || (isMac && app.getLoginItemSettings().wasOpenedAsHidden);

if (!app.requestSingleInstanceLock()) app.quit();

let win = null;
let tray = null;
let quitting = false;
let store;
let auth; // the active sign-in (authUser or authApp)
let authUser; // your account, browser sign-in
let authApp; // app-only with certificate
let engine;
let tenant = null; // parsed tenant URL (or demo)
let isDemo = false;
let op = null; // { kind, cancel }
let monitorTimer = null;
let lang = 'en';
let silentRun = false;

const log = (m) => { if (process.env.JB_DEBUG) console.log('[jb]', m); };

function send(type, data = {}) {
  if (win && !win.isDestroyed()) win.webContents.send('evt', { type, ...data });
}

/* ---------------- services ---------------- */

const protect = {
  encrypt: (s) => (safeStorage.isEncryptionAvailable() ? safeStorage.encryptString(s) : Buffer.from('plain:' + s, 'utf8')),
  decrypt: (b) => {
    const buf = Buffer.isBuffer(b) ? b : Buffer.from(b);
    if (buf.slice(0, 6).toString('utf8') === 'plain:') return buf.slice(6).toString('utf8');
    return safeStorage.decryptString(buf);
  },
};

const fetchImpl = (url, opts) => net.fetch(url, opts);
const APP_UA = () => `NONISV|JohnnyBravo|SPCostManagement/${app.getVersion()}`;

// How SharePoint is called. The self-test (probeSharePoint) can switch these when SharePoint
// refuses the default combination but accepts another one.
const transport = { fetch: 'electron', scopes: 'default', ua: 'app' };

function spScopes(url) {
  const host = new URL(url).host.toLowerCase();
  if (host === 'graph.microsoft.com') return null;
  return transport.scopes === 'explicit' ? [`https://${host}/AllSites.FullControl`] : [`https://${host}/.default`];
}

function makeClient() {
  if (isDemo) return demo.createDemoClient();
  return createClient({
    fetchImpl: (url, opts) => (transport.fetch === 'node' ? globalThis.fetch(url, opts) : net.fetch(url, opts)),
    userAgent: () => (transport.ua === 'app' ? APP_UA() : 'Mozilla/5.0 JohnnyBravoSPCost'),
    // during automatic checks never open a browser: a missing sign-in just makes the check fail
    getToken: (url, o) => auth.getToken(url, { ...o, scopes: (o && o.scopes) || spScopes(url), interactive: !silentRun }),
    log,
  });
}

/**
 * Calls one simple SharePoint URL in several ways (network stack, token form, user agent) and
 * reports what SharePoint answers to each, including its x-ms-diagnostics header. When the current
 * way fails and another works, the app switches to that one.
 */
async function probeSharePoint(siteUrl) {
  const target = `${siteUrl}/_api/web?$select=Title`;
  const host = new URL(siteUrl).host;
  const variants = [
    { name: 'electron · .default · app UA', fetch: 'electron', scopes: 'default', ua: 'app' },
    { name: 'electron · .default · plain UA', fetch: 'electron', scopes: 'default', ua: 'plain' },
    { name: 'node · .default · plain UA', fetch: 'node', scopes: 'default', ua: 'plain' },
    { name: 'node · AllSites.FullControl · plain UA', fetch: 'node', scopes: 'explicit', ua: 'plain' },
    { name: 'electron · AllSites.FullControl · app UA', fetch: 'electron', scopes: 'explicit', ua: 'app' },
  ];
  const results = [];
  for (const v of variants) {
    const r = { name: v.name };
    try {
      const scopes = v.scopes === 'explicit' ? [`https://${host}/AllSites.FullControl`] : [`https://${host}/.default`];
      const token = await auth.getToken(target, { scopes, interactive: false });
      const info = tokenInfo(token);
      r.aud = info && info.aud;
      const headers = { Authorization: `Bearer ${token}`, Accept: 'application/json;odata=nometadata', 'User-Agent': v.ua === 'app' ? APP_UA() : 'Mozilla/5.0 JohnnyBravoSPCost' };
      const res = await (v.fetch === 'node' ? globalThis.fetch(target, { headers }) : net.fetch(target, { headers }));
      r.status = res.status;
      r.diagnostics = res.headers.get('x-ms-diagnostics') || res.headers.get('www-authenticate') || '';
      r.requestId = res.headers.get('sprequestguid') || res.headers.get('request-id') || '';
      const body = await res.text();
      if (!res.ok) r.body = body.slice(0, 200);
    } catch (err) {
      r.error = String(err.message || err).slice(0, 200);
    }
    results.push({ ...r, variant: v });
  }
  const current = results.find((x) => x.variant.fetch === transport.fetch && x.variant.scopes === transport.scopes && x.variant.ua === transport.ua);
  const working = results.find((x) => x.status === 200);
  let adapted = null;
  if (working && !(current && current.status === 200)) {
    Object.assign(transport, { fetch: working.variant.fetch, scopes: working.variant.scopes, ua: working.variant.ua });
    adapted = working.name;
    try { store.write('transport.json', transport); } catch (_) {}
  }
  return { results: results.map(({ variant, ...x }) => x), adapted };
}

function settings() { return store.settings(); }

function setupEngine() {
  engine = new Engine({
    client: makeClient(), settings, log,
    inspectToken: isDemo ? null : async (url) => tokenInfo(await auth.getToken(url, { interactive: false, scopes: spScopes(url) })),
    probe: isDemo ? null : probeSharePoint,
  });
  engine.on('phase', (p) => send('inv:phase', p));
  engine.on('libs', (p) => send('libs:progress', p));
  engine.on('scan', (p) => send('scan:progress', p));
  engine.on('entry', (e) => send('scan:entry', { entry: e }));
  engine.on('delete', (p) => send('delete:progress', p));
}

function errOut(err) {
  return { ok: false, code: err.code || (err.status === 403 ? 'forbidden' : 'unknown'), status: err.status || null, error: String((err && err.message) || err).slice(0, 500), notes: err.notes || null, diag: err.diag || null };
}

async function runOp(kind, fn) {
  if (op) return { ok: false, code: 'busy' };
  const cancel = new CancelToken();
  op = { kind, cancel };
  send('busy', { kind });
  try {
    return { ok: true, ...(await fn(cancel)) };
  } catch (err) {
    return errOut(err);
  } finally {
    op = null;
    send('busy', { kind: null });
  }
}

/* ---------------- window, tray ---------------- */

function overlay() {
  const dark = nativeTheme.shouldUseDarkColors;
  return { color: dark ? '#27272b' : '#f0f0f2', symbolColor: dark ? '#f2f2f4' : '#1c1c1e', height: 40 };
}

function createWindow() {
  win = new BrowserWindow({
    width: 1440,
    height: 880,
    minWidth: 1000,
    minHeight: 600,
    show: false,
    title: APP_NAME,
    icon: path.join(__dirname, 'assets', 'icon.png'),
    titleBarStyle: isMac ? 'hiddenInset' : 'hidden',
    ...(isMac ? {} : { titleBarOverlay: overlay() }),
    backgroundColor: nativeTheme.shouldUseDarkColors ? '#1c1c1f' : '#ffffff',
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false, sandbox: true },
  });
  win.once('ready-to-show', () => { if (!startHidden || !backgroundWanted()) win.show(); });
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  win.webContents.on('will-navigate', (e) => e.preventDefault());
  win.loadFile(path.join(__dirname, 'renderer', 'index.html'));
  win.on('close', (e) => {
    if (!quitting && backgroundWanted()) { e.preventDefault(); win.hide(); }
  });
  win.on('closed', () => { win = null; });
}

nativeTheme.on('updated', () => {
  if (win && !isMac && win.setTitleBarOverlay) win.setTitleBarOverlay(overlay());
});

function backgroundWanted() {
  const m = settings().monitor;
  return Boolean(m.background);
}

function showWindow() {
  if (!win) createWindow();
  else { if (win.isMinimized()) win.restore(); win.show(); win.focus(); }
}

const TRAY = {
  nl: { open: 'Openen', refresh: 'Opslag nu controleren', quit: 'Stoppen' },
  en: { open: 'Open', refresh: 'Check storage now', quit: 'Quit' },
  de: { open: 'Öffnen', refresh: 'Speicher jetzt prüfen', quit: 'Beenden' },
};

function updateTray() {
  if (!backgroundWanted()) {
    if (tray) { tray.destroy(); tray = null; }
    return;
  }
  if (!tray) {
    const img = nativeImage.createFromPath(path.join(__dirname, 'assets', isMac ? 'trayTemplate.png' : 'tray.png'));
    if (isMac) img.setTemplateImage(true);
    tray = new Tray(img);
    tray.setToolTip(APP_NAME);
    tray.on('click', showWindow);
  }
  const t = TRAY[lang] || TRAY.en;
  tray.setContextMenu(Menu.buildFromTemplate([
    { label: t.open, click: showWindow },
    { label: t.refresh, click: () => monitorTick(true) },
    { type: 'separator' },
    { label: t.quit, click: () => { quitting = true; app.quit(); } },
  ]));
}

function applyLoginItem() {
  const m = settings().monitor;
  if (!app.isPackaged) return;
  try {
    app.setLoginItemSettings({ openAtLogin: Boolean(m.startAtLogin), openAsHidden: Boolean(m.background), args: m.background ? ['--hidden'] : [] });
  } catch (err) { log('login item: ' + err.message); }
}

/* ---------------- monitoring & alerts ---------------- */

function scheduleMonitor() {
  if (monitorTimer) clearInterval(monitorTimer);
  monitorTimer = null;
  const min = Number(settings().monitor.intervalMinutes) || 0;
  if (min > 0) monitorTimer = setInterval(() => monitorTick(false), Math.max(15, min) * 60000);
}

async function monitorTick(manual) {
  if (op || !tenant) return;
  if (!isDemo && !auth.status().signedIn) return;
  silentRun = !manual;
  try {
    const res = await refreshInventory();
    if (manual && !res.ok) showWindow();
  } finally {
    silentRun = false;
  }
}

async function sendAlerts(inv, { force = false } = {}) {
  const s = settings();
  const prev = force ? {} : store.alertState(inv.tenant);
  const { send: due, state } = rules.alertsToSend(inv.alerts, prev, Number(s.alerts.renotifyHours) || 0);
  store.saveAlertState(inv.tenant, state);
  if (!due.length) return {};
  return alerts.dispatch(due, {
    settings: s, lang, tenant: inv.tenant, client: engine.client, fetchImpl,
    notify: (title, body) => {
      if (!Notification.isSupported()) return;
      const n = new Notification({ title, body, icon: path.join(__dirname, 'assets', 'icon.png') });
      n.on('click', showWindow);
      n.show();
    },
  });
}

async function refreshInventory() {
  const res = await runOp('inventory', async (cancel) => {
    let inv = await engine.refresh(tenant, { cancel });
    const probe = (inv.diag || []).find((d) => d.id === 'probe');
    if (probe && probe.adapted) {
      // the self-test found a way SharePoint accepts: fetch everything again that way
      const first = probe;
      inv = await engine.refresh(tenant, { cancel });
      inv.diag.push({ ...first, id: 'probe_before' });
    }
    const history = isDemo ? demo.history(inv) : store.addHistory(inv.tenant, inv);
    let delivery = {};
    if (!isDemo) delivery = await sendAlerts(inv).catch((err) => ({ error: err.message }));
    return { inventory: inv, history, delivery };
  });
  send('inv:done', res);
  updateTray();
  return res;
}

/* ---------------- app-only certificate ---------------- */

const CERT_FILE = 'app-cert.bin';
function loadCert() {
  try {
    const f = path.join(app.getPath('userData'), CERT_FILE);
    if (!fs.existsSync(f)) return null;
    const c = JSON.parse(protect.decrypt(fs.readFileSync(f)));
    return { ...c, ...certs.info(c.certPem) };
  } catch (err) { log('certificate unreadable: ' + err.message); return null; }
}
function saveCert(c) {
  fs.writeFileSync(path.join(app.getPath('userData'), CERT_FILE), protect.encrypt(JSON.stringify({ certPem: c.certPem, keyPem: c.keyPem })), { mode: 0o600 });
}
function certPublic(c) {
  return c ? { subject: c.subject, validFrom: c.validFrom, validTo: c.validTo, thumbprintSha1: c.thumbprintSha1, thumbprintSha256: c.thumbprintSha256 } : null;
}

/** Picks and configures the sign-in that the settings ask for. Throws with a code when something is missing. */
function useAuth(s, parsed) {
  const authority = (s.tenantId || '').trim() || parsed.defaultAuthority;
  if (s.authMode === 'apponly') {
    const clientId = (s.appClientId || s.clientId || '').trim();
    if (!/^[0-9a-f-]{36}$/i.test(clientId)) throw Object.assign(new Error('no client id'), { code: 'no_client_id' });
    const cert = loadCert();
    if (!cert) throw Object.assign(new Error('no certificate'), { code: 'no_certificate' });
    authApp.configure({ clientId, authority, certificate: cert });
    auth = authApp;
  } else {
    if (!/^[0-9a-f-]{36}$/i.test((s.clientId || '').trim())) throw Object.assign(new Error('no client id'), { code: 'no_client_id' });
    authUser.configure({ clientId: s.clientId.trim(), authority });
    auth = authUser;
  }
  return auth;
}

ipcMain.handle('cert:status', async () => ({ ok: true, cert: certPublic(loadCert()) }));

ipcMain.handle('cert:generate', async () => {
  try {
    const c = certs.generate({ years: 2 });
    saveCert(c);
    return { ok: true, cert: certPublic(c) };
  } catch (err) { return errOut(err); }
});

ipcMain.handle('cert:export', async () => {
  const c = loadCert();
  if (!c) return { ok: false, code: 'no_certificate' };
  const { canceled, filePath } = await dialog.showSaveDialog(win, { defaultPath: 'Johnny-Bravo-SharePoint-Cost-Management.cer', filters: [{ name: 'Certificate', extensions: ['cer'] }] });
  if (canceled || !filePath) return { ok: false, code: 'cancelled' };
  fs.writeFileSync(filePath, certs.toDer(c.certPem));
  return { ok: true, path: filePath };
});

ipcMain.handle('cert:import', async (_e, { password }) => {
  const { canceled, filePaths } = await dialog.showOpenDialog(win, { properties: ['openFile'], filters: [{ name: 'PFX / P12', extensions: ['pfx', 'p12'] }] });
  if (canceled || !filePaths.length) return { ok: false, code: 'cancelled' };
  try {
    const c = certs.importPfx(fs.readFileSync(filePaths[0]), password || '');
    saveCert(c);
    return { ok: true, cert: certPublic(c) };
  } catch (err) {
    return { ok: false, code: err.code || 'pfx_invalid', error: String(err.message || err).slice(0, 300) };
  }
});

/* ---------------- IPC ---------------- */

ipcMain.handle('init', async () => {
  const s = settings();
  return {
    settings: s,
    version: app.getVersion(),
    platform: process.platform,
    arch: process.arch,
    auth: auth.status(),
    tenant: tenant ? tenant.tenant : null,
    demo: isDemo,
    demoArg: process.argv.includes('--demo'),
  };
});

ipcMain.handle('settings:save', async (_e, next) => {
  const prev = settings();
  const saved = store.saveSettings(next);
  if (['authMode', 'clientId', 'appClientId', 'tenantId'].some((k) => prev[k] !== saved[k]) && tenant && !isDemo) {
    // another way of signing in: the current connection no longer applies
    tenant = null;
    engine.inventory = null;
    setupEngine();
    send('auth:reset', {});
  }
  if (JSON.stringify(prev.monitor) !== JSON.stringify(saved.monitor)) { scheduleMonitor(); updateTray(); applyLoginItem(); }
  const inv = engine.reevaluate();
  return { ok: true, settings: saved, inventory: inv };
});

ipcMain.handle('auth:connect', async (_e, { url }) => {
  if (op) return { ok: false, code: 'busy' };
  const s = settings();
  if (String(url || '').trim().toLowerCase() === 'demo') {
    isDemo = true;
    tenant = demo.TENANT;
    setupEngine();
    store.saveSettings({ ...s, url: 'demo' });
    return { ok: true, auth: { signedIn: true, name: 'Demo', username: 'demo@contoso.onmicrosoft.com' }, tenant: tenant.tenant, demo: true };
  }
  let parsed;
  try { parsed = parseTenantUrl(url); } catch (err) { return errOut(err); }
  try {
    isDemo = false;
    useAuth(s, parsed);
    if (auth === authApp) await auth.signIn(); // app-only: always fresh tokens on Connect (new permissions)
    else await auth.restore();
    if (!auth.status().signedIn) {
      if (auth === authUser) send('auth:browser', {});
      await auth.signIn({ rootUrl: parsed.rootUrl });
    }
    tenant = parsed;
    setupEngine();
    store.saveSettings({ ...settings(), url: parsed.siteUrl || parsed.rootUrl });
    return { ok: true, auth: auth.status(), tenant: parsed.tenant, siteUrl: parsed.siteUrl };
  } catch (err) {
    return errOut(err);
  }
});

ipcMain.handle('auth:signout', async () => {
  if (op) op.cancel.cancel();
  if (!isDemo) await auth.signOut();
  isDemo = false;
  tenant = null;
  engine.inventory = null;
  engine.scan = null;
  setupEngine();
  return { ok: true };
});

ipcMain.handle('inv:refresh', async () => {
  if (!tenant) return { ok: false, code: 'not_connected' };
  refreshInventory();
  return { ok: true };
});

ipcMain.handle('libs:load', async (_e, sites) => runOp('libs', async (cancel) => ({ results: await engine.libraries(cleanSites(sites), { cancel }) })));

ipcMain.handle('libs:setLimits', async (_e, { targets, enable, majorLimit, minorLimit }) =>
  runOp('limits', async () => ({ results: await engine.setVersionLimits(targets || [], { enable, majorLimit, minorLimit }) })));

ipcMain.handle('bin:empty', async (_e, site) => runOp('bin', async () => ({ site, recycleBin: await engine.emptyRecycleBin(site) })));

ipcMain.handle('scan:start', async (_e, o) => {
  if (!tenant) return { ok: false, code: 'not_connected' };
  const sites = cleanSites(o.sites);
  if (!sites.length) return { ok: false, code: 'no_sites' };
  const s = settings();
  store.saveSettings({ ...s, cleanup: { ...s.cleanup, keep: o.keep, olderThanDays: o.olderThanDays } });
  const res = await runOp('scan', async (cancel) => engine.scanVersions({ ...o, sites }, { cancel }));
  if (engine.scan) res.entries = engine.scanEntries().map(publicEntry);
  return res;
});

ipcMain.handle('scan:replan', async (_e, o) => {
  if (op) return { ok: false, code: 'busy' };
  const r = engine.replan(o);
  return r ? { ok: true, ...r } : { ok: false, code: 'no_scan' };
});

ipcMain.handle('scan:delete', async (_e, { keys, mode }) => {
  const s = settings();
  store.saveSettings({ ...s, cleanup: { ...s.cleanup, mode } });
  const res = await runOp('delete', async (cancel) => engine.deleteVersions({ keys, mode }, { cancel }));
  if (engine.scan) res.entries = engine.scanEntries().map(publicEntry);
  return res;
});

ipcMain.handle('stop', async () => { if (op) op.cancel.cancel(); return { ok: true }; });

ipcMain.handle('alerts:test', async () => {
  try {
    const s = settings();
    const res = await alerts.dispatch([alerts.testAlert(lang)], {
      settings: { ...s, alerts: { ...s.alerts, desktop: true } }, lang, tenant: tenant ? tenant.tenant : 'demo', client: engine.client, fetchImpl,
      notify: (title, body) => new Notification({ title, body }).show(),
    });
    return { ok: true, results: res };
  } catch (err) { return errOut(err); }
});

ipcMain.handle('export:save', async (_e, { name, text }) => {
  const { canceled, filePath } = await dialog.showSaveDialog(win, { defaultPath: name, filters: [{ name: 'CSV', extensions: ['csv'] }] });
  if (canceled || !filePath) return { ok: false, code: 'cancelled' };
  fs.writeFileSync(filePath, text, 'utf8');
  return { ok: true, path: filePath };
});

ipcMain.handle('open:url', async (_e, url) => {
  if (/^https:\/\/([a-z0-9-]+\.)*(sharepoint\.(com|us|de|cn)|github\.com|microsoft\.com|office\.com|cloud\.microsoft)(\/|$)/i.test(String(url))) shell.openExternal(url);
  return { ok: true };
});

function cleanSites(list) {
  return [...new Set((Array.isArray(list) ? list : String(list || '').split(/[\s,;]+/))
    .map((u) => String(u).trim().replace(/\/+$/, ''))
    .filter((u) => /^https:\/\/[a-z0-9-]+(-my)?\.sharepoint\.(com|us|de|cn)(\/.*)?$/i.test(u) || (isDemo && /^https:\/\//.test(u))))];
}

/* ---------------- menu & updates ---------------- */
const MENU = {
  nl: { about: 'Over', hide: 'Verberg', hideOthers: 'Verberg andere', showAll: 'Toon alles', quit: 'Stop', file: 'Bestand', edit: 'Wijzig', undo: 'Herstel', redo: 'Opnieuw', cut: 'Knip', copy: 'Kopieer', paste: 'Plak', selectAll: 'Selecteer alles', window: 'Venster', minimize: 'Minimaliseer', close: 'Sluit venster', help: 'Help', reload: 'Herlaad' },
  en: { about: 'About', hide: 'Hide', hideOthers: 'Hide Others', showAll: 'Show All', quit: 'Quit', file: 'File', edit: 'Edit', undo: 'Undo', redo: 'Redo', cut: 'Cut', copy: 'Copy', paste: 'Paste', selectAll: 'Select All', window: 'Window', minimize: 'Minimize', close: 'Close Window', help: 'Help', reload: 'Reload' },
  de: { about: 'Über', hide: '%s ausblenden', hideOthers: 'Andere ausblenden', showAll: 'Alle einblenden', quit: '%s beenden', file: 'Datei', edit: 'Bearbeiten', undo: 'Widerrufen', redo: 'Wiederholen', cut: 'Ausschneiden', copy: 'Kopieren', paste: 'Einsetzen', selectAll: 'Alles auswählen', window: 'Fenster', minimize: 'Minimieren', close: 'Fenster schließen', help: 'Hilfe', reload: 'Neu laden' },
};

const UPD = {
  nl: { menu: 'Zoek naar updates…', available: 'Versie {v} is beschikbaar', current: 'Je hebt versie {c}.', install: 'Installeren', later: 'Later', notes: 'Wat is er nieuw', latest: 'Je hebt de nieuwste versie ({c}).', failed: 'Zoeken naar updates is mislukt.', installFailed: 'De update is niet geïnstalleerd.', manual: 'Het programma kan zichzelf hier niet bijwerken. De downloadpagina wordt geopend.', notPackaged: 'Bijwerken werkt alleen in de geïnstalleerde app.', noChecksum: 'Bij deze release staat geen controlegetal; de update wordt niet geïnstalleerd.', badChecksum: 'Het gedownloade bestand klopt niet met het controlegetal; de update wordt niet geïnstalleerd.', busy: 'Wacht tot de huidige actie klaar is of stop die eerst.', detail: 'De app downloadt de nieuwe versie, controleert het SHA-256-controlegetal, vervangt de huidige app (er blijft geen oude versie achter) en start opnieuw. Mag de app zijn eigen map niet aanpassen, dan vraagt macOS één keer om een beheerderswachtwoord.' },
  en: { menu: 'Check for Updates…', available: 'Version {v} is available', current: 'You have version {c}.', install: 'Install', later: 'Later', notes: 'What’s new', latest: 'You have the latest version ({c}).', failed: 'Checking for updates failed.', installFailed: 'The update was not installed.', manual: 'The app cannot update itself here. The download page will open.', notPackaged: 'Updating only works in the installed app.', noChecksum: 'This release has no checksum; the update is not installed.', badChecksum: 'The downloaded file does not match its checksum; the update is not installed.', busy: 'Wait for the current action to finish, or stop it first.', detail: 'The app downloads the new version, checks its SHA-256 checksum, replaces the current app (no old copy is left behind) and restarts. If the app may not change its own folder, macOS asks once for an administrator password.' },
  de: { menu: 'Nach Updates suchen…', available: 'Version {v} ist verfügbar', current: 'Du hast Version {c}.', install: 'Installieren', later: 'Später', notes: 'Neuigkeiten', latest: 'Du hast die neueste Version ({c}).', failed: 'Die Suche nach Updates ist fehlgeschlagen.', installFailed: 'Das Update wurde nicht installiert.', manual: 'Die App kann sich hier nicht selbst aktualisieren. Die Downloadseite wird geöffnet.', notPackaged: 'Aktualisieren geht nur in der installierten App.', noChecksum: 'Diese Version hat keine Prüfsumme; das Update wird nicht installiert.', badChecksum: 'Die heruntergeladene Datei passt nicht zur Prüfsumme; das Update wird nicht installiert.', busy: 'Warte, bis die aktuelle Aktion fertig ist, oder beende sie.', detail: 'Die App lädt die neue Version herunter, prüft die SHA-256-Prüfsumme, ersetzt die aktuelle App (es bleibt keine alte Version zurück) und startet neu. Darf die App ihren eigenen Ordner nicht ändern, fragt macOS einmal nach einem Administratorpasswort.' },
};
let pendingUpdate = null;
let installing = false;
const u = (k, p = {}) => String((UPD[lang] || UPD.en)[k]).replace(/\{(\w)\}/g, (_, x) => (x in p ? p[x] : ''));

async function checkForUpdates(manual) {
  let info;
  try {
    info = await updater.checkLatest(app.getVersion());
  } catch (err) {
    if (manual && win) dialog.showMessageBox(win, { type: 'warning', message: u('failed'), detail: String(err.message || err) });
    send('update:checked', { ok: false });
    return;
  }
  if (info.available) {
    pendingUpdate = info;
    send('update:available', { version: info.version });
    if (manual) promptUpdate();
  } else {
    send('update:checked', { ok: true, latest: true });
    if (manual && win) dialog.showMessageBox(win, { type: 'info', message: u('latest', { c: app.getVersion() }) });
  }
}

async function promptUpdate() {
  const info = pendingUpdate;
  if (!info || !win || installing) return;
  const notes = (info.notes || '').replace(/\*\*/g, '').trim();
  const { response } = await dialog.showMessageBox(win, {
    type: 'info',
    message: u('available', { v: info.version }),
    detail: `${u('current', { c: app.getVersion() })}\n\n${notes ? notes.slice(0, 1500) + '\n\n' : ''}${u('detail')}`,
    buttons: [u('install'), u('later'), u('notes')],
    defaultId: 0,
    cancelId: 1,
  });
  if (response === 2) { shell.openExternal(info.page); return; }
  if (response !== 0) return;
  if (op) { dialog.showMessageBox(win, { type: 'warning', message: u('busy') }); return; }
  installing = true;
  try {
    const res = await updater.downloadAndInstall(info, {
      userAgent: `JohnnyBravoSPCost/${app.getVersion()}`,
      onStage: (stage) => send('update:progress', { stage }),
      onProgress: (done, total) => send('update:progress', { stage: 'download', done, total }),
    });
    if (res.ok && res.relaunch) { quitting = true; app.relaunch(); app.exit(0); return; }
    if (res.ok) { quitting = true; app.quit(); return; }
    await dialog.showMessageBox(win, { type: 'info', message: u('manual') });
    shell.openExternal(info.page);
  } catch (err) {
    if (err.code === 'install_cancelled') { send('update:progress', { stage: 'failed' }); return; }
    const key = { not_packaged: 'notPackaged', no_checksum: 'noChecksum', bad_checksum: 'badChecksum' }[err.code];
    send('update:progress', { stage: 'failed' });
    dialog.showMessageBox(win, { type: 'warning', message: u('installFailed'), detail: key ? u(key) : String(err.message || err) });
  } finally {
    installing = false;
  }
}

ipcMain.handle('update:prompt', async () => { promptUpdate(); return { ok: true }; });
ipcMain.handle('update:check', async () => { checkForUpdates(true); return { ok: true }; });

function buildMenu() {
  const m = MENU[lang] || MENU.en;
  const name = app.getName();
  const withName = (label) => (label.includes('%s') ? label.replace('%s', name) : `${label} ${name}`);
  const updItem = { label: (UPD[lang] || UPD.en).menu, click: () => checkForUpdates(true) };
  const template = isMac
    ? [
        { label: name, submenu: [{ role: 'about', label: withName(m.about) }, updItem, { type: 'separator' }, { role: 'hide', label: withName(m.hide) }, { role: 'hideOthers', label: m.hideOthers }, { role: 'unhide', label: m.showAll }, { type: 'separator' }, { label: withName(m.quit), accelerator: 'Cmd+Q', click: () => { quitting = true; app.quit(); } }] },
        { label: m.edit, submenu: [{ role: 'undo', label: m.undo }, { role: 'redo', label: m.redo }, { type: 'separator' }, { role: 'cut', label: m.cut }, { role: 'copy', label: m.copy }, { role: 'paste', label: m.paste }, { role: 'selectAll', label: m.selectAll }] },
        { label: m.window, submenu: [{ role: 'minimize', label: m.minimize }, { role: 'close', label: m.close }] },
      ]
    : [
        { label: m.file, submenu: [{ label: withName(m.quit), click: () => { quitting = true; app.quit(); } }] },
        { label: m.edit, submenu: [{ role: 'undo', label: m.undo }, { role: 'redo', label: m.redo }, { type: 'separator' }, { role: 'cut', label: m.cut }, { role: 'copy', label: m.copy }, { role: 'paste', label: m.paste }, { role: 'selectAll', label: m.selectAll }] },
        { label: m.help, submenu: [updItem, { role: 'about', label: withName(m.about) }] },
      ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

ipcMain.handle('lang:set', async (_e, next) => {
  lang = ['nl', 'en', 'de'].includes(next) ? next : 'en';
  buildMenu();
  updateTray();
  return { ok: true };
});

/* ---------------- start ---------------- */

app.on('second-instance', showWindow);

/**
 * Version 1.1.0 was called "stack42 SharePoint Cost Management" (other settings folder). If that
 * folder holds newer settings than ours, take them over once.
 */
function migrateOldSettings() {
  try {
    const oldDir = path.join(app.getPath('appData'), 'stack42 SharePoint Cost Management');
    const newDir = app.getPath('userData');
    const marker = path.join(newDir, 'migrated-from-stack42');
    const oldSettings = path.join(oldDir, 'settings.json');
    const newSettings = path.join(newDir, 'settings.json');
    if (!fs.existsSync(oldSettings) || fs.existsSync(marker)) return;
    fs.mkdirSync(newDir, { recursive: true });
    if (!fs.existsSync(newSettings) || fs.statSync(oldSettings).mtimeMs > fs.statSync(newSettings).mtimeMs) {
      for (const f of ['settings.json', 'history.json', 'alert-state.json']) {
        if (fs.existsSync(path.join(oldDir, f))) fs.copyFileSync(path.join(oldDir, f), path.join(newDir, f));
      }
    }
    fs.writeFileSync(marker, new Date().toISOString());
  } catch (err) { log('migrate: ' + err.message); }
}

app.whenReady().then(async () => {
  if (!process.env.JB_USERDATA) migrateOldSettings();
  store = new Store(app.getPath('userData'));
  Object.assign(transport, store.read('transport.json', {}) || {});
  authUser = new Auth({
    cacheFile: path.join(app.getPath('userData'), 'token-cache.bin'),
    protect,
    openBrowser: async (url) => { await shell.openExternal(url); },
    log,
  });
  authApp = new AppOnlyAuth({ log });
  auth = authUser;
  setupEngine();
  app.setAboutPanelOptions({ applicationName: APP_NAME, applicationVersion: app.getVersion(), copyright: 'Johnny Bravo' });

  // silently restore an earlier sign-in for the saved URL
  const s = settings();
  if (s.url && s.url !== 'demo') {
    try {
      const parsed = parseTenantUrl(s.url);
      useAuth(s, parsed);
      if (await auth.restore()) { tenant = parsed; setupEngine(); }
    } catch (err) { log('restore: ' + err.message); }
  }

  createWindow();
  buildMenu();
  updateTray();
  scheduleMonitor();
  if (updater.installKind()) {
    // remove copies left by earlier updates or the earlier app name
    setTimeout(() => {
      const gone = updater.cleanupLeftovers({ trash: (p) => shell.trashItem(p).catch(() => {}) });
      if (gone.length) log('removed leftovers: ' + gone.join(', '));
    }, 3000);
    setTimeout(() => checkForUpdates(false), 5000);
  }
  if (process.env.JB_SMOKE) { try { require('./smoke')(win); } catch (_) {} }
  app.on('activate', showWindow);
});

app.on('before-quit', () => { quitting = true; });
app.on('window-all-closed', () => {
  if (op) op.cancel.cancel();
  if (!backgroundWanted()) app.quit();
});
