'use strict';
/* global jb, I18N */
const $ = (id) => document.getElementById(id);

/* ======================= taal & opmaak ======================= */
const LANGS = ['nl', 'en', 'de'];
let lang = 'en';
let nfmt = new Intl.NumberFormat('en-GB');

function t(key, ...args) {
  const entry = I18N[lang][key] !== undefined ? I18N[lang][key] : I18N.en[key];
  if (typeof entry === 'function') return entry(...args);
  if (entry === undefined) return key;
  const p = args[0] || {};
  return entry.replace(/\{(\w+)\}/g, (_m, n) => (p[n] !== undefined ? String(p[n]) : ''));
}
const fmt = (n, d = 0) => new Intl.NumberFormat(I18N[lang].locale, { maximumFractionDigits: d, minimumFractionDigits: d }).format(n);

function bytes(n) {
  const units = ['B', 'KB', 'MB', 'GB', 'TB', 'PB'];
  let v = Number(n) || 0;
  let i = 0;
  while (Math.abs(v) >= 1024 && i < units.length - 1) { v /= 1024; i++; }
  const d = i === 0 ? 0 : Math.abs(v) < 10 ? 2 : Math.abs(v) < 100 ? 1 : 0;
  return `${fmt(v, d)} ${units[i]}`;
}
function money(n) {
  const cur = (state.settings && state.settings.cost.currency) || 'EUR';
  try { return new Intl.NumberFormat(I18N[lang].locale, { style: 'currency', currency: cur, maximumFractionDigits: n < 100 ? 2 : 0 }).format(n || 0); }
  catch (_) { return `${cur} ${fmt(n || 0, 2)}`; }
}
const pct = (p) => (p === null || p === undefined ? '–' : `${fmt(p, p < 10 ? 1 : 0)}%`);
function date(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  return Number.isNaN(d.getTime()) ? '' : d.toLocaleDateString(I18N[lang].locale, { day: '2-digit', month: 'short', year: 'numeric' });
}
const GB = 1024 ** 3;

function initialLanguage() {
  try { const s = localStorage.getItem('jb.language'); if (LANGS.includes(s)) return s; } catch (_) {}
  const sys = (navigator.languages || [navigator.language || 'en']).map((l) => String(l).slice(0, 2).toLowerCase());
  return sys.find((l) => LANGS.includes(l)) || 'en';
}

/* ======================= toestand ======================= */
const state = {
  settings: null,
  version: '',
  platform: '',
  auth: { signedIn: false },
  tenant: null,
  demo: false,
  inv: null,
  history: [],
  busy: null,
  phase: null,
  tab: 'overview',
  sel: new Set(), // site urls
  sortKey: 'usedBytes',
  sortDir: -1,
  scan: { entries: new Map(), summary: null, opts: null, ran: false },
  fileSel: new Set(),
  verSortKey: 'removeBytes',
  verSortDir: -1,
  libs: [], // [{ site, libraries, recycleBin, error }]
  libSel: new Set(), // "site|listId" (single libraries)
  siteVer: new Map(), // site url -> { libraries, recycleBin, error, loading }
  svSel: new Set(), // selected sites in the version table
  expanded: new Set(),
  svSortKey: 'usedBytes',
  svSortDir: -1,
  showUnnamed: false,
  status: { fn: () => t('ready'), error: false },
  urlError: null,
  updateVersion: null,
};

const el = {
  play: $('playBtn'), stop: $('stopBtn'), url: $('url'), urlHint: $('urlHint'), connect: $('connectBtn'),
  connChip: $('connChip'), connLabel: $('connLabel'), updChip: $('updChip'), updLabel: $('updLabel'), lang: $('lang'),
  status: $('status'), bar: $('progressBar'), progress: $('progress'),
  siteRows: $('siteRows'), siteEmpty: $('siteEmpty'), filter: $('filter'), onlyAlerts: $('onlyAlerts'), count: $('count'), selAll: $('selAll'),
  toCleanup: $('toCleanup'), exportSites: $('exportSites'),
  verRows: $('verRows'), verEmpty: $('verEmpty'), verAll: $('verAll'), libRows: $('libRows'), libEmpty: $('libEmpty'), libAll: $('libAll'),
  cleanSites: $('cleanSites'), keep: $('keep'), olderThan: $('olderThan'), cleanSummary: $('cleanSummary'),
  libBtn: $('libBtn'), scanBtn: $('scanBtn'), delBtn: $('delBtn'), exportScan: $('exportScan'), applyLimit: $('applyLimit'), newLimit: $('newLimit'), newMinor: $('newMinor'),
};

/* ======================= algemene weergave ======================= */
function setStatus(fn, isError) { state.status = { fn, error: Boolean(isError) }; renderStatus(); }
function renderStatus() { el.status.textContent = state.status.fn(); el.status.classList.toggle('error', state.status.error); }
function setProgress(f) {
  const p = f === null ? 0 : Math.max(0, Math.min(100, Math.round(f * 100)));
  el.bar.style.width = p + '%';
  el.progress.setAttribute('aria-valuenow', String(p));
}

function errorText(res) {
  if (!res) return t('err_unknown', { error: '' });
  const key = 'err_' + (res.code || 'unknown');
  const msg = res.error || '';
  if (/user_cancelled|access_denied|AADSTS65004|authentication_canceled/i.test(msg)) return t('err_cancelled_login');
  if (/AADSTS700016/i.test(msg)) return t('err_app_not_found');
  if (/AADSTS700027|AADSTS700024|AADSTS7000215|client assertion|key was not found/i.test(msg)) return t('err_cert_not_registered');
  if (/AADSTS50011|redirect/i.test(msg) && /AADSTS/.test(msg)) return t('err_redirect');
  if (/AADSTS65001|consent/i.test(msg)) return t('err_consent');
  return I18N.en[key] ? t(key, { error: msg }) : t('err_unknown', { error: msg });
}

const connected = () => Boolean(state.tenant && (state.auth.signedIn || state.demo));

function renderConn() {
  el.connChip.classList.toggle('ok', connected());
  el.connChip.classList.toggle('err', !connected() && Boolean(state.settings && state.settings.url));
  if (state.demo) el.connLabel.textContent = t('conn_demo');
  else if (connected()) el.connLabel.textContent = state.auth.appOnly ? `${t('auth_apponly')} · ${state.tenant}` : `${state.auth.username || state.auth.name} · ${state.tenant}`;
  else el.connLabel.textContent = t('conn_none');
  el.connect.textContent = connected() && !urlChanged() ? t('sign_out') : t('connect');
  el.play.disabled = Boolean(state.busy) || !connected();
  el.stop.disabled = !state.busy;
  el.connect.disabled = Boolean(state.busy);
  $('signOut').disabled = !connected();
  $('account').textContent = connected() ? t('signed_in_as', { name: state.auth.name || '', user: state.auth.username || '', tenant: state.tenant }) : '';
}

function urlChanged() {
  if (!connected()) return true;
  const v = el.url.value.trim().toLowerCase();
  if (!v) return false;
  if (state.demo) return v !== 'demo';
  const m = /^(?:https?:\/\/)?([a-z0-9-]+?)(?:-admin|-my)?\.sharepoint\./i.exec(v);
  return !m || m[1] !== state.tenant;
}

function renderUrlHint() {
  el.urlHint.textContent = state.urlError ? state.urlError() : t('url_hint');
  el.urlHint.classList.toggle('error', Boolean(state.urlError));
}

function renderUpdateChip() {
  el.updChip.hidden = !state.updateVersion;
  if (state.updateVersion) { el.updLabel.textContent = t('update_chip', { v: state.updateVersion }); el.updChip.title = t('update_title'); }
}

function setBusy(kind) {
  state.busy = kind;
  document.body.classList.toggle('busy', Boolean(kind));
  if (!kind) setProgress(0);
  renderConn();
  renderCleanControls();
}

function applyLanguage() {
  document.documentElement.lang = lang;
  nfmt = new Intl.NumberFormat(I18N[lang].locale);
  document.querySelectorAll('[data-i18n]').forEach((n) => (n.textContent = t(n.dataset.i18n)));
  document.querySelectorAll('[data-i18n-title]').forEach((n) => (n.title = t(n.dataset.i18nTitle)));
  document.querySelectorAll('[data-i18n-aria]').forEach((n) => n.setAttribute('aria-label', t(n.dataset.i18nAria)));
  document.querySelectorAll('[data-i18n-placeholder]').forEach((n) => (n.placeholder = t(n.dataset.i18nPlaceholder)));
  $('regSteps').innerHTML = '';
  for (const s of I18N[lang].reg_steps || I18N.en.reg_steps) {
    const li = document.createElement('li');
    // stappen bevatten alleen eigen tekst met `code`-markering
    s.split(/(`[^`]+`)/).forEach((part) => {
      if (/^`.*`$/.test(part)) { const c = document.createElement('code'); c.textContent = part.slice(1, -1); li.appendChild(c); }
      else li.appendChild(document.createTextNode(part));
    });
    $('regSteps').appendChild(li);
  }
  $('appSteps').innerHTML = '';
  for (const st of I18N[lang].app_steps || I18N.en.app_steps) {
    const li = document.createElement('li');
    st.split(/(`[^`]+`)/).forEach((part) => {
      if (/^`.*`$/.test(part)) { const c = document.createElement('code'); c.textContent = part.slice(1, -1); li.appendChild(c); }
      else li.appendChild(document.createTextNode(part));
    });
    $('appSteps').appendChild(li);
  }
  $('versionText').textContent = t('version_text', { v: state.version, p: state.platform === 'darwin' ? 'macOS' : state.platform === 'win32' ? 'Windows' : state.platform, a: state.arch || '' });
  el.lang.value = lang;
  document.querySelectorAll('.col-resize').forEach((h) => (h.title = t('resize_hint')));
  renderAll();
}

function setLanguage(next) {
  lang = LANGS.includes(next) ? next : 'en';
  try { localStorage.setItem('jb.language', lang); } catch (_) {}
  jb.setLanguage(lang);
  applyLanguage();
}

function renderAll() {
  renderConn();
  renderUrlHint();
  renderUpdateChip();
  renderStatus();
  renderOverview();
  renderSites();
  renderThresholds();
  renderCleanup();
  renderSettings();
}

/* ======================= tabbladen ======================= */
function showTab(name) {
  state.tab = name;
  document.querySelectorAll('input[name="tab"]').forEach((r) => (r.checked = r.value === name));
  document.querySelectorAll('main > .panel').forEach((p) => (p.hidden = p.id !== 'tab-' + name));
  if (name === 'cleanup') renderCleanControls();
}
document.querySelectorAll('input[name="tab"]').forEach((r) => r.addEventListener('change', () => showTab(r.value)));

/* ======================= verbinden ======================= */
async function connect() {
  const url = el.url.value.trim();
  state.urlError = null;
  renderUrlHint();
  if (connected() && !urlChanged()) { await signOut(); return; }
  if (!url) { state.urlError = () => t('err_url_empty'); renderUrlHint(); el.url.focus(); return; }
  const appOnly = state.settings.authMode === 'apponly';
  if (url.toLowerCase() !== 'demo' && appOnly && !state.cert) {
    showTab('settings');
    setStatus(() => t('err_no_certificate'), true);
    return;
  }
  if (url.toLowerCase() !== 'demo' && !appOnly && !(state.settings.clientId || '').trim()) {
    showTab('settings');
    $('clientId').focus();
    setStatus(() => t('err_no_client_id'), true);
    return;
  }
  setBusy('connect');
  setStatus(() => t('st_signing_in'));
  const res = await jb.connect({ url });
  setBusy(null);
  if (!res.ok) {
    if (/^url_/.test(res.code)) { state.urlError = () => errorText(res); renderUrlHint(); }
    if (res.code === 'no_client_id') showTab('settings');
    setStatus(() => errorText(res), true);
    return;
  }
  state.auth = res.auth;
  state.tenant = res.tenant;
  state.demo = Boolean(res.demo);
  if (res.siteUrl) el.cleanSites.value = res.siteUrl;
  state.inv = null;
  state.scan = { entries: new Map(), summary: null, opts: null, ran: false };
  state.siteVer = new Map(); state.svSel.clear(); state.libSel.clear(); state.expanded.clear();
  renderAll();
  refresh();
}

async function signOut() {
  await jb.signOut();
  state.auth = { signedIn: false };
  state.tenant = null;
  state.demo = false;
  state.inv = null;
  state.history = [];
  state.sel.clear();
  state.scan = { entries: new Map(), summary: null, opts: null, ran: false };
  state.siteVer = new Map(); state.svSel.clear(); state.libSel.clear(); state.expanded.clear();
  setStatus(() => t('st_signed_out'));
  renderAll();
}

async function refresh() {
  if (!connected()) return;
  const res = await jb.refresh();
  if (!res.ok) setStatus(() => errorText(res), true);
}

el.connect.addEventListener('click', connect);
el.url.addEventListener('keydown', (e) => { if (e.key === 'Enter') connect(); });
el.url.addEventListener('input', () => { state.urlError = null; renderUrlHint(); renderConn(); });
el.play.addEventListener('click', refresh);
el.stop.addEventListener('click', () => jb.stop());
el.connChip.addEventListener('click', () => (connected() ? refresh() : el.url.focus()));
el.updChip.addEventListener('click', () => jb.updatePrompt());
el.lang.addEventListener('change', () => setLanguage(el.lang.value));
$('diagCopy').addEventListener('click', () => state.inv && copyDiag(state.inv.diag));
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && state.busy && !$('modal').open) jb.stop(); });

/* ======================= overzicht ======================= */
const CATS = ['groups', 'teams', 'onedrive', 'sharepoint'];

function renderOverview() {
  const inv = state.inv;
  $('ovBody').hidden = !inv;
  $('ovEmpty').hidden = Boolean(inv);
  if (!inv) {
    $('ovEmpty').innerHTML = '';
    const p = document.createElement('p');
    const s = document.createElement('strong');
    s.textContent = connected() ? (state.busy === 'inventory' ? t('empty_loading') : t('empty_connected')) : t('empty_title');
    p.appendChild(s);
    p.appendChild(document.createTextNode(connected() ? t('empty_connected_sub') : t('empty_sub')));
    $('ovEmpty').appendChild(p);
    if (connected() && state.lastDiag && state.lastDiag.length && state.busy !== 'inventory') {
      const box = document.createElement('div');
      box.className = 'diagbox';
      const h = document.createElement('h3');
      h.textContent = t('diag_failed_title');
      const b = document.createElement('button');
      b.className = 'btn tiny'; b.type = 'button'; b.textContent = t('diag_copy');
      b.addEventListener('click', () => copyDiag(state.lastDiag));
      box.append(h, diagList(state.lastDiag), b);
      $('ovEmpty').appendChild(box);
    }
    return;
  }
  const c = inv.cost;
  const th = state.settings.thresholds.tenant;
  // pool
  if (c.poolTotalBytes) {
    $('poolValue').innerHTML = '';
    $('poolValue').append(bytes(c.poolUsedBytes), small(` ${t('of')} ${bytes(c.poolTotalBytes)}`));
    $('poolSub').textContent = t('pool_sub', { pct: pct(c.poolPct), free: bytes(Math.max(0, c.poolAvailableBytes)) });
  } else {
    $('poolValue').textContent = bytes(c.poolUsedBytes);
    $('poolSub').textContent = t('pool_unknown');
  }
  const meter = $('poolMeter');
  const lvl = c.poolPct === null ? 'ok' : c.poolPct >= th.critPct ? 'crit' : c.poolPct >= th.warnPct ? 'warn' : 'ok';
  meter.className = 'meter ' + lvl;
  meter.querySelector('i').style.width = Math.min(100, c.poolPct || 0) + '%';
  meter.querySelector('.mk.warn').style.left = th.warnPct + '%';
  meter.querySelector('.mk.crit').style.left = th.critPct + '%';
  meter.querySelector('.mk.warn').hidden = !(th.warnPct > 0);
  meter.querySelector('.mk.crit').hidden = !(th.critPct > 0);
  // kosten
  $('costValue').textContent = money(c.monthly);
  $('costValue').classList.toggle('error', c.overIncludedBytes > 0);
  $('costSub').textContent = c.overIncludedBytes > 0
    ? t('cost_sub_over', { over: bytes(c.overIncludedBytes), price: money(c.pricePerGB) })
    : c.includedBytes ? t('cost_sub_ok', { included: bytes(c.includedBytes) }) : t('cost_sub_unknown');
  // opschoonpotentieel
  const sum = state.scan.summary;
  if (sum && state.scan.ran) {
    $('cleanValue').textContent = bytes(sum.removeBytes);
    $('cleanSub').textContent = t('clean_sub', { n: fmt(sum.removeCount), money: money((sum.removeBytes / GB) * c.pricePerGB) });
  } else {
    $('cleanValue').textContent = '–';
    $('cleanSub').textContent = t('clean_sub_none');
  }
  // waarschuwingen
  const crit = inv.alerts.filter((a) => a.level === 'crit').length;
  const warn = inv.alerts.length - crit;
  $('alertValue').textContent = fmt(inv.alerts.length);
  $('alertValue').className = 'tile-value' + (crit ? ' error' : warn ? ' warn' : '');
  $('alertSub').textContent = t('alert_sub', { crit: fmt(crit), warn: fmt(warn) });

  // categorieën
  const cats = $('cats');
  cats.innerHTML = '';
  const total = inv.totals.allBytes || 1;
  for (const k of CATS) {
    const v = inv.totals.byCat[k];
    const nAlerts = inv.alerts.filter((a) => a.category === k).length;
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'cat';
    b.innerHTML = `<span class="sw ${k}"></span><span class="name"></span><span class="val"></span><span class="sub"></span>`;
    b.querySelector('.name').textContent = t('cat_' + k) + (k === 'onedrive' ? ` · ${t('not_in_pool')}` : '');
    b.querySelector('.val').textContent = bytes(v.usedBytes);
    const sub = b.querySelector('.sub');
    sub.textContent = t('cat_sub', { n: fmt(v.count), share: pct((v.usedBytes / total) * 100) });
    if (nAlerts) { const s = document.createElement('span'); s.className = 'bad'; s.textContent = ` · ${t('n_alerts', nAlerts, fmt)}`; sub.appendChild(s); }
    b.addEventListener('click', () => { setCatFilter(k); showTab('storage'); });
    cats.appendChild(b);
  }
  const stack = $('stack');
  stack.innerHTML = '';
  for (const k of CATS) {
    const v = inv.totals.byCat[k].usedBytes;
    if (!v) continue;
    const s = document.createElement('div');
    s.className = 'seg ' + k;
    s.style.flex = String(v / total);
    s.title = `${t('cat_' + k)}: ${bytes(v)}`;
    stack.appendChild(s);
  }

  // grootste sites
  const top = inv.sites.filter((x) => !x.unnamed).sort((a, b) => b.usedBytes - a.usedBytes).slice(0, 10);
  const max = top.length ? top[0].usedBytes || 1 : 1;
  const tb = $('topRows');
  tb.innerHTML = '';
  for (const s of top) {
    const tr = document.createElement('tr');
    tr.innerHTML = '<td><span class="tag"></span> <span class="tt"></span></td><td class="bar"><div class="pbar"><i></i></div></td><td class="n"></td>';
    tr.querySelector('.tag').className = 'tag ' + s.category;
    tr.querySelector('.tag').textContent = t('cat_' + s.category);
    tr.querySelector('.tt').textContent = siteName(s);
    tr.title = s.concealed ? '' : s.url;
    const bar = tr.querySelector('.pbar i');
    bar.style.width = (s.usedBytes / max) * 100 + '%';
    bar.className = 'seg ' + s.category;
    tr.querySelector('.n').textContent = bytes(s.usedBytes);
    tr.addEventListener('click', () => { el.filter.value = s.url; setCatFilter('all'); showTab('storage'); renderSites(); });
    tb.appendChild(tr);
  }

  // waarschuwingen
  const ul = $('alertList');
  ul.innerHTML = '';
  if (!inv.alerts.length) {
    const li = document.createElement('li');
    li.className = 'none';
    li.textContent = t('no_alerts');
    ul.appendChild(li);
  }
  for (const a of inv.alerts.slice(0, 100)) {
    const li = document.createElement('li');
    li.innerHTML = '<span class="dot"></span><span class="t"></span><span class="d"></span>';
    li.querySelector('.dot').classList.add(a.level);
    li.querySelector('.t').textContent = a.kind === 'pool' ? t('pool_title') : siteName(a);
    li.querySelector('.t').title = a.url || '';
    li.querySelector('.d').textContent = `${bytes(a.usedBytes)}${a.pct !== null && a.pct !== undefined ? ' · ' + pct(a.pct) : ''}`;
    ul.appendChild(li);
  }

  const unnamed = inv.sites.filter((x) => x.unnamed);
  if (unnamed.length) {
    const tr = document.createElement('tr');
    tr.className = 'unnamed-row';
    const c = document.createElement('td');
    c.colSpan = 3;
    c.textContent = t('unnamed_line', { n: fmt(unnamed.length), size: bytes(unnamed.reduce((sum, x) => sum + x.usedBytes, 0)) });
    tr.appendChild(c);
    tr.addEventListener('click', () => { state.showUnnamed = true; $('showUnnamed').checked = true; setCatFilter('all'); showTab('storage'); });
    tb.appendChild(tr);
  }
  // banner: why names are missing and how to get them
  const banner = $('nameBanner');
  banner.hidden = inv.adminAccess;
  if (!banner.hidden) {
    const adm = (inv.diag || []).find((d) => d.id === 'admin_sites');
    banner.querySelector('.b-title').textContent = t('banner_title', { n: fmt(unnamed.length) });
    const verdict = inv.verdict;
    banner.querySelector('.b-text').textContent = verdict ? t('banner_' + verdict) : adm && (adm.status === 401 || adm.status === 403) ? t('banner_403') : t('banner_other', { error: (adm && adm.message) || '' });
  }
  renderTrend();
  $('diagList').replaceWith(Object.assign(diagList(inv.diag), { id: 'diagList' }));
  $('diagCard').hidden = !(inv.diag && inv.diag.length);
  const notes = [];
  if (!inv.adminAccess) notes.push(t('note_no_admin'));
  if (inv.notes.some((n) => n.what === 'reports_concealed')) notes.push(t('note_concealed'));
  if (inv.notes.some((n) => n.what === 'groups')) notes.push(t('note_no_groups'));
  notes.push(t('note_updated', { when: new Date(inv.at).toLocaleString(I18N[lang].locale) }));
  $('notes').textContent = notes.join(' ');
}

/** Name to show: sites from reports with concealed names only have a short code. */
function siteName(x) { return x.unnamed ? t(x.category === 'onedrive' ? 'concealed_onedrive' : 'concealed_site', { id: String(x.title || '').replace(/^#/, '') }) : x.title; }

function diagList(diag) {
  const ul = document.createElement('ul');
  ul.className = 'diag';
  const hasToken = (diag || []).some((x) => x.id === 'token' && x.info);
  for (const d of diag || []) {
    if (d.id === 'probe' || d.id === 'probe_before') {
      const li = document.createElement('li');
      li.className = d.ok ? 'ok' : 'bad';
      li.innerHTML = '<span class="ic"></span><span class="n"></span><span class="m"></span>';
      li.querySelector('.ic').textContent = d.ok ? '✓' : '✕';
      li.querySelector('.n').textContent = t(d.id === 'probe' ? 'diag_probe' : 'diag_probe_before');
      const lines = (d.results || []).map((r) => `${r.name}: ${r.status ? 'HTTP ' + r.status : r.error || '?'}${r.diagnostics ? ' [' + r.diagnostics + ']' : ''}${r.body && r.status !== 200 ? ' ' + r.body.replace(/\s+/g, ' ').slice(0, 80) : ''}`);
      li.querySelector('.m').textContent = (d.message || lines.join('  ·  ')) + (d.adapted ? '  →  ' + t('probe_adapted', { way: d.adapted }) : '');
      ul.appendChild(li);
      continue;
    }
    const li = document.createElement('li');
    li.className = d.ok ? 'ok' : 'bad';
    li.innerHTML = '<span class="ic"></span><span class="n"></span><span class="m"></span>';
    li.querySelector('.ic').textContent = d.ok ? '✓' : '✕';
    li.querySelector('.n').textContent = t('diag_' + d.id);
    if (d.id === 'token') {
      const i = d.info;
      li.className = d.verdict && d.verdict !== 'denied' ? 'bad' : 'ok';
      li.querySelector('.ic').textContent = li.className === 'bad' ? '✕' : 'ℹ';
      li.querySelector('.m').textContent = !i ? (d.message || '–') : t('token_line', {
        scopes: (i.appOnly ? i.roles : i.scopes).join(', ') || '–',
        roles: i.adminRoles === null ? t('token_roles_unknown') : i.adminRoles.join(', ') || t('token_no_role'),
        device: i.deviceId ? t('yes') : t('no'),
        user: i.upn || (i.appOnly ? 'app-only' + (i.appName ? ' (' + i.appName + ')' : '') : '–'),
      }) + (d.verdict ? ' — ' + t('verdict_' + d.verdict) : '');
      ul.appendChild(li);
      continue;
    }
    li.querySelector('.m').textContent = d.ok
      ? t('diag_count', { n: fmt(d.count || 0) })
      : `${d.status ? 'HTTP ' + d.status + ' · ' : ''}${d.message || ''}${(d.status === 401 || d.status === 403) && !hasToken && !/^\s*403 forbidden/i.test(d.message || '') ? ' — ' + t('diag_hint_' + (d.id.startsWith('admin') || d.id === 'quota' ? 'admin' : d.id.startsWith('report') ? 'reports' : 'graph')) : ''}`;
    ul.appendChild(li);
  }
  return ul;
}

function copyDiag(diag) {
  const text = JSON.stringify({ app: state.version, platform: state.platform, tenant: state.tenant, account: state.auth.username, at: new Date().toISOString(), sources: diag }, null, 2);
  navigator.clipboard.writeText(text).then(() => setStatus(() => t('diag_copied')), () => setStatus(() => t('diag_copy_failed'), true));
}

function small(text) { const s = document.createElement('small'); s.textContent = text; return s; }

function renderTrend() {
  const box = $('trend');
  box.innerHTML = '';
  const h = state.history || [];
  if (h.length < 2) {
    const d = document.createElement('div');
    d.className = 'none';
    d.textContent = t('trend_none');
    box.appendChild(d);
    return;
  }
  const W = 1000; const H = 150; const L = 64; const R = 10; const T = 10; const B = 22;
  const xs = h.map((p) => new Date(p.day).getTime());
  const x0 = Math.min(...xs); const x1 = Math.max(...xs);
  const cap = Math.max(...h.map((p) => p.poolTotalBytes || 0));
  const ymax = Math.max(cap, ...h.map((p) => p.poolUsedBytes)) * 1.08 || 1;
  const X = (v) => L + ((v - x0) / (x1 - x0 || 1)) * (W - L - R);
  const Y = (v) => T + (1 - v / ymax) * (H - T - B);
  const pts = h.map((p) => `${X(new Date(p.day).getTime()).toFixed(1)},${Y(p.poolUsedBytes).toFixed(1)}`);
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.setAttribute('viewBox', `0 0 ${W} ${H}`);
  svg.setAttribute('preserveAspectRatio', 'none');
  const mk = (tag, attrs, text) => { const n = document.createElementNS(ns, tag); for (const [k, v] of Object.entries(attrs)) n.setAttribute(k, v); if (text) n.textContent = text; svg.appendChild(n); return n; };
  for (let i = 0; i <= 3; i++) {
    const v = (ymax / 3) * i;
    mk('line', { x1: L, x2: W - R, y1: Y(v), y2: Y(v), class: 'grid' });
    mk('text', { x: L - 8, y: Y(v) + 3, 'text-anchor': 'end', class: 'axis' }, bytes(v));
  }
  mk('path', { d: `M${X(x0)},${Y(0)} L${pts.join(' L')} L${X(x1)},${Y(0)} Z`, class: 'area' });
  mk('polyline', { points: pts.join(' '), class: 'line' });
  if (cap) mk('line', { x1: L, x2: W - R, y1: Y(cap), y2: Y(cap), class: 'cap' });
  mk('text', { x: L, y: H - 4, class: 'axis' }, date(h[0].day));
  mk('text', { x: W - R, y: H - 4, 'text-anchor': 'end', class: 'axis' }, date(h[h.length - 1].day));
  box.appendChild(svg);
}

/* ======================= opslagtabel ======================= */
function catFilter() { return document.querySelector('input[name="cat"]:checked').value; }
function setCatFilter(v) { document.querySelectorAll('input[name="cat"]').forEach((r) => (r.checked = r.value === v)); renderSites(); }
document.querySelectorAll('input[name="cat"]').forEach((r) => r.addEventListener('change', renderSites));
el.filter.addEventListener('input', renderSites);
el.onlyAlerts.addEventListener('change', renderSites);
$('showUnnamed').addEventListener('change', () => { state.showUnnamed = $('showUnnamed').checked; renderSites(); });

const LV = { ok: 0, warn: 1, crit: 2 };
function visibleSites() {
  if (!state.inv) return [];
  const q = el.filter.value.trim().toLowerCase();
  const cat = catFilter();
  let list = state.inv.sites;
  if (!state.showUnnamed) list = list.filter((s) => !s.unnamed);
  if (cat !== 'all') list = list.filter((s) => s.category === cat);
  if (el.onlyAlerts.checked) list = list.filter((s) => s.level !== 'ok');
  if (q) list = list.filter((s) => [siteName(s), s.concealed ? '' : s.url, s.owner, t('cat_' + s.category)].join(' ').toLowerCase().includes(q));
  const k = state.sortKey; const dir = state.sortDir;
  const val = (s) => (k === 'level' ? LV[s.level] : k === 'category' ? t('cat_' + s.category) : k === 'pct' ? (s.pct === null ? -1 : s.pct) : s[k]);
  return [...list].sort((a, b) => {
    const va = val(a); const vb = val(b);
    if ((va === null || va === undefined || va === '') && vb) return 1;
    if ((vb === null || vb === undefined || vb === '') && va) return -1;
    const c = typeof va === 'number' && typeof vb === 'number' ? va - vb : String(va || '').localeCompare(String(vb || ''), lang, { numeric: true });
    return c * dir || b.usedBytes - a.usedBytes;
  });
}

function td(cls, text, title) {
  const c = document.createElement('td');
  if (cls) c.className = cls;
  if (text !== undefined && text !== null) c.textContent = text;
  if (title) c.title = title;
  return c;
}

function siteThresholdText(s) {
  const o = state.settings.thresholds.sites[s.url.toLowerCase()];
  if (!o || (!o.warnGB && !o.critGB)) return null;
  return `${o.warnGB ? fmt(o.warnGB) : '–'} / ${o.critGB ? fmt(o.critGB) : '–'} GB`;
}

function renderSites() {
  const list = visibleSites();
  const frag = document.createDocumentFragment();
  for (const s of list) {
    const tr = document.createElement('tr');
    if (state.sel.has(s.url)) tr.classList.add('selected');
    const sel = td('c-sel');
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = state.sel.has(s.url);
    cb.setAttribute('aria-label', siteName(s));
    cb.disabled = Boolean(s.concealed);
    cb.addEventListener('change', () => { cb.checked ? state.sel.add(s.url) : state.sel.delete(s.url); tr.classList.toggle('selected', cb.checked); renderSelInfo(); });
    sel.appendChild(cb);
    tr.appendChild(sel);
    const lv = td('c-lvl');
    const dot = document.createElement('span');
    dot.className = 'dot ' + s.level;
    dot.title = t('level_' + s.level);
    lv.appendChild(dot);
    tr.appendChild(lv);
    const ct = td('c-cat');
    const tag = document.createElement('span');
    tag.className = 'tag ' + s.category;
    tag.textContent = t('cat_' + s.category);
    ct.appendChild(tag);
    tr.appendChild(ct);
    tr.appendChild(td('c-title', siteName(s), siteName(s)));
    const u = td('c-url', null, s.concealed ? t('concealed_url') : s.url);
    if (s.concealed) {
      const m = document.createElement('span');
      m.className = 'muted';
      m.textContent = '—';
      u.appendChild(m);
    } else {
      const a = document.createElement('a');
      a.textContent = s.url.replace(/^https:\/\//, '');
      a.addEventListener('click', () => jb.openUrl(s.url));
      u.appendChild(a);
    }
    tr.appendChild(u);
    tr.appendChild(td('c-owner', s.owner, s.owner));
    tr.appendChild(td('c-num', bytes(s.usedBytes)));
    tr.appendChild(td('c-num', s.quotaBytes ? bytes(s.quotaBytes) : '–'));
    const pc = td('c-pct');
    const wrap = document.createElement('div');
    wrap.className = 'pctcell';
    wrap.innerHTML = '<div class="pbar"><i></i></div><span></span>';
    wrap.querySelector('i').style.width = Math.min(100, s.pct || 0) + '%';
    wrap.querySelector('i').className = s.level;
    wrap.querySelector('span').textContent = pct(s.pct);
    pc.appendChild(wrap);
    tr.appendChild(pc);
    tr.appendChild(td('c-num', money(s.monthly)));
    tr.appendChild(td('c-date', date(s.lastActivity)));
    const thc = td('c-th');
    const b = document.createElement('button');
    const txt = siteThresholdText(s);
    b.className = 'thbtn' + (txt ? ' set' : '');
    b.textContent = txt || t('set_threshold');
    b.addEventListener('click', () => editSiteThreshold(s.url, siteName(s)));
    thc.appendChild(b);
    tr.appendChild(thc);
    frag.appendChild(tr);
  }
  const hiddenUnnamed = !state.showUnnamed && state.inv ? state.inv.sites.filter((x) => x.unnamed && (catFilter() === 'all' || x.category === catFilter())) : [];
  if (hiddenUnnamed.length) {
    const tr = document.createElement('tr');
    tr.className = 'unnamed-row';
    const c = document.createElement('td');
    c.colSpan = 12;
    c.textContent = t('unnamed_hidden', { n: fmt(hiddenUnnamed.length), size: bytes(hiddenUnnamed.reduce((sum, x) => sum + x.usedBytes, 0)) });
    tr.appendChild(c);
    tr.addEventListener('click', () => { state.showUnnamed = true; $('showUnnamed').checked = true; renderSites(); });
    frag.appendChild(tr);
  }
  el.siteRows.replaceChildren(frag);
  el.siteEmpty.hidden = list.length > 0;
  el.siteEmpty.innerHTML = '';
  if (!list.length) {
    const p = document.createElement('p');
    const s = document.createElement('strong');
    s.textContent = state.inv ? t('no_match') : connected() ? t('empty_connected') : t('empty_title');
    p.append(s, document.createTextNode(state.inv ? '' : connected() ? t('empty_connected_sub') : t('empty_sub')));
    el.siteEmpty.appendChild(p);
  }
  document.querySelectorAll('#siteTable th.sortable').forEach((th) => {
    if (th.dataset.key === state.sortKey) th.setAttribute('aria-sort', state.sortDir === 1 ? 'ascending' : 'descending');
    else th.removeAttribute('aria-sort');
  });
  el.count.textContent = state.inv ? t('count_sites', { shown: fmt(list.length), total: fmt(state.inv.sites.length), size: bytes(list.reduce((x, s) => x + s.usedBytes, 0)) }) : '';
  el.selAll.checked = list.some((s) => !s.concealed) && list.filter((s) => !s.concealed).every((s) => state.sel.has(s.url));
  el.exportSites.disabled = !state.inv;
  renderSelInfo();
}

function renderSelInfo() {
  el.toCleanup.disabled = state.sel.size === 0;
  el.toCleanup.textContent = state.sel.size ? t('to_cleanup_n', { n: fmt(state.sel.size) }) : t('to_cleanup');
}

el.selAll.addEventListener('change', () => {
  for (const s of visibleSites()) if (!s.concealed) el.selAll.checked ? state.sel.add(s.url) : state.sel.delete(s.url);
  renderSites();
});
document.querySelectorAll('#siteTable th.sortable button').forEach((b) => b.addEventListener('click', () => {
  const k = b.parentElement.dataset.key;
  if (state.sortKey === k) state.sortDir *= -1;
  else { state.sortKey = k; state.sortDir = ['title', 'url', 'owner', 'category'].includes(k) ? 1 : -1; }
  renderSites();
}));
el.toCleanup.addEventListener('click', () => {
  el.cleanSites.value = [...state.sel].join(', ');
  showTab('cleanup');
  renderCleanControls();
});
el.exportSites.addEventListener('click', () => {
  const cols = [
    { label: t('col_status'), value: (s) => t('level_' + s.level) },
    { label: t('col_type'), value: (s) => t('cat_' + s.category) },
    { label: t('col_title'), value: (s) => siteName(s) },
    { label: t('col_url'), value: (s) => (s.concealed ? '' : s.url) },
    { label: t('col_owner'), value: 'owner' },
    { label: t('col_used') + ' (GB)', value: (s) => (s.usedBytes / GB).toFixed(3) },
    { label: t('col_quota') + ' (GB)', value: (s) => (s.quotaBytes ? (s.quotaBytes / GB).toFixed(3) : '') },
    { label: t('col_pct'), value: (s) => (s.pct === null ? '' : s.pct.toFixed(1)) },
    { label: `${t('col_cost')} (${state.settings.cost.currency})`, value: (s) => s.monthly.toFixed(2) },
    { label: t('col_activity'), value: (s) => (s.lastActivity || '').slice(0, 10) },
    { label: 'Template', value: 'template' },
  ];
  exportCsv(`sharepoint-storage-${state.tenant}-${today()}.csv`, cols, visibleSites());
});

/* ======================= drempels ======================= */
let saveTimer = null;
function saveSettingsSoon() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(saveSettings, 350);
}
async function saveSettings() {
  const res = await jb.saveSettings(state.settings);
  if (res.ok) {
    state.settings = res.settings;
    if (res.inventory) state.inv = res.inventory;
    renderOverview();
    renderSites();
  }
}
const numVal = (input, min = 0, max = Infinity) => { const v = parseFloat(input.value); return Number.isFinite(v) ? Math.min(max, Math.max(min, v)) : 0; };

function bindNum(id, get, set, min, max) {
  const n = $(id);
  n.addEventListener('change', () => { set(numVal(n, min, max)); n.value = get(); saveSettingsSoon(); });
}

function renderThresholds() {
  const s = state.settings;
  if (!s) return;
  const th = s.thresholds;
  $('thPoolWarn').value = th.tenant.warnPct;
  $('thPoolCrit').value = th.tenant.critPct;
  const body = $('thTypes');
  body.innerHTML = '';
  for (const k of CATS) {
    const tr = document.createElement('tr');
    const l = document.createElement('td');
    l.className = 'lbl';
    const tag = document.createElement('span');
    tag.className = 'tag ' + k;
    tag.textContent = t('cat_' + k);
    l.appendChild(tag);
    tr.appendChild(l);
    for (const f of ['warnPct', 'critPct', 'warnGB', 'critGB']) {
      const c = document.createElement('td');
      const i = document.createElement('input');
      i.type = 'number'; i.className = 'num'; i.min = '0'; i.step = '1';
      if (/Pct/.test(f)) i.max = '100';
      i.value = th.categories[k][f];
      i.setAttribute('aria-label', `${t('cat_' + k)} ${t(f.replace('Pct', '_pct').replace('GB', '_gb').replace('warn', 'warn').replace('crit', 'crit'))}`);
      i.addEventListener('change', () => { th.categories[k][f] = numVal(i, 0, /Pct/.test(f) ? 100 : 1e9); i.value = th.categories[k][f]; saveSettingsSoon(); });
      c.appendChild(i);
      tr.appendChild(c);
    }
    body.appendChild(tr);
  }
  const sb = $('thSites');
  sb.innerHTML = '';
  const entries = Object.entries(th.sites);
  if (!entries.length) {
    const tr = document.createElement('tr');
    const c = document.createElement('td');
    c.colSpan = 4; c.className = 'muted'; c.textContent = t('th_sites_none');
    tr.appendChild(c);
    sb.appendChild(tr);
  }
  for (const [url, o] of entries) {
    const tr = document.createElement('tr');
    const u = document.createElement('td');
    u.className = 'mono'; u.textContent = url;
    tr.appendChild(u);
    for (const f of ['warnGB', 'critGB']) {
      const c = document.createElement('td');
      const i = document.createElement('input');
      i.type = 'number'; i.className = 'num'; i.min = '0'; i.value = o[f] || 0;
      i.addEventListener('change', () => { o[f] = numVal(i, 0, 1e9); saveSettingsSoon(); });
      c.appendChild(i);
      tr.appendChild(c);
    }
    const c = document.createElement('td');
    const b = document.createElement('button');
    b.className = 'btn tiny'; b.type = 'button'; b.textContent = t('remove');
    b.addEventListener('click', () => { delete th.sites[url]; renderThresholds(); saveSettingsSoon(); });
    c.appendChild(b);
    tr.appendChild(c);
    sb.appendChild(tr);
  }
  const m = s.monitor;
  $('monInterval').value = String(m.intervalMinutes);
  if ($('monInterval').value !== String(m.intervalMinutes)) $('monInterval').value = '0';
  $('monBackground').checked = m.background;
  $('monLogin').checked = m.startAtLogin;
  const a = s.alerts;
  $('alDesktop').checked = a.desktop;
  $('alEmail').checked = a.email;
  $('alEmailTo').value = a.emailTo;
  $('alEmailTo').disabled = !a.email;
  $('alWebhook').checked = a.webhook;
  $('alWebhookUrl').value = a.webhookUrl;
  $('alWebhookUrl').disabled = !a.webhook;
  $('alRenotify').value = a.renotifyHours;
}

bindNum('thPoolWarn', () => state.settings.thresholds.tenant.warnPct, (v) => (state.settings.thresholds.tenant.warnPct = v), 0, 100);
bindNum('thPoolCrit', () => state.settings.thresholds.tenant.critPct, (v) => (state.settings.thresholds.tenant.critPct = v), 0, 100);
bindNum('alRenotify', () => state.settings.alerts.renotifyHours, (v) => (state.settings.alerts.renotifyHours = Math.round(v)), 0, 8760);
$('monInterval').addEventListener('change', () => { state.settings.monitor.intervalMinutes = parseInt($('monInterval').value, 10) || 0; saveSettingsSoon(); });
$('monBackground').addEventListener('change', () => { state.settings.monitor.background = $('monBackground').checked; saveSettingsSoon(); });
$('monLogin').addEventListener('change', () => { state.settings.monitor.startAtLogin = $('monLogin').checked; saveSettingsSoon(); });
$('alDesktop').addEventListener('change', () => { state.settings.alerts.desktop = $('alDesktop').checked; saveSettingsSoon(); });
$('alEmail').addEventListener('change', () => { state.settings.alerts.email = $('alEmail').checked; renderThresholds(); saveSettingsSoon(); });
$('alEmailTo').addEventListener('change', () => { state.settings.alerts.emailTo = $('alEmailTo').value.trim(); saveSettingsSoon(); });
$('alWebhook').addEventListener('change', () => { state.settings.alerts.webhook = $('alWebhook').checked; renderThresholds(); saveSettingsSoon(); });
$('alWebhookUrl').addEventListener('change', () => { state.settings.alerts.webhookUrl = $('alWebhookUrl').value.trim(); saveSettingsSoon(); });
$('thAdd').addEventListener('click', () => {
  const url = $('thNewUrl').value.trim().replace(/\/+$/, '').toLowerCase();
  if (!/^https:\/\//.test(url)) { $('thNewUrl').focus(); return; }
  state.settings.thresholds.sites[url] = { warnGB: numVal($('thNewWarn')), critGB: numVal($('thNewCrit')) };
  $('thNewUrl').value = ''; $('thNewWarn').value = ''; $('thNewCrit').value = '';
  renderThresholds();
  saveSettingsSoon();
});
$('alTest').addEventListener('click', async () => {
  await saveSettings();
  setStatus(() => t('st_test_sending'));
  const res = await jb.testAlert();
  if (!res.ok) { setStatus(() => errorText(res), true); return; }
  const parts = Object.entries(res.results || {}).map(([k, v]) => `${t('ch_' + k)}: ${v.ok ? t('ok') : v.error}`);
  const failed = Object.values(res.results || {}).some((v) => !v.ok);
  setStatus(() => (parts.length ? parts.join(' · ') : t('st_test_none')), failed);
});

async function editSiteThreshold(url, title) {
  const key = url.toLowerCase();
  const cur = state.settings.thresholds.sites[key] || { warnGB: 0, critGB: 0 };
  const res = await modal({
    title: t('th_edit_title', { title }),
    text: t('th_edit_text'),
    fields: [{ id: 'warnGB', label: t('warn_gb'), value: cur.warnGB }, { id: 'critGB', label: t('crit_gb'), value: cur.critGB }],
    ok: t('save'),
  });
  if (!res) return;
  const w = Math.max(0, parseFloat(res.warnGB) || 0);
  const c = Math.max(0, parseFloat(res.critGB) || 0);
  if (!w && !c) delete state.settings.thresholds.sites[key];
  else state.settings.thresholds.sites[key] = { warnGB: w, critGB: c };
  renderThresholds();
  await saveSettings();
}

/* ======================= opschonen ======================= */
function subTab() { return document.querySelector('input[name="sub"]:checked').value; }
document.querySelectorAll('input[name="sub"]').forEach((r) => r.addEventListener('change', renderCleanup));
function mode() { return document.querySelector('input[name="mode"]:checked').value; }
function cleanSiteList() { return [...new Set(el.cleanSites.value.split(/[\s,;]+/).map((s) => s.trim().replace(/\/+$/, '')).filter((s) => /^https:\/\//i.test(s)))]; }

function renderCleanControls() {
  const busy = Boolean(state.busy);
  const ok = connected();
  const hasSites = cleanSiteList().length > 0;
  // only blocked while busy or not connected; an empty site field gives a message on click
  el.libBtn.disabled = busy || !ok;
  el.scanBtn.disabled = busy || !ok;
  el.libBtn.title = el.scanBtn.title = hasSites ? '' : t('err_no_sites');
  const selectedRemovable = [...state.fileSel].map((k) => state.scan.entries.get(k)).filter((e) => e && e.removeCount > 0);
  el.delBtn.disabled = busy || !selectedRemovable.length;
  el.delBtn.textContent = selectedRemovable.length
    ? t('delete_n', { n: fmt(selectedRemovable.reduce((s, e) => s + e.removeCount, 0)), size: bytes(selectedRemovable.reduce((s, e) => s + e.removeBytes, 0)) })
    : t('delete_selected');
  el.exportScan.disabled = busy || state.scan.entries.size === 0;
  el.applyLimit.disabled = busy || (state.svSel.size === 0 && state.libSel.size === 0);
  el.cleanSites.disabled = busy;
  el.keep.disabled = busy;
  el.olderThan.disabled = busy;
}

function renderCleanup() {
  if (!state.settings) return;
  const sub = subTab();
  $('verWrap').hidden = sub !== 'versions';
  $('libWrap').hidden = sub !== 'libraries';
  if (!el.keep.value) el.keep.value = state.settings.cleanup.keep;
  if (!el.olderThan.value) el.olderThan.value = state.settings.cleanup.olderThanDays;
  document.querySelectorAll('input[name="mode"]').forEach((r) => { if (!r.dataset.touched) r.checked = r.value === state.settings.cleanup.mode; });
  renderVersions();
  renderLibraries();
  renderCleanControls();
}

function visibleEntries() {
  const k = state.verSortKey; const dir = state.verSortDir;
  return [...state.scan.entries.values()].sort((a, b) => {
    const va = a[k]; const vb = b[k];
    const c = typeof va === 'number' ? va - vb : String(va || '').localeCompare(String(vb || ''), lang, { numeric: true });
    return c * dir || b.removeBytes - a.removeBytes;
  });
}

function renderVersions() {
  const list = visibleEntries();
  const frag = document.createDocumentFragment();
  const LIMIT = 3000;
  for (const e of list.slice(0, LIMIT)) {
    const tr = document.createElement('tr');
    if (state.fileSel.has(e.key)) tr.classList.add('selected');
    const sel = td('c-sel');
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = state.fileSel.has(e.key);
    cb.disabled = !e.removeCount;
    cb.addEventListener('change', () => { cb.checked ? state.fileSel.add(e.key) : state.fileSel.delete(e.key); tr.classList.toggle('selected', cb.checked); renderCleanControls(); });
    sel.appendChild(cb);
    tr.appendChild(sel);
    tr.appendChild(td('c-lib', e.library, e.site));
    const f = td('c-file', null, e.path);
    const b = document.createElement('b');
    b.textContent = e.name;
    f.append(b, document.createTextNode(e.path.slice(0, e.path.length - e.name.length)));
    tr.appendChild(f);
    tr.appendChild(td('c-num', bytes(e.size)));
    tr.appendChild(td('c-num', fmt(e.versionCount)));
    tr.appendChild(td('c-num', bytes(e.versionBytes)));
    tr.appendChild(td('c-num', fmt(e.removeCount), (e.removeLabels || []).join(', ')));
    tr.appendChild(td('c-num', e.removeBytes ? bytes(e.removeBytes) : '–'));
    const note = td('c-note');
    if (e.error) { note.className += ' err-text'; note.textContent = e.error; note.title = e.error; }
    else if (e.checkedOutTo) { note.textContent = t('checked_out', { who: e.checkedOutTo }); }
    tr.appendChild(note);
    frag.appendChild(tr);
  }
  el.verRows.replaceChildren(frag);
  el.verEmpty.hidden = list.length > 0;
  el.verEmpty.innerHTML = '';
  if (!list.length) {
    const p = document.createElement('p');
    const s = document.createElement('strong');
    s.textContent = state.scan.ran ? t('scan_nothing') : t('scan_empty');
    p.append(s, document.createTextNode(state.scan.ran ? '' : t('scan_empty_sub')));
    el.verEmpty.appendChild(p);
  }
  document.querySelectorAll('#verTable th.sortable').forEach((th) => {
    if (th.dataset.key === state.verSortKey) th.setAttribute('aria-sort', state.verSortDir === 1 ? 'ascending' : 'descending');
    else th.removeAttribute('aria-sort');
  });
  el.verAll.checked = list.length > 0 && list.filter((e) => e.removeCount).every((e) => state.fileSel.has(e.key));
  const sum = state.scan.summary;
  el.cleanSummary.textContent = sum
    ? t('scan_summary', { files: fmt(sum.files), versions: fmt(sum.versions), vsize: bytes(sum.versionBytes), remove: fmt(sum.removeCount), rsize: bytes(sum.removeBytes), money: money((sum.removeBytes / GB) * state.settings.cost.pricePerGB) }) + (list.length > LIMIT ? ` · ${t('shown_first', { n: fmt(LIMIT) })}` : '')
    : '';
}

function recomputeSummary() {
  let files = 0; let versions = 0; let versionBytes = 0; let removeCount = 0; let removeBytes = 0;
  for (const e of state.scan.entries.values()) { files++; versions += e.versionCount; versionBytes += e.versionBytes; removeCount += e.removeCount; removeBytes += e.removeBytes; }
  state.scan.summary = { files, versions, versionBytes, removeCount, removeBytes };
}

document.querySelectorAll('#verTable th.sortable button').forEach((b) => b.addEventListener('click', () => {
  const k = b.parentElement.dataset.key;
  if (state.verSortKey === k) state.verSortDir *= -1;
  else { state.verSortKey = k; state.verSortDir = ['library', 'path'].includes(k) ? 1 : -1; }
  renderVersions();
}));
el.verAll.addEventListener('change', () => {
  for (const e of state.scan.entries.values()) if (e.removeCount) el.verAll.checked ? state.fileSel.add(e.key) : state.fileSel.delete(e.key);
  renderVersions();
  renderCleanControls();
});
['input', 'change', 'paste', 'keyup'].forEach((ev) => el.cleanSites.addEventListener(ev, () => setTimeout(renderCleanControls, 0)));
document.querySelectorAll('input[name="mode"]').forEach((r) => r.addEventListener('change', () => { document.querySelectorAll('input[name="mode"]').forEach((x) => (x.dataset.touched = '1')); }));

let replanTimer = null;
function onKeepChange() {
  const keep = Math.max(1, Math.floor(numVal(el.keep, 1, 50000)) || 1);
  el.keep.value = keep;
  const older = Math.max(0, Math.floor(numVal(el.olderThan, 0, 36500)));
  el.olderThan.value = older;
  if (!state.scan.ran) return;
  clearTimeout(replanTimer);
  replanTimer = setTimeout(async () => {
    const res = await jb.replan({ keep, olderThanDays: older });
    if (res.ok) {
      state.scan.entries = new Map(res.entries.map((e) => [e.key, e]));
      for (const k of [...state.fileSel]) { const e = state.scan.entries.get(k); if (!e || !e.removeCount) state.fileSel.delete(k); }
      recomputeSummary();
      renderVersions();
      renderOverview();
      renderCleanControls();
    }
  }, 250);
}
el.keep.addEventListener('change', onKeepChange);
el.olderThan.addEventListener('change', onKeepChange);

function needSites() {
  const sites = cleanSiteList();
  if (!sites.length) { setStatus(() => t('err_no_sites'), true); el.cleanSites.focus(); }
  return sites;
}

el.scanBtn.addEventListener('click', async () => {
  const sites = needSites();
  if (!sites.length) return;
  onKeepChange();
  const keep = parseInt(el.keep.value, 10) || 10;
  const olderThanDays = parseInt(el.olderThan.value, 10) || 0;
  const libraries = {};
  for (const k of state.libSel) { const [site, id] = k.split('|'); (libraries[site] = libraries[site] || []).push(id); }
  state.scan = { entries: new Map(), summary: null, opts: { keep, olderThanDays }, ran: false };
  state.fileSel.clear();
  document.querySelector('input[name="sub"][value="versions"]').checked = true;
  renderCleanup();
  setStatus(() => t('st_scan_start'));
  running.scan = true;
  const res = await jb.scan({ sites, keep, olderThanDays, libraries: Object.keys(libraries).length ? libraries : null });
  running.scan = false;
  state.scan.ran = true;
  if (res.entries) state.scan.entries = new Map(res.entries.map((e) => [e.key, e]));
  recomputeSummary();
  if (!res.ok) setStatus(() => (res.code === 'cancelled' ? t('st_scan_stopped') : errorText(res)), res.code !== 'cancelled');
  else {
    const errs = res.errors || [];
    setStatus(() => t('st_scan_done', { files: fmt(res.filesSeen), checked: fmt(res.filesChecked), remove: fmt(res.removeCount), size: bytes(res.removeBytes) }) + (errs.length ? ` · ${t('scan_errors', { n: fmt(errs.length), first: errs[0].error })}` : ''), errs.length > 0);
    // standaard: alles wat weg kan selecteren
    for (const e of state.scan.entries.values()) if (e.removeCount) state.fileSel.add(e.key);
  }
  renderCleanup();
  renderOverview();
});

el.delBtn.addEventListener('click', async () => {
  const sel = [...state.fileSel].map((k) => state.scan.entries.get(k)).filter((e) => e && e.removeCount);
  if (!sel.length) return;
  const n = sel.reduce((s, e) => s + e.removeCount, 0);
  const size = sel.reduce((s, e) => s + e.removeBytes, 0);
  const m = mode();
  const word = t('confirm_word');
  const res = await modal({
    title: t('del_title', { n: fmt(n), files: fmt(sel.length) }),
    text: m === 'delete' ? t('del_text_delete', { size: bytes(size) }) : t('del_text_recycle', { size: bytes(size) }),
    warn: m === 'delete',
    fields: m === 'delete' ? [{ id: 'confirm', label: t('type_to_confirm', { word }), value: '', text: true }] : [],
    ok: m === 'delete' ? t('delete_permanently') : t('to_recycle'),
    danger: true,
    validate: (v) => m !== 'delete' || String(v.confirm || '').trim().toLowerCase() === word.toLowerCase(),
  });
  if (!res) return;
  setStatus(() => t('st_deleting', { n: fmt(n) }));
  running.delete = true;
  const out = await jb.deleteVersions({ keys: sel.map((e) => e.key), mode: m });
  running.delete = false;
  if (out.entries) state.scan.entries = new Map(out.entries.map((e) => [e.key, e]));
  for (const k of [...state.fileSel]) { const e = state.scan.entries.get(k); if (!e || !e.removeCount) state.fileSel.delete(k); }
  recomputeSummary();
  if (!out.ok) setStatus(() => (out.code === 'cancelled' ? t('st_delete_stopped') : errorText(out)), out.code !== 'cancelled');
  else {
    const msg = t(out.mode === 'delete' ? 'st_deleted' : 'st_recycled', { n: fmt(out.done - out.failed), size: bytes(out.freed) });
    setStatus(() => msg + (out.failed ? ` · ${t('st_delete_failed', { n: fmt(out.failed), first: (out.errors[0] || {}).error || '' })}` : ''), out.failed > 0);
  }
  renderCleanup();
  renderOverview();
});

el.exportScan.addEventListener('click', () => {
  const cols = [
    { label: t('col_site'), value: 'site' },
    { label: t('col_library'), value: 'library' },
    { label: t('col_file'), value: 'path' },
    { label: t('col_size') + ' (MB)', value: (e) => (e.size / 1048576).toFixed(2) },
    { label: t('col_versions'), value: 'versionCount' },
    { label: t('col_version_size') + ' (MB)', value: (e) => (e.versionBytes / 1048576).toFixed(2) },
    { label: t('col_remove'), value: 'removeCount' },
    { label: t('col_freed') + ' (MB)', value: (e) => (e.removeBytes / 1048576).toFixed(2) },
    { label: t('col_note'), value: (e) => e.error || (e.checkedOutTo ? t('checked_out', { who: e.checkedOutTo }) : '') },
  ];
  exportCsv(`sharepoint-versions-${state.tenant}-${today()}.csv`, cols, visibleEntries());
});

/* ---------- sites en versie-instellingen ---------- */
// Every site with a URL from the inventory, with its version settings once loaded.
// Selecting sites here fills the site field, so "Scan versions" works on them too.

function svSites() {
  if (!state.inv) return [];
  const q = $('svFilter').value.trim().toLowerCase();
  const cat = document.querySelector('input[name="svcat"]:checked').value;
  let list = state.inv.sites.filter((x) => !x.concealed);
  if (cat !== 'all') list = list.filter((x) => x.category === cat);
  if (q) list = list.filter((x) => [x.title, x.url, x.owner].join(' ').toLowerCase().includes(q));
  const k = state.svSortKey; const dir = state.svSortDir;
  const val = (x) => {
    const v = svInfo(x.url);
    if (k === 'title') return x.title || '';
    if (k === 'category') return t('cat_' + x.category);
    if (k === 'usedBytes') return x.usedBytes;
    return v ? v[k] : null;
  };
  return [...list].sort((a2, b2) => {
    const va = val(a2); const vb = val(b2);
    if ((va === null || va === undefined) && vb !== null && vb !== undefined) return 1;
    if ((vb === null || vb === undefined) && va !== null && va !== undefined) return -1;
    const c = typeof va === 'number' && typeof vb === 'number' ? va - vb : String(va || '').localeCompare(String(vb || ''), lang, { numeric: true });
    return c * dir || b2.usedBytes - a2.usedBytes;
  });
}

/** Summary of one site's libraries: count, versioning on/off/mixed, limit range, version overhead, recycle bin. */
function svInfo(url) {
  const r = state.siteVer.get(url);
  if (!r || !r.libraries) return null;
  const libs = r.libraries;
  const on = libs.filter((l) => l.versioning);
  const lims = on.map((l) => l.majorLimit).filter((n) => n > 0);
  const minors = on.filter((l) => l.minor).map((l) => l.minorLimit);
  return {
    libCount: libs.length,
    versioning: !libs.length ? '' : on.length === libs.length ? 'on' : on.length ? 'mixed' : 'off',
    minLimit: lims.length ? Math.min(...lims) : null,
    maxLimit: lims.length ? Math.max(...lims) : null,
    minorLimit: minors.length ? Math.max(...minors) : null,
    overhead: libs.reduce((sum, l) => sum + (l.metrics ? Math.max(0, l.metrics.totalBytes - l.metrics.streamBytes) : 0), 0),
    binBytes: r.recycleBin ? r.recycleBin.firstBytes + r.recycleBin.secondBytes : null,
  };
}

function syncSitesField() {
  if (state.svSel.size) el.cleanSites.value = [...state.svSel].join(', ');
  renderCleanControls();
}

function svToggle(url, on) {
  if (on) state.svSel.add(url); else state.svSel.delete(url);
  syncSitesField();
}

function libCells(tr, l) {
  tr.appendChild(td('c-num', fmt(l.metrics ? l.metrics.fileCount : l.itemCount)));
  tr.appendChild(td('c-vb', l.versioning ? (l.minor ? t('major_minor') : t('major_only')) : t('off')));
  tr.appendChild(td('c-num', l.versioning ? fmt(l.majorLimit) : '–'));
  tr.appendChild(td('c-num', l.versioning && l.minor ? fmt(l.minorLimit) : '–'));
  tr.appendChild(td('c-num', l.metrics ? bytes(Math.max(0, l.metrics.totalBytes - l.metrics.streamBytes)) : '–', t('overhead_title')));
}

function renderLibraries() {
  const list = svSites();
  const frag = document.createDocumentFragment();
  const LIMIT = 2000;
  for (const x of list.slice(0, LIMIT)) {
    const r = state.siteVer.get(x.url);
    const v = svInfo(x.url);
    const open = state.expanded.has(x.url);
    const tr = document.createElement('tr');
    if (state.svSel.has(x.url)) tr.classList.add('selected');
    const sel = td('c-sel');
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = state.svSel.has(x.url);
    cb.setAttribute('aria-label', x.title);
    cb.addEventListener('change', () => { svToggle(x.url, cb.checked); tr.classList.toggle('selected', cb.checked); el.libAll.checked = false; });
    sel.appendChild(cb);
    tr.appendChild(sel);
    const name = td('c-title', null, x.url);
    const tw = document.createElement('button');
    tw.type = 'button';
    tw.className = 'twisty' + (open ? ' open' : '');
    tw.textContent = '▸';
    tw.disabled = !(r && r.libraries && r.libraries.length);
    tw.setAttribute('aria-label', t('show_libraries'));
    tw.setAttribute('aria-expanded', String(open));
    tw.addEventListener('click', () => { open ? state.expanded.delete(x.url) : state.expanded.add(x.url); renderLibraries(); });
    const nm = document.createElement('span');
    nm.textContent = x.title;
    const u = document.createElement('a');
    u.className = 'sub-url';
    u.textContent = x.url.replace(/^https:\/\//, '');
    u.addEventListener('click', () => jb.openUrl(x.url));
    const wrap = document.createElement('div');
    wrap.className = 'namecell';
    const txt = document.createElement('div');
    txt.append(nm, u);
    wrap.append(tw, txt);
    name.appendChild(wrap);
    tr.appendChild(name);
    const ct = td('c-cat');
    const tag = document.createElement('span');
    tag.className = 'tag ' + x.category;
    tag.textContent = t('cat_' + x.category);
    ct.appendChild(tag);
    tr.appendChild(ct);
    tr.appendChild(td('c-num', bytes(x.usedBytes)));
    if (r && r.loading) {
      const c = td('muted', t('sv_loading'));
      c.colSpan = 6;
      tr.appendChild(c);
    } else if (r && r.error) {
      // a bare "403 FORBIDDEN" on one site means: this account has no access to that site collection
      const bare = r.status === 403 && /^\s*403 forbidden\s*$/i.test(r.error || '');
      const gone = r.status === 404 && /^\s*404 file not found\s*$/i.test(r.error || '');
      const why = bare ? t(x.category === 'onedrive' ? 'site_403_onedrive' : 'site_403') : gone ? t(x.category === 'onedrive' ? 'site_404_onedrive' : 'site_404') : r.error;
      const c = td('err-text', `${r.status ? 'HTTP ' + r.status + ' · ' : ''}${why}`, r.error);
      c.colSpan = 6;
      tr.appendChild(c);
    } else if (!v) {
      const c = td('muted', t('sv_not_loaded'));
      c.colSpan = 6;
      tr.appendChild(c);
    } else {
      tr.appendChild(td('c-num', fmt(v.libCount)));
      tr.appendChild(td('c-vb', v.versioning ? t('vs_' + v.versioning) : '–'));
      tr.appendChild(td('c-num', v.maxLimit === null ? '–' : v.minLimit === v.maxLimit ? fmt(v.maxLimit) : `${fmt(v.minLimit)}–${fmt(v.maxLimit)}`));
      tr.appendChild(td('c-num', v.minorLimit === null ? '–' : fmt(v.minorLimit)));
      tr.appendChild(td('c-num', bytes(v.overhead), t('overhead_title')));
      const bc = td('c-bin');
      if (v.binBytes !== null) {
        const sp = document.createElement('span');
        sp.textContent = bytes(v.binBytes) + (r.recycleBin.truncated ? '+' : '');
        bc.appendChild(sp);
        if (v.binBytes > 0) {
          const b = document.createElement('button');
          b.type = 'button';
          b.className = 'btn tiny';
          b.textContent = t('bin_empty');
          b.disabled = Boolean(state.busy);
          b.addEventListener('click', () => emptyBin(x.url));
          bc.appendChild(b);
        }
      } else bc.textContent = '–';
      tr.appendChild(bc);
    }
    frag.appendChild(tr);
    if (open && r && r.libraries) {
      for (const l of r.libraries) {
        const key = `${x.url}|${l.id}`;
        const lr = document.createElement('tr');
        lr.className = 'child' + (state.libSel.has(key) ? ' selected' : '');
        const lsel = td('c-sel');
        const lcb = document.createElement('input');
        lcb.type = 'checkbox';
        lcb.checked = state.libSel.has(key);
        lcb.setAttribute('aria-label', l.title);
        lcb.addEventListener('change', () => { lcb.checked ? state.libSel.add(key) : state.libSel.delete(key); lr.classList.toggle('selected', lcb.checked); renderCleanControls(); });
        lsel.appendChild(lcb);
        lr.appendChild(lsel);
        const ln = td('c-title child-name', l.title, l.url);
        ln.colSpan = 3;
        lr.appendChild(ln);
        libCells(lr, l);
        lr.appendChild(td('c-bin'));
        frag.appendChild(lr);
      }
    }
  }
  el.libRows.replaceChildren(frag);
  el.libEmpty.innerHTML = '';
  el.libEmpty.hidden = list.length > 0;
  if (!list.length) {
    const p = document.createElement('p');
    const st = document.createElement('strong');
    st.textContent = state.inv ? t('no_match') : t('libs_empty');
    p.append(st, document.createTextNode(state.inv ? '' : t('libs_empty_sub')));
    el.libEmpty.appendChild(p);
  }
  const loaded = list.filter((x) => svInfo(x.url)).length;
  const hidden = state.inv ? state.inv.sites.filter((x) => x.concealed).length : 0;
  $('svCount').textContent = state.inv
    ? t('sv_count', { shown: fmt(list.length), loaded: fmt(loaded), sel: fmt(state.svSel.size) }) + (hidden ? ` · ${t('sv_hidden', { n: fmt(hidden) })}` : '') + (list.length > LIMIT ? ` · ${t('shown_first', { n: fmt(LIMIT) })}` : '')
    : '';
  el.libAll.checked = list.length > 0 && list.every((x) => state.svSel.has(x.url));
  document.querySelectorAll('#libTable th.sortable').forEach((th) => {
    if (th.dataset.key === state.svSortKey) th.setAttribute('aria-sort', state.svSortDir === 1 ? 'ascending' : 'descending');
    else th.removeAttribute('aria-sort');
  });
  renderCleanControls();
}

$('svFilter').addEventListener('input', renderLibraries);
document.querySelectorAll('input[name="svcat"]').forEach((r) => r.addEventListener('change', renderLibraries));
document.querySelectorAll('#libTable th.sortable button').forEach((b) => b.addEventListener('click', () => {
  const k = b.parentElement.dataset.key;
  if (state.svSortKey === k) state.svSortDir *= -1;
  else { state.svSortKey = k; state.svSortDir = ['title', 'category', 'versioning'].includes(k) ? 1 : -1; }
  renderLibraries();
}));
el.libAll.addEventListener('change', () => {
  for (const x of svSites()) el.libAll.checked ? state.svSel.add(x.url) : state.svSel.delete(x.url);
  syncSitesField();
  renderLibraries();
});

/** Which sites "Load version settings" works on: selection, else the site field, else all shown. */
async function sitesToLoad() {
  if (state.svSel.size) return [...state.svSel];
  const typed = cleanSiteList();
  if (typed.length) return typed;
  const all = svSites().map((x) => x.url);
  if (all.length > 25) {
    const ok = await modal({ title: t('sv_load_all_title', { n: fmt(all.length) }), text: t('sv_load_all_text'), ok: t('sv_load_all_ok') });
    if (!ok) return [];
  }
  return all;
}

el.libBtn.addEventListener('click', async () => {
  if (!state.inv) { setStatus(() => t('err_no_inventory'), true); return; }
  document.querySelector('input[name="sub"][value="libraries"]').checked = true;
  renderCleanup();
  const sites = await sitesToLoad();
  if (!sites.length) return;
  await loadVersionSettings(sites);
});

async function loadVersionSettings(sites) {
  for (const u of sites) state.siteVer.set(u, { loading: true });
  renderLibraries();
  setStatus(() => t('st_libs_loading'));
  running.libs = true;
  const res = await jb.loadLibraries(sites);
  running.libs = false;
  for (const u of sites) { const r = state.siteVer.get(u); if (r && r.loading) state.siteVer.delete(u); }
  if (res.results) for (const r of res.results) state.siteVer.set(r.site, r);
  if (!res.ok) { setStatus(() => (res.code === 'cancelled' ? t('st_stopped') : errorText(res)), res.code !== 'cancelled'); renderLibraries(); return false; }
  const n = res.results.reduce((sum, r) => sum + (r.libraries ? r.libraries.length : 0), 0);
  const errs = res.results.filter((r) => r.error);
  setStatus(() => t('st_libs_done', { n: fmt(n), sites: fmt(res.results.length) }) + (errs.length ? ` · ${t('sv_errors', { n: fmt(errs.length), first: errs[0].error })}` : ''), errs.length > 0);
  renderLibraries();
  return true;
}

el.applyLimit.addEventListener('click', async () => {
  const limit = Math.max(1, Math.floor(numVal(el.newLimit, 1, 50000)));
  el.newLimit.value = limit;
  // sites that are selected but not loaded yet: load them first
  const notLoaded = [...state.svSel].filter((u) => !svInfo(u));
  if (notLoaded.length && !(await loadVersionSettings(notLoaded))) return;
  const targets = [];
  const seen = new Set();
  const add = (site, listId) => { const k = `${site}|${listId}`; if (!seen.has(k)) { seen.add(k); targets.push({ site, listId }); } };
  for (const u of state.svSel) for (const l of (state.siteVer.get(u) || {}).libraries || []) add(u, l.id);
  for (const k of state.libSel) { const [site, id] = k.split('|'); add(site, id); }
  if (!targets.length) { setStatus(() => t('sv_nothing_selected'), true); return; }
  const siteCount = new Set(targets.map((x) => x.site)).size;
  const ok = await modal({
    title: t('limit_title_sites', { n: fmt(targets.length), sites: fmt(siteCount) }),
    text: t('limit_text', { limit: fmt(limit) }) + (limit < 100 ? ' ' + t('limit_low') : ''),
    warn: limit < 100,
    ok: t('apply'),
  });
  if (!ok) return;
  const minor = el.newMinor.checked ? Math.min(limit, 500) : null;
  const res = await jb.setLimits({ targets, enable: true, majorLimit: limit, minorLimit: minor });
  if (!res.ok) { setStatus(() => errorText(res), true); return; }
  const failed = res.results.filter((r) => !r.ok);
  for (const r of res.results) {
    if (!r.ok) continue;
    const lib = ((state.siteVer.get(r.site) || {}).libraries || []).find((l) => l.id === r.listId);
    if (lib) { lib.versioning = true; lib.majorLimit = limit; if (minor !== null && lib.minor) lib.minorLimit = minor; }
  }
  setStatus(() => t('st_limit_done', { n: fmt(res.results.length - failed.length) }) + (failed.length ? ` · ${t('st_limit_failed', { n: fmt(failed.length), first: failed[0].error })}` : ''), failed.length > 0);
  renderLibraries();
});

async function emptyBin(site) {
  const r = state.siteVer.get(site);
  const b = r && r.recycleBin;
  if (!b) return;
  const ok = await modal({
    title: t('bin_title'),
    text: t('bin_text', { site, size: bytes(b.firstBytes + b.secondBytes), n: fmt(b.firstCount + b.secondCount) }),
    warn: true,
    ok: t('bin_empty'),
    danger: true,
  });
  if (!ok) return;
  const res = await jb.emptyBin(site);
  if (!res.ok) { setStatus(() => errorText(res), true); return; }
  r.recycleBin = res.recycleBin || { firstBytes: 0, secondBytes: 0, firstCount: 0, secondCount: 0 };
  setStatus(() => t('st_bin_done', { size: bytes(b.firstBytes + b.secondBytes) }));
  renderLibraries();
}

/* ======================= instellingen ======================= */
function renderCert() {
  const box = $('certInfo');
  box.innerHTML = '';
  const c = state.cert;
  if (!c) { box.textContent = t('cert_none'); $('certExport').disabled = true; return; }
  $('certExport').disabled = false;
  const days = Math.round((new Date(c.validTo).getTime() - Date.now()) / 86400000);
  const line = (label, value, cls) => {
    const d = document.createElement('div');
    d.append(document.createTextNode(label + ': '));
    const v = document.createElement('code');
    v.textContent = value;
    if (cls) v.className = cls;
    d.appendChild(v);
    box.appendChild(d);
  };
  line(t('cert_subject'), c.subject);
  line(t('cert_thumb'), c.thumbprintSha1);
  line(t('cert_valid_to'), `${date(c.validTo)} (${t('cert_days', { n: fmt(days) })})`, days < 30 ? 'warn' : '');
}

function renderSettings() {
  const s = state.settings;
  if (!s) return;
  const appOnly = s.authMode === 'apponly';
  document.querySelectorAll('input[name="authmode"]').forEach((r) => (r.checked = r.value === (appOnly ? 'apponly' : 'delegated')));
  $('delegatedBox').hidden = appOnly;
  $('appOnlyBox').hidden = !appOnly;
  $('clientIdField').hidden = appOnly;
  if (document.activeElement !== $('appClientId')) $('appClientId').value = s.appClientId || '';
  if (document.activeElement !== $('alEmailFrom')) $('alEmailFrom').value = s.alerts.emailFrom || '';
  renderCert();
  if (document.activeElement !== $('clientId')) $('clientId').value = s.clientId;
  if (document.activeElement !== $('tenantId')) $('tenantId').value = s.tenantId;
  $('price').value = s.cost.pricePerGB;
  $('currency').value = s.cost.currency;
  $('licenses').value = s.cost.licenses;
  $('poolOverride').value = s.cost.poolOverrideGB;
  $('odPrice').value = s.cost.oneDrivePricePerGB;
}
$('clientId').addEventListener('change', () => { state.settings.clientId = $('clientId').value.trim(); saveSettingsSoon(); });
document.querySelectorAll('input[name="authmode"]').forEach((r) => r.addEventListener('change', () => { state.settings.authMode = r.value; renderSettings(); saveSettingsSoon(); }));
$('appClientId').addEventListener('change', () => { state.settings.appClientId = $('appClientId').value.trim(); saveSettingsSoon(); });
$('alEmailFrom').addEventListener('change', () => { state.settings.alerts.emailFrom = $('alEmailFrom').value.trim(); saveSettingsSoon(); });
$('certGen').addEventListener('click', async () => {
  if (state.cert) {
    const ok = await modal({ title: t('cert_replace_title'), text: t('cert_replace_text'), ok: t('cert_generate'), warn: true });
    if (!ok) return;
  }
  const res = await jb.certGenerate();
  if (!res.ok) { setStatus(() => errorText(res), true); return; }
  state.cert = res.cert;
  renderCert();
  setStatus(() => t('st_cert_created'));
});
$('certExport').addEventListener('click', async () => {
  const res = await jb.certExport();
  if (res.ok) setStatus(() => t('st_exported', { path: res.path }));
});
$('certImport').addEventListener('click', async () => {
  const res = await jb.certImport({ password: $('certPw').value });
  $('certPw').value = '';
  if (!res.ok) { if (res.code !== 'cancelled') setStatus(() => t('err_pfx', { error: res.error || res.code }), true); return; }
  state.cert = res.cert;
  renderCert();
  setStatus(() => t('st_cert_imported'));
});
$('tenantId').addEventListener('change', () => { state.settings.tenantId = $('tenantId').value.trim(); saveSettingsSoon(); });
bindNum('price', () => state.settings.cost.pricePerGB, (v) => (state.settings.cost.pricePerGB = v), 0, 1000);
bindNum('licenses', () => state.settings.cost.licenses, (v) => (state.settings.cost.licenses = Math.round(v)), 0, 10000000);
bindNum('poolOverride', () => state.settings.cost.poolOverrideGB, (v) => (state.settings.cost.poolOverrideGB = v), 0, 1e9);
bindNum('odPrice', () => state.settings.cost.oneDrivePricePerGB, (v) => (state.settings.cost.oneDrivePricePerGB = v), 0, 1000);
$('currency').addEventListener('change', () => { state.settings.cost.currency = $('currency').value; saveSettingsSoon(); });
let manualUpdate = false;
$('checkUpd').addEventListener('click', () => { manualUpdate = true; setStatus(() => t('st_update_checking')); jb.updateCheck(); });
$('signOut').addEventListener('click', signOut);

/* ======================= dialoog ======================= */
function modal({ title, text, fields = [], ok, cancel, warn, danger, validate }) {
  return new Promise((resolve) => {
    const d = $('modal');
    $('modalTitle').textContent = title;
    const body = $('modalBody');
    body.innerHTML = '';
    if (text) { const p = document.createElement('p'); p.textContent = text; if (warn) p.className = 'warn'; body.appendChild(p); }
    const inputs = {};
    for (const f of fields) {
      const w = document.createElement('div');
      w.className = 'field';
      const l = document.createElement('label');
      l.textContent = f.label;
      const i = document.createElement('input');
      i.type = f.text ? 'text' : 'number';
      if (!f.text) { i.className = 'num'; i.min = '0'; i.step = 'any'; }
      i.value = f.value;
      i.id = 'm_' + f.id;
      l.htmlFor = i.id;
      w.append(l, i);
      body.appendChild(w);
      inputs[f.id] = i;
    }
    $('modalOk').textContent = ok || t('ok');
    $('modalOk').className = 'btn ' + (danger ? 'danger' : 'primary');
    $('modalCancel').textContent = cancel || t('cancel');
    const values = () => Object.fromEntries(Object.entries(inputs).map(([k, i]) => [k, i.value]));
    const check = () => { $('modalOk').disabled = validate ? !validate(values()) : false; };
    Object.values(inputs).forEach((i) => i.addEventListener('input', check));
    check();
    d.returnValue = 'cancel';
    d.addEventListener('close', function onClose() {
      d.removeEventListener('close', onClose);
      if (d.returnValue !== 'ok') return resolve(null);
      const v = values();
      if (validate && !validate(v)) return resolve(null);
      resolve(fields.length ? v : true);
    });
    d.showModal();
    const first = Object.values(inputs)[0];
    if (first) first.focus(); else $('modalCancel').focus();
  });
}

/* ======================= export ======================= */
function today() { return new Date().toISOString().slice(0, 10); }
function exportCsv(name, columns, rows) {
  const delim = lang === 'en' ? ',' : ';';
  const esc = (v) => {
    if (v === null || v === undefined) return '';
    let s = String(v);
    if (delim === ';' && /^-?\d+\.\d+$/.test(s)) s = s.replace('.', ',');
    return /["\r\n]/.test(s) || s.includes(delim) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  const lines = [columns.map((c) => esc(c.label)).join(delim)];
  for (const r of rows) lines.push(columns.map((c) => esc(typeof c.value === 'function' ? c.value(r) : r[c.value])).join(delim));
  jb.saveExport({ name, text: '﻿' + lines.join('\r\n') + '\r\n' }).then((res) => {
    if (res.ok) setStatus(() => t('st_exported', { path: res.path }));
  });
}

/* ======================= gebeurtenissen uit het hoofdproces ======================= */
const PHASES = ['quota', 'sites', 'reports', 'names', 'onedrive', 'groups'];
let renderPending = false;
let libRenderPending = false;
// progress messages can arrive after the final result; ignore them once an action has finished
const running = { scan: false, delete: false, libs: false };
jb.onEvent((ev) => {
  switch (ev.type) {
    case 'busy':
      setBusy(ev.kind);
      if (ev.kind === 'inventory') { setProgress(0.03); renderOverview(); }
      break;
    case 'auth:reset':
      state.tenant = null;
      state.auth = { signedIn: false };
      state.inv = null;
      renderAll();
      setStatus(() => t('st_auth_reset'));
      break;
    case 'auth:browser':
      setStatus(() => t('st_browser'));
      break;
    case 'inv:phase': {
      const i = PHASES.indexOf(ev.phase);
      setProgress(0.05 + (Math.max(0, i) / PHASES.length) * 0.9);
      setStatus(() => t('ph_' + ev.phase, { n: ev.n ? fmt(ev.n) : '' }));
      break;
    }
    case 'inv:done':
      if (ev.ok) {
        state.inv = ev.inventory;
        state.history = ev.history || [];
        state.lastDiag = ev.inventory.diag || null;
        const inv = state.inv;
        const valid = new Set(inv.sites.map((s) => s.url));
        for (const u of [...state.sel]) if (!valid.has(u)) state.sel.delete(u);
        const deliv = ev.delivery || {};
        const failedCh = Object.entries(deliv).filter(([, v]) => v && v.ok === false);
        setStatus(() => t('st_inv_done', { n: fmt(inv.sites.length), size: bytes(inv.totals.allBytes), alerts: t('n_alerts', inv.alerts.length, fmt) }) + (failedCh.length ? ` · ${t('alert_failed', { ch: t('ch_' + failedCh[0][0]), error: failedCh[0][1].error })}` : ''), failedCh.length > 0);
      } else {
        if (ev.diag) { state.lastDiag = ev.diag; state.inv = null; }
        setStatus(() => (ev.code === 'cancelled' ? t('st_stopped') : errorText(ev)), ev.code !== 'cancelled');
      }
      renderOverview();
      renderSites();
      renderLibraries();
      break;
    case 'libs:progress':
      if (!running.libs) break;
      if (ev.result) {
        state.siteVer.set(ev.result.site, ev.result);
        if (!libRenderPending) { libRenderPending = true; setTimeout(() => { libRenderPending = false; renderLibraries(); }, 300); }
      }
      setProgress(ev.done / ev.total);
      setStatus(() => t('st_libs_progress', { done: fmt(ev.done), total: fmt(ev.total) }));
      break;
    case 'scan:progress':
      if (!running.scan) break;
      if (ev.stage === 'list') setStatus(() => t('st_scan_list', { lib: ev.library, n: fmt(ev.filesSeen) }));
      else {
        setStatus(() => t('st_scan_versions', { lib: ev.library, done: fmt(ev.libDone), total: fmt(ev.libTotal) }));
        setProgress(ev.libTotal ? ev.libDone / ev.libTotal : 0);
      }
      break;
    case 'scan:entry':
      state.scan.entries.set(ev.entry.key, ev.entry);
      if (!renderPending) { renderPending = true; setTimeout(() => { renderPending = false; recomputeSummary(); renderVersions(); }, 400); }
      break;
    case 'delete:progress':
      if (!running.delete) break;
      setProgress(ev.done / ev.total);
      setStatus(() => t('st_delete_progress', { done: fmt(ev.done), total: fmt(ev.total), size: bytes(ev.freed) }));
      break;
    case 'update:available':
      state.updateVersion = ev.version;
      if (manualUpdate) setStatus(() => t('update_chip', { v: ev.version }));
      manualUpdate = false;
      renderUpdateChip();
      break;
    case 'update:checked':
      if (manualUpdate) setStatus(() => (ev.ok ? t('st_update_latest') : t('st_update_failed_check')), !ev.ok);
      manualUpdate = false;
      break;
    case 'update:progress':
      if (ev.stage === 'download' && ev.total) setProgress(ev.done / ev.total);
      setStatus(() => t('st_update_' + ev.stage, { pct: ev.total ? Math.round((ev.done / ev.total) * 100) : 0 }), ev.stage === 'failed');
      break;
    default:
  }
});

/* ======================= kolombreedte ======================= */
/** Drag the edge of a column header to resize; double-click it to go back to the default widths. */
function makeResizable(table) {
  const key = 'jb.cols.' + table.id;
  const ths = [...table.querySelectorAll('thead th')];
  const apply = (widths) => {
    ths.forEach((th, i) => { th.style.width = widths[i] + 'px'; });
    table.style.width = widths.reduce((a, b) => a + b, 0) + 'px';
  };
  try {
    const saved = JSON.parse(localStorage.getItem(key) || 'null');
    if (Array.isArray(saved) && saved.length === ths.length) apply(saved);
  } catch (_) {}
  ths.forEach((th, i) => {
    if (th.classList.contains('c-sel')) return;
    const h = document.createElement('span');
    h.className = 'col-resize';
    h.setAttribute('aria-hidden', 'true');
    h.title = t('resize_hint');
    th.appendChild(h);
    h.addEventListener('click', (e) => e.stopPropagation());
    h.addEventListener('mousedown', (e) => {
      e.preventDefault();
      e.stopPropagation();
      const widths = ths.map((x) => x.getBoundingClientRect().width);
      apply(widths);
      const x0 = e.clientX;
      const w0 = widths[i];
      h.classList.add('active');
      document.body.classList.add('resizing');
      const move = (ev) => { widths[i] = Math.max(36, w0 + ev.clientX - x0); apply(widths); };
      const up = () => {
        document.removeEventListener('mousemove', move);
        document.removeEventListener('mouseup', up);
        h.classList.remove('active');
        document.body.classList.remove('resizing');
        try { localStorage.setItem(key, JSON.stringify(widths.map(Math.round))); } catch (_) {}
      };
      document.addEventListener('mousemove', move);
      document.addEventListener('mouseup', up);
    });
    h.addEventListener('dblclick', (e) => {
      e.stopPropagation();
      try { localStorage.removeItem(key); } catch (_) {}
      ths.forEach((x) => { x.style.width = ''; });
      table.style.width = '';
    });
  });
}
['siteTable', 'verTable', 'libTable'].forEach((id) => makeResizable($(id)));

/* ======================= start ======================= */
(async function start() {
  const info = await jb.init();
  state.settings = info.settings;
  state.version = info.version;
  state.platform = info.platform;
  state.arch = info.arch;
  state.auth = info.auth;
  state.tenant = info.tenant;
  state.demo = info.demo;
  document.body.classList.add(info.platform === 'darwin' ? 'mac' : info.platform === 'win32' ? 'win' : 'linux');
  el.url.value = info.settings.url || '';
  try { state.cert = (await jb.certStatus()).cert; } catch (_) { state.cert = null; }
  lang = initialLanguage();
  jb.setLanguage(lang);
  applyLanguage();
  if (info.demoArg && !connected()) { el.url.value = 'demo'; connect(); }
  else if (connected()) refresh();
  else if (!info.settings.url) el.url.focus();
})();
