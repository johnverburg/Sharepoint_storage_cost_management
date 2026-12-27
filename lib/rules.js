'use strict';
// Pure functions: classification, totals, cost, thresholds and the cleanup plan. No I/O, so they
// are covered by unit tests.

const GB = 1024 ** 3;
const CATEGORIES = ['groups', 'teams', 'onedrive', 'sharepoint'];

const DEFAULT_SETTINGS = {
  url: '',
  clientId: '',
  tenantId: '',
  authMode: 'delegated', // 'delegated' (your account, browser sign-in) | 'apponly' (certificate)
  appClientId: '', // app registration for app-only (may be the same as clientId)
  cost: { pricePerGB: 0.2, currency: 'EUR', licenses: 0, poolOverrideGB: 0, oneDrivePricePerGB: 0 },
  thresholds: {
    tenant: { warnPct: 80, critPct: 90 },
    categories: {
      groups: { warnPct: 80, critPct: 95, warnGB: 0, critGB: 0 },
      teams: { warnPct: 80, critPct: 95, warnGB: 0, critGB: 0 },
      onedrive: { warnPct: 85, critPct: 95, warnGB: 0, critGB: 0 },
      sharepoint: { warnPct: 80, critPct: 95, warnGB: 0, critGB: 0 },
    },
    sites: {}, // url -> { warnGB, critGB }
  },
  monitor: { intervalMinutes: 0, background: false, startAtLogin: false },
  alerts: { desktop: true, email: false, emailTo: '', emailFrom: '', webhook: false, webhookUrl: '', renotifyHours: 24 },
  cleanup: { keep: 10, olderThanDays: 0, mode: 'recycle' },
};

function isObj(v) { return v && typeof v === 'object' && !Array.isArray(v); }

const clone = (v) => JSON.parse(JSON.stringify(v));

/** Deep merge of saved settings over the defaults, so new options get their default value. */
function mergeSettings(saved, defaults = DEFAULT_SETTINGS) {
  const out = clone(defaults);
  if (!isObj(saved)) return out;
  for (const [k, v] of Object.entries(saved)) {
    if (!(k in defaults)) continue;
    if (k === 'sites') out[k] = isObj(v) ? clone(v) : {};
    else if (isObj(defaults[k])) out[k] = mergeSettings(v, defaults[k]);
    else if (typeof v === typeof defaults[k]) out[k] = v;
  }
  return out;
}

function classify(site, groups) {
  const tpl = String(site.template || '').toUpperCase();
  const url = String(site.url || '');
  if (tpl.startsWith('SPSPERS') || /-my\.sharepoint\.[a-z]+\/personal\//i.test(url) || url.startsWith('concealed:onedrive:')) return 'onedrive';
  if (tpl.startsWith('TEAMCHANNEL') || site.channelType) return 'teams';
  if (site.isTeams) return 'teams';
  const g = site.groupId && groups ? groups.get(site.groupId) : null;
  if (g && g.isTeam) return 'teams';
  if (tpl.startsWith('GROUP') || site.groupId) return 'groups';
  return 'sharepoint';
}

// Sites that hold no user content and only confuse the totals.
const SYSTEM_TEMPLATES = /^(REDIRECTSITE|SPSMSITEHOST|SRCHCEN|APPCATALOG|POINTPUBLISHINGHUB|POINTPUBLISHINGTOPIC|EDISC|TENANTADMIN|SPSMSITEHOST)/i;

/**
 * Merges the site lists from the sources (first wins per URL, later sources fill gaps), classifies
 * each site and drops system sites without content.
 */
function mergeSites(sources, groups) {
  const byUrl = new Map();
  for (const list of sources) {
    for (const s of list || []) {
      const key = String(s.url || s.siteId || '').toLowerCase();
      if (!key) continue;
      const prev = byUrl.get(key);
      if (!prev) { byUrl.set(key, { ...s }); continue; }
      for (const [k, v] of Object.entries(s)) {
        if ((prev[k] === undefined || prev[k] === null || prev[k] === '' || prev[k] === 0 || prev[k] === false) && v) prev[k] = v;
      }
    }
  }
  const out = [];
  for (const s of byUrl.values()) {
    if (SYSTEM_TEMPLATES.test(s.template || '') && !s.usedBytes) continue;
    const g = s.groupId && groups ? groups.get(s.groupId) : null;
    if (!s.title && g) s.title = g.name;
    if (!s.title) s.title = s.concealed ? `#${s.concealedId || ''}` : titleFromUrl(s.url);
    s.unnamed = Boolean(s.concealed && /^#/.test(s.title));
    s.category = classify(s, groups);
    out.push(s);
  }
  return out;
}

function titleFromUrl(url) {
  const m = /\/(sites|teams|personal)\/([^/]+)/i.exec(url || '');
  if (!m) return url ? new URL(url).hostname : '';
  return decodeURIComponent(m[2]).replace(/_/g, m[1].toLowerCase() === 'personal' ? '.' : ' ');
}

/** Totals per category and for the SharePoint pool (OneDrive does not count towards the pool). */
function totals(sites) {
  const byCat = Object.fromEntries(CATEGORIES.map((c) => [c, { count: 0, usedBytes: 0 }]));
  for (const s of sites) {
    const c = byCat[s.category] || byCat.sharepoint;
    c.count++;
    c.usedBytes += s.usedBytes || 0;
  }
  const poolBytes = byCat.groups.usedBytes + byCat.teams.usedBytes + byCat.sharepoint.usedBytes;
  return { byCat, poolBytes, allBytes: poolBytes + byCat.onedrive.usedBytes, siteCount: sites.length };
}

/**
 * Pool size and monthly cost.
 * - included: 1 TB + 10 GB per licence (when the licence count is set), otherwise the pool size the
 *   admin API reports (which also contains purchased extra storage).
 * - extra cost: storage used above the included amount, times the price per GB per month.
 */
function cost(t, quota, c) {
  const poolUsed = quota && quota.usedBytes ? quota.usedBytes : t.poolBytes;
  let poolTotal = quota && quota.totalBytes ? quota.totalBytes : 0;
  if (c.poolOverrideGB > 0) poolTotal = c.poolOverrideGB * GB;
  const included = c.licenses > 0 ? (1024 + 10 * c.licenses) * GB : poolTotal;
  const overIncluded = included > 0 ? Math.max(0, poolUsed - included) : 0;
  const purchased = c.licenses > 0 && poolTotal > included ? poolTotal - included : 0;
  const monthly = (overIncluded / GB) * (c.pricePerGB || 0) + (t.byCat.onedrive.usedBytes / GB) * (c.oneDrivePricePerGB || 0);
  return {
    poolUsedBytes: poolUsed,
    poolTotalBytes: poolTotal,
    poolAvailableBytes: poolTotal ? poolTotal - poolUsed : null,
    poolPct: poolTotal ? (poolUsed / poolTotal) * 100 : null,
    includedBytes: included,
    purchasedBytes: purchased,
    overIncludedBytes: overIncluded,
    monthly,
    pricePerGB: c.pricePerGB || 0,
    currency: c.currency || 'EUR',
  };
}

/** Indicative monthly cost of one site (used for charge-back). */
function siteCost(site, c) {
  const price = site.category === 'onedrive' ? c.oneDrivePricePerGB || 0 : c.pricePerGB || 0;
  return ((site.usedBytes || 0) / GB) * price;
}

const LEVEL = { ok: 0, warn: 1, crit: 2 };

/** Threshold level of one site: 'ok' | 'warn' | 'crit', with the reason. Site overrides add to the type rules. */
function siteLevel(site, th) {
  const cat = (th.categories && th.categories[site.category]) || {};
  const own = (th.sites && th.sites[String(site.url).toLowerCase()]) || {};
  const usedGB = (site.usedBytes || 0) / GB;
  const pct = site.quotaBytes > 0 ? (site.usedBytes / site.quotaBytes) * 100 : null;
  const checks = [
    ['crit', 'site_gb', own.critGB > 0 && usedGB >= own.critGB],
    ['crit', 'cat_gb', cat.critGB > 0 && usedGB >= cat.critGB],
    ['crit', 'pct', pct !== null && cat.critPct > 0 && pct >= cat.critPct],
    ['warn', 'site_gb', own.warnGB > 0 && usedGB >= own.warnGB],
    ['warn', 'cat_gb', cat.warnGB > 0 && usedGB >= cat.warnGB],
    ['warn', 'pct', pct !== null && cat.warnPct > 0 && pct >= cat.warnPct],
  ];
  const hit = checks.find((c) => c[2]);
  return hit ? { level: hit[0], reason: hit[1], pct } : { level: 'ok', reason: null, pct };
}

function poolLevel(costInfo, th) {
  const pct = costInfo.poolPct;
  if (pct === null || pct === undefined) return { level: 'ok', pct: null };
  if (th.tenant.critPct > 0 && pct >= th.tenant.critPct) return { level: 'crit', pct };
  if (th.tenant.warnPct > 0 && pct >= th.tenant.warnPct) return { level: 'warn', pct };
  return { level: 'ok', pct };
}

/** All active alerts after a refresh, most severe first. */
function evaluate(sites, costInfo, th) {
  const alerts = [];
  const pl = poolLevel(costInfo, th);
  if (pl.level !== 'ok') alerts.push({ key: 'pool', kind: 'pool', level: pl.level, pct: pl.pct, usedBytes: costInfo.poolUsedBytes, quotaBytes: costInfo.poolTotalBytes, title: 'pool' });
  for (const s of sites) {
    const r = siteLevel(s, th);
    s.level = r.level;
    s.pct = r.pct;
    if (r.level !== 'ok') {
      alerts.push({ key: 'site:' + String(s.url).toLowerCase(), kind: 'site', level: r.level, reason: r.reason, pct: r.pct, usedBytes: s.usedBytes, quotaBytes: s.quotaBytes, title: s.title, url: s.concealed ? '' : s.url, concealed: Boolean(s.concealed), unnamed: Boolean(s.unnamed), category: s.category });
    }
  }
  alerts.sort((a, b) => LEVEL[b.level] - LEVEL[a.level] || (a.kind === 'pool' ? -1 : b.kind === 'pool' ? 1 : (b.pct || 0) - (a.pct || 0)));
  return alerts;
}

/**
 * Decides which alerts to send now. An alert is sent when it is new, when it got worse, or when
 * it has been quiet for `renotifyHours`. Returns { send, state } (state is the new memory).
 */
function alertsToSend(alerts, prevState, renotifyHours, now = Date.now()) {
  const state = {};
  const send = [];
  for (const a of alerts) {
    const prev = prevState && prevState[a.key];
    const worse = !prev || LEVEL[a.level] > LEVEL[prev.level];
    const stale = prev && renotifyHours > 0 && now - prev.at >= renotifyHours * 3600000;
    if (worse || stale) { send.push(a); state[a.key] = { level: a.level, at: now }; }
    else state[a.key] = prev;
  }
  return { send, state };
}

/** Parses "12.3" into [12, 3]. */
function parseLabel(label) {
  const m = /^(\d+)(?:\.(\d+))?/.exec(String(label || ''));
  return m ? [parseInt(m[1], 10), parseInt(m[2] || '0', 10)] : [1, 0];
}

/** Could this file have any previous versions? (Saves a request per file that has none.) */
function mayHaveVersions(label) {
  if (!label) return true; // unknown: check
  const [maj, min] = parseLabel(label);
  return maj > 1 || min > 0;
}

/**
 * Cleanup plan for one file. `versions` are the previous versions (not the current one).
 * keep = number of versions to keep including the current one, so keep 10 leaves 9 old versions.
 * olderThanDays > 0 only removes versions older than that.
 */
function planVersions(versions, { keep = 10, olderThanDays = 0 } = {}, now = Date.now()) {
  const sorted = [...versions].sort((a, b) => b.id - a.id); // newest first (ID = major*512 + minor)
  const keepOld = Math.max(0, Math.floor(keep) - 1);
  const cutoff = olderThanDays > 0 ? now - olderThanDays * 86400000 : Infinity;
  const remove = sorted.slice(keepOld).filter((v) => {
    const t = new Date(v.created).getTime();
    return !(olderThanDays > 0) || (Number.isFinite(t) && t < cutoff);
  });
  return {
    versionCount: versions.length,
    versionBytes: versions.reduce((s, v) => s + (v.size || 0), 0),
    remove,
    removeBytes: remove.reduce((s, v) => s + (v.size || 0), 0),
  };
}

module.exports = {
  GB, CATEGORIES, DEFAULT_SETTINGS, mergeSettings, classify, mergeSites, titleFromUrl, totals, cost, siteCost,
  siteLevel, poolLevel, evaluate, alertsToSend, parseLabel, mayHaveVersions, planVersions, LEVEL,
};
