'use strict';
// Orchestrates the work: inventory refresh, library overview, version scan and cleanup.
// Electron-free, so it can be driven by tests with a mock client.
const { EventEmitter } = require('events');
const sp = require('./sharepoint');
const rules = require('./rules');
const { pool } = require('./http');

class Engine extends EventEmitter {
  /**
   * @param {object} o
   * @param {object} o.client     http client from lib/http (request, getAll)
   * @param {function} o.settings () => current settings
   */
  constructor({ client, settings, log = () => {}, inspectToken = null, probe = null }) {
    super();
    this.inspectToken = inspectToken;
    this.probe = probe;
    this.client = client;
    this.settings = settings;
    this.log = log;
    this.inventory = null;
    this.scan = null; // { opts, entries: Map }
  }

  /* ---------------- inventory ---------------- */

  async refresh(tenant, { cancel } = {}) {
    const c = this.client;
    const notes = [];
    // one line per data source, shown in the app so a failing source is visible
    const diag = [];
    const ok = (id, count) => diag.push({ id, ok: true, count });
    const fail = (id, err) => {
      if (err && err.code === 'cancelled') throw err;
      const message = String((err && err.message) || err).slice(0, 400);
      notes.push({ what: id, status: (err && err.status) || null, message });
      diag.push({ id, ok: false, status: (err && err.status) || null, message });
      this.log(`${id}: ${message}`);
    };
    const step = async (id, fn, count = (r) => (Array.isArray(r) ? r.length : r ? 1 : 0)) => {
      try { const r = await fn(); ok(id, count(r)); return r; } catch (err) { fail(id, err); return null; }
    };
    const progress = (n) => this.emit('phase', { phase: 'sites', n });

    this.emit('phase', { phase: 'quota' });
    const quota = await step('quota', () => sp.getTenantQuota(c, tenant.adminUrl));

    this.emit('phase', { phase: 'sites' });
    const sources = [];
    const admin = await step('admin_sites', () => sp.getSitesFromAdmin(c, tenant.adminUrl, { cancel, onProgress: progress }));
    if (admin && admin.length) sources.push(admin);
    // The admin centre's own site list: fills in sites the API call may not page through.
    const list = await step('admin_list', () => sp.getSitesFromAggregatedList(c, tenant.adminUrl, { cancel, onProgress: progress }));
    if (list && list.length) sources.push(list);
    const adminOk = sources.length > 0;
    if (!adminOk) await this.explainAdminFailure(tenant, diag);

    this.emit('phase', { phase: 'groups' });
    const groups = (await step('groups', () => sp.getGroups(c, { cancel }), (m) => (m ? m.size : 0))) || new Map();

    let concealed = false;
    if (!adminOk) {
      this.emit('phase', { phase: 'reports' });
      const rep = await step('report_sites', () => sp.getSitesFromReports(c, { cancel }));
      if (rep && rep.length) {
        await this.nameReportSites(rep, tenant, groups, { cancel, step });
        concealed = rep.some((x) => x.concealed);
        sources.push(rep);
      }
    }
    const hasOneDrive = sources.some((l) => l.some((s) => /SPSPERS/i.test(s.template) || /\/personal\//i.test(s.url)));
    if (!hasOneDrive) {
      this.emit('phase', { phase: 'onedrive' });
      const od = await step('report_onedrive', () => sp.getOneDrivesFromReports(c, { cancel, myUrl: tenant.myUrl }));
      if (od && od.length) {
        if (od.some((x) => x.concealed)) concealed = true;
        sources.push(od);
      }
    }

    const settings = this.settings();
    const sites = rules.mergeSites(sources, groups);
    if (!sites.length) {
      const e = new Error(notes.map((n) => n.message).filter(Boolean)[0] || 'no data');
      e.code = notes.some((n) => n.status === 403 || n.status === 401) ? 'no_access' : 'no_data';
      e.notes = notes;
      e.diag = diag;
      throw e;
    }
    if (concealed) notes.push({ what: 'reports_concealed' });
    for (const s of sites) s.monthly = rules.siteCost(s, settings.cost);
    const t = rules.totals(sites);
    const costInfo = rules.cost(t, quota, settings.cost);
    const alerts = rules.evaluate(sites, costInfo, settings.thresholds);
    this.inventory = { at: new Date().toISOString(), tenant: tenant.tenant, quota, sites, totals: t, cost: costInfo, alerts, notes, diag, adminAccess: adminOk, verdict: (diag.find((d) => d.id === 'token') || {}).verdict || null };
    return this.inventory;
  }

  /**
   * Why the admin API refused: looks at the sign-in token (permissions, admin role) and at the
   * kind of 403. A bare "403 FORBIDDEN" body means SharePoint blocked the request itself (device or
   * network access policy), not a missing permission (that gives "Access denied").
   */
  async explainAdminFailure(tenant, diag) {
    const adm = diag.find((d) => d.id === 'admin_sites');
    const entry = { id: 'token', ok: true, info: null, verdict: null };
    try {
      entry.info = this.inspectToken ? await this.inspectToken(tenant.adminUrl) : null;
    } catch (err) {
      entry.ok = false;
      entry.message = String(err.message || err).slice(0, 300);
    }
    const info = entry.info;
    const bare = (d) => d && !d.ok && d.status === 403 && /^\s*403 forbidden\s*$/i.test(d.message || '');
    if (info && info.appOnly) {
      if (!info.roles.some((x) => /^Sites\.FullControl\.All$/i.test(x))) entry.verdict = 'no_app_role';
      else if (bare(adm) || diag.some(bare)) entry.verdict = 'blocked';
      else if (adm && (adm.status === 401 || adm.status === 403)) entry.verdict = 'denied';
    } else if (info && !info.scopes.some((x) => /^AllSites\.(FullControl|Manage)$/i.test(x) || /^Sites\.FullControl\.All$/i.test(x))) entry.verdict = 'no_scope';
    else if (info && info.adminRoles && !info.adminRoles.length) entry.verdict = 'no_role';
    else if (bare(adm) || diag.some(bare)) entry.verdict = 'blocked';
    else if (adm && (adm.status === 401 || adm.status === 403)) entry.verdict = 'denied';
    diag.push(entry);
    if (this.probe) {
      try {
        const p = await this.probe(tenant.rootUrl);
        diag.push({ id: 'probe', ok: p.results.some((r) => r.status === 200), results: p.results, adapted: p.adapted });
      } catch (err) {
        diag.push({ id: 'probe', ok: false, message: String(err.message || err).slice(0, 300) });
      }
    }
  }

  /**
   * The usage report often leaves the site URL empty. Fill in names and URLs, cheapest first:
   *   1. group sites: the report's owner name is the group's name -> Microsoft 365 group (and Teams)
   *   2. SharePoint search and Graph search (site collection id -> URL)
   *   3. the group's root site, then the site id, one by one
   * Only sites the signed-in account may open get a URL; a SharePoint Administrator gets them all
   * through the admin API instead.
   */
  async nameReportSites(rep, tenant, groups, { cancel, step }) {
    const c = this.client;
    const byName = new Map();
    for (const [id, g] of groups) {
      const k = g.name.toLowerCase();
      byName.set(k, byName.has(k) ? null : { id, ...g }); // null = ambiguous name
    }
    for (const x of rep) {
      if (!/group/i.test(x.template) || !x.ownerName) continue;
      const g = byName.get(x.ownerName.toLowerCase());
      if (!g) continue;
      x.groupId = g.id;
      x.isTeams = g.isTeam;
      if (!x.title) x.title = g.name;
    }
    const open = () => rep.filter((x) => x.concealed);
    if (!open().length) return;
    const apply = (map) => {
      if (!map || !map.size) return;
      for (const x of open()) {
        const hit = x.siteId && map.get(String(x.siteId).toLowerCase());
        if (hit) { x.url = hit.url; x.title = hit.title || x.title; x.concealed = false; }
      }
    };
    apply(await step('graph_all_sites', () => sp.getAllSitesGraph(c, { cancel }), (m) => (m ? m.size : 0)));
    if (open().length) apply(await step('sp_search', () => sp.searchSiteCollections(c, tenant.rootUrl, { cancel }), (m) => (m ? m.size : 0)));
    if (open().length) apply(await step('site_search', () => sp.searchSites(c, { cancel }), (m) => (m ? m.size : 0)));
    const todo = open().filter((x) => x.groupId || /^[0-9a-f-]{36}$/i.test(String(x.siteId || ''))).slice(0, 3000);
    if (!todo.length) return;
    const host = new URL(tenant.rootUrl).host;
    let done = 0;
    await step('site_lookup', async () => {
      const named = [];
      await pool(todo, 8, async (x) => {
        let hit = x.groupId ? await sp.getGroupSite(c, x.groupId, { cancel }) : null;
        if (!hit && x.siteId) hit = await sp.getSiteById(c, host, x.siteId, { cancel });
        if (hit) { x.url = hit.url; x.title = x.title || hit.title; x.concealed = false; named.push(x); }
        done++;
        if (done % 20 === 0) this.emit('phase', { phase: 'names', n: done, total: todo.length });
      }, cancel);
      return named;
    });
  }

  /** Re-applies thresholds and prices to the last inventory after a settings change (no network). */
  reevaluate() {
    const inv = this.inventory;
    if (!inv) return null;
    const settings = this.settings();
    for (const s of inv.sites) s.monthly = rules.siteCost(s, settings.cost);
    inv.totals = rules.totals(inv.sites);
    inv.cost = rules.cost(inv.totals, inv.quota, settings.cost);
    inv.alerts = rules.evaluate(inv.sites, inv.cost, settings.thresholds);
    return inv;
  }

  /* ---------------- libraries ---------------- */

  /** Libraries with their version settings and size, plus the recycle bin, per site (3 sites at a time). */
  async libraries(siteUrls, { cancel } = {}) {
    const out = [];
    await pool(siteUrls, 3, async (site) => {
      let result;
      try {
        const libs = await sp.getLibraries(this.client, site, { cancel });
        await pool(libs, 4, async (l) => {
          l.metrics = await sp.getFolderMetrics(this.client, site, l.url, { cancel });
        }, cancel);
        let bin = null;
        try { bin = await sp.getRecycleBin(this.client, site, { cancel }); } catch (err) { if (err.code === 'cancelled') throw err; }
        result = { site, libraries: libs, recycleBin: bin };
      } catch (err) {
        if (err.code === 'cancelled') throw err;
        result = { site, error: err.message, status: err.status || null };
      }
      out.push(result);
      this.emit('libs', { site, done: out.length, total: siteUrls.length, result });
    }, cancel);
    return out;
  }

  async setVersionLimits(targets, opts) {
    const results = [];
    for (const t of targets) {
      try {
        await sp.setVersionLimits(this.client, t.site, t.listId, opts);
        results.push({ ...t, ok: true });
      } catch (err) {
        results.push({ ...t, ok: false, error: err.message, status: err.status });
      }
    }
    return results;
  }

  async emptyRecycleBin(site) {
    await sp.emptyRecycleBin(this.client, site);
    return sp.getRecycleBin(this.client, site).catch(() => null);
  }

  /* ---------------- version scan ---------------- */

  /**
   * @param {object} o
   * @param {string[]} o.sites
   * @param {object}  [o.libraries]  site -> [listId] to limit the scan (all document libraries otherwise)
   * @param {number}  o.keep          versions to keep, current one included
   * @param {number}  o.olderThanDays only remove versions older than this (0 = no age limit)
   */
  async scanVersions(o, { cancel } = {}) {
    const entries = new Map();
    const opts = { keep: Math.max(1, Math.floor(o.keep || 10)), olderThanDays: Math.max(0, Math.floor(o.olderThanDays || 0)) };
    this.scan = { opts, entries, sites: o.sites, at: new Date().toISOString() };
    const errors = [];
    let filesSeen = 0;
    let filesChecked = 0;
    for (const site of o.sites) {
      let libs;
      try { libs = await sp.getLibraries(this.client, site, { cancel }); }
      catch (err) {
        if (err.code === 'cancelled') throw err;
        errors.push({ site, error: err.message, status: err.status });
        continue;
      }
      const only = o.libraries && o.libraries[site];
      if (only && only.length) libs = libs.filter((l) => only.includes(l.id));
      for (const lib of libs) {
        this.emit('scan', { stage: 'list', site, library: lib.title, filesSeen, filesChecked });
        let files;
        try {
          files = await sp.getLibraryFiles(this.client, site, lib.id, { cancel, onPage: (n) => this.emit('scan', { stage: 'list', site, library: lib.title, filesSeen: filesSeen + n, filesChecked }) });
        } catch (err) {
          if (err.code === 'cancelled') throw err;
          errors.push({ site, library: lib.title, error: err.message, status: err.status });
          continue;
        }
        filesSeen += files.length;
        const candidates = files.filter((f) => rules.mayHaveVersions(f.label));
        let libDone = 0;
        await pool(candidates, 6, async (f) => {
          let entry;
          try {
            const versions = await sp.getFileVersions(this.client, site, f.path, { cancel });
            const plan = rules.planVersions(versions, opts);
            entry = {
              key: `${site}|${f.path}`, site, library: lib.title, path: f.path, name: f.name, size: f.size, label: f.label,
              modified: f.modified, checkedOutTo: f.checkedOutTo,
              versionCount: plan.versionCount, versionBytes: plan.versionBytes,
              versions, remove: plan.remove, removeCount: plan.remove.length, removeBytes: plan.removeBytes,
            };
          } catch (err) {
            if (err.code === 'cancelled') throw err;
            entry = { key: `${site}|${f.path}`, site, library: lib.title, path: f.path, name: f.name, size: f.size, label: f.label, versionCount: 0, versionBytes: 0, remove: [], removeCount: 0, removeBytes: 0, error: err.message };
          }
          if (entry.versionCount > 0 || entry.error) {
            entries.set(entry.key, entry);
            this.emit('entry', publicEntry(entry));
          }
          libDone++;
          filesChecked++;
          if (libDone % 10 === 0 || libDone === candidates.length) {
            this.emit('scan', { stage: 'versions', site, library: lib.title, filesSeen, filesChecked, libDone, libTotal: candidates.length });
          }
        }, cancel);
      }
    }
    return { ...summary(entries), filesSeen, filesChecked, errors };
  }

  /** Removes the planned versions of the given files. mode: 'recycle' (restorable) | 'delete'. */
  async deleteVersions({ keys, mode }, { cancel } = {}) {
    if (!this.scan) throw Object.assign(new Error('no scan'), { code: 'no_scan' });
    const list = (keys || []).map((k) => this.scan.entries.get(k)).filter((e) => e && e.remove.length);
    const total = list.reduce((s, e) => s + e.remove.length, 0);
    let done = 0; let freed = 0; let failed = 0;
    const errors = [];
    await pool(list, 4, async (e) => {
      const left = [];
      for (const v of e.remove) {
        if (cancel) cancel.check();
        try {
          await sp.removeFileVersion(this.client, e.site, e.path, v.id, { recycle: mode !== 'delete', cancel });
          freed += v.size || 0;
          e.versionCount--;
          e.versionBytes -= v.size || 0;
          if (e.versions) e.versions = e.versions.filter((x) => x.id !== v.id);
        } catch (err) {
          if (err.code === 'cancelled') throw err;
          failed++;
          left.push(v);
          if (errors.length < 50) errors.push({ path: e.path, label: v.label, error: err.message });
        }
        done++;
        if (done % 5 === 0 || done === total) this.emit('delete', { done, total, freed, failed });
      }
      e.remove = left;
      e.removeCount = left.length;
      e.removeBytes = left.reduce((s, v) => s + (v.size || 0), 0);
      this.emit('entry', publicEntry(e));
    }, cancel);
    return { done, total, freed, failed, errors, mode, ...summary(this.scan.entries) };
  }

  /** Recomputes the plan of the last scan with new keep/age settings (no network). */
  replan(opts) {
    if (!this.scan) return null;
    this.scan.opts = { keep: Math.max(1, Math.floor(opts.keep || 10)), olderThanDays: Math.max(0, Math.floor(opts.olderThanDays || 0)) };
    for (const e of this.scan.entries.values()) {
      if (!e.versions) continue;
      const plan = rules.planVersions(e.versions, this.scan.opts);
      e.remove = plan.remove;
      e.removeCount = plan.remove.length;
      e.removeBytes = plan.removeBytes;
    }
    return { ...summary(this.scan.entries), entries: [...this.scan.entries.values()].map(publicEntry) };
  }

  scanEntries() {
    return this.scan ? [...this.scan.entries.values()] : [];
  }
}

function publicEntry(e) {
  const { remove, versions, ...rest } = e;
  return { ...rest, removeLabels: (remove || []).slice(0, 8).map((v) => v.label) };
}

function summary(entries) {
  let files = 0; let versions = 0; let versionBytes = 0; let removeCount = 0; let removeBytes = 0;
  for (const e of entries.values()) {
    files++;
    versions += e.versionCount;
    versionBytes += e.versionBytes;
    removeCount += e.removeCount;
    removeBytes += e.removeBytes;
  }
  return { files, versions, versionBytes, removeCount, removeBytes };
}

module.exports = { Engine, publicEntry, summary };
