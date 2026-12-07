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
  constructor({ client, settings, log = () => {} }) {
    super();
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
    const fail = (what, err) => {
      if (err && err.code === 'cancelled') throw err;
      notes.push({ what, status: err && err.status, message: String((err && err.message) || err).slice(0, 300) });
      this.log(`${what}: ${err && err.message}`);
    };

    this.emit('phase', { phase: 'quota' });
    let quota = null;
    try { quota = await sp.getTenantQuota(c, tenant.adminUrl); } catch (err) { fail('quota', err); }

    this.emit('phase', { phase: 'sites' });
    const sources = [];
    let adminOk = false;
    try {
      const s = await sp.getSitesFromAdmin(c, tenant.adminUrl, { cancel, onProgress: (n) => this.emit('phase', { phase: 'sites', n }) });
      if (s.length) { sources.push(s); adminOk = true; }
    } catch (err) { fail('admin_sites', err); }
    // The admin centre's own site list: fills in sites the API call may not page through.
    try {
      const s = await sp.getSitesFromAggregatedList(c, tenant.adminUrl, { cancel, onProgress: (n) => this.emit('phase', { phase: 'sites', n }) });
      if (s.length) { sources.push(s); adminOk = true; }
    } catch (err) { fail('admin_list', err); }
    if (!adminOk) {
      this.emit('phase', { phase: 'reports' });
      try { sources.push(await sp.getSitesFromReports(c, { cancel })); } catch (err) { fail('report_sites', err); }
    }
    const hasOneDrive = sources.some((l) => l.some((s) => /SPSPERS/i.test(s.template) || /\/personal\//i.test(s.url)));
    if (!hasOneDrive) {
      this.emit('phase', { phase: 'onedrive' });
      try { sources.push(await sp.getOneDrivesFromReports(c, { cancel })); } catch (err) { fail('report_onedrive', err); }
    }

    this.emit('phase', { phase: 'groups' });
    let groups = new Map();
    try { groups = await sp.getGroups(c, { cancel }); } catch (err) { fail('groups', err); }

    if (!sources.some((l) => l.length)) {
      const e = new Error(notes.map((n) => n.message).filter(Boolean)[0] || 'no data');
      e.code = notes.some((n) => n.status === 403 || n.status === 401) ? 'no_access' : 'no_data';
      e.notes = notes;
      throw e;
    }
    // concealed report names show up as hashes instead of URLs
    if (!adminOk && sources.every((l) => l.every((s) => !/^https:\/\//i.test(s.url)))) notes.push({ what: 'reports_concealed' });

    const settings = this.settings();
    const sites = rules.mergeSites(sources, groups).filter((s) => /^https:\/\//i.test(s.url));
    for (const s of sites) s.monthly = rules.siteCost(s, settings.cost);
    const t = rules.totals(sites);
    const costInfo = rules.cost(t, quota, settings.cost);
    const alerts = rules.evaluate(sites, costInfo, settings.thresholds);
    this.inventory = { at: new Date().toISOString(), tenant: tenant.tenant, quota, sites, totals: t, cost: costInfo, alerts, notes, adminAccess: adminOk };
    return this.inventory;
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

  async libraries(siteUrls, { cancel } = {}) {
    const out = [];
    for (const site of siteUrls) {
      if (cancel) cancel.check();
      let libs;
      try {
        libs = await sp.getLibraries(this.client, site, { cancel });
      } catch (err) {
        if (err.code === 'cancelled') throw err;
        out.push({ site, error: err.message, status: err.status });
        continue;
      }
      await pool(libs, 4, async (l) => {
        l.metrics = await sp.getFolderMetrics(this.client, site, l.url, { cancel });
      }, cancel);
      let bin = null;
      try { bin = await sp.getRecycleBin(this.client, site, { cancel }); } catch (err) { if (err.code === 'cancelled') throw err; }
      out.push({ site, libraries: libs, recycleBin: bin });
      this.emit('libs', { site, done: out.length, total: siteUrls.length });
    }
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
