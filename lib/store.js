'use strict';
// JSON files in the app's user-data folder: settings, storage history and alert memory.
const fs = require('fs');
const path = require('path');
const { mergeSettings } = require('./rules');

class Store {
  constructor(dir) {
    this.dir = dir;
    fs.mkdirSync(dir, { recursive: true });
  }
  file(name) { return path.join(this.dir, name); }
  read(name, fallback) {
    try { return JSON.parse(fs.readFileSync(this.file(name), 'utf8')); } catch (_) { return fallback; }
  }
  write(name, data) {
    const f = this.file(name);
    const tmp = f + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify(data, null, 2));
    fs.renameSync(tmp, f);
  }

  settings() { return mergeSettings(this.read('settings.json', {})); }
  saveSettings(s) { const m = mergeSettings(s); this.write('settings.json', m); return m; }

  history() { return this.read('history.json', []); }
  /** One point per day per tenant (the last refresh of the day wins); keeps two years. */
  addHistory(tenant, inv) {
    const day = inv.at.slice(0, 10);
    const point = {
      day, tenant,
      poolUsedBytes: inv.cost.poolUsedBytes,
      poolTotalBytes: inv.cost.poolTotalBytes,
      byCat: Object.fromEntries(Object.entries(inv.totals.byCat).map(([k, v]) => [k, v.usedBytes])),
      monthly: inv.cost.monthly,
    };
    const h = this.history().filter((p) => !(p.day === day && p.tenant === tenant));
    h.push(point);
    h.sort((a, b) => (a.day < b.day ? -1 : 1));
    const keep = h.slice(-730 * 3);
    this.write('history.json', keep);
    return keep.filter((p) => p.tenant === tenant);
  }

  alertState(tenant) { return (this.read('alert-state.json', {}) || {})[tenant] || {}; }
  saveAlertState(tenant, state) {
    const all = this.read('alert-state.json', {}) || {};
    all[tenant] = state;
    this.write('alert-state.json', all);
  }
}

module.exports = { Store };
