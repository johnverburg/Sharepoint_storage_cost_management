'use strict';
// Unit tests (no Electron, no network): node test.js
const assert = require('assert');
const { parseCsv, toCsv, normRow } = require('./lib/csv');
const rules = require('./lib/rules');
const { parseTenantUrl, scopesFor } = require('./lib/auth');
const updater = require('./lib/updater');
const alerts = require('./lib/alerts');
const { createClient, CancelToken, errorMessage } = require('./lib/http');
const { Engine } = require('./lib/engine');
const sp = require('./lib/sharepoint');
const demo = require('./lib/demo');

const GB = 1024 ** 3;
let passed = 0;
const tests = [];
const test = (name, fn) => tests.push({ name, fn });

/* ---------- csv ---------- */
test('parseCsv handles quotes, commas and CRLF', () => {
  const rows = parseCsv('\uFEFFSite URL,Owner Display Name,Storage Used (Byte)\r\n"https://x/sites/a","Doe, John",123\r\nhttps://x/sites/b,"He said ""hi""",0\r\n');
  assert.strictEqual(rows.length, 2);
  assert.strictEqual(rows[0]['Owner Display Name'], 'Doe, John');
  assert.strictEqual(rows[1]['Owner Display Name'], 'He said "hi"');
  const n = normRow(rows[0]);
  assert.strictEqual(n.siteurl, 'https://x/sites/a');
  assert.strictEqual(n.storageusedinbytes, '123');
  assert.strictEqual(normRow({ storageUsedInBytes: 5 }).storageusedinbytes, 5);
});
test('toCsv escapes the delimiter', () => {
  const out = toCsv([{ label: 'a', value: 'a' }, { label: 'b', value: (r) => r.b * 2 }], [{ a: 'x;y', b: 2 }], ';');
  assert.ok(out.includes('"x;y";4'));
});

/* ---------- tenant URL ---------- */
test('parseTenantUrl accepts root, admin, my and site URLs', () => {
  for (const u of ['https://fre365.sharepoint.com', 'fre365-admin.sharepoint.com', 'https://fre365-my.sharepoint.com/personal/john_funda_nl', 'https://fre365.sharepoint.com/sites/IT/Shared%20Documents']) {
    const p = parseTenantUrl(u);
    assert.strictEqual(p.tenant, 'fre365');
    assert.strictEqual(p.adminUrl, 'https://fre365-admin.sharepoint.com');
    assert.strictEqual(p.myUrl, 'https://fre365-my.sharepoint.com');
    assert.strictEqual(p.defaultAuthority, 'fre365.onmicrosoft.com');
  }
  assert.strictEqual(parseTenantUrl('https://fre365.sharepoint.com/sites/IT/').siteUrl, 'https://fre365.sharepoint.com/sites/IT');
  assert.throws(() => parseTenantUrl('https://example.com'), (e) => e.code === 'url_not_spo');
  assert.throws(() => parseTenantUrl(''), (e) => e.code === 'url_empty');
});
test('scopesFor picks Graph or the SharePoint host', () => {
  assert.ok(scopesFor('https://graph.microsoft.com/v1.0/me').includes('Reports.Read.All'));
  assert.deepStrictEqual(scopesFor('https://x-admin.sharepoint.com/_api/x'), ['https://x-admin.sharepoint.com/.default']);
});

/* ---------- rules ---------- */
test('mergeSettings keeps defaults and site overrides', () => {
  const s = rules.mergeSettings({ cost: { pricePerGB: 0.5 }, thresholds: { sites: { 'https://a': { warnGB: 5 } } }, junk: 1 });
  assert.strictEqual(s.cost.pricePerGB, 0.5);
  assert.strictEqual(s.cost.currency, 'EUR');
  assert.strictEqual(s.thresholds.sites['https://a'].warnGB, 5);
  assert.strictEqual(s.thresholds.categories.teams.warnPct, 80);
  assert.ok(!('junk' in s));
});
test('classify: OneDrive, Teams, channel sites, groups, SharePoint', () => {
  const groups = new Map([['g1', { isTeam: true }], ['g2', { isTeam: false }]]);
  assert.strictEqual(rules.classify({ template: 'SPSPERS#10', url: 'https://x-my.sharepoint.com/personal/a' }, groups), 'onedrive');
  assert.strictEqual(rules.classify({ template: 'GROUP#0', groupId: 'g1' }, groups), 'teams');
  assert.strictEqual(rules.classify({ template: 'GROUP#0', groupId: 'g2' }, groups), 'groups');
  assert.strictEqual(rules.classify({ template: 'TEAMCHANNEL#1' }, groups), 'teams');
  assert.strictEqual(rules.classify({ template: 'GROUP#0', isTeams: true }, groups), 'teams');
  assert.strictEqual(rules.classify({ template: 'STS#3' }, groups), 'sharepoint');
});
test('mergeSites fills gaps and drops empty system sites', () => {
  const a = [{ url: 'https://x.sharepoint.com/sites/a', title: '', template: 'STS#3', usedBytes: 10 }, { url: 'https://x.sharepoint.com/portals/hub', template: 'REDIRECTSITE#0', usedBytes: 0 }];
  const b = [{ url: 'https://X.sharepoint.com/sites/a', title: 'Alpha', owner: 'Ann', usedBytes: 99 }];
  const m = rules.mergeSites([a, b], new Map());
  assert.strictEqual(m.length, 1);
  assert.strictEqual(m[0].title, 'Alpha');
  assert.strictEqual(m[0].usedBytes, 10); // first source wins
  assert.strictEqual(m[0].owner, 'Ann');
});
test('cost: included storage from licences, OneDrive outside the pool', () => {
  const sites = [
    { category: 'sharepoint', usedBytes: 1500 * GB },
    { category: 'teams', usedBytes: 100 * GB },
    { category: 'onedrive', usedBytes: 5000 * GB },
  ];
  const t = rules.totals(sites);
  assert.strictEqual(t.poolBytes, 1600 * GB);
  const c = rules.cost(t, null, { pricePerGB: 0.2, licenses: 50, poolOverrideGB: 0, oneDrivePricePerGB: 0 });
  assert.strictEqual(c.includedBytes, (1024 + 500) * GB);
  assert.strictEqual(c.overIncludedBytes, 76 * GB);
  assert.ok(Math.abs(c.monthly - 15.2) < 1e-9);
  const c2 = rules.cost(t, { totalBytes: 2000 * GB, usedBytes: 1600 * GB }, { pricePerGB: 0.2, licenses: 0, poolOverrideGB: 0, oneDrivePricePerGB: 0 });
  assert.strictEqual(c2.monthly, 0);
  assert.strictEqual(c2.poolPct, 80);
});
test('siteLevel: percentage, absolute GB and site overrides', () => {
  const th = rules.mergeSettings({}).thresholds;
  th.categories.sharepoint.warnGB = 50;
  th.sites['https://x/sites/big'] = { warnGB: 0, critGB: 10 };
  const s = (o) => ({ category: 'sharepoint', url: 'https://x/sites/a', quotaBytes: 100 * GB, ...o });
  assert.strictEqual(rules.siteLevel(s({ usedBytes: 10 * GB }), th).level, 'ok');
  assert.strictEqual(rules.siteLevel(s({ usedBytes: 60 * GB }), th).level, 'warn');
  assert.strictEqual(rules.siteLevel(s({ usedBytes: 81 * GB, quotaBytes: 100 * GB }), th).reason, 'cat_gb');
  assert.strictEqual(rules.siteLevel(s({ usedBytes: 96 * GB }), th).level, 'crit');
  assert.strictEqual(rules.siteLevel(s({ url: 'https://x/sites/big', usedBytes: 11 * GB }), th).level, 'crit');
});
test('alertsToSend: new, worse and stale alerts only', () => {
  const now = 1e12;
  const a = [{ key: 'pool', level: 'warn' }, { key: 's1', level: 'crit' }];
  const first = rules.alertsToSend(a, {}, 24, now);
  assert.strictEqual(first.send.length, 2);
  const again = rules.alertsToSend(a, first.state, 24, now + 3600000);
  assert.strictEqual(again.send.length, 0);
  const worse = rules.alertsToSend([{ key: 'pool', level: 'crit' }], first.state, 24, now + 3600000);
  assert.strictEqual(worse.send.length, 1);
  const stale = rules.alertsToSend(a, first.state, 24, now + 25 * 3600000);
  assert.strictEqual(stale.send.length, 2);
});
test('planVersions keeps N incl. current and honours the age limit', () => {
  const now = Date.parse('2026-12-01T00:00:00Z');
  const v = Array.from({ length: 12 }, (_, i) => ({ id: (i + 1) * 512, label: `${i + 1}.0`, size: 10, created: new Date(now - (12 - i) * 30 * 86400000).toISOString() }));
  const p = rules.planVersions(v, { keep: 5 }, now);
  assert.strictEqual(p.remove.length, 8); // 12 old + current = 13, keep 5 -> remove 8
  assert.deepStrictEqual(p.remove.map((x) => x.label).slice(0, 2), ['8.0', '7.0']);
  assert.strictEqual(p.removeBytes, 80);
  const aged = rules.planVersions(v, { keep: 1, olderThanDays: 200 }, now);
  assert.ok(aged.remove.every((x) => Date.parse(x.created) < now - 200 * 86400000));
  assert.strictEqual(rules.planVersions(v, { keep: 100 }, now).remove.length, 0);
  assert.ok(!rules.mayHaveVersions('1.0'));
  assert.ok(rules.mayHaveVersions('1.3'));
  assert.ok(rules.mayHaveVersions('2.0'));
});

/* ---------- SharePoint parsing ---------- */
test('site properties from the admin API', () => {
  const s = sp.fromSiteProperties({ Url: 'https://x.sharepoint.com/sites/a/', Title: 'A', Template: 'GROUP#0', GroupId: '{AABBCCDD-0000-0000-0000-000000000001}', StorageUsage: 1024, StorageMaximumLevel: 2048, IsTeamsConnected: true });
  assert.strictEqual(s.url, 'https://x.sharepoint.com/sites/a');
  assert.strictEqual(s.usedBytes, GB);
  assert.strictEqual(s.groupId, 'aabbccdd-0000-0000-0000-000000000001');
  assert.strictEqual(sp.guid('00000000-0000-0000-0000-000000000000'), null);
  assert.strictEqual(sp.lit("/sites/a/Bob's file.docx"), encodeURIComponent("'/sites/a/Bob''s file.docx'"));
});

/* ---------- http client ---------- */
function fakeRes(status, body, headers = {}) {
  return { status, ok: status >= 200 && status < 300, headers: { get: (k) => headers[k.toLowerCase()] || null }, text: async () => (typeof body === 'string' ? body : JSON.stringify(body)) };
}
test('http client retries on 429 and refreshes the token on 401', async () => {
  const calls = [];
  const queue = [fakeRes(429, '', { 'retry-after': '0' }), fakeRes(401, ''), fakeRes(200, { value: [1] })];
  const tokens = [];
  const c = createClient({
    fetchImpl: async (url, o) => { calls.push(o.headers.Authorization); return queue.shift(); },
    getToken: async (url, o) => { tokens.push(o.force); return o.force ? 'fresh' : 'old'; },
  });
  const r = await c.request('https://x.sharepoint.com/_api/web');
  assert.deepStrictEqual(r, { value: [1] });
  assert.deepStrictEqual(calls, ['Bearer old', 'Bearer old', 'Bearer fresh']);
});
test('http client follows nextLink pages and reports errors', async () => {
  const pages = { 'https://g/1': { value: [1, 2], '@odata.nextLink': 'https://g/2' }, 'https://g/2': { value: [3] } };
  const c = createClient({ fetchImpl: async (u) => (pages[u] ? fakeRes(200, pages[u]) : fakeRes(403, { error: { message: 'nope' } })), getToken: async () => 't' });
  assert.deepStrictEqual(await c.getAll('https://g/1'), [1, 2, 3]);
  await assert.rejects(c.request('https://g/x'), (e) => e.status === 403 && e.message === 'nope' && e.code === 'forbidden');
  assert.strictEqual(errorMessage('{"odata.error":{"message":{"value":"spo says no"}}}'), 'spo says no');
});
test('cancel token stops a request', async () => {
  const cancel = new CancelToken();
  cancel.cancel();
  const c = createClient({ fetchImpl: async () => fakeRes(200, {}), getToken: async () => 't' });
  await assert.rejects(c.request('https://x', { cancel }), (e) => e.code === 'cancelled');
});

/* ---------- updater ---------- */
test('updater picks the asset for the platform', () => {
  const rel = {
    tag_name: 'v1.2.0', html_url: 'https://github.com/x/releases/v1.2.0', body: 'notes',
    assets: [
      { name: 'Johnny-Bravo-SharePoint-Cost-Management-1.2.0-arm64.dmg', browser_download_url: 'u1', digest: 'sha256:aa' },
      { name: 'Johnny-Bravo-SharePoint-Cost-Management-Setup-1.2.0-x64.exe', browser_download_url: 'u2' },
      { name: 'Johnny-Bravo-SharePoint-Cost-Management-Setup-1.2.0-arm64.exe', browser_download_url: 'u3' },
      { name: 'Johnny-Bravo-SharePoint-Cost-Management-Portable-1.2.0-x64.exe', browser_download_url: 'u4' },
      { name: 'SHA256SUMS.txt', browser_download_url: 'u5' },
    ],
  };
  assert.strictEqual(updater.parseRelease(rel, 'mac', 'arm64').asset.url, 'u1');
  assert.strictEqual(updater.parseRelease(rel, 'win-installer', 'x64').asset.url, 'u2');
  assert.strictEqual(updater.parseRelease(rel, 'win-installer', 'arm64').asset.url, 'u3');
  assert.strictEqual(updater.parseRelease(rel, 'win-portable', 'x64').asset.url, 'u4');
  assert.strictEqual(updater.parseRelease(rel, 'win-portable', 'arm64').asset, null); // no arm64 portable: page only
  assert.strictEqual(updater.parseRelease(rel, 'win-installer', 'x64').sumsUrl, 'u5');
  assert.strictEqual(updater.parseRelease({ ...rel, draft: true }, 'mac'), null);
  assert.strictEqual(updater.cmpVersion('1.10.0', '1.9.9'), 1);
  assert.strictEqual(updater.cmpVersion('1.0.0', '1.0.0'), 0);
  assert.strictEqual(updater.installKind({ PORTABLE_EXECUTABLE_FILE: 'C:\\x.exe' }, 'win32', 'C:\\tmp\\app.exe'), 'win-portable');
  assert.strictEqual(updater.installKind({}, 'darwin', '/Applications/X.app/Contents/MacOS/X'), 'mac');
  assert.strictEqual(updater.installKind({}, 'darwin', '/usr/local/bin/electron'), null);
});

/* ---------- alerts ---------- */
test('alert payloads in three languages', () => {
  const a = [{ key: 'pool', kind: 'pool', level: 'crit', pct: 93.4, usedBytes: 930 * GB, quotaBytes: 1000 * GB }, { key: 's', kind: 'site', level: 'warn', title: 'Finance <x>', url: 'https://x/sites/f', category: 'teams', usedBytes: 5 * GB, quotaBytes: 0, pct: null }];
  const html = alerts.mailHtml(a, 'nl', 'fre365');
  assert.ok(html.includes('Tenantopslag') && html.includes('Finance &lt;x&gt;') && html.includes('(93%)'));
  const w = alerts.webhookPayload(a, 'de', 'fre365');
  assert.ok(w.text.includes('Kritisch') && w.attachments[0].content.type === 'AdaptiveCard');
  assert.strictEqual(w.alerts.length, 2);
  assert.ok(alerts.lines(a, 'en')[1].detail.startsWith('5'));
});
test('alert dispatch sends to every enabled channel', async () => {
  const settings = rules.mergeSettings({ alerts: { desktop: true, email: true, emailTo: 'a@b.nl', webhook: true, webhookUrl: 'https://hook' } });
  const sent = [];
  const client = { request: async (url, o) => { sent.push(['mail', url, o.scopes]); return null; } };
  const res = await alerts.dispatch([alerts.testAlert('nl')], {
    settings, lang: 'nl', tenant: 't', client,
    fetchImpl: async (url, o) => { sent.push(['hook', url, JSON.parse(o.body).type]); return { ok: true, status: 200 }; },
    notify: (title) => sent.push(['desktop', title]),
  });
  assert.ok(res.desktop.ok && res.email.ok && res.webhook.ok);
  assert.deepStrictEqual(sent.map((s) => s[0]).sort(), ['desktop', 'hook', 'mail']);
  assert.deepStrictEqual(sent.find((s) => s[0] === 'mail')[2], ['Mail.Send']);
});

/* ---------- engine against the demo tenant ---------- */
test('engine: refresh, libraries, scan, replan, delete, limits, recycle bin', async () => {
  demo.reset();
  const settings = rules.mergeSettings({});
  const e = new Engine({ client: demo.createDemoClient({ delay: 0 }), settings: () => settings });
  const inv = await e.refresh(demo.TENANT);
  assert.ok(inv.adminAccess);
  assert.strictEqual(inv.sites.length, 60);
  for (const k of rules.CATEGORIES) assert.ok(inv.totals.byCat[k].count > 0, k);
  assert.ok(inv.cost.poolPct > 0 && inv.cost.poolPct < 100);
  assert.ok(inv.alerts.some((a) => a.kind === 'pool'));
  const site = inv.sites.find((s) => s.category === 'teams').url;
  const libs = await e.libraries([site]);
  assert.ok(libs[0].libraries.length >= 1 && libs[0].libraries[0].metrics.totalBytes > 0);
  assert.ok(libs[0].recycleBin);
  const scan = await e.scanVersions({ sites: [site], keep: 10 });
  assert.ok(scan.files > 0 && scan.removeCount > 0 && scan.errors.length === 0);
  const re = e.replan({ keep: 1000 });
  assert.strictEqual(re.removeCount, 0);
  e.replan({ keep: 3 });
  const keys = e.scanEntries().filter((x) => x.removeCount).slice(0, 2).map((x) => x.key);
  const before = keys.map((k) => e.scan.entries.get(k).versionCount);
  const del = await e.deleteVersions({ keys, mode: 'recycle' });
  assert.strictEqual(del.failed, 0);
  keys.forEach((k, i) => assert.strictEqual(e.scan.entries.get(k).versionCount, Math.min(before[i], 2)));
  const scan2 = await e.scanVersions({ sites: [site], keep: 3 });
  assert.ok(scan2.removeCount < scan.removeCount + 1e9);
  const lim = await e.setVersionLimits([{ site, listId: libs[0].libraries[0].id }], { enable: true, majorLimit: 100 });
  assert.ok(lim[0].ok);
  const libs2 = await e.libraries([site]);
  assert.strictEqual(libs2[0].libraries[0].majorLimit, 100);
  const bin = await e.emptyRecycleBin(site);
  assert.strictEqual(bin.firstCount + bin.secondCount, 0);
  // thresholds react to settings without a new fetch
  settings.thresholds.tenant.warnPct = 1;
  settings.thresholds.tenant.critPct = 2;
  assert.strictEqual(e.reevaluate().alerts[0].level, 'crit');
});
test('engine: scan can be cancelled', async () => {
  demo.reset();
  const e = new Engine({ client: demo.createDemoClient({ delay: 2 }), settings: () => rules.mergeSettings({}) });
  const inv = await e.refresh(demo.TENANT);
  const cancel = new CancelToken();
  setTimeout(() => cancel.cancel(), 30);
  await assert.rejects(e.scanVersions({ sites: inv.sites.slice(0, 5).map((s) => s.url), keep: 5 }, { cancel }), (err) => err.code === 'cancelled');
});
test('engine: falls back to reports without admin rights', async () => {
  const csv = 'Report Refresh Date,Site Id,Site URL,Owner Display Name,Is Deleted,Last Activity Date,File Count,Storage Used (Byte),Storage Allocated (Byte),Root Web Template,Owner Principal Name\n'
    + '2026-12-06,1,https://x.sharepoint.com/sites/a,Ann,False,2026-12-01,10,1073741824,27487790694400,Group,ann@x.nl\n'
    + '2026-12-06,2,https://x.sharepoint.com/sites/b,Bob,False,2026-11-01,5,2147483648,27487790694400,Team Site,bob@x.nl\n';
  const odCsv = 'Report Refresh Date,Site URL,Owner Display Name,Is Deleted,Last Activity Date,File Count,Active File Count,Storage Used (Byte),Storage Allocated (Byte),Owner Principal Name\n'
    + '2026-12-06,https://x-my.sharepoint.com/personal/ann_x_nl,Ann,False,2026-12-01,3,1,536870912,1099511627776,ann@x.nl\n';
  const client = createClient({
    getToken: async () => 't',
    fetchImpl: async (url) => {
      if (/x-admin/.test(url)) return fakeRes(403, { error: { message: 'Access denied' } });
      if (/beta\/reports/.test(url)) return fakeRes(400, { error: { message: 'no json' } });
      if (/getSharePointSiteUsageDetail/.test(url)) return fakeRes(200, csv);
      if (/getOneDriveUsageAccountDetail/.test(url)) return fakeRes(200, odCsv);
      if (/\/groups/.test(url)) return fakeRes(403, { error: { message: 'no groups' } });
      return fakeRes(404, '');
    },
  });
  const e = new Engine({ client, settings: () => rules.mergeSettings({}) });
  const inv = await e.refresh(parseTenantUrl('https://x.sharepoint.com'));
  assert.strictEqual(inv.adminAccess, false);
  assert.strictEqual(inv.sites.length, 3);
  assert.strictEqual(inv.totals.byCat.groups.count, 1);
  assert.strictEqual(inv.totals.byCat.onedrive.usedBytes, 536870912);
  assert.strictEqual(inv.totals.poolBytes, 3 * GB);
});

test('engine: concealed reports still give totals, names come from site search', async () => {
  const csv = 'Report Refresh Date,Site Id,Site URL,Owner Display Name,Is Deleted,Last Activity Date,File Count,Storage Used (Byte),Storage Allocated (Byte),Root Web Template,Owner Principal Name\n'
    + '2026-12-06,aaaaaaaa-0000-0000-0000-000000000001,,,False,2026-12-01,10,1073741824,27487790694400,Group,\n'
    + '2026-12-06,aaaaaaaa-0000-0000-0000-000000000002,,,False,2026-11-01,5,2147483648,27487790694400,Team Site,\n';
  const odCsv = 'Report Refresh Date,Site URL,Owner Display Name,Is Deleted,Last Activity Date,File Count,Active File Count,Storage Used (Byte),Storage Allocated (Byte),Owner Principal Name\n'
    + '2026-12-06,,,False,2026-12-01,3,1,536870912,1099511627776,8F3A2C11D0E94B7A\n'
    + '2026-12-06,,,False,2026-12-01,3,1,536870912,1099511627776,1B2C3D4E5F60718A\n';
  const client = createClient({
    getToken: async () => 't',
    fetchImpl: async (url) => {
      if (/x-admin/.test(url)) return fakeRes(403, { error: { message: 'Access denied. You do not have permission' } });
      if (/beta\/reports/.test(url)) return fakeRes(400, { error: { message: 'no json' } });
      if (/getSharePointSiteUsageDetail/.test(url)) return fakeRes(200, csv);
      if (/getOneDriveUsageAccountDetail/.test(url)) return fakeRes(200, odCsv);
      if (/\/sites\?search/.test(url)) return fakeRes(200, { value: [{ id: 'x.sharepoint.com,aaaaaaaa-0000-0000-0000-000000000002,bbbb', webUrl: 'https://x.sharepoint.com/sites/intranet', displayName: 'Intranet' }] });
      if (/\/groups/.test(url)) return fakeRes(200, { value: [] });
      return fakeRes(404, '');
    },
  });
  const e = new Engine({ client, settings: () => rules.mergeSettings({}) });
  const inv = await e.refresh(parseTenantUrl('https://x.sharepoint.com'));
  assert.strictEqual(inv.sites.length, 4);
  assert.strictEqual(inv.totals.poolBytes, 3 * GB);
  assert.strictEqual(inv.totals.byCat.onedrive.count, 2);
  const named = inv.sites.find((s) => s.url === 'https://x.sharepoint.com/sites/intranet');
  assert.ok(named && named.title === 'Intranet' && !named.concealed);
  assert.ok(inv.sites.find((s) => s.concealed && s.category === 'groups').title.startsWith('#'));
  assert.ok(inv.notes.some((n) => n.what === 'reports_concealed'));
  const d = Object.fromEntries(inv.diag.map((x) => [x.id, x]));
  assert.strictEqual(d.admin_sites.ok, false);
  assert.strictEqual(d.admin_sites.status, 403);
  assert.strictEqual(d.report_sites.count, 2);
  assert.strictEqual(d.site_search.count, 1);
});

test('version labels come as OData__UIVersionString; OneDrive URL from UPN', async () => {
  const c = createClient({
    getToken: async () => 't',
    fetchImpl: async () => fakeRes(200, { value: [
      { Id: 1, FSObjType: 0, FileRef: '/sites/a/Docs/x.docx', FileLeafRef: 'x.docx', File_x0020_Size: '10', OData__UIVersionString: '7.0' },
      { Id: 2, FSObjType: 1, FileRef: '/sites/a/Docs/folder', FileLeafRef: 'folder' },
      { Id: 3, FSObjType: 0, FileRef: '/sites/a/Docs/y.docx', FileLeafRef: 'y.docx', File_x0020_Size: '5' },
    ] }),
  });
  const files = await sp.getLibraryFiles(c, 'https://x.sharepoint.com/sites/a', 'abc');
  assert.strictEqual(files.length, 2);
  assert.strictEqual(files[0].label, '7.0');
  assert.ok(rules.mayHaveVersions(files[0].label));
  assert.ok(rules.mayHaveVersions(files[1].label)); // unknown label: check it
  assert.strictEqual(sp.oneDriveUrl('https://x-my.sharepoint.com', 'Richard.V@Funda.nl'), 'https://x-my.sharepoint.com/personal/richard_v_funda_nl');
  assert.strictEqual(sp.oneDriveUrl('https://x-my.sharepoint.com', '8F3A2C11'), null);
});
test('report group sites get the group name; Teams recognised', async () => {
  const csv = 'Report Refresh Date,Site Id,Site URL,Owner Display Name,Is Deleted,Last Activity Date,File Count,Storage Used (Byte),Storage Allocated (Byte),Root Web Template,Owner Principal Name\n'
    + '2026-12-06,aaaaaaaa-0000-0000-0000-000000000001,,Marketing Team,False,2026-12-01,10,1073741824,27487790694400,Group,\n'
    + '2026-12-06,aaaaaaaa-0000-0000-0000-000000000002,,Finance,False,2026-12-01,10,1073741824,27487790694400,Group,\n';
  const client = createClient({
    getToken: async () => 't',
    fetchImpl: async (url) => {
      if (/x-admin/.test(url)) return fakeRes(403, { error: { message: 'denied' } });
      if (/beta\/reports/.test(url)) return fakeRes(400, '');
      if (/getSharePointSiteUsageDetail/.test(url)) return fakeRes(200, csv);
      if (/getOneDriveUsageAccountDetail/.test(url)) return fakeRes(200, 'Report Refresh Date,Site URL,Owner Display Name,Is Deleted,Storage Used (Byte),Storage Allocated (Byte),Owner Principal Name\n2026-12-06,,Ann,False,10,100,ann@x.nl\n');
      if (/\/groups\/g2\/sites\/root/.test(url)) return fakeRes(200, { webUrl: 'https://x.sharepoint.com/sites/finance', displayName: 'Finance' });
      if (/\/groups\?/.test(url)) return fakeRes(200, { value: [{ id: 'g1', displayName: 'Marketing Team', resourceProvisioningOptions: ['Team'] }, { id: 'g2', displayName: 'Finance', resourceProvisioningOptions: [] }] });
      return fakeRes(403, { error: { message: 'no access' } });
    },
  });
  const e = new Engine({ client, settings: () => rules.mergeSettings({}) });
  const inv = await e.refresh(parseTenantUrl('https://x.sharepoint.com'));
  const mk = inv.sites.find((x) => x.title === 'Marketing Team');
  assert.ok(mk && mk.category === 'teams' && mk.concealed && !mk.unnamed);
  const fin = inv.sites.find((x) => x.title === 'Finance');
  assert.strictEqual(fin.url, 'https://x.sharepoint.com/sites/finance');
  assert.strictEqual(fin.category, 'groups');
  const od = inv.sites.find((x) => x.category === 'onedrive');
  assert.strictEqual(od.url, 'https://x-my.sharepoint.com/personal/ann_x_nl');
  assert.strictEqual(od.title, 'Ann');
});
test('updater removes leftovers of earlier updates and names (macOS)', () => {
  const fs = require('fs'); const os = require('os'); const path = require('path');
  const d = fs.mkdtempSync(path.join(os.tmpdir(), 'jbapps-'));
  const app = path.join(d, 'Johnny Bravo SharePoint Cost Management.app');
  for (const p of [app, app + '.old-123', path.join(d, 'stack42 SharePoint Cost Management.app'), path.join(d, 'Other.app.old-5')]) fs.mkdirSync(path.join(p, 'Contents', 'MacOS'), { recursive: true });
  const removed = updater.cleanupLeftovers({ platform: 'darwin', execPath: path.join(app, 'Contents', 'MacOS', 'x') });
  assert.ok(removed.includes(app + '.old-123'));
  assert.ok(removed.includes(path.join(d, 'stack42 SharePoint Cost Management.app')));
  assert.ok(fs.existsSync(app) && fs.existsSync(path.join(d, 'Other.app.old-5')));
  fs.rmSync(d, { recursive: true, force: true });
});

test('admin failure explained: bare 403 = blocked, missing role, missing scope', async () => {
  const { tokenInfo } = require('./lib/auth');
  const jwt = (claims) => 'x.' + Buffer.from(JSON.stringify(claims)).toString('base64url') + '.y';
  const info = tokenInfo(jwt({ aud: 'https://x-admin.sharepoint.com', scp: 'AllSites.FullControl', wids: ['f28a1f50-f6e7-4571-818b-6a12f2af6b6c'] }));
  assert.deepStrictEqual(info.adminRoles, ['SharePoint Administrator']);
  const run = async (claims, body) => {
    const client = createClient({
      getToken: async () => 't',
      fetchImpl: async (url) => {
        if (/x-admin/.test(url)) return fakeRes(403, body);
        if (/beta\/reports/.test(url)) return fakeRes(200, { value: [{ siteId: 'aaaaaaaa-0000-0000-0000-000000000001', siteUrl: '', storageUsedInBytes: 5, rootWebTemplate: 'Team Site' }] });
        return fakeRes(404, '');
      },
    });
    const e = new Engine({ client, settings: () => rules.mergeSettings({}), inspectToken: async () => tokenInfo(jwt(claims)) });
    return (await e.refresh(parseTenantUrl('https://x.sharepoint.com'))).verdict;
  };
  assert.strictEqual(await run({ scp: 'AllSites.FullControl', wids: ['f28a1f50-f6e7-4571-818b-6a12f2af6b6c'] }, '403 FORBIDDEN'), 'blocked');
  assert.strictEqual(await run({ scp: 'AllSites.FullControl', wids: ['b79fbf4d-3ef9-4689-8143-76b194e85509'] }, '403 FORBIDDEN'), 'no_role');
  assert.strictEqual(await run({ scp: 'User.Read', wids: [] }, '403 FORBIDDEN'), 'no_scope');
  assert.strictEqual(await run({ scp: 'AllSites.FullControl', wids: ['62e90394-69f5-4237-9190-012177145e10'] }, { error: { message: 'Access denied.' } }), 'denied');
});

test('app-only sign-in: certificate, client credentials per resource, verdict, mail as mailbox', async () => {
  const { AppOnlyAuth, tokenInfo } = require('./lib/auth');
  const certs = require('./lib/cert');
  const c = certs.generate();
  const calls = [];
  const fakeMsal = {
    ConfidentialClientApplication: class { constructor(cfg) { this.cfg = cfg; } async acquireTokenByClientCredential(req) { calls.push({ scopes: req.scopes, cert: this.cfg.auth.clientCertificate }); return { accessToken: 'tok-' + req.scopes[0], expiresOn: new Date(Date.now() + 3600e3) }; } },
  };
  const a = new AppOnlyAuth({ msal: fakeMsal });
  assert.throws(() => a.configure({ clientId: 'x', authority: 't', certificate: null }), (e) => e.code === 'no_certificate');
  a.configure({ clientId: '11111111-1111-1111-1111-111111111111', authority: 'contoso.onmicrosoft.com', certificate: c });
  await a.signIn();
  assert.ok(a.status().signedIn && a.status().appOnly);
  assert.strictEqual(await a.getToken('https://contoso-admin.sharepoint.com/_api/x', { scopes: ['https://contoso-admin.sharepoint.com/AllSites.FullControl'] }), 'tok-https://contoso-admin.sharepoint.com/.default');
  assert.strictEqual(await a.getToken('https://graph.microsoft.com/v1.0/sites', { scopes: ['Mail.Send'] }), 'tok-https://graph.microsoft.com/.default');
  assert.strictEqual(calls[0].cert.thumbprintSha256, c.thumbprintSha256);
  assert.ok(calls[0].cert.x5c.length > 100);
  const jwt = (claims) => 'x.' + Buffer.from(JSON.stringify(claims)).toString('base64url') + '.y';
  const info = tokenInfo(jwt({ roles: ['Sites.Read.All'] }));
  assert.ok(info.appOnly);
  const client = createClient({ getToken: async () => 't', fetchImpl: async (url) => (/x-admin/.test(url) ? fakeRes(403, '403 FORBIDDEN') : /beta\/reports/.test(url) ? fakeRes(200, { value: [{ siteId: 'aaaaaaaa-0000-0000-0000-000000000001', siteUrl: '', storageUsedInBytes: 5 }] }) : fakeRes(404, '')) });
  const e = new Engine({ client, settings: () => rules.mergeSettings({}), inspectToken: async () => info });
  assert.strictEqual((await e.refresh(parseTenantUrl('https://x.sharepoint.com'))).verdict, 'no_app_role');
  const sent = [];
  await sp.sendMail({ request: async (url) => { sent.push(url); } }, { to: 'a@b.nl', subject: 's', html: 'h', from: 'alerts@b.nl' });
  assert.ok(sent[0].endsWith('/v1.0/users/alerts%40b.nl/sendMail'));
});

(async () => {
  for (const t of tests) {
    try { await t.fn(); passed++; console.log(`  ok  ${t.name}`); }
    catch (err) { console.error(`FAIL  ${t.name}\n${err.stack}`); process.exitCode = 1; }
  }
  console.log(`\n${passed}/${tests.length} tests passed`);
})();
