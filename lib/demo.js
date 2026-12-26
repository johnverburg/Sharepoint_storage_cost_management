'use strict';
// Demo tenant: a fake client that answers the Graph and SharePoint calls the app makes, so the app
// can be tried (and tested) without a Microsoft 365 tenant. Type "demo" as the URL.
const MB = 1024 * 1024;
const GB = 1024 * MB;
const DAY = 86400000;

const TENANT = {
  tenant: 'contoso',
  rootUrl: 'https://contoso.sharepoint.com',
  adminUrl: 'https://contoso-admin.sharepoint.com',
  myUrl: 'https://contoso-my.sharepoint.com',
  siteUrl: null,
};

function rng(seed) {
  let s = seed >>> 0;
  return () => { s = (s * 1664525 + 1013904223) >>> 0; return s / 4294967296; };
}

const TEAMS = ['Sales Benelux', 'Marketing', 'Product Development', 'Customer Support', 'Finance', 'HR', 'IT Operations', 'Data & Analytics', 'Legal', 'Facilities', 'Project Atlas', 'Project Nova', 'Management Team', 'Partner Program', 'Brand Studio', 'Recruitment'];
const GROUPS = ['Board Communication', 'Works Council', 'Social Committee', 'Security Champions', 'Innovation Lab', 'Procurement', 'Office Utrecht', 'Office Amsterdam'];
const SITES = ['Intranet', 'Policies', 'Templates', 'Archive 2019', 'Archive 2020', 'Archive 2021', 'Knowledge Base', 'Brand Assets', 'Contracts', 'Quality Manual', 'Media Library', 'Training'];
const PEOPLE = ['Anna de Vries', 'Bram Jansen', 'Chloé Bakker', 'Daan Visser', 'Eva Smit', 'Finn Meijer', 'Gijs de Boer', 'Hanna Mulder', 'Iris de Groot', 'Jasper Bos', 'Kim Vos', 'Lars Peters', 'Mila Hendriks', 'Noah van Leeuwen', 'Olivia Dekker', 'Pim Brouwer', 'Roos de Wit', 'Sem Dijkstra', 'Tess Smits', 'Vince de Graaf'];
const slug = (s) => s.replace(/[^A-Za-z0-9]/g, '');

function build() {
  const r = rng(42);
  const sites = [];
  const groups = [];
  const add = (o) => sites.push({ quotaMB: 25 * 1024 * 1024, lastDays: Math.floor(r() * 120), ...o });
  TEAMS.forEach((n, i) => {
    const id = `1a2b3c4d-0000-4000-8000-${String(100000000000 + i).slice(-12)}`;
    groups.push({ id, displayName: n, resourceProvisioningOptions: ['Team'] });
    add({ url: `${TENANT.rootUrl}/sites/${slug(n)}`, title: n, template: 'GROUP#0', groupId: id, usedMB: Math.round((r() ** 2) * 330 * 1024 + 2000), owner: PEOPLE[i % PEOPLE.length], teams: true });
    if (i % 4 === 1) add({ url: `${TENANT.rootUrl}/sites/${slug(n)}-Confidential`, title: `${n} - Confidential`, template: 'TEAMCHANNEL#0', groupId: null, usedMB: Math.round(r() * 40 * 1024 + 500), owner: PEOPLE[(i + 3) % PEOPLE.length], channel: 'Private' });
  });
  GROUPS.forEach((n, i) => {
    const id = `5e6f7a8b-0000-4000-8000-${String(200000000000 + i).slice(-12)}`;
    groups.push({ id, displayName: n, resourceProvisioningOptions: [] });
    add({ url: `${TENANT.rootUrl}/sites/${slug(n)}`, title: n, template: 'GROUP#0', groupId: id, usedMB: Math.round(r() * 30 * 1024 + 300), owner: PEOPLE[(i + 5) % PEOPLE.length] });
  });
  SITES.forEach((n, i) => {
    add({ url: i === 0 ? TENANT.rootUrl : `${TENANT.rootUrl}/sites/${slug(n)}`, title: n, template: i === 0 ? 'SITEPAGEPUBLISHING#0' : 'STS#3', usedMB: Math.round((r() ** 1.5) * 560 * 1024 + 1000), owner: 'SharePoint Admin', quotaMB: i === 3 || i === 4 ? 1200 * 1024 : 25 * 1024 * 1024 });
  });
  PEOPLE.forEach((n, i) => {
    const upn = n.toLowerCase().replace(/ /g, '.').replace(/é/g, 'e') + '@contoso.com';
    add({ url: `${TENANT.myUrl}/personal/${upn.replace(/[.@]/g, '_')}`, title: n, template: 'SPSPERS#10', usedMB: Math.round((r() ** 2) * 950 * 1024 + 200), owner: upn, quotaMB: 1024 * 1024 });
  });
  // make a few sites cross thresholds
  sites[3].quotaMB = Math.round(sites[3].usedMB / 0.86);
  sites[7].quotaMB = Math.round(sites[7].usedMB / 0.97);
  sites[sites.length - 2].usedMB = 990 * 1024;
  const libs = new Map();
  return { sites, groups, libs };
}

let DB = null;
function db() { if (!DB) DB = build(); return DB; }

function siteLibs(siteUrl) {
  const d = db();
  const key = siteUrl.toLowerCase();
  if (d.libs.has(key)) return d.libs.get(key);
  const r = rng([...key].reduce((s, c) => s + c.charCodeAt(0) * 31, 7));
  const base = new URL(siteUrl).pathname.replace(/\/$/, '');
  const names = /\/personal\//.test(siteUrl) ? [['Documents', 'Documents']] : [['Documents', 'Shared Documents'], ['Projects', 'Projects'], ['Site Pages', 'SitePages']];
  const now = Date.now();
  const list = names.map(([title, url], li) => {
    const files = [];
    const n = 15 + Math.floor(r() * 50);
    for (let i = 0; i < n; i++) {
      const ext = ['docx', 'xlsx', 'pptx', 'pdf', 'mp4', 'vsdx'][Math.floor(r() * 6)];
      const size = Math.round((ext === 'mp4' ? 80 : ext === 'pptx' ? 12 : 1.5) * MB * (0.2 + r()));
      const vCount = r() < 0.25 ? 0 : Math.floor(r() ** 2 * 140) + 1;
      const versions = [];
      for (let v = 1; v <= vCount; v++) versions.push({ ID: v * 512, VersionLabel: `${v}.0`, Size: Math.round(size * (0.7 + r() * 0.3)), Created: new Date(now - (vCount - v + 1) * DAY * (1 + r() * 6)).toISOString(), IsCurrentVersion: false });
      files.push({
        Id: i + 1, FSObjType: 0, FileLeafRef: `${['Plan', 'Report', 'Budget', 'Overview', 'Proposal', 'Minutes', 'Design', 'Roadmap'][i % 8]} ${2021 + (i % 5)}-${i}.${ext}`,
        File_x0020_Size: size, _UIVersionString: `${vCount + 1}.0`, Modified: new Date(now - r() * 90 * DAY).toISOString(), versions,
      });
      files[i].FileRef = `${base}/${url}/${files[i].FileLeafRef}`;
    }
    return { Id: `a0b1c2d3-0000-4000-8000-${String(300000000000 + li).slice(-12)}`, Title: title, BaseType: 1, Hidden: false, IsCatalog: false, IsSystemList: false, ItemCount: files.length, EnableVersioning: true, EnableMinorVersions: false, MajorVersionLimit: 500, MajorWithMinorVersionsLimit: 0, RootFolder: { ServerRelativeUrl: `${base}/${url}` }, files };
  });
  const bin = Array.from({ length: Math.floor(r() * 30) }, (_, i) => ({ Size: Math.round(r() * 40 * MB), ItemState: i % 3 === 0 ? 2 : 1 }));
  const entry = { lists: list, bin };
  d.libs.set(key, entry);
  return entry;
}

const wait = (ms) => new Promise((r) => setTimeout(r, ms));

function siteFor(url) {
  const d = db();
  const m = /^(https:\/\/[^/]+(?:\/(?:sites|teams|personal)\/[^/]+)?)\/_api\//i.exec(url);
  const base = m ? m[1] : null;
  return d.sites.find((s) => s.url.toLowerCase() === String(base).toLowerCase()) ? base : null;
}

function alias(url) {
  const m = /@a=([^&]+)/.exec(url);
  if (!m) return null;
  return decodeURIComponent(m[1]).replace(/^'|'$/g, '').replace(/''/g, "'");
}

function createDemoClient({ delay = 25 } = {}) {
  async function request(url, opts = {}) {
    if (opts.cancel) opts.cancel.check();
    await wait(delay);
    const d = db();
    const method = opts.method || 'GET';
    if (process.env.JB_DEMO_CONCEALED) {
      // dev only: an account without SharePoint admin rights and concealed report names
      if (/-admin\.sharepoint/i.test(url)) throw Object.assign(new Error('Access denied. You do not have permission to perform this action or access this resource.'), { status: 403, code: 'forbidden' });
      const hash = (x) => [...x].reduce((h, ch) => ((h * 31 + ch.charCodeAt(0)) >>> 0), 7).toString(16).toUpperCase().padStart(8, '0');
      if (/getSharePointSiteUsageDetail/i.test(url)) return { value: d.sites.filter((x) => !/SPSPERS/.test(x.template)).map((x) => ({ siteId: hash(x.url) + '-0000-0000-0000-000000000000', siteUrl: '', storageUsedInBytes: x.usedMB * MB, storageAllocatedInBytes: x.quotaMB * MB, rootWebTemplate: /GROUP/.test(x.template) ? 'Group' : 'Team Site', lastActivityDate: '2026-12-01', isDeleted: false })) };
      if (/getOneDriveUsageAccountDetail/i.test(url)) return { value: d.sites.filter((x) => /SPSPERS/.test(x.template)).map((x) => ({ ownerPrincipalName: hash(x.owner), siteUrl: '', storageUsedInBytes: x.usedMB * MB, storageAllocatedInBytes: x.quotaMB * MB, lastActivityDate: '2026-12-01', isDeleted: false })) };
      const byId = /\/v1\.0\/sites\/[^,/]+,([0-9a-f-]{36})/i.exec(url);
      if (byId) {
        const i = d.sites.findIndex((x) => `${hash(x.url).toLowerCase()}-0000-0000-0000-000000000000` === byId[1].toLowerCase());
        if (i >= 0 && i % 2 === 0) return { id: 'x', webUrl: d.sites[i].url, displayName: d.sites[i].title };
        throw Object.assign(new Error('Access denied'), { status: 403 });
      }
      if (/\/sites\?search/i.test(url)) return { value: d.sites.slice(0, 10).map((x) => ({ id: `contoso.sharepoint.com,${hash(x.url).toLowerCase()}-0000-0000-0000-000000000000,w`, webUrl: x.url, displayName: x.title })) };
    }
    if (/StorageQuotas/i.test(url)) {
      const used = d.sites.filter((s) => !/SPSPERS/.test(s.template)).reduce((s, x) => s + x.usedMB, 0);
      const total = 1024 * 1024 + 10 * 1024 * 420;
      return { value: [{ TenantStorageMB: total, GeoAllocatedStorageMB: total, GeoUsedStorageMB: used, GeoAvailableStorageMB: total - used }] };
    }
    if (/GetSitePropertiesFromSharePointByFilters/i.test(url)) {
      return {
        value: d.sites.map((s) => ({
          Url: s.url, Title: s.title, Template: s.template, GroupId: s.groupId || '00000000-0000-0000-0000-000000000000', Owner: s.owner,
          StorageUsage: s.usedMB, StorageMaximumLevel: s.quotaMB, StorageWarningLevel: Math.round(s.quotaMB * 0.9),
          LastContentModifiedDate: new Date(Date.now() - s.lastDays * DAY).toISOString(), IsTeamsConnected: Boolean(s.teams), IsTeamsChannelConnected: Boolean(s.channel), TeamsChannelType: s.channel || null,
        })),
        NextStartIndexFromSharePoint: null,
      };
    }
    if (/graph\.microsoft\.com\/v1\.0\/groups/i.test(url)) return { value: d.groups };
    if (/graph\.microsoft\.com\/v1\.0\/me\/sendMail/i.test(url)) return null;
    const site = siteFor(url);
    if (!site) throw Object.assign(new Error('Not found (demo)'), { status: 404, code: 'not_found' });
    const L = siteLibs(site);
    if (/\/_api\/web\/lists\?/i.test(url)) return { value: L.lists.map(({ files, ...l }) => l) };
    if (/StorageMetrics/i.test(url)) {
      const folder = alias(url);
      const l = L.lists.find((x) => x.RootFolder.ServerRelativeUrl === folder);
      const stream = l.files.reduce((s, f) => s + f.File_x0020_Size, 0);
      const vers = l.files.reduce((s, f) => s + f.versions.reduce((a, v) => a + v.Size, 0), 0);
      return { TotalSize: stream + vers + l.files.length * 40000, TotalFileStreamSize: stream, TotalFileCount: l.files.length };
    }
    if (/\/_api\/site\/RecycleBin\?/i.test(url)) return { value: L.bin };
    if (/RecycleBin\/(DeleteAll|DeleteAllSecondStageItems)\(\)/i.test(url)) { L.bin = []; return null; }
    let m = /\/lists\(guid'([^']+)'\)\/items/i.exec(url);
    if (m) {
      const l = L.lists.find((x) => x.Id === m[1]);
      return { value: l.files.map(({ versions, _UIVersionString, ...f }) => ({ ...f, OData__UIVersionString: `${versions.length + 1}.0` })) };
    }
    m = /\/lists\(guid'([^']+)'\)$/i.exec(url.split('?')[0]);
    if (m && method === 'POST') {
      const l = L.lists.find((x) => x.Id === m[1]);
      const body = JSON.parse(opts.body);
      for (const k of ['EnableVersioning', 'MajorVersionLimit', 'MajorWithMinorVersionsLimit']) if (k in body) l[k] = body[k];
      return null;
    }
    const path = alias(url);
    const file = path && L.lists.flatMap((l) => l.files).find((f) => f.FileRef === path);
    if (/\/Versions\/(RecycleByID|DeleteByID)\(vid=(\d+)\)/i.test(url)) {
      const vid = parseInt(/vid=(\d+)/.exec(url)[1], 10);
      if (!file) throw Object.assign(new Error('File not found (demo)'), { status: 404 });
      file.versions = file.versions.filter((v) => v.ID !== vid);
      return null;
    }
    if (/\/Versions\?/i.test(url)) {
      if (!file) throw Object.assign(new Error('File not found (demo)'), { status: 404 });
      return { value: file.versions };
    }
    throw Object.assign(new Error('Unsupported demo call: ' + url), { status: 400 });
  }
  async function getAll(url, opts = {}) {
    const r = await request(url, opts);
    const v = (r && r.value) || [];
    if (opts.onPage) opts.onPage(v.length);
    return v;
  }
  return { request, getAll, demo: true };
}

/** A year of made-up history that ends at the current inventory, for the trend chart. */
function history(inv) {
  const out = [];
  const now = Date.now();
  for (let i = 52; i >= 0; i--) {
    const f = 1 - i * 0.0085 + Math.sin(i / 3) * 0.004;
    out.push({
      day: new Date(now - i * 7 * DAY).toISOString().slice(0, 10), tenant: inv.tenant,
      poolUsedBytes: inv.cost.poolUsedBytes * f, poolTotalBytes: inv.cost.poolTotalBytes,
      byCat: Object.fromEntries(Object.entries(inv.totals.byCat).map(([k, v]) => [k, v.usedBytes * f])),
      monthly: inv.cost.monthly * f,
    });
  }
  return out;
}

function reset() { DB = null; }

module.exports = { TENANT, createDemoClient, history, reset, GB };
