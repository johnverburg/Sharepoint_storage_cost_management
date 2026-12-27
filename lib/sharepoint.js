'use strict';
// Calls to Microsoft Graph and SharePoint Online REST used by the app.
const { parseCsv, normRow } = require('./csv');
const { HttpError } = require('./http');

const GRAPH = 'https://graph.microsoft.com';
const MB = 1024 * 1024;
const ZERO_GUID = '00000000-0000-0000-0000-000000000000';

const num = (v) => {
  const n = typeof v === 'number' ? v : parseFloat(String(v || '').replace(/,/g, ''));
  return Number.isFinite(n) ? n : 0;
};
const guid = (v) => {
  const s = String(v || '').replace(/[{}]/g, '').toLowerCase();
  return /^[0-9a-f-]{36}$/.test(s) && s !== ZERO_GUID ? s : null;
};
const isoOrNull = (v) => {
  if (!v) return null;
  const d = new Date(v);
  return Number.isNaN(d.getTime()) || d.getFullYear() < 2000 ? null : d.toISOString();
};
/** SharePoint REST string literal inside a parameter alias: quote doubled, then URI-encoded. */
const lit = (s) => encodeURIComponent(`'${String(s).replace(/'/g, "''")}'`);
const trimUrl = (u) => String(u || '').replace(/\/+$/, '');

async function getMe(client) {
  return client.request(`${GRAPH}/v1.0/me?$select=displayName,userPrincipalName,mail`);
}

/* ---------------- tenant storage pool ---------------- */

/** Total, used and available tenant storage (the SharePoint pool), in bytes. */
async function getTenantQuota(client, adminUrl) {
  try {
    const r = await client.request(`${adminUrl}/_api/StorageQuotas()?api-version=1.3.2`);
    const rows = (r && (r.value || (r.d && r.d.results))) || [];
    if (rows.length) {
      const total = rows.reduce((s, x) => s + num(x.TenantStorageMB || x.GeoAllocatedStorageMB), 0);
      const used = rows.reduce((s, x) => s + num(x.GeoUsedStorageMB), 0);
      const avail = rows.reduce((s, x) => s + num(x.GeoAvailableStorageMB), 0);
      const tenantTotal = num(rows[0].TenantStorageMB) || total;
      return { source: 'storagequotas', totalBytes: tenantTotal * MB, usedBytes: used * MB, availableBytes: (avail || tenantTotal - used) * MB };
    }
  } catch (err) {
    if (err instanceof HttpError && err.status === 403) throw err;
  }
  // fallback: tenant properties
  const t = await client.request(`${adminUrl}/_api/SPO.Tenant`);
  if (t && (t.StorageQuota || t.StorageQuotaAllocated)) {
    return { source: 'tenant', totalBytes: num(t.StorageQuota) * MB, usedBytes: null, availableBytes: null };
  }
  return null;
}

/* ---------------- site inventory ---------------- */

function fromSiteProperties(p) {
  const url = trimUrl(p.Url);
  return {
    url,
    title: p.Title || '',
    template: p.Template || '',
    groupId: guid(p.GroupId || p.RelatedGroupId),
    owner: p.OwnerName || p.OwnerLoginName || p.Owner || p.OwnerEmail || '',
    usedBytes: num(p.StorageUsage) * MB,
    quotaBytes: num(p.StorageMaximumLevel) * MB,
    warnBytes: num(p.StorageWarningLevel) * MB,
    lastActivity: isoOrNull(p.LastContentModifiedDate),
    isTeams: p.IsTeamsConnected === true || p.IsTeamsChannelConnected === true,
    channelType: p.TeamsChannelType || null,
    locked: p.LockState && p.LockState !== 'Unlock' ? p.LockState : null,
    source: 'admin',
  };
}

function extractArray(r) {
  if (!r) return [];
  if (Array.isArray(r)) return r;
  for (const k of ['value', '_Child_Items_', 'Items', 'results']) if (Array.isArray(r[k])) return r[k];
  if (r.d) return extractArray(r.d.GetSitePropertiesFromSharePointByFilters || r.d);
  return [];
}

/** All site collections, OneDrive included, via the SharePoint admin API (needs the SharePoint admin role). */
async function getSitesFromAdmin(client, adminUrl, { cancel, onProgress } = {}) {
  const out = [];
  let start = null;
  for (let page = 0; page < 500; page++) {
    const filter = { Filter: null, IncludeDetail: true, IncludePersonalSite: 1, StartIndex: start, Template: null };
    let r;
    try {
      r = await client.request(`${adminUrl}/_api/SPO.Tenant/GetSitePropertiesFromSharePointByFilters`, { method: 'POST', cancel, body: { speFilter: filter } });
    } catch (err) {
      if (err.status !== 400) throw err;
      // some tenants only accept the verbose OData form with the parameter's type
      r = await client.request(`${adminUrl}/_api/SPO.Tenant/GetSitePropertiesFromSharePointByFilters`, {
        method: 'POST', cancel, accept: 'application/json;odata=verbose',
        headers: { 'Content-Type': 'application/json;odata=verbose' },
        body: JSON.stringify({ speFilter: { __metadata: { type: 'Microsoft.Online.SharePoint.TenantAdministration.SPOSitePropertiesEnumerableFilter' }, ...filter } }),
      });
    }
    const items = extractArray(r);
    out.push(...items.map(fromSiteProperties).filter((s) => s.url));
    if (onProgress) onProgress(out.length);
    const next = r && (r.NextStartIndexFromSharePoint || (r.d && r.d.NextStartIndexFromSharePoint));
    if (!next || next === start || !items.length) break;
    start = String(next);
  }
  return out;
}

/** Fallback: the hidden list the SharePoint admin centre uses for its "Active sites" page. */
async function getSitesFromAggregatedList(client, adminUrl, { cancel, onProgress } = {}) {
  let rows = null;
  let lastErr = null;
  // the "ALL_SITES" variant also holds OneDrive; older tenants only have the first one
  for (const title of ['DO_NOT_DELETE_SPLIST_TENANTADMIN_ALL_SITES_AGGREGATED_SITECOLLECTIONS', 'DO_NOT_DELETE_SPLIST_TENANTADMIN_AGGREGATED_SITECOLLECTIONS']) {
    try {
      rows = await client.getAll(`${adminUrl}/_api/web/lists/GetByTitle('${title}')/items?$top=5000`, { cancel, onPage: onProgress });
      break;
    } catch (err) {
      if (err.code === 'cancelled' || err.status === 401 || err.status === 403) throw err;
      lastErr = err;
      rows = null;
    }
  }
  if (!rows) throw lastErr;
  return rows
    .filter((r) => r.SiteUrl && !r.TimeDeleted)
    .map((r) => ({
      url: trimUrl(r.SiteUrl),
      title: r.Title || '',
      template: r.TemplateName || '',
      groupId: guid(r.GroupId),
      owner: r.SiteOwnerName || r.SiteOwnerEmail || '',
      usedBytes: num(r.StorageUsed),
      quotaBytes: num(r.StorageQuota),
      warnBytes: 0,
      lastActivity: isoOrNull(r.LastActivityOn),
      isTeams: false,
      source: 'adminlist',
    }));
}

/** Graph usage report; tries the JSON (beta) form first, then the CSV (v1.0) form. */
async function getReport(client, name, { cancel } = {}) {
  try {
    const rows = await client.getAll(`${GRAPH}/beta/reports/${name}(period='D7')?$format=application/json`, { cancel, accept: 'application/json' });
    if (rows.length) return rows.map(normRow);
  } catch (err) {
    if (err.code === 'cancelled') throw err;
  }
  const text = await client.request(`${GRAPH}/v1.0/reports/${name}(period='D7')`, { cancel, accept: '*/*', as: 'text' });
  return parseCsv(text).map(normRow);
}

const isUrl = (u) => /^https:\/\//i.test(String(u || ''));
const shortId = (v) => String(v || '').replace(/[^a-z0-9]/gi, '').slice(0, 8).toUpperCase();

async function getSitesFromReports(client, opts = {}) {
  const rows = await getReport(client, 'getSharePointSiteUsageDetail', opts);
  return rows
    .filter((r) => String(r.isdeleted).toLowerCase() !== 'true')
    .map((r, i) => ({
      // with "concealed names" on, URL and owner are hashes; the row is kept under a stand-in key
      url: isUrl(r.siteurl) ? trimUrl(r.siteurl) : `concealed:site:${r.siteid || r.siteurl || i}`,
      concealed: !isUrl(r.siteurl),
      concealedId: isUrl(r.siteurl) ? null : shortId(r.siteid || r.siteurl || i),
      title: '',
      template: r.rootwebtemplate || '',
      groupId: null,
      owner: r.ownerdisplayname || r.ownerprincipalname || '',
      ownerName: r.ownerdisplayname || '',
      usedBytes: num(r.storageusedinbytes),
      quotaBytes: num(r.storageallocatedinbytes),
      warnBytes: 0,
      lastActivity: isoOrNull(r.lastactivitydate),
      isTeams: /team channel/i.test(r.rootwebtemplate || ''),
      siteId: r.siteid || null,
      source: 'report',
    }));
}

/**
 * Looks a site collection up by its id (as in the usage report) through Graph:
 * /sites/{host},{site collection id} returns its root web. null when not found or no access.
 */
async function getSiteById(client, host, siteId, { cancel } = {}) {
  const id = String(siteId || '').toLowerCase();
  if (!/^[0-9a-f-]{36}$/.test(id)) return null;
  try {
    const r = await client.request(`${GRAPH}/v1.0/sites/${host},${id}?$select=id,webUrl,displayName,name`, { cancel, accept: 'application/json' });
    return r && r.webUrl ? { url: trimUrl(r.webUrl), title: r.displayName || r.name || '' } : null;
  } catch (err) {
    if (err.code === 'cancelled') throw err;
    if (err.status === 404 || err.status === 403 || err.status === 400) return null;
    throw err;
  }
}

/** All site collections through Graph (application permission only): site collection id -> { url, title }. */
async function getAllSitesGraph(client, { cancel } = {}) {
  const map = new Map();
  const rows = await client.getAll(`${GRAPH}/v1.0/sites/getAllSites?$select=id,webUrl,displayName&$top=999`, { cancel, accept: 'application/json' });
  for (const s of rows) {
    const parts = String(s.id || '').split(',');
    if (parts.length >= 2 && s.webUrl) {
      const key = parts[1].toLowerCase();
      if (!map.has(key) || s.webUrl.length < map.get(key).url.length) map.set(key, { url: trimUrl(s.webUrl), title: s.displayName || '' });
    }
  }
  return map;
}

/** Root site of a Microsoft 365 group (null when the account cannot open it). */
async function getGroupSite(client, groupId, { cancel } = {}) {
  try {
    const r = await client.request(`${GRAPH}/v1.0/groups/${groupId}/sites/root?$select=id,webUrl,displayName`, { cancel, accept: 'application/json' });
    return r && r.webUrl ? { url: trimUrl(r.webUrl), title: r.displayName || '' } : null;
  } catch (err) {
    if (err.code === 'cancelled') throw err;
    if ([400, 403, 404].includes(err.status)) return null;
    throw err;
  }
}

/** Site collections through SharePoint search: site collection id -> { url, title }. */
async function searchSiteCollections(client, rootUrl, { cancel } = {}) {
  const map = new Map();
  const q = encodeURIComponent("'contentclass:STS_Site'");
  const props = encodeURIComponent("'Title,SPSiteUrl,SiteId,Path'");
  for (let start = 0; start < 20000; start += 500) {
    const r = await client.request(`${rootUrl}/_api/search/query?querytext=${q}&selectproperties=${props}&rowlimit=500&startrow=${start}&trimduplicates=false`, { cancel });
    const table = r && r.PrimaryQueryResult && r.PrimaryQueryResult.RelevantResults && r.PrimaryQueryResult.RelevantResults.Table;
    const rows = (table && table.Rows) || [];
    for (const row of rows) {
      const cells = Object.fromEntries((row.Cells || []).map((c) => [c.Key, c.Value]));
      const id = String(cells.SiteId || '').replace(/[{}]/g, '').toLowerCase();
      const url = cells.SPSiteUrl || cells.Path;
      if (id && url) map.set(id, { url: trimUrl(url), title: cells.Title || '' });
    }
    if (rows.length < 500) break;
  }
  return map;
}

/** Sites the signed-in user can find through Graph search: site collection id -> { url, title }. */
async function searchSites(client, { cancel } = {}) {
  const map = new Map();
  let next = `${GRAPH}/v1.0/sites?search=*&$select=id,webUrl,displayName&$top=999`;
  for (let page = 0; next && page < 20; page++) {
    const r = await client.request(next, { cancel, accept: 'application/json' });
    for (const s of (r && r.value) || []) {
      const parts = String(s.id || '').split(',');
      if (parts.length >= 2 && s.webUrl) {
        const key = parts[1].toLowerCase();
        // the root web of a site collection wins over subsites
        if (!map.has(key) || s.webUrl.length < map.get(key).url.length) map.set(key, { url: trimUrl(s.webUrl), title: s.displayName || '' });
      }
    }
    next = r && r['@odata.nextLink'];
  }
  return map;
}

/** OneDrive URL of a user: https://tenant-my.sharepoint.com/personal/john_contoso_com */
function oneDriveUrl(myUrl, upn) {
  if (!myUrl || !/^[^@\s]+@[^@\s]+$/.test(String(upn || ''))) return null;
  return `${myUrl}/personal/${String(upn).toLowerCase().replace(/[^a-z0-9]/g, '_')}`;
}

async function getOneDrivesFromReports(client, opts = {}) {
  const rows = await getReport(client, 'getOneDriveUsageAccountDetail', opts);
  return rows
    .filter((r) => String(r.isdeleted).toLowerCase() !== 'true')
    .map((r, i) => {
      const upn = r.ownerprincipalname || '';
      const built = isUrl(r.siteurl) ? trimUrl(r.siteurl) : oneDriveUrl(opts.myUrl, upn);
      const hidden = !built;
      return {
        url: hidden ? `concealed:onedrive:${upn || r.siteurl || i}` : built,
        concealed: hidden,
        concealedId: hidden ? shortId(upn || r.siteurl || i) : null,
        title: hidden ? '' : r.ownerdisplayname || upn || '',
        template: 'SPSPERS',
        groupId: null,
        owner: hidden ? '' : upn || r.ownerdisplayname || '',
        usedBytes: num(r.storageusedinbytes),
        quotaBytes: num(r.storageallocatedinbytes),
        warnBytes: 0,
        lastActivity: isoOrNull(r.lastactivitydate),
        isTeams: false,
        source: 'report',
      };
    });
}

/** Microsoft 365 groups: id -> { name, isTeam }. */
async function getGroups(client, { cancel } = {}) {
  const rows = await client.getAll(
    `${GRAPH}/v1.0/groups?$filter=groupTypes/any(c:c eq 'Unified')&$select=id,displayName,resourceProvisioningOptions,mail&$top=999`,
    { cancel, accept: 'application/json' }
  );
  const map = new Map();
  for (const g of rows) {
    map.set(String(g.id).toLowerCase(), {
      name: g.displayName || '',
      mail: g.mail || '',
      isTeam: Array.isArray(g.resourceProvisioningOptions) && g.resourceProvisioningOptions.includes('Team'),
    });
  }
  return map;
}

/* ---------------- libraries, versions, recycle bin ---------------- */

const SKIP_LIB = /^(PreservationHoldLibrary|FormServerTemplates|_catalogs|Style Library|SiteAssets\/__siteIcon__)/i;

async function getLibraries(client, siteUrl, { cancel } = {}) {
  const sel = 'Id,Title,BaseTemplate,BaseType,Hidden,IsCatalog,IsSystemList,ItemCount,EnableVersioning,EnableMinorVersions,MajorVersionLimit,MajorWithMinorVersionsLimit,RootFolder/ServerRelativeUrl';
  const lists = await client.getAll(`${siteUrl}/_api/web/lists?$select=${sel}&$expand=RootFolder&$filter=BaseType eq 1`, { cancel });
  return lists
    .filter((l) => !l.Hidden && !l.IsCatalog && !l.IsSystemList)
    .map((l) => ({
      id: String(l.Id).toLowerCase(),
      title: l.Title,
      url: l.RootFolder && l.RootFolder.ServerRelativeUrl,
      itemCount: l.ItemCount || 0,
      versioning: Boolean(l.EnableVersioning),
      minor: Boolean(l.EnableMinorVersions),
      majorLimit: l.MajorVersionLimit || 0,
      minorLimit: l.MajorWithMinorVersionsLimit || 0,
    }))
    .filter((l) => l.url && !SKIP_LIB.test(l.url.split('/').pop()));
}

/** Total size (with versions and metadata) and the size of the current file streams. */
async function getFolderMetrics(client, siteUrl, serverRelativeUrl, { cancel } = {}) {
  try {
    const r = await client.request(`${siteUrl}/_api/web/GetFolderByServerRelativePath(decodedurl=@a)/StorageMetrics?@a=${lit(serverRelativeUrl)}`, { cancel });
    return { totalBytes: num(r.TotalSize), streamBytes: num(r.TotalFileStreamSize), fileCount: num(r.TotalFileCount) };
  } catch (err) {
    if (err.code === 'cancelled') throw err;
    return null;
  }
}

/** All files in a library (id, path, size, version label), paged by id so it works past 5,000 items. */
async function getLibraryFiles(client, siteUrl, listId, { cancel, onPage } = {}) {
  const sel = 'Id,FileRef,FileLeafRef,FSObjType,File_x0020_Size,_UIVersionString,Modified,CheckoutUser/Title';
  return (await client.getAll(
    `${siteUrl}/_api/web/lists(guid'${listId}')/items?$select=${sel}&$expand=CheckoutUser&$orderby=Id&$top=5000`,
    { cancel, onPage }
  )).filter((i) => Number(i.FSObjType) === 0).map((i) => ({
    id: i.Id,
    path: i.FileRef,
    name: i.FileLeafRef,
    size: num(i.File_x0020_Size),
    // SharePoint renames fields that start with "_" in JSON: _UIVersionString -> OData__UIVersionString
    label: i.OData__UIVersionString || i._UIVersionString || null,
    modified: i.Modified,
    checkedOutTo: i.CheckoutUser && i.CheckoutUser.Title ? i.CheckoutUser.Title : null,
  }));
}

async function getFileVersions(client, siteUrl, serverRelativeUrl, { cancel } = {}) {
  const r = await client.getAll(
    `${siteUrl}/_api/web/GetFileByServerRelativePath(decodedurl=@a)/Versions?$select=ID,VersionLabel,Size,Created,IsCurrentVersion&@a=${lit(serverRelativeUrl)}`,
    { cancel }
  );
  return r.filter((v) => !v.IsCurrentVersion).map((v) => ({ id: v.ID, label: v.VersionLabel, size: num(v.Size), created: v.Created }));
}

async function removeFileVersion(client, siteUrl, serverRelativeUrl, versionId, { recycle = true, cancel } = {}) {
  const op = recycle ? 'RecycleByID' : 'DeleteByID';
  await client.request(`${siteUrl}/_api/web/GetFileByServerRelativePath(decodedurl=@a)/Versions/${op}(vid=${Number(versionId)})?@a=${lit(serverRelativeUrl)}`, { method: 'POST', cancel });
}

/** Changes the version settings of a library. majorLimit 0 leaves the current value. */
async function setVersionLimits(client, siteUrl, listId, { enable = true, majorLimit = 0, minorLimit = null } = {}) {
  const body = { __metadata: { type: 'SP.List' }, EnableVersioning: Boolean(enable) };
  if (majorLimit > 0) body.MajorVersionLimit = Math.round(majorLimit);
  if (minorLimit !== null && minorLimit >= 0) body.MajorWithMinorVersionsLimit = Math.round(minorLimit);
  await client.request(`${siteUrl}/_api/web/lists(guid'${listId}')`, {
    method: 'POST',
    accept: 'application/json;odata=verbose',
    headers: { 'Content-Type': 'application/json;odata=verbose', 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' },
    body: JSON.stringify(body),
  });
}

/** Size of the site collection recycle bin, split into first and second stage. */
async function getRecycleBin(client, siteUrl, { cancel } = {}) {
  const r = await client.request(`${siteUrl}/_api/site/RecycleBin?$select=Size,ItemState&$top=5000`, { cancel });
  const items = extractArray(r);
  let first = 0; let second = 0; let n1 = 0; let n2 = 0;
  for (const i of items) {
    const st = String(i.ItemState);
    if (st === '2' || /second/i.test(st)) { second += num(i.Size); n2++; } else { first += num(i.Size); n1++; }
  }
  return { firstBytes: first, secondBytes: second, firstCount: n1, secondCount: n2, truncated: items.length >= 5000 };
}

/** Permanently empties the site collection recycle bin (both stages). */
async function emptyRecycleBin(client, siteUrl) {
  await client.request(`${siteUrl}/_api/site/RecycleBin/DeleteAll()`, { method: 'POST' });
  await client.request(`${siteUrl}/_api/site/RecycleBin/DeleteAllSecondStageItems()`, { method: 'POST' });
}

/* ---------------- mail ---------------- */

async function sendMail(client, { to, subject, html, from = null }) {
  const recipients = String(to || '').split(/[;,\s]+/).filter((x) => /@/.test(x)).map((a) => ({ emailAddress: { address: a } }));
  if (!recipients.length) throw Object.assign(new Error('no recipients'), { code: 'no_recipients' });
  // app-only has no "me": it sends as the configured mailbox
  const path = from ? `users/${encodeURIComponent(from)}/sendMail` : 'me/sendMail';
  await client.request(`${GRAPH}/v1.0/${path}`, {
    method: 'POST',
    accept: 'application/json',
    headers: { 'Content-Type': 'application/json' },
    body: { message: { subject, body: { contentType: 'HTML', content: html }, toRecipients: recipients }, saveToSentItems: true },
    scopes: ['Mail.Send'],
  });
}

module.exports = {
  GRAPH, MB, num, guid, lit,
  getMe, getTenantQuota, getSitesFromAdmin, getSitesFromAggregatedList, getSitesFromReports, getOneDrivesFromReports, getGroups, searchSites, getSiteById, getGroupSite, getAllSitesGraph, searchSiteCollections, oneDriveUrl,
  getLibraries, getFolderMetrics, getLibraryFiles, getFileVersions, removeFileVersion, setVersionLimits,
  getRecycleBin, emptyRecycleBin, sendMail, extractArray, fromSiteProperties,
};
