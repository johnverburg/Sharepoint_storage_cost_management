'use strict';
// Sign-in with Microsoft Entra ID (delegated, authorization code + PKCE via the system browser).
// One interactive sign-in; tokens for Graph and each SharePoint host are then fetched silently
// with the refresh token. The MSAL token cache is stored encrypted (Electron safeStorage).
const fs = require('fs');

const GRAPH_SCOPES = ['User.Read', 'Sites.Read.All', 'Reports.Read.All', 'Group.Read.All'];
const MAIL_SCOPES = ['Mail.Send'];

/**
 * Accepts any SharePoint Online URL of the tenant (root, admin centre, OneDrive or a site) and
 * returns the tenant name and the three hosts the app needs.
 */
function parseTenantUrl(input) {
  let s = String(input || '').trim();
  if (!s) throw Object.assign(new Error('empty'), { code: 'url_empty' });
  if (!/^https?:\/\//i.test(s)) s = 'https://' + s;
  let u;
  try { u = new URL(s); } catch (_) { throw Object.assign(new Error('invalid'), { code: 'url_invalid' }); }
  const m = /^([a-z0-9][a-z0-9-]*?)(-admin|-my)?\.sharepoint\.(com|us|de|cn)$/i.exec(u.hostname);
  if (!m) throw Object.assign(new Error('not sharepoint'), { code: 'url_not_spo' });
  const tenant = m[1].toLowerCase();
  const tld = m[3].toLowerCase();
  const root = `https://${tenant}.sharepoint.${tld}`;
  return {
    tenant,
    rootUrl: root,
    adminUrl: `https://${tenant}-admin.sharepoint.${tld}`,
    myUrl: `https://${tenant}-my.sharepoint.${tld}`,
    defaultAuthority: `${tenant}.onmicrosoft.com`,
    // a site URL the user typed (e.g. /sites/finance) is kept so it can be preselected for cleanup
    siteUrl: /^\/(sites|teams|personal)\//i.test(u.pathname) ? `${u.origin}${u.pathname.replace(/\/+$/, '')}` : null,
  };
}

function scopesFor(url) {
  const host = new URL(url).host.toLowerCase();
  if (host === 'graph.microsoft.com') return GRAPH_SCOPES;
  // ".default" = the SharePoint permissions the admin consented to; works for every tenant host,
  // including the admin centre (tenant-admin.sharepoint.com) and OneDrive (tenant-my).
  return [`https://${host}/.default`];
}

/** Scope used to ask consent for SharePoint at sign-in (".default" cannot be mixed with Graph scopes). */
function consentScopesFor(url) {
  return [`https://${new URL(url).host.toLowerCase()}/AllSites.FullControl`];
}

const PAGE = (title, text) => `<!doctype html><meta charset="utf-8"><title>${title}</title>
<body style="font:15px -apple-system,Segoe UI,sans-serif;display:grid;place-items:center;height:90vh;margin:0;background:#f0f0f2;color:#1c1c1e">
<div style="text-align:center"><div style="width:56px;height:56px;border-radius:50%;background:#ffc629;margin:0 auto 18px"></div>
<h2 style="margin:0 0 6px">Johnny Bravo SharePoint Cost Management</h2><p style="color:#696971">${text}</p></div>`;

class Auth {
  /**
   * @param {object} o
   * @param {string} o.cacheFile     path of the encrypted token cache
   * @param {object} o.protect       { encrypt(string)->Buffer, decrypt(Buffer)->string }
   * @param {function} o.openBrowser async (url) => void
   * @param {object} [o.msal]        injectable @azure/msal-node (tests)
   */
  constructor({ cacheFile, protect, openBrowser, msal, log = () => {} }) {
    this.cacheFile = cacheFile;
    this.protect = protect;
    this.openBrowser = openBrowser;
    this.msal = msal || require('@azure/msal-node');
    this.log = log;
    this.pca = null;
    this.account = null;
    this.config = null;
    this.tokens = new Map(); // scope key -> { token, exp }
    this.pending = new Map();
  }

  configure({ clientId, authority }) {
    const key = `${clientId}|${authority}`;
    if (this.config && this.config.key === key) return;
    const self = this;
    const cachePlugin = {
      async beforeCacheAccess(ctx) {
        try {
          if (fs.existsSync(self.cacheFile)) ctx.tokenCache.deserialize(self.protect.decrypt(fs.readFileSync(self.cacheFile)));
        } catch (err) { self.log('token cache unreadable: ' + err.message); }
      },
      async afterCacheAccess(ctx) {
        if (!ctx.cacheHasChanged) return;
        try { fs.writeFileSync(self.cacheFile, self.protect.encrypt(ctx.tokenCache.serialize()), { mode: 0o600 }); }
        catch (err) { self.log('token cache not saved: ' + err.message); }
      },
    };
    this.pca = new this.msal.PublicClientApplication({
      auth: { clientId, authority: `https://login.microsoftonline.com/${authority}` },
      cache: { cachePlugin },
      system: { loggerOptions: { loggerCallback: () => {}, piiLoggingEnabled: false } },
    });
    this.config = { key, clientId, authority };
    this.account = null;
    this.tokens.clear();
  }

  async restore() {
    if (!this.pca) return null;
    const accounts = await this.pca.getTokenCache().getAllAccounts();
    this.account = accounts[0] || null;
    return this.account;
  }

  async signIn({ rootUrl, loginHint } = {}) {
    if (!this.pca) throw Object.assign(new Error('not configured'), { code: 'no_client_id' });
    const res = await this.pca.acquireTokenInteractive({
      scopes: GRAPH_SCOPES,
      extraScopesToConsent: rootUrl ? consentScopesFor(rootUrl) : [],
      prompt: 'select_account',
      loginHint,
      openBrowser: this.openBrowser,
      successTemplate: PAGE('OK', 'Signed in. You can close this tab and return to the app.'),
      errorTemplate: PAGE('Error', 'Sign-in failed: {{error}} {{errorDescription}}'),
    });
    this.account = res.account;
    this.remember(GRAPH_SCOPES, res);
    return this.status();
  }

  async signOut() {
    if (this.pca) {
      const cache = this.pca.getTokenCache();
      for (const a of await cache.getAllAccounts()) await cache.removeAccount(a);
    }
    this.account = null;
    this.tokens.clear();
    try { fs.unlinkSync(this.cacheFile); } catch (_) {}
  }

  status() {
    return this.account
      ? { signedIn: true, username: this.account.username, name: this.account.name || this.account.username, tenantId: this.account.tenantId }
      : { signedIn: false };
  }

  remember(scopes, res) {
    this.tokens.set(scopes.join(' '), { token: res.accessToken, exp: res.expiresOn ? new Date(res.expiresOn).getTime() : Date.now() + 30 * 60000 });
  }

  /** Token for the resource behind `url`. Falls back to an interactive prompt when consent is missing. */
  async getToken(url, { force = false, scopes = null, interactive = true } = {}) {
    if (!this.pca || !this.account) throw Object.assign(new Error('not signed in'), { code: 'not_signed_in' });
    const sc = scopes || scopesFor(url);
    const key = sc.join(' ');
    const hit = this.tokens.get(key);
    if (!force && hit && hit.exp - Date.now() > 5 * 60000) return hit.token;
    if (!force && this.pending.has(key)) return this.pending.get(key);
    const p = (async () => {
      try {
        const res = await this.pca.acquireTokenSilent({ account: this.account, scopes: sc, forceRefresh: force });
        this.remember(sc, res);
        return res.accessToken;
      } catch (err) {
        const needsUser = err instanceof this.msal.InteractionRequiredAuthError || /interaction_required|consent_required|invalid_grant|login_required/i.test(err.errorCode || err.message || '');
        if (!needsUser || !interactive) throw Object.assign(err, { code: err.code || 'token_failed' });
        const res = await this.pca.acquireTokenInteractive({
          scopes: sc,
          loginHint: this.account.username,
          openBrowser: this.openBrowser,
          successTemplate: PAGE('OK', 'Permission granted. You can close this tab and return to the app.'),
          errorTemplate: PAGE('Error', 'Sign-in failed: {{error}} {{errorDescription}}'),
        });
        this.account = res.account;
        this.remember(sc, res);
        return res.accessToken;
      } finally {
        this.pending.delete(key);
      }
    })();
    this.pending.set(key, p);
    return p;
  }
}

// Directory role template ids that may call the SharePoint admin API.
const ADMIN_ROLES = {
  '62e90394-69f5-4237-9190-012177145e10': 'Global Administrator',
  'f28a1f50-f6e7-4571-818b-6a12f2af6b6c': 'SharePoint Administrator',
};

/** Reads (does not verify) the claims of an access token that matter for troubleshooting. */
function tokenInfo(token) {
  try {
    const part = String(token).split('.')[1];
    const json = JSON.parse(Buffer.from(part.replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString('utf8'));
    const wids = Array.isArray(json.wids) ? json.wids.map((x) => String(x).toLowerCase()) : null;
    return {
      aud: json.aud || null,
      scopes: String(json.scp || '').split(' ').filter(Boolean),
      adminRoles: wids ? wids.filter((w) => ADMIN_ROLES[w]).map((w) => ADMIN_ROLES[w]) : null, // null = claim absent
      upn: json.upn || json.unique_name || null,
      deviceId: Boolean(json.deviceid),
      appName: json.app_displayname || null,
    };
  } catch (_) {
    return null;
  }
}

module.exports = { tokenInfo, ADMIN_ROLES, Auth, parseTenantUrl, scopesFor, GRAPH_SCOPES, MAIL_SCOPES };
