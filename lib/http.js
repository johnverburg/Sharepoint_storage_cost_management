'use strict';
// Small HTTP client for Microsoft Graph and SharePoint REST.
// - adds a bearer token per host (the token callback decides which resource/scopes)
// - honours throttling (429/503 + Retry-After) with exponential backoff
// - retries once with a fresh token on 401
// - can be cancelled between requests

class HttpError extends Error {
  constructor(status, message, url) {
    super(message || `HTTP ${status}`);
    this.status = status;
    this.url = url;
    this.code = status === 401 ? 'unauthorized' : status === 403 ? 'forbidden' : status === 404 ? 'not_found' : 'http';
  }
}

class Cancelled extends Error {
  constructor() {
    super('cancelled');
    this.code = 'cancelled';
  }
}

class CancelToken {
  constructor() { this.cancelled = false; }
  cancel() { this.cancelled = true; }
  check() { if (this.cancelled) throw new Cancelled(); }
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

/** Pulls a readable message out of a Graph or SharePoint error body. */
function errorMessage(text) {
  if (!text) return '';
  try {
    const j = JSON.parse(text);
    if (j.error && typeof j.error === 'object') {
      if (typeof j.error.message === 'string') return j.error.message;
      if (j.error.message && j.error.message.value) return j.error.message.value;
    }
    if (j['odata.error'] && j['odata.error'].message) return j['odata.error'].message.value || '';
    if (typeof j.error_description === 'string') return j.error_description;
  } catch (_) {}
  return String(text).slice(0, 300);
}

function createClient({ fetchImpl, getToken, userAgent = 'JohnnyBravoSPCost', maxRetries = 6, log = () => {} }) {
  async function request(url, opts = {}) {
    const { method = 'GET', body, headers = {}, accept = 'application/json;odata=nometadata', as = 'json', cancel, scopes = null } = opts;
    let fresh = false;
    for (let attempt = 0; ; attempt++) {
      if (cancel) cancel.check();
      const token = await getToken(url, { force: fresh, scopes });
      const h = { Authorization: `Bearer ${token}`, Accept: accept, 'User-Agent': typeof userAgent === 'function' ? userAgent() : userAgent, ...headers };
      let payload = body;
      if (body !== undefined && typeof body !== 'string') {
        payload = JSON.stringify(body);
        if (!h['Content-Type']) h['Content-Type'] = 'application/json;odata=nometadata';
      }
      if (method !== 'GET' && payload === undefined) {
        payload = '';
        if (!h['Content-Type']) h['Content-Type'] = 'application/json;odata=nometadata';
      }
      let res;
      try {
        res = await fetchImpl(url, { method, headers: h, body: payload, redirect: 'follow' });
      } catch (err) {
        if (attempt < 3) { await sleep(1000 * 2 ** attempt); continue; }
        throw err;
      }
      if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < maxRetries) {
        const ra = parseInt(res.headers.get('retry-after') || '', 10);
        const wait = Number.isFinite(ra) ? ra * 1000 : Math.min(60000, 1500 * 2 ** attempt);
        log(`throttled (${res.status}) on ${url}, waiting ${wait} ms`);
        await res.text().catch(() => {});
        await sleep(wait);
        continue;
      }
      if (res.status === 401 && !fresh) {
        fresh = true;
        await res.text().catch(() => {});
        continue;
      }
      const text = await res.text();
      if (!res.ok) {
        const err = new HttpError(res.status, errorMessage(text) || `HTTP ${res.status}`, url);
        // SharePoint explains many refusals in a response header rather than in the body
        err.diagnostics = res.headers.get('x-ms-diagnostics') || res.headers.get('www-authenticate') || null;
        if (err.diagnostics) err.message += ` [${String(err.diagnostics).slice(0, 300)}]`;
        throw err;
      }
      if (as === 'text') return text;
      if (!text) return null;
      try { return JSON.parse(text); } catch (_) { return text; }
    }
  }

  /** Follows @odata.nextLink / odata.nextLink pages and returns all values. */
  async function getAll(url, opts = {}) {
    const out = [];
    let next = url;
    while (next) {
      const page = await request(next, opts);
      if (!page) break;
      const vals = page.value || (page.d && page.d.results) || [];
      out.push(...vals);
      if (opts.onPage) opts.onPage(out.length);
      next = page['@odata.nextLink'] || page['odata.nextLink'] || (page.d && page.d.__next) || null;
    }
    return out;
  }

  return { request, getAll };
}

/** Runs fn over items with a fixed number of workers. */
async function pool(items, size, fn, cancel) {
  let i = 0;
  const workers = Array.from({ length: Math.min(size, items.length) }, async () => {
    while (i < items.length) {
      if (cancel) cancel.check();
      const idx = i++;
      await fn(items[idx], idx);
    }
  });
  await Promise.all(workers);
}

module.exports = { createClient, HttpError, Cancelled, CancelToken, errorMessage, pool, sleep };
