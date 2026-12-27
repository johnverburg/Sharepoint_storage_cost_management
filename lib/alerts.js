'use strict';
// Sends threshold alerts: desktop notification, e-mail (Graph sendMail as the signed-in user) and
// a webhook (Teams Workflows "post to a channel when a webhook request is received", or any URL).
const sp = require('./sharepoint');

const T = {
  nl: {
    pool: 'Tenantopslag', crit: 'Kritiek', warn: 'Waarschuwing', test: 'Testmelding',
    subject: (n, tenant) => `${n} opslagwaarschuwing${n === 1 ? '' : 'en'} voor ${tenant}`,
    intro: 'De volgende opslagdrempels zijn overschreden:',
    used: (u, q, p) => `${u} gebruikt${q ? ` van ${q}` : ''}${p !== null ? ` (${p}%)` : ''}`,
    testBody: 'Dit is een testmelding van Johnny Bravo SharePoint Cost Management. Meldingen werken.',
    cat: { groups: 'Microsoft 365-groep', teams: 'Teams', onedrive: 'OneDrive', sharepoint: 'SharePoint' },
    footer: 'Verstuurd door Johnny Bravo SharePoint Cost Management',
  },
  en: {
    pool: 'Tenant storage', crit: 'Critical', warn: 'Warning', test: 'Test alert',
    subject: (n, tenant) => `${n} storage alert${n === 1 ? '' : 's'} for ${tenant}`,
    intro: 'The following storage thresholds have been exceeded:',
    used: (u, q, p) => `${u} used${q ? ` of ${q}` : ''}${p !== null ? ` (${p}%)` : ''}`,
    testBody: 'This is a test alert from Johnny Bravo SharePoint Cost Management. Alerts work.',
    cat: { groups: 'Microsoft 365 group', teams: 'Teams', onedrive: 'OneDrive', sharepoint: 'SharePoint' },
    footer: 'Sent by Johnny Bravo SharePoint Cost Management',
  },
  de: {
    pool: 'Mandantenspeicher', crit: 'Kritisch', warn: 'Warnung', test: 'Testbenachrichtigung',
    subject: (n, tenant) => `${n} Speicherwarnung${n === 1 ? '' : 'en'} für ${tenant}`,
    intro: 'Die folgenden Speicherschwellenwerte wurden überschritten:',
    used: (u, q, p) => `${u} belegt${q ? ` von ${q}` : ''}${p !== null ? ` (${p} %)` : ''}`,
    testBody: 'Dies ist eine Testbenachrichtigung von Johnny Bravo SharePoint Cost Management. Benachrichtigungen funktionieren.',
    cat: { groups: 'Microsoft 365-Gruppe', teams: 'Teams', onedrive: 'OneDrive', sharepoint: 'SharePoint' },
    footer: 'Gesendet von Johnny Bravo SharePoint Cost Management',
  },
};

function bytes(n, locale) {
  const units = ['B', 'KB', 'MB', 'GB', 'TB', 'PB'];
  let v = Number(n) || 0;
  let i = 0;
  while (v >= 1024 && i < units.length - 1) { v /= 1024; i++; }
  return `${new Intl.NumberFormat(locale, { maximumFractionDigits: v < 10 && i > 0 ? 2 : 1 }).format(v)} ${units[i]}`;
}

function lines(alerts, lang) {
  const t = T[lang] || T.en;
  const locale = { nl: 'nl-NL', de: 'de-DE' }[lang] || 'en-GB';
  return alerts.map((a) => {
    const name = a.kind === 'pool' ? t.pool : `${a.title} (${t.cat[a.category] || a.category})`;
    const pct = a.pct === null || a.pct === undefined ? null : Math.round(a.pct);
    return { level: a.level, label: t[a.level], name, url: a.url || '', detail: t.used(bytes(a.usedBytes, locale), a.quotaBytes ? bytes(a.quotaBytes, locale) : '', pct) };
  });
}

const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

function mailHtml(alerts, lang, tenant) {
  const t = T[lang] || T.en;
  const rows = lines(alerts, lang).map((l) => `<tr>
<td style="padding:6px 10px;border-bottom:1px solid #ececf0"><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:${l.level === 'crit' ? '#d63a3a' : '#ffc629'}"></span> ${esc(l.label)}</td>
<td style="padding:6px 10px;border-bottom:1px solid #ececf0">${l.url ? `<a href="${esc(l.url)}">${esc(l.name)}</a>` : esc(l.name)}</td>
<td style="padding:6px 10px;border-bottom:1px solid #ececf0">${esc(l.detail)}</td></tr>`).join('');
  return `<div style="font:14px Segoe UI,-apple-system,sans-serif;color:#1c1c1e">
<div style="border-left:4px solid #ffc629;padding-left:12px;margin-bottom:12px"><b>Johnny Bravo SharePoint Cost Management</b><br>${esc(tenant)}</div>
<p>${esc(t.intro)}</p><table style="border-collapse:collapse">${rows}</table>
<p style="color:#696971;font-size:12px">${esc(t.footer)}</p></div>`;
}

function webhookPayload(alerts, lang, tenant) {
  const t = T[lang] || T.en;
  const ls = lines(alerts, lang);
  const text = `${t.subject(alerts.length, tenant)}\n` + ls.map((l) => `• ${l.label}: ${l.name}, ${l.detail}`).join('\n');
  return {
    type: 'message',
    text,
    attachments: [{
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: {
        $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
        type: 'AdaptiveCard',
        version: '1.4',
        body: [
          { type: 'TextBlock', size: 'Medium', weight: 'Bolder', text: t.subject(alerts.length, tenant), wrap: true },
          ...ls.slice(0, 25).map((l) => ({ type: 'TextBlock', wrap: true, text: `${l.level === 'crit' ? '🔴' : '🟡'} **${l.name}**: ${l.detail}`, color: l.level === 'crit' ? 'Attention' : 'Warning' })),
        ],
      },
    }],
    alerts: alerts.map((a) => ({ level: a.level, kind: a.kind, title: a.title, url: a.url || null, category: a.category || null, usedBytes: a.usedBytes, quotaBytes: a.quotaBytes || null, pct: a.pct })),
  };
}

/**
 * @param {object[]} alerts
 * @param {object} o  { settings, lang, tenant, client, fetchImpl, notify(title, body) }
 * @returns {Promise<object>} per-channel result
 */
async function dispatch(alerts, { settings, lang, tenant, client, fetchImpl, notify }) {
  const a = settings.alerts;
  const t = T[lang] || T.en;
  const out = {};
  if (!alerts.length) return out;
  if (a.desktop && notify) {
    const ls = lines(alerts, lang);
    const body = ls.slice(0, 3).map((l) => `${l.label}: ${l.name}, ${l.detail}`).join('\n') + (ls.length > 3 ? `\n+${ls.length - 3}` : '');
    try { notify(t.subject(alerts.length, tenant), body); out.desktop = { ok: true }; } catch (err) { out.desktop = { ok: false, error: err.message }; }
  }
  if (a.email && a.emailTo) {
    try { await sp.sendMail(client, { to: a.emailTo, from: settings.authMode === 'apponly' ? a.emailFrom || null : null, subject: t.subject(alerts.length, tenant), html: mailHtml(alerts, lang, tenant) }); out.email = { ok: true }; }
    catch (err) { out.email = { ok: false, error: err.message }; }
  }
  if (a.webhook && /^https:\/\//i.test(a.webhookUrl || '')) {
    try {
      const res = await fetchImpl(a.webhookUrl, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(webhookPayload(alerts, lang, tenant)) });
      out.webhook = res.ok ? { ok: true } : { ok: false, error: `HTTP ${res.status}` };
    } catch (err) { out.webhook = { ok: false, error: err.message }; }
  }
  return out;
}

function testAlert(lang) {
  const t = T[lang] || T.en;
  return { key: 'test', kind: 'site', level: 'warn', title: t.test, category: 'sharepoint', usedBytes: 8 * 1024 ** 3, quotaBytes: 10 * 1024 ** 3, pct: 80, url: '' };
}

module.exports = { dispatch, mailHtml, webhookPayload, lines, bytes, testAlert };
