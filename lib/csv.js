'use strict';

/** Parses RFC 4180 CSV (as returned by Microsoft Graph reports) into an array of objects. */
function parseCsv(text) {
  const s = String(text || '').replace(/^﻿/, '');
  const rows = [];
  let row = [];
  let field = '';
  let quoted = false;
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (quoted) {
      if (c === '"') {
        if (s[i + 1] === '"') { field += '"'; i++; } else quoted = false;
      } else field += c;
    } else if (c === '"') quoted = true;
    else if (c === ',') { row.push(field); field = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && s[i + 1] === '\n') i++;
      row.push(field); field = '';
      if (row.length > 1 || row[0] !== '') rows.push(row);
      row = [];
    } else field += c;
  }
  if (field !== '' || row.length) { row.push(field); rows.push(row); }
  if (!rows.length) return [];
  const head = rows.shift();
  return rows.map((r) => Object.fromEntries(head.map((h, i) => [h, r[i] !== undefined ? r[i] : ''])));
}

/** Builds CSV text. The delimiter follows the language (Excel in NL/DE expects a semicolon). */
function toCsv(columns, rows, delimiter = ',') {
  const esc = (v) => {
    if (v === null || v === undefined) return '';
    const str = String(v);
    return /["\r\n]/.test(str) || str.includes(delimiter) ? `"${str.replace(/"/g, '""')}"` : str;
  };
  const lines = [columns.map((c) => esc(c.label)).join(delimiter)];
  for (const r of rows) lines.push(columns.map((c) => esc(typeof c.value === 'function' ? c.value(r) : r[c.value])).join(delimiter));
  return '﻿' + lines.join('\r\n') + '\r\n';
}

/** Normalises a report row's keys: "Storage Used (Byte)" and "storageUsedInBytes" both become comparable. */
function normKey(k) {
  return String(k).toLowerCase().replace(/\(byte\)/g, 'inbytes').replace(/[^a-z0-9]/g, '');
}
function normRow(row) {
  const out = {};
  for (const [k, v] of Object.entries(row)) out[normKey(k)] = v;
  return out;
}

module.exports = { parseCsv, toCsv, normRow, normKey };
