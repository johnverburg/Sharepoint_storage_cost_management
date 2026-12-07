'use strict';
// Visual smoke test (development only): JB_SMOKE=/tmp/shots electron . --demo
// Walks through every tab with the demo tenant and saves screenshots.
const fs = require('fs');
const path = require('path');
const { app } = require('electron');

module.exports = function smoke(win) {
  const out = process.env.JB_SMOKE;
  fs.mkdirSync(out, { recursive: true });
  const wc = win.webContents;
  const js = (code) => wc.executeJavaScript(code, true);
  const wait = (ms) => new Promise((r) => setTimeout(r, ms));
  const until = async (code, ms = 20000) => { const end = Date.now() + ms; while (Date.now() < end) { if (await js(code)) return true; await wait(150); } throw new Error('timeout: ' + code); };
  const shot = async (name) => { await wait(400); const img = await wc.capturePage(); fs.writeFileSync(path.join(out, name + '.png'), img.toPNG()); };
  const tab = (v) => js(`document.querySelector('input[name="tab"][value="${v}"]').click()`);
  wc.on('console-message', (e) => { if (e.level === 'error' || e.level === 3) console.log('[renderer]', e.message); });
  wc.once('did-finish-load', async () => {
    try {
      const lang = process.env.JB_LANG || 'nl';
      await js(`localStorage.setItem('jb.language','${lang}'); document.getElementById('lang').value='${lang}'; document.getElementById('lang').dispatchEvent(new Event('change'))`);
      await until(`!!document.querySelector('#cats .cat')`);
      await shot('1-overview');
      await tab('storage'); await shot('2-storage');
      await js(`document.querySelector('#siteRows tr:nth-child(1) input').click(); document.querySelector('#siteRows tr:nth-child(2) input').click(); document.getElementById('toCleanup').click()`);
      await js(`document.getElementById('scanBtn').click()`);
      await until(`!document.body.classList.contains('busy') && document.getElementById('verRows').children.length > 0`, 60000);
      await shot('3-cleanup-versions');
      await js(`document.getElementById('libBtn').click()`);
      await until(`!document.body.classList.contains('busy') && document.getElementById('libRows').children.length > 0`, 60000);
      await shot('4-cleanup-libraries');
      await js(`document.querySelector('input[name="sub"][value="versions"]').click(); document.getElementById('delBtn').click()`);
      await shot('5-delete-confirm');
      await js(`document.getElementById('modalCancel').click()`);
      await tab('thresholds'); await shot('6-thresholds');
      await tab('settings'); await shot('7-settings');
      console.log('SMOKE OK');
    } catch (err) {
      console.log('SMOKE FAIL', err.message);
      await shot('error');
    }
    app.exit(0);
  });
};
