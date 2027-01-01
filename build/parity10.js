#!/usr/bin/env node
/* Parity test: runs the SAME actions in a reference app (the development build) and in a protected build, with the same workbook(s), and compares
 *   - KPI cards, Teams table, Employees table (first page), Records department counts for every scope x filter scenario,
 *   - every Excel export cell by cell (values, types, formulas, style ids, layout) using build/compare-xlsx.js,
 *   - network activity (must be none: the app must be fully offline), JavaScript errors, and load time (performance).
 * When both builds expose window.__app (dev build + test build) the full analysis model is compared as well.
 *
 *   NODE_PATH=$(npm root -g) node build/parity.js --ref=<path>/index.html --prot=<path>/index.html --wb=<workbook.xlsb|xlsx>[,<more>] --out=<dir> [--label=test|production]
 * Requires Playwright (not part of the build dependencies): npm install --no-save playwright@1.63.0 && npx playwright install chromium
 * Exit code 0 only if everything is identical. */
'use strict';
const fs = require('fs'), path = require('path');
const { chromium } = require('playwright');
const { compare } = require('./compare-xlsx');
const args = process.argv.slice(2), arg = k => { const a = args.find(x => x.startsWith('--' + k + '=')); return a ? a.slice(k.length + 3) : ''; };
const REF = arg('ref'), PROT = arg('prot'), WBS = arg('wb').split(',').filter(Boolean), OUT = arg('out') || 'parity_out', LABEL = arg('label') || 'protected';
if (!REF || !PROT || !WBS.length) { console.error('usage: --ref=index.html --prot=index.html --wb=file[,file] [--out=dir] [--label=name]'); process.exit(2); }
const toUrl = p => /^file:/.test(p) ? p : 'file://' + path.resolve(p);
const SCOPES = ['total', 'open', 'valid', 'pending'];
const SCEN = [['none', {}], ['dates', { from: '2026-11-04', to: '2026-11-07' }], ['sla-after', { sla: 'after' }], ['dates+within', { from: '2026-11-03', sla: 'within' }]];
async function runApp(url, wb, dir, tag) {
  fs.mkdirSync(dir, { recursive: true });
  const br = await chromium.launch(), ctx = await br.newContext({ acceptDownloads: true }), page = await ctx.newPage();
  const errs = [], net = [];
  page.on('pageerror', e => errs.push(e.message)); page.on('console', m => { if (m.type() === 'error') errs.push(m.text()); });
  await ctx.route('**/*', r => { const u = r.request().url(); if (/^(file|blob|data|about):/.test(u)) return r.continue(); net.push(u); return r.abort(); });   // any network attempt is recorded and blocked
  await page.goto(url);
  const t0 = Date.now(); await page.setInputFiles('#file', wb); await page.waitForSelector('#appView:not([hidden])', { timeout: 300000 }); const loadMs = Date.now() - t0; await page.waitForTimeout(400);
  const R = { tag, loadMs, dom: {}, files: {}, model: null };
  const tab = async t => { await page.click('[data-tab=' + t + ']'); await page.waitForTimeout(100); };
  async function dl(sel, name) { const trig = /exSpec/.test(sel) ? '#abSp' : /^#ex/.test(sel) ? '#abXl' : null; if (trig && await page.$(trig)) await page.click(trig); const [d] = await Promise.all([page.waitForEvent('download', { timeout: 300000 }), page.click(sel)]); const p = path.join(dir, name); await d.saveAs(p); R.files[name] = p; }
  const hasHook = await page.evaluate(() => !!window.__app); R.hasHook = hasHook;
  for (const [sn, f] of SCEN) {
    await page.click('#btnReset'); await page.waitForTimeout(100);
    await page.fill('#fDateFrom', f.from || ''); await page.fill('#fDateTo', f.to || ''); await page.selectOption('#fSla', f.sla || ''); await page.waitForTimeout(120);
    for (const sc of SCOPES) {
      const k = sn + '/' + sc; await tab('dash'); await page.selectOption('#fMeasure', sc); await page.waitForTimeout(120);
      R.dom[k + '/kpi'] = await page.$$eval('#kpis .kpi', e => e.map(x => x.innerText));
      R.dom[k + '/rank'] = await page.$eval('#tab-dash', e => e.innerText);
      await tab('teams'); R.dom[k + '/teams'] = await page.$eval('#tab-teams', e => e.innerText);
      await tab('agents'); R.dom[k + '/agents'] = await page.$eval('#tab-agents', e => e.innerText);
      await tab('records'); R.dom[k + '/records'] = await page.$$eval('#tab-records .chips button', b => b.map(x => x.innerText).filter(t => t !== 'Email Center'));
      const nm = k.replace(/[^\w]+/g, '_');
      await tab('dash'); await dl('#dl-dash', nm + '_dash.xlsx'); await tab('teams'); await dl('#dl-teams', nm + '_teams.xlsx');
      await tab('agents'); await dl('#dl-agents', nm + '_agents.xlsx'); await tab('records'); await dl('#dl-records', nm + '_records.xlsx');
    }
  }
  await page.click('#btnReset'); await page.waitForTimeout(100);
  for (const sc of ['total', 'valid']) { await page.selectOption('#fMeasure', sc); await page.waitForTimeout(100); await dl('#exDetail', 'detail_' + sc + '.xlsx'); await dl('#exAll', 'all_' + sc + '.xlsx'); await dl('#exTeam', 'team_' + sc + '.xlsx'); }
  await page.selectOption('#fMeasure', 'total'); await tab('agents'); await dl('#tab-agents .row-dl', 'employee_row.xlsx');
  await tab('dq'); R.dom['dq/text'] = await page.$eval('#tab-dq', e => e.innerText); await dl('#dl-dq', 'dq.xlsx');
  await tab('links'); R.dom['links'] = await page.$$eval('#quickLinks a', a => a.map(x => [x.textContent, x.getAttribute('href')]));
  if (hasHook) R.model = await page.evaluate(() => { const m = window.__app.state.model; return JSON.stringify({ agents: m.agents.map(a => [a.bss, a.tl, a.virtual || false, a.total, a.open, a.valid, a.pending]), dq: m.dq.map(d => [d.title, d.count]), stats: m.stats, transfers: (m.transfers || []).length, unattr: (m.unattr || []).length }); });
  R.errs = errs; R.net = net; await br.close(); return R;
}
(async () => {
  let totalDiffs = 0; const report = [];
  for (const wb of WBS) {
    const base = path.join(OUT, path.basename(wb).replace(/\W+/g, '_'));
    const a = await runApp(toUrl(REF), wb, path.join(base, 'ref'), 'reference'), b = await runApp(toUrl(PROT), wb, path.join(base, 'prot'), LABEL);
    const diffs = [];
    Object.keys(a.dom).forEach(k => { if (JSON.stringify(a.dom[k]) !== JSON.stringify(b.dom[k])) diffs.push('screen differs: ' + k); });
    let cells = 0, sheets = 0, nfiles = 0;
    for (const n of Object.keys(a.files)) {
      nfiles++; if (!b.files[n]) { diffs.push('export missing in protected build: ' + n); continue; }
      const r = await compare(fs.readFileSync(a.files[n]), fs.readFileSync(b.files[n])); cells += r.cells; sheets += r.sheets; r.diffs.slice(0, 5).forEach(d => diffs.push(n + ' :: ' + d));
    }
    if (a.model !== null && b.model !== null && a.model !== b.model) diffs.push('analysis model differs');
    if (a.errs.length || b.errs.length) diffs.push('JS errors: ' + JSON.stringify([a.errs.slice(0, 2), b.errs.slice(0, 2)]));
    if (b.net.length || a.net.length) diffs.push('network requests attempted: ' + JSON.stringify(b.net.concat(a.net).slice(0, 3)));
    totalDiffs += diffs.length;
    const rec = { workbook: path.basename(wb), screens: Object.keys(a.dom).length, exports: nfiles, sheets, cells, modelCompared: a.model !== null && b.model !== null, loadMs: { reference: a.loadMs, [LABEL]: b.loadMs }, jsErrors: a.errs.length + b.errs.length, networkRequests: a.net.length + b.net.length, diffs };
    report.push(rec); console.log(JSON.stringify(rec, null, 1));
  }
  fs.writeFileSync(path.join(OUT, 'parity_report.json'), JSON.stringify(report, null, 2));
  console.log(totalDiffs === 0 ? 'PARITY: IDENTICAL' : 'PARITY: ' + totalDiffs + ' DIFFERENCE(S)'); process.exit(totalDiffs ? 1 : 0);
})();
