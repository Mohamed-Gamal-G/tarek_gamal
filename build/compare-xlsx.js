#!/usr/bin/env node
/* Cell-by-cell comparison of two .xlsx files (values, data types, formulas, style ids, and the non-cell parts: styles.xml, column widths, panes, filters, merges, sheet list).
 *   node build/compare-xlsx.js a.xlsx b.xlsx
 * The only value ignored is the "Generated at" timestamp cell of the Report Info sheet. Exit code 0 = identical.
 * Also exported: compare(bufA, bufB) -> { ok, cells, sheets, diffs[] }. */
'use strict';
const path = require('path'), fs = require('fs');
const JSZip = require(path.join(__dirname, '..', 'js', 'jszip.min.js'));
const unesc = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
function cells(xml) {
  const out = new Map(); const re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let m;
  while ((m = re.exec(xml))) {
    const at = {}; (m[1].match(/(\w+)="([^"]*)"/g) || []).forEach(a => { const k = a.slice(0, a.indexOf('=')); at[k] = a.slice(a.indexOf('"') + 1, -1); });
    const body = m[2] || '', f = (body.match(/<f\b[^>]*>([\s\S]*?)<\/f>/) || [])[1], v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
    const t = body.match(/<is>[\s\S]*?<\/is>/) ? (body.match(/<t\b[^>]*>([\s\S]*?)<\/t>/g) || []).map(x => x.replace(/<[^>]+>/g, '')).join('') : undefined;
    out.set(at.r, { type: at.t || 'n', style: at.s || '', formula: f === undefined ? '' : unesc(f), value: v !== undefined ? unesc(v) : t !== undefined ? unesc(t) : '' });
  }
  return out;
}
async function load(buf) { const z = await JSZip.loadAsync(buf); const o = {}; for (const n of Object.keys(z.files)) if (!z.files[n].dir) o[n] = await z.file(n).async('string'); return o; }
async function compare(a, b) {
  const A = await load(a), B = await load(b), diffs = []; let ncells = 0, nsheets = 0;
  const names = [...new Set(Object.keys(A).concat(Object.keys(B)))].sort();
  for (const n of names) {
    if (!(n in A) || !(n in B)) { diffs.push('part only in one file: ' + n); continue; }
    if (/^xl\/worksheets\/sheet\d+\.xml$/.test(n)) {
      nsheets++;
      const ca = cells(A[n]), cb = cells(B[n]);
      const gen = new Set(); [[ca, A[n]], [cb, B[n]]].forEach(([c]) => { c.forEach((v, r) => { if (v.value === 'Generated at') { const row = r.replace(/^[A-Z]+/, ''); gen.add('B' + row); } }); });
      const keys = new Set([...ca.keys(), ...cb.keys()]);
      keys.forEach(r => {
        ncells++; const x = ca.get(r), y = cb.get(r);
        if (!x || !y) { diffs.push(n + ' ' + r + ': cell present in one file only'); return; }
        if (gen.has(r)) return;
        ['type', 'style', 'formula', 'value'].forEach(k => { if (x[k] !== y[k]) diffs.push(n + ' ' + r + ' ' + k + ': ' + JSON.stringify(x[k]).slice(0, 60) + ' vs ' + JSON.stringify(y[k]).slice(0, 60)); });
      });
      const strip = s => s.replace(/<sheetData>[\s\S]*<\/sheetData>/, '<sheetData/>').replace(/<dimension[^>]*\/>/, '');
      if (strip(A[n]) !== strip(B[n])) diffs.push(n + ': layout differs (columns / panes / filter / merges)');
      const dim = s => (s.match(/<dimension ref="([^"]*)"/) || [])[1]; if (dim(A[n]) !== dim(B[n])) diffs.push(n + ': dimension ' + dim(A[n]) + ' vs ' + dim(B[n]));
    } else if (A[n] !== B[n]) diffs.push('part differs: ' + n);
  }
  return { ok: diffs.length === 0, cells: ncells, sheets: nsheets, diffs };
}
module.exports = { compare };
if (require.main === module) {
  const [a, b] = process.argv.slice(2); if (!a || !b) { console.error('usage: node build/compare-xlsx.js a.xlsx b.xlsx'); process.exit(2); }
  compare(fs.readFileSync(a), fs.readFileSync(b)).then(r => { console.log((r.ok ? 'IDENTICAL' : 'DIFFERENT') + ': ' + r.sheets + ' sheets, ' + r.cells + ' cells compared'); r.diffs.slice(0, 30).forEach(d => console.log('  ' + d)); process.exit(r.ok ? 0 : 1); });
}
