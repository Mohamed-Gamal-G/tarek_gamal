#!/usr/bin/env node
/* Verifies a build produced by build/build.js. Needs only Node (no npm packages).
 *   node build/verify.js --mode=production      checks dist/ and its ZIP
 *   node build/verify.js --mode=test            checks dist-test/ (same protection, window.__app kept)
 * Exit code 0 only if every hard check passes. Prints a report that can be pasted into the release report. */
'use strict';
const fs = require('fs'), path = require('path'), crypto = require('crypto'), vm = require('vm');
const ROOT = path.resolve(__dirname, '..');
const args = process.argv.slice(2), arg = (k, d) => { const a = args.find(x => x.startsWith('--' + k + '=')); return a ? a.split('=')[1] : d; };
const MODE = arg('mode', 'production');
const BASE = path.join(ROOT, MODE === 'production' ? 'dist' : 'dist-test'), DIR = path.join(BASE, 'WE_Faulty_Analyzer');
const ALLOW = ['index.html', 'css/style.css', 'js/jszip.min.js', 'js/reader.js', 'js/analysis.js', 'js/xlsxwriter.js', 'js/config.js', 'js/app.js'];
const PROTECTED = ['js/reader.js', 'js/analysis.js', 'js/xlsxwriter.js', 'js/app.js'], AS_IS = ['index.html', 'css/style.css', 'js/jszip.min.js', 'js/config.js'];
const sha = b => crypto.createHash('sha256').update(b).digest('hex');
let hard = 0, passed = 0; const lines = [];
function T(name, ok, detail) { if (ok) passed++; else hard++; lines.push((ok ? 'PASS ' : 'FAIL ') + name + (detail !== undefined ? '  [' + (typeof detail === 'string' ? detail : JSON.stringify(detail)).slice(0, 300) + ']' : '')); }
function walk(d, base) { let o = []; for (const e of fs.readdirSync(d, { withFileTypes: true })) { const p = path.join(d, e.name); if (e.isDirectory()) o = o.concat(walk(p, base)); else o.push(path.relative(base, p).split(path.sep).join('/')); } return o; }
(async () => {
  if (!fs.existsSync(DIR)) { console.error('Nothing to verify: ' + DIR + ' does not exist. Run the build first.'); process.exit(2); }
  const info = JSON.parse(fs.readFileSync(path.join(BASE, 'BUILD_INFO.json'), 'utf8'));
  // 1. development files untouched
  const SRC = Object.keys(info.sourceHashesBefore);
  T('1a dev source hashes identical before/after the build (' + SRC.length + ' files)', SRC.every(f => info.sourceHashesBefore[f] === info.sourceHashesAfter[f]));
  T('1b dev sources on disk still equal the recorded hashes', SRC.every(f => sha(fs.readFileSync(path.join(ROOT, f))) === info.sourceHashesBefore[f]));
  // 2. exact file list
  const files = walk(DIR, DIR).sort();
  T('2a output folder contains exactly the runtime allowlist', JSON.stringify(files) === JSON.stringify(ALLOW.slice().sort()), files);
  T('2b no source maps / sources / guide / tooling in the output', !files.some(f => /\.map$|\.md$|\.diff$|\.txt$|build\/|node_modules|package|VERSION/.test(f)), files);
  if (MODE === 'production') {
    const JSZip = require(path.join(ROOT, 'js', 'jszip.min.js'));
    const zp = path.join(BASE, info.zip.file), buf = fs.readFileSync(zp); const z = await JSZip.loadAsync(buf);
    const zf = Object.keys(z.files).filter(n => !z.files[n].dir).sort();
    T('2c ZIP contains exactly the runtime allowlist (under WE_Faulty_Analyzer/)', JSON.stringify(zf) === JSON.stringify(ALLOW.map(f => 'WE_Faulty_Analyzer/' + f).sort()), zf);
    T('2d ZIP sha256 equals BUILD_INFO', sha(buf) === info.zip.sha256, sha(buf));
    let same = true; for (const f of ALLOW) { const b = Buffer.from(await z.file('WE_Faulty_Analyzer/' + f).async('nodebuffer')); if (!b.equals(fs.readFileSync(path.join(DIR, f)))) same = false; }
    T('2e ZIP entries are byte-identical to the dist folder', same);
    lines.push('ZIP FILE LIST:'); zf.forEach(n => lines.push('   ' + n + '  ' + (await_size(z, n))));
  }
  // 3. as-is files byte-identical to the development files (jszip.min.js must be unchanged)
  AS_IS.forEach(f => T('3 ' + f + ' is byte-identical to the development file', sha(fs.readFileSync(path.join(DIR, f))) === sha(fs.readFileSync(path.join(ROOT, f)))));
  // 4. protected files differ, parse, carry no source maps / comments / test hook
  const comments = [];
  PROTECTED.forEach(f => {
    const dev = fs.readFileSync(path.join(ROOT, f), 'utf8'), out = fs.readFileSync(path.join(DIR, f), 'utf8');
    T('4a ' + f + ' differs from the development file', dev !== out && sha(dev) !== sha(out));
    let ok = true; try { new vm.Script(out, { filename: f }); } catch (e) { ok = false; lines.push('   syntax error: ' + e.message); } T('4b ' + f + ' is syntactically valid JavaScript (parsed, not executed)', ok);
    T('4c ' + f + ' has no sourceMappingURL', !/sourceMappingURL/.test(out));
    T('4d ' + f + ' is not human-readable (few line breaks, size ratio)', out.split('\n').length < Math.max(40, dev.split('\n').length / 10), out.split('\n').length + ' lines vs ' + dev.split('\n').length);
    // comment text of the original must be gone
    const cm = []; (dev.match(/\/\*[\s\S]*?\*\//g) || []).forEach(c => cm.push(c)); (dev.match(/(^|\s)\/\/[^\n]{25,}/g) || []).forEach(c => cm.push(c.trim()));
    const leaked = cm.map(c => c.replace(/^\/\*+|\*+\/$|^\/\/+/g, '').trim().split('\n')[0].trim()).filter(t => t.length >= 20 && out.indexOf(t) >= 0);
    T('4e ' + f + ' contains none of the ' + cm.length + ' original comments', leaked.length === 0, leaked.slice(0, 3)); comments.push(cm.length);
    // original long string literals must not be readable (string array + base64)
    const lits = new Set(); (dev.match(/'(?:[^'\\\n]|\\.){14,}'|"(?:[^"\\\n]|\\.){14,}"/g) || []).forEach(s => lits.add(s.slice(1, -1)));
    const clear = [...lits].filter(s => out.indexOf(s) >= 0);
    const pct = lits.size ? clear.length / lits.size : 0;
    T('4f ' + f + ' long string literals are not readable (' + clear.length + ' of ' + lits.size + ' remain in clear text; limit 5%)', pct <= 0.05, clear.slice(0, 5));
    // original identifiers
    const ids = new Set(); (dev.match(/\b(?:function|var|let|const)\s+([A-Za-z_$][\w$]{9,})/g) || []).forEach(m => ids.add(m.split(/\s+/).pop()));
    const keep = [...ids].filter(n => new RegExp('\\b' + n.replace(/\$/g, '\\$') + '\\b').test(out));
    lines.push('INFO ' + f + ': ' + keep.length + ' of ' + ids.size + ' original declared names (>=10 chars) still appear (top-level globals are intentionally not renamed): ' + keep.slice(0, 8).join(', '));
  });
  const app = fs.readFileSync(path.join(DIR, 'js/app.js'), 'utf8');
  if (MODE === 'production') { T('5 window.__app test hook is absent (plain text and base64 form)', !/__app/.test(app) && !/X19hcHA/.test(app)); }
  else lines.push('INFO test build keeps window.__app on purpose (not for distribution)');
  // 6. index.html unchanged (script order)
  const html = fs.readFileSync(path.join(DIR, 'index.html'), 'utf8'); T('6 index.html loads the six scripts in the expected order, no external URLs', JSON.stringify([...html.matchAll(/<script src="([^"]+)"/g)].map(m => m[1])) === JSON.stringify(['js/jszip.min.js', 'js/reader.js', 'js/analysis.js', 'js/xlsxwriter.js', 'js/config.js', 'js/app.js']) && !/(src|href)="https?:/i.test(html));
  // 7. protection settings that were recorded
  const oc = JSON.parse(fs.readFileSync(path.join(ROOT, 'build/obfuscator.config.json'), 'utf8')); T('7 obfuscator config: string array + encoding on, flattening/dead code/self-defending/debug off', oc.stringArray && oc.stringArrayEncoding.length && !oc.controlFlowFlattening && !oc.deadCodeInjection && !oc.selfDefending && !oc.debugProtection && !oc.sourceMap);
  T('8 pinned tool versions recorded', info.tools.terser === '5.31.6' && info.tools['javascript-obfuscator'] === '4.1.1', info.tools);
  lines.push('', 'File sizes (source -> output):'); PROTECTED.forEach(f => lines.push('   ' + f + '  ' + info.files[f].sourceBytes + ' -> ' + info.files[f].outputBytes + ' bytes'));
  console.log(lines.join('\n')); console.log('\nVERIFY (' + MODE + '): ' + passed + ' passed, ' + hard + ' failed'); console.log('NOTE: this proves what is in the package; it does not prove the code cannot be reverse engineered, and it does not replace the functional/parity tests.');
  process.exit(hard ? 1 : 0);
})();
function await_size(z, n) { return (z.files[n]._data && z.files[n]._data.uncompressedSize) || ''; }
