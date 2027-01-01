#!/usr/bin/env node
/* WE Faulty Analyzer — production build.
 *
 *   node build/build.js --mode=production   -> dist/WE_Faulty_Analyzer/ + dist/WE_Faulty_Analyzer_<VERSION>.zip
 *   node build/build.js --mode=test         -> dist-test/WE_Faulty_Analyzer/   (protected, but window.__app is KEPT so the existing browser test suites still work)
 *   node build/build.js --self-check        -> checks the build inputs/config only (no tools needed, writes nothing)
 *
 * The development files (index.html, css/, js/) are only READ. Their SHA-256 hashes are taken before and after the build and the build fails if any differs.
 * Tools are pinned in package.json (exact versions); the installed versions are checked here and the build refuses to run with anything else.
 * Nothing in this script touches the network. */
'use strict';
const fs = require('fs'), path = require('path'), crypto = require('crypto');
const ROOT = path.resolve(__dirname, '..');
const PINS = { terser: '5.31.6', 'javascript-obfuscator': '4.1.1' };
const JS_PROTECT = ['reader.js', 'analysis.js', 'xlsxwriter.js', 'app.js'];      // minified + obfuscated
const COPY_AS_IS = ['index.html', 'css/style.css', 'js/jszip.min.js', 'js/config.js'];   // config.js stays readable ON PURPOSE: it holds the editable About text and webmail URL            // byte-for-byte
const RUNTIME = ['index.html', 'css/style.css', 'js/jszip.min.js', 'js/reader.js', 'js/analysis.js', 'js/xlsxwriter.js', 'js/config.js', 'js/app.js'];   // exact ZIP content (allowlist)
const SOURCES = ['index.html', 'css/style.css', 'js/jszip.min.js', 'js/reader.js', 'js/analysis.js', 'js/xlsxwriter.js', 'js/config.js', 'js/app.js', 'دليل_الاستخدام.txt'];   // every development file (hash-guarded)
const TEST_HOOK = /^[ \t]*window\.__app\s*=\s*\{[^\n]*\};[^\n]*\r?\n?/m;         // the single line that exposes the test hook
const args = process.argv.slice(2), arg = (k, d) => { const a = args.find(x => x.startsWith('--' + k + '=')); return a ? a.split('=')[1] : d; };
const MODE = arg('mode', 'production'), SELF = args.includes('--self-check');
const sha = b => crypto.createHash('sha256').update(b).digest('hex');
const rd = p => fs.readFileSync(path.join(ROOT, p));
const fail = m => { console.error('BUILD FAILED: ' + m); process.exit(1); };
function hashSources() { const o = {}; SOURCES.forEach(f => { o[f] = sha(rd(f)); }); return o; }
function loadTool(name) {
  let pj; try { pj = require(require.resolve(name + '/package.json', { paths: [ROOT] })); } catch (e) { fail(name + ' is not installed. Run "npm ci" (or "npm install") in ' + ROOT + ' on a machine with npm access. No substitute tool is used.'); }
  if (pj.version !== PINS[name]) fail(name + ' version mismatch: installed ' + pj.version + ', required exactly ' + PINS[name] + '.');
  return require(require.resolve(name, { paths: [ROOT] }));
}
function selfCheck() {
  const pkg = JSON.parse(rd('package.json').toString());
  Object.keys(PINS).forEach(k => { if (pkg.devDependencies[k] !== PINS[k]) fail('package.json must pin ' + k + ' to exactly ' + PINS[k]); });
  SOURCES.forEach(f => { if (!fs.existsSync(path.join(ROOT, f))) fail('missing source ' + f); });
  const ob = JSON.parse(rd('build/obfuscator.config.json').toString());
  ['controlFlowFlattening', 'deadCodeInjection', 'selfDefending', 'debugProtection', 'sourceMap'].forEach(k => { if (ob[k] !== false) fail('obfuscator option ' + k + ' must stay false'); });
  if (ob.stringArray !== true || !ob.stringArrayEncoding || !ob.stringArrayEncoding.length) fail('string array + encoding must stay enabled');
  const html = rd('index.html').toString();
  const tags = [...html.matchAll(/<script src="([^"]+)"/g)].map(m => m[1]);
  const want = ['js/jszip.min.js', 'js/reader.js', 'js/analysis.js', 'js/xlsxwriter.js', 'js/config.js', 'js/app.js'];
  if (JSON.stringify(tags) !== JSON.stringify(want)) fail('index.html script tags/order changed: ' + tags.join(', '));
  if (rd('js/app.js').toString().split(/\r?\n/).filter(l => TEST_HOOK.test(l)).length !== 1) fail('expected exactly one window.__app line in js/app.js');
  console.log('Self-check OK (inputs, pins, protection settings, script order, test-hook line).'); console.log('Version file: ' + fs.readFileSync(path.join(ROOT, 'VERSION'), 'utf8').trim());
}
async function main() {
  if (SELF) return selfCheck();
  if (!['production', 'test'].includes(MODE)) fail('--mode must be production or test');
  selfCheck();
  const before = hashSources();
  const terser = loadTool('terser'), JSO = loadTool('javascript-obfuscator');
  const tcfg = JSON.parse(rd('build/terser.config.json').toString()); delete tcfg._comment;
  const ocfg = JSON.parse(rd('build/obfuscator.config.json').toString()); delete ocfg._comment;
  const version = fs.readFileSync(path.join(ROOT, 'VERSION'), 'utf8').trim();
  const outBase = path.join(ROOT, MODE === 'production' ? 'dist' : 'dist-test'), outDir = path.join(outBase, 'WE_Faulty_Analyzer');
  fs.rmSync(outBase, { recursive: true, force: true });
  RUNTIME.forEach(f => fs.mkdirSync(path.dirname(path.join(outDir, f)), { recursive: true }));
  COPY_AS_IS.forEach(f => fs.writeFileSync(path.join(outDir, f), rd(f)));
  const info = { version, mode: MODE, node: process.version, tools: PINS, files: {} };
  for (const f of JS_PROTECT) {
    let code = rd('js/' + f).toString('utf8');
    if (f === 'app.js' && MODE === 'production') {
      const lines = code.split(/\r?\n/); const n = lines.filter(l => TEST_HOOK.test(l)).length;
      if (n !== 1) fail('window.__app line not found exactly once'); code = code.replace(TEST_HOOK, '');
      if (/__app/.test(code)) fail('window.__app still present after removal');
    }
    const min = await terser.minify(code, tcfg); if (!min.code) fail('terser produced no output for ' + f);
    const res = JSO.obfuscate(min.code, ocfg); const out = res.getObfuscatedCode(); if (!out || out.length < 100) fail('obfuscator produced no output for ' + f);
    fs.writeFileSync(path.join(outDir, 'js', f), out, 'utf8');
    info.files['js/' + f] = { sourceSha256: sha(rd('js/' + f)), outputSha256: sha(Buffer.from(out, 'utf8')), sourceBytes: rd('js/' + f).length, outputBytes: Buffer.byteLength(out) };
  }
  COPY_AS_IS.forEach(f => { info.files[f] = { sourceSha256: sha(rd(f)), outputSha256: sha(fs.readFileSync(path.join(outDir, f))) }; });
  info.config = { obfuscator: sha(rd('build/obfuscator.config.json')), terser: sha(rd('build/terser.config.json')) };
  const after = hashSources();
  RUNTIME.concat(['دليل_الاستخدام.txt']).forEach(f => { if (before[f] !== after[f]) fail('development file was modified during the build: ' + f); });
  info.sourceHashesBefore = before; info.sourceHashesAfter = after;
  if (MODE === 'production') {
    const JSZip = require(path.join(ROOT, 'js', 'jszip.min.js')); const z = new JSZip();
    const fixed = new Date(Date.UTC(2020, 0, 1));                                   // fixed timestamps -> reproducible ZIP bytes
    RUNTIME.slice().sort().forEach(f => z.file('WE_Faulty_Analyzer/' + f, fs.readFileSync(path.join(outDir, f)), { date: fixed, createFolders: false, unixPermissions: 0o644 }));
    const buf = await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 9 }, platform: 'UNIX' });
    const zipPath = path.join(outBase, 'WE_Faulty_Analyzer_' + version + '.zip'); fs.writeFileSync(zipPath, buf); info.zip = { file: path.basename(zipPath), sha256: sha(buf), bytes: buf.length };
    console.log('ZIP: ' + zipPath);
  }
  fs.writeFileSync(path.join(outBase, 'BUILD_INFO.json'), JSON.stringify(info, null, 2));   // outside the ZIP
  console.log('Build (' + MODE + ') finished: ' + outDir + '\nNot verified yet — run: node build/verify.js --mode=' + MODE);
}
main().catch(e => fail(e && e.stack || String(e)));
