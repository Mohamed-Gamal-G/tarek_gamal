# WE Faulty Analyzer — protected production build

Status of this package: **build infrastructure only. The protected build has NOT been run here** (the npm registry is blocked in the authoring environment), so nothing in this package claims that a build, the verification or the functional tests have passed.

## What it does
`node build/build.js` reads the development files and writes a protected copy to `dist/` (never modifying the development files):

| Development file | Production output | Treatment |
|---|---|---|
| `index.html` | `index.html` | byte-for-byte copy |
| `css/style.css` | `css/style.css` | byte-for-byte copy |
| `js/jszip.min.js` | `js/jszip.min.js` | byte-for-byte copy (unchanged) |
| `js/config.js` | `js/config.js` | byte-for-byte copy, readable ON PURPOSE (editable About text + webmail URL; contains no secrets) |
| `js/reader.js`, `js/analysis.js`, `js/xlsxwriter.js` | same names | Terser 5.31.6 minify → javascript-obfuscator 4.1.1 (standard + base64 string-array encoding) |
| `js/app.js` | `js/app.js` | the `window.__app = …` test-hook line removed (production only), then minified + obfuscated |
| `دليل_الاستخدام.txt` | — | not shipped |

Settings: `build/terser.config.json`, `build/obfuscator.config.json` (control-flow flattening, dead-code injection, self-defending, debug protection, domain lock and source maps are all OFF; globals/properties are not renamed; fixed seed for reproducible output). No network access is used at runtime or during the build. Encryption is not used.

Two modes: `--mode=production` (hook removed, makes the ZIP) and `--mode=test` (same protection, `window.__app` kept so the existing browser test suites can run; never distribute it).

## Files required to run the build elsewhere
```
index.html  css/  js/                       (development sources, read only)
build/build.js  build/verify.js  build/compare-xlsx.js  build/parity.js
build/obfuscator.config.json  build/terser.config.json
package.json  VERSION  .gitignore            (package-lock.json is created by the first npm install — keep it)
```
Do not copy `node_modules/`, `dist/` or `dist-test/` between machines.

## Steps (machine with Node >= 18 — Node 22 recommended — and npm access)
```
cd FaultyAnalyzer
npm install            # first time only: installs terser@5.31.6 + javascript-obfuscator@4.1.1 (exact pins) and writes package-lock.json
                       # afterwards always use:  npm ci   (reproducible, fails if the lock and package.json disagree)
npm run check          # inputs / pins / settings check, needs no tools
npm run build:test     # -> dist-test/WE_Faulty_Analyzer   (protected, hook kept)
node build/verify.js --mode=test
npm run build          # -> dist/WE_Faulty_Analyzer_<VERSION>.zip  (production)
node build/verify.js --mode=production
```
The build refuses to run if the installed tool versions differ from the pins, and fails if any development file hash changes during the build.

Optional parity check (needs Playwright, which is not a build dependency): `npm install --no-save playwright@1.63.0 && npx playwright install chromium`, then
```
node build/parity.js --ref=index.html --prot=dist-test/WE_Faulty_Analyzer/index.html --wb=<workbook.xlsb> --out=parity_test --label=test-build
node build/parity.js --ref=index.html --prot=dist/WE_Faulty_Analyzer/index.html      --wb=<workbook.xlsb> --out=parity_prod --label=production
```
It compares screens and every Excel export cell by cell (values, data types, formulas, style ids, layout), blocks and records any network access, and reports JS errors and load times.

## What to send back for the functional test
`dist/` (ZIP + `BUILD_INFO.json`), `dist-test/`, `package-lock.json`, and the console output of every command above. The full functional suites (Update 4/5, Date/SLA, exports, offline) are then run against both the test build and the real production build, and the final verification report is produced.

## Honest limits
Minification + obfuscation makes the code much harder to read and copy; it cannot make client-side code impossible to reverse engineer. Transitive dependency versions are only fully pinned once `package-lock.json` exists (commit it).
