/* reader.js — قراءة ملفات Excel محليًا (xlsb / xlsx) بدون أي اتصال بالإنترنت.
 * يعتمد فقط على JSZip (موجود محليًا). لا يعدّل الملف الأصلي (قراءة فقط).
 * الناتج: { format, sheets: [{ name, hidden, rows: Array<Array<value|null>> }] }
 * القيم: number | string | boolean | null (الخلية الفارغة أو الخطأ مثل #N/A = null).
 * Phase 1: لكل شيت أيضًا (بدون تغيير شكل rows):
 *   errors: [[row(1-based), col(0-based), 'قيمة الخطأ مثل #N/A'], ...]  — خلايا الخطأ تُحفظ هنا ولا تُهمَل بصمت
 *   big:    [[row, col, number], ...]  — أرقام |x| >= 1e15 (Excel يحفظ 15 رقمًا معنويًا فقط؛ الأرقام الأطول قد تكون تالفة في المصدر)
 */
(function (g) {
  'use strict';

  var ERR_NAMES = { 0: '#NULL!', 7: '#DIV/0!', 15: '#VALUE!', 23: '#REF!', 29: '#NAME?', 36: '#NUM!', 42: '#N/A', 43: '#GETTING_DATA' };
  function errName(code) { return ERR_NAMES[code] || ('#ERROR(0x' + code.toString(16) + ')'); }
  var BIG = 1e15;

  var U16 = typeof TextDecoder !== 'undefined' ? new TextDecoder('utf-16le') : null;

  function wide(dv, u8, off) {
    // XLWideString: cch (uint32) + UTF-16LE chars
    var n = dv.getUint32(off, true);
    var s;
    if (n < 48 || !U16) {
      var a = new Array(n);
      for (var i = 0; i < n; i++) a[i] = String.fromCharCode(dv.getUint16(off + 4 + i * 2, true));
      s = a.join('');
    } else {
      s = U16.decode(u8.subarray(off + 4, off + 4 + n * 2));
    }
    return { s: s, end: off + 4 + n * 2 };
  }

  function rkValue(u32) {
    var x;
    if (u32 & 2) {
      x = (u32 | 0) >> 2;
    } else {
      var b = new DataView(new ArrayBuffer(8));
      b.setUint32(4, (u32 & 0xFFFFFFFC) >>> 0, true);
      x = b.getFloat64(0, true);
    }
    if (u32 & 1) x = x / 100;
    return x;
  }

  // ---------- XLSB ----------
  function parseSharedStringsBin(u8) {
    var dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    var out = [];
    var p = 0, n = u8.length;
    while (p < n) {
      var b = u8[p++], t = b & 0x7f;
      if (b & 0x80) { b = u8[p++]; t |= (b & 0x7f) << 7; }
      var len = 0, sh = 0, i = 0;
      do { b = u8[p++]; len |= (b & 0x7f) << sh; sh += 7; i++; } while ((b & 0x80) && i < 4);
      if (t === 19) { // BrtSSTItem: flags(1) + XLWideString
        out.push(wide(dv, u8, p + 1).s);
      }
      p += len;
    }
    return out;
  }

  function parseSheetBin(u8, sst, meta) {
    var dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    var rows = [];
    var cur = null, curIdx = -1;
    var p = 0, n = u8.length;
    while (p < n) {
      var b = u8[p++], t = b & 0x7f;
      if (b & 0x80) { b = u8[p++]; t |= (b & 0x7f) << 7; }
      var len = 0, sh = 0, i = 0;
      do { b = u8[p++]; len |= (b & 0x7f) << sh; sh += 7; i++; } while ((b & 0x80) && i < 4);
      if (t === 0) { // BrtRowHdr
        curIdx = dv.getUint32(p, true);
        cur = null; // الصف يُنشأ فقط عند وجود خلية بها قيمة (يتجنب صفوف التنسيق الفارغة)
      } else if (t >= 1 && t <= 11 && curIdx >= 0) {
        var col = dv.getUint32(p, true);
        var v;
        switch (t) {
          case 1: v = null; break;                                   // blank
          case 2: v = rkValue(dv.getUint32(p + 8, true)); break;     // RK
          case 3: case 11: v = null; if (meta) meta.errors.push([curIdx + 1, col, errName(dv.getUint8(p + 8))]); break; // error (#N/A …) — يُحفظ في meta.errors
          case 4: case 10: v = dv.getUint8(p + 8) === 1; break;      // bool
          case 5: case 9: v = dv.getFloat64(p + 8, true); break;     // real / formula real
          case 6: case 8: v = wide(dv, u8, p + 8).s; break;         // inline str / formula str
          case 7: v = sst[dv.getUint32(p + 8, true)]; if (v === undefined) v = null; break; // shared str
        }
        if (v === '') v = null;
        if (meta && typeof v === 'number' && isFinite(v) && Math.abs(v) >= BIG) meta.big.push([curIdx + 1, col, v]);
        if (v !== null) { if (!cur) cur = rows[curIdx] || (rows[curIdx] = []); cur[col] = v; }
      }
      p += len;
    }
    return rows;
  }

  function relsMap(xml) {
    var map = {};
    var re = /<Relationship\b[^>]*>/g, m;
    while ((m = re.exec(xml))) {
      var tag = m[0];
      var id = /\bId="([^"]*)"/.exec(tag), tg = /\bTarget="([^"]*)"/.exec(tag);
      if (id && tg) map[id[1]] = tg[1];
    }
    return map;
  }
  function resolveTarget(t) {
    if (t.charAt(0) === '/') return t.replace(/^\//, '');
    return 'xl/' + t.replace(/^\.\//, '');
  }

  async function readXlsb(zip, progress) {
    var wbBin = await zip.file('xl/workbook.bin').async('uint8array');
    var relsXml = await zip.file('xl/_rels/workbook.bin.rels').async('string');
    var rels = relsMap(relsXml);
    var sst = [];
    var sstFile = zip.file('xl/sharedStrings.bin');
    if (sstFile) sst = parseSharedStringsBin(await sstFile.async('uint8array'));

    var dv = new DataView(wbBin.buffer, wbBin.byteOffset, wbBin.byteLength);
    var sheetsMeta = [];
    var p = 0, n = wbBin.length;
    while (p < n) {
      var b = wbBin[p++], t = b & 0x7f;
      if (b & 0x80) { b = wbBin[p++]; t |= (b & 0x7f) << 7; }
      var len = 0, sh = 0, i = 0;
      do { b = wbBin[p++]; len |= (b & 0x7f) << sh; sh += 7; i++; } while ((b & 0x80) && i < 4);
      if (t === 156) { // BrtBundleSh
        var hs = dv.getUint32(p, true);
        var off = p + 8;
        var relLen = dv.getUint32(off, true);
        var relId = '';
        if (relLen !== 0xFFFFFFFF) { var r = wide(dv, wbBin, off); relId = r.s; off = r.end; } else off += 4;
        var nm = wide(dv, wbBin, off).s;
        sheetsMeta.push({ name: nm, relId: relId, hidden: hs !== 0 });
      }
      p += len;
    }
    var sheets = [];
    for (var k = 0; k < sheetsMeta.length; k++) {
      var meta = sheetsMeta[k];
      var target = rels[meta.relId];
      if (!target) continue;
      var f = zip.file(resolveTarget(target));
      if (!f) continue;
      if (progress) progress('Reading sheet: ' + meta.name, (k + 1) / sheetsMeta.length);
      var u8 = await f.async('uint8array');
      var sm = { errors: [], big: [] };
      var prows = parseSheetBin(u8, sst, sm);
      sheets.push({ name: meta.name, hidden: meta.hidden, rows: prows, errors: sm.errors, big: sm.big });
      await new Promise(function (r) { setTimeout(r, 0); }); // يترك المتصفح يحدّث الشاشة
    }
    return { format: 'xlsb', sheets: sheets };
  }

  // ---------- XLSX ----------
  function xmlDecode(s) {
    return s.replace(/&(#x[0-9a-fA-F]+|#\d+|lt|gt|amp|quot|apos);/g, function (m, e) {
      switch (e) {
        case 'lt': return '<'; case 'gt': return '>'; case 'amp': return '&';
        case 'quot': return '"'; case 'apos': return "'";
      }
      if (e.charAt(1) === 'x') return String.fromCodePoint(parseInt(e.slice(2), 16));
      return String.fromCodePoint(parseInt(e.slice(1), 10));
    });
  }
  function colIndex(ref) {
    var c = 0;
    for (var i = 0; i < ref.length; i++) {
      var ch = ref.charCodeAt(i);
      if (ch >= 65 && ch <= 90) c = c * 26 + (ch - 64); else break;
    }
    return c - 1;
  }
  function parseSharedStringsXml(xml) {
    var out = [];
    var re = /<si\b[^>]*>([\s\S]*?)<\/si>|<si\b[^>]*\/>/g, m;
    while ((m = re.exec(xml))) {
      var inner = (m[1] || '').replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
      var s = '', tre = /<t\b[^>]*>([\s\S]*?)<\/t>/g, tm;
      while ((tm = tre.exec(inner))) s += tm[1];
      out.push(xmlDecode(s));
    }
    return out;
  }
  function parseSheetXml(xml, sst, meta) {
    var rows = [];
    var re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, m;
    var maxRowSeen = 0;
    while ((m = re.exec(xml))) {
      var attrs = m[1], body = m[2];
      if (!body) continue;
      var rm = /\br="([A-Z]+)(\d+)"/.exec(attrs);
      if (!rm) continue;
      var c = colIndex(rm[1]), r = parseInt(rm[2], 10) - 1;
      var tm = /\bt="([^"]*)"/.exec(attrs);
      var t = tm ? tm[1] : 'n';
      var v = null;
      if (t === 'inlineStr') {
        var s = '', tre = /<t\b[^>]*>([\s\S]*?)<\/t>/g, x;
        while ((x = tre.exec(body))) s += x[1];
        v = xmlDecode(s);
      } else {
        var vm = /<v>([\s\S]*?)<\/v>/.exec(body);
        if (!vm) continue;
        var raw = vm[1];
        if (t === 's') { v = sst[parseInt(raw, 10)]; if (v === undefined) v = null; }
        else if (t === 'str') v = xmlDecode(raw);
        else if (t === 'b') v = raw === '1';
        else if (t === 'e') { v = null; if (meta) meta.errors.push([r + 1, c, xmlDecode(raw)]); }
        else { v = parseFloat(raw); if (isNaN(v)) v = null; }
      }
      if (v === '' || v === null) continue;
      if (meta && typeof v === 'number' && Math.abs(v) >= BIG) meta.big.push([r + 1, c, v]);
      (rows[r] || (rows[r] = []))[c] = v;
    }
    return rows;
  }

  async function readXlsx(zip, progress) {
    var wbXml = await zip.file('xl/workbook.xml').async('string');
    var relsXml = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    var rels = relsMap(relsXml);
    var sst = [];
    var sf = zip.file('xl/sharedStrings.xml');
    if (sf) sst = parseSharedStringsXml(await sf.async('string'));
    var sheets = [];
    var re = /<sheet\b[^>]*>/g, m, list = [];
    while ((m = re.exec(wbXml))) {
      var tag = m[0];
      var nm = /\bname="([^"]*)"/.exec(tag), rid = /\br:id="([^"]*)"/.exec(tag), st = /\bstate="([^"]*)"/.exec(tag);
      if (nm && rid) list.push({ name: xmlDecode(nm[1]), rid: rid[1], hidden: !!st && st[1] !== 'visible' });
    }
    for (var k = 0; k < list.length; k++) {
      var tg = rels[list[k].rid];
      if (!tg) continue;
      var f = zip.file(resolveTarget(tg));
      if (!f) continue;
      if (progress) progress('Reading sheet: ' + list[k].name, (k + 1) / list.length);
      var xml = await f.async('string');
      var sm2 = { errors: [], big: [] };
      var xrows = parseSheetXml(xml, sst, sm2);
      sheets.push({ name: list[k].name, hidden: list[k].hidden, rows: xrows, errors: sm2.errors, big: sm2.big });
      await new Promise(function (r) { setTimeout(r, 0); });
    }
    return { format: 'xlsx', sheets: sheets };
  }

  async function readWorkbook(arrayBuffer, fileName, progress) {
    var u8 = new Uint8Array(arrayBuffer);
    var isZip = u8.length > 4 && u8[0] === 0x50 && u8[1] === 0x4B;
    var isOle = u8.length > 8 && u8[0] === 0xD0 && u8[1] === 0xCF && u8[2] === 0x11 && u8[3] === 0xE0;
    if (isOle) {
      throw new Error('The legacy .xls format (BIFF8) is not supported in the browser without external libraries. Open the file in Excel, save it as .xlsx or .xlsb, then upload it again.');
    }
    if (!isZip) {
      throw new Error('The file is not a valid Excel workbook (.xlsx or .xlsb). Make sure it is not corrupted and is not a CSV or PDF.');
    }
    var zip;
    try { zip = await JSZip.loadAsync(arrayBuffer); }
    catch (e) { throw new Error('Could not open the file (it may be corrupted or password-protected): ' + e.message); }
    var out = null;
    if (zip.file('xl/workbook.bin')) out = await readXlsb(zip, progress);
    else if (zip.file('xl/workbook.xml')) out = await readXlsx(zip, progress);
    if (out) { out.fileName = fileName || ''; return out; }
    throw new Error('No Excel workbook structure (xl/workbook) was found in the file. The file is not supported.');
  }

  g.XReader = { readWorkbook: readWorkbook };
})(typeof window !== 'undefined' ? window : globalThis);
