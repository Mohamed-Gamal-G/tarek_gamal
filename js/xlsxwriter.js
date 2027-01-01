/* xlsxwriter.js — كتابة ملف .xlsx محليًا (بدون مكتبات خارجية عدا JSZip).
 * build({ sheets:[{ name, rows:[[cell]], widths:[n], freeze:rowsCount, filterRow:rowIndex(1-based)|0 }] }) -> Promise<Blob>
 * cell = قيمة مباشرة (number|string|boolean|null) أو { v, s } حيث s اسم النمط: title|hdr|bold|muted|wrap|hl
 * الأرقام تُكتب كأرقام حقيقية (وليست نصوصًا).
 */
(function (g) {
  'use strict';
  var STYLE = { title: 1, hdr: 2, bold: 3, muted: 4, wrap: 5, hl: 6, hdrHl: 7,
    hdrY: 8, cell: 9, num: 10, zero: 11, miss: 12, hlNum: 13, hlZero: 14, foot: 15, footNum: 16, hlCell: 17 };

  function esc(s) {
    return String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function colName(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  function safeSheetName(n, used) {
    var s = String(n).replace(/[\\\/\?\*\[\]:]/g, '-').replace(/^'+|'+$/g, '').slice(0, 31) || 'Sheet';
    var base = s, k = 2;
    while (used[s.toLowerCase()]) { var suf = ' (' + k++ + ')'; s = base.slice(0, 31 - suf.length) + suf; }
    used[s.toLowerCase()] = true;
    return s;
  }

  function sheetXml(sh) {
    var rows = sh.rows, maxC = 0, out = [];
    out.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">');
    rows.forEach(function (r) { if (r && r.length > maxC) maxC = r.length; });
    var lastRef = colName(Math.max(maxC, 1) - 1) + Math.max(rows.length, 1);
    out.push('<dimension ref="A1:' + lastRef + '"/>');
    out.push('<sheetViews><sheetView workbookViewId="0"' + (sh.rtl ? ' rightToLeft="1"' : '') + '>');
    if (sh.freeze && sh.freezeCols) out.push('<pane xSplit="' + sh.freezeCols + '" ySplit="' + sh.freeze + '" topLeftCell="' + colName(sh.freezeCols) + (sh.freeze + 1) + '" activePane="bottomRight" state="frozen"/>');
    else if (sh.freeze) out.push('<pane ySplit="' + sh.freeze + '" topLeftCell="A' + (sh.freeze + 1) + '" activePane="bottomLeft" state="frozen"/>');
    out.push('</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>');
    if (sh.widths && sh.widths.length) {
      out.push('<cols>');
      sh.widths.forEach(function (w, i) { out.push('<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'); });
      out.push('</cols>');
    }
    out.push('<sheetData>');
    for (var r = 0; r < rows.length; r++) {
      var row = rows[r];
      if (!row || !row.length) { continue; }
      var cells = [];
      for (var c = 0; c < row.length; c++) {
        var cell = row[c];
        if (cell === null || cell === undefined || cell === '') continue;
        var v = cell, s = 0;
        if (typeof cell === 'object' && cell !== null && 'v' in cell) { v = cell.v; s = STYLE[cell.s] || 0; }
        if (v === null || v === undefined || v === '') continue;
        var ref = colName(c) + (r + 1), sa = s ? ' s="' + s + '"' : '';
        if (typeof v === 'number') { if (isFinite(v)) cells.push('<c r="' + ref + '"' + sa + '><v>' + String(v) + '</v></c>'); }
        else if (typeof v === 'boolean') cells.push('<c r="' + ref + '"' + sa + ' t="b"><v>' + (v ? 1 : 0) + '</v></c>');
        else {
          var str = String(v); if (str.length > 32000) str = str.slice(0, 32000) + '…[truncated]';
          cells.push('<c r="' + ref + '"' + sa + ' t="inlineStr"><is><t xml:space="preserve">' + esc(str) + '</t></is></c>');
        }
      }
      if (cells.length) out.push('<row r="' + (r + 1) + '">' + cells.join('') + '</row>');
    }
    out.push('</sheetData>');
    if (sh.filterRow && maxC > 0 && rows.length >= sh.filterRow) {
      out.push('<autoFilter ref="A' + sh.filterRow + ':' + colName(maxC - 1) + rows.length + '"/>');
    }
    out.push('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>');
    return out.join('');
  }

  var STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="7">' +
    '<font><sz val="11"/><name val="Calibri"/></font>' +
    '<font><b/><sz val="14"/><color rgb="FF1F3A5F"/><name val="Calibri"/></font>' +
    '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +
    '<font><b/><sz val="11"/><name val="Calibri"/></font>' +
    '<font><i/><sz val="10"/><color rgb="FF666666"/><name val="Calibri"/></font>' +
    '<font><sz val="11"/><color rgb="FF6B7686"/><name val="Calibri"/></font>' +
    '<font><sz val="11"/><color rgb="FFB3261E"/><name val="Calibri"/></font>' +
    '</fonts>' +
    '<fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FF1F3A5F"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFB45F06"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF3F5F9"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>' +
    '<border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border>' +
    '<border><left/><right/><top/><bottom style="thin"><color rgb="FFDDE3EC"/></bottom><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="18">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="3" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
    '<xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="left"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
    '<xf numFmtId="0" fontId="5" fillId="0" borderId="2" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
    '<xf numFmtId="0" fontId="6" fillId="0" borderId="2" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="3" borderId="2" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
    '<xf numFmtId="0" fontId="5" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
    '<xf numFmtId="0" fontId="3" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left"/></xf>' +
    '<xf numFmtId="0" fontId="3" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="3" borderId="2" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left"/></xf>' +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

  async function build(spec) {
    var zip = new JSZip(), used = {};
    var names = spec.sheets.map(function (s) { return safeSheetName(s.name, used); });
    var ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>';
    spec.sheets.forEach(function (s, i) { ct += '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; });
    ct += '</Types>';
    zip.file('[Content_Types].xml', ct);
    zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    var wb = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>';
    var rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
    names.forEach(function (n, i) {
      wb += '<sheet name="' + esc(n) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>';
      rels += '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>';
    });
    wb += '</sheets></workbook>';
    rels += '<Relationship Id="rId' + (names.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';
    zip.file('xl/workbook.xml', wb);
    zip.file('xl/_rels/workbook.xml.rels', rels);
    zip.file('xl/styles.xml', STYLES);
    spec.sheets.forEach(function (s, i) { zip.file('xl/worksheets/sheet' + (i + 1) + '.xml', sheetXml(s)); });
    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', compression: 'DEFLATE' });
  }
  g.XWriter = { build: build };
})(typeof window !== 'undefined' ? window : globalThis);
