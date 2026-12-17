/**
 * Internal-website Bookmarklet Source Generator
 * Generates a self-contained, zero-dependency bookmarklet that runs directly inside
 * the internal website tab (no external crawling, no CDN needed) and downloads an
 * A4-formatted .xlsx inventory file ready to upload into the mobile PWA.
 */
(function (global) {
  'use strict';

  function bookmarkletPayload() {
    var now = new Date(),
      y = now.getFullYear(),
      m = String(now.getMonth() + 1).padStart(2, '0'),
      d = now.getDate(),
      ym = y + '-' + m;
    var kC1 = 'cal1_d_' + ym, kC2 = 'cal2_d_' + ym, kE = 'ext_d_' + ym;
    var kW1 = 'w1_d_' + ym, kW2 = 'w2_d_' + ym, kW3 = 'w3_d_' + ym, kW4 = 'w4_d_' + ym;
    var kS1 = 's1_d_' + ym, kS2 = 's2_d_' + ym, kS3 = 's3_d_' + ym, kS4 = 's4_d_' + ym;
    var kT1 = 't1_d_' + ym, kT2 = 't2_d_' + ym, kT3 = 't3_d_' + ym, kT4 = 't4_d_' + ym;
    var kM1 = 'm1_d_' + ym, kM2 = 'm2_d_' + ym, kM3 = 'm3_d_' + ym, kM4 = 'm4_d_' + ym;
    var expStoreKey = 'bk_exp_dates', userKey = 'bk_user_name';

    var svC1 = localStorage.getItem(kC1) || '', svC2 = localStorage.getItem(kC2) || '', svE = localStorage.getItem(kE) || '';
    var svW1 = localStorage.getItem(kW1) || '', svW2 = localStorage.getItem(kW2) || '', svW3 = localStorage.getItem(kW3) || '', svW4 = localStorage.getItem(kW4) || '';
    var svS1 = localStorage.getItem(kS1) || '', svS2 = localStorage.getItem(kS2) || '', svS3 = localStorage.getItem(kS3) || '', svS4 = localStorage.getItem(kS4) || '';
    var svT1 = localStorage.getItem(kT1) || '', svT2 = localStorage.getItem(kT2) || '', svT3 = localStorage.getItem(kT3) || '', svT4 = localStorage.getItem(kT4) || '';
    var svM1 = localStorage.getItem(kM1) || '', svM2 = localStorage.getItem(kM2) || '', svM3 = localStorage.getItem(kM3) || '', svM4 = localStorage.getItem(kM4) || '';
    var svUser = localStorage.getItem(userKey) || '郭尚宜';

    var savedExps = {};
    try { savedExps = JSON.parse(localStorage.getItem(expStoreKey) || '{}'); } catch (e) { savedExps = {}; }
    for (var k in savedExps) {
      if (typeof savedExps[k] === 'string') savedExps[k] = { exp: savedExps[k], dur: 0 };
    }

    function getOpts(sv) {
      var opt = '<option value="">-- 留空 --</option>';
      for (var i = 1; i <= d; i++) {
        var v = m + '/' + String(i).padStart(2, '0');
        opt += '<option value="' + v + '"' + (v === sv ? ' selected' : '') + '>' + v + '</option>';
      }
      return opt;
    }

    function getExpSelect(sv) {
      var cy = new Date().getFullYear(), opt = '<option value="">- 無/未設 -</option>';
      for (var yy = cy - 2; yy <= cy + 5; yy++) {
        for (var mm = 1; mm <= 12; mm++) {
          var v = yy + '/' + String(mm).padStart(2, '0');
          opt += '<option value="' + v + '"' + (v === sv ? ' selected' : '') + '>' + v + '</option>';
        }
      }
      return opt;
    }

    function getDurY(val) {
      var opt = '<option value="0">- 年 -</option>';
      for (var i = 1; i <= 10; i++) opt += '<option value="' + i + '"' + (i === val ? ' selected' : '') + '>' + i + '年</option>';
      return opt;
    }

    function getDurM(val) {
      var opt = '<option value="0">- 月 -</option>';
      for (var i = 1; i <= 11; i++) opt += '<option value="' + i + '"' + (i === val ? ' selected' : '') + '>' + i + '個月</option>';
      return opt;
    }

    function extractTableData() {
      var t = document.querySelector('table');
      if (!t) return null;
      var rs = t.querySelectorAll('tr'), g = [];
      for (var i = 0; i < rs.length; i++) {
        var cs = rs[i].querySelectorAll('td, th');
        if (!g[i]) g[i] = [];
        var cIdx = 0;
        for (var j = 0; j < cs.length; j++) {
          while (g[i][cIdx] !== undefined) cIdx++;
          var c = cs[j], txt = (c.innerText || c.textContent || '').trim();
          var rSpan = parseInt(c.getAttribute('rowspan'), 10) || 1;
          var cSpan = parseInt(c.getAttribute('colspan'), 10) || 1;
          for (var r = 0; r < rSpan; r++) {
            for (var cl = 0; cl < cSpan; cl++) {
              if (!g[i + r]) g[i + r] = [];
              g[i + r][cIdx + cl] = txt;
            }
          }
          cIdx += cSpan;
        }
      }
      var eCol = -1, hLim = 0;
      for (var r2 = 0; r2 < Math.min(5, g.length); r2++) {
        for (var c2 = 0; c2 < g[r2].length; c2++) {
          if (g[r2][c2] && g[r2][c2].indexOf('期末存貨') !== -1) { eCol = c2; hLim = r2 + 1; break; }
        }
        if (eCol !== -1) break;
      }
      if (eCol === -1) return { error: '找不到「期末存貨」欄位！' };
      var validRows = [];
      for (var r3 = hLim; r3 < g.length; r3++) {
        var v = parseFloat((g[r3][eCol] || '0').replace(/,/g, '')) || 0;
        var n = g[r3][2] || '';
        var ex = n.indexOf('洗車210元') !== -1 || n.indexOf('散裝尿素水') !== -1 || n.indexOf('洗車') !== -1;
        if (v > 0 && n !== '合計' && n !== '' && !ex) {
          validRows.push({ data: g[r3], val: v, name: n, eCol: eCol });
        }
      }
      validRows.sort(function (a, b) { return b.val - a.val; });
      return { data: validRows };
    }

    /* --- Zero-dependency Pure-JS OOXML .xlsx Generator --- */
    function buildXlsxBytes(u, ts, validRows, dailyTasks, extList) {
      var crcT = new Uint32Array(256);
      for (var ci = 0; ci < 256; ci++) {
        var cc = ci;
        for (var ck = 0; ck < 8; ck++) cc = (cc & 1) ? (0xEDB88320 ^ (cc >>> 1)) : (cc >>> 1);
        crcT[ci] = cc >>> 0;
      }
      function crc32(b) {
        var c = 0xFFFFFFFF;
        for (var i = 0; i < b.length; i++) c = crcT[(c ^ b[i]) & 255] ^ (c >>> 8);
        return (c ^ 0xFFFFFFFF) >>> 0;
      }
      function esc(s) {
        return String(s == null ? '' : s).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
          .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
      }
      function colL(c) {
        var s = '', n = c + 1;
        while (n > 0) { var rem = (n - 1) % 26; s = String.fromCharCode(65 + rem) + s; n = Math.floor((n - 1) / 26); }
        return s;
      }

      var rowMap = {}, rowH = {}, merges = [];
      function sc(r, c, spec) { if (!rowMap[r]) rowMap[r] = {}; rowMap[r][c] = spec; }
      function sh(r, h) { if (!rowH[r] || h > rowH[r]) rowH[r] = h; }

      sc(1, 0, { t: 's', v: '盤點人員：' + u + '      匯出時間：' + ts, s: 1 });
      for (var tc = 1; tc <= 10; tc++) sc(1, tc, { t: 'e', s: 1 });
      merges.push('A1:K1'); sh(1, 28); sh(2, 8);

      var lh = ['效期', '品項', '期末', '實地(倉庫)', '1島', '2島', '差異'];
      for (var hi = 0; hi < lh.length; hi++) sc(3, hi, { t: 's', v: lh[hi], s: 2 });
      sc(3, 8, { t: 's', v: '每日應做', s: 14 }); sc(3, 9, { t: 'e', s: 14 }); sc(3, 10, { t: 'e', s: 14 });
      merges.push('I3:K3'); sh(3, 24);

      var cy = now.getFullYear(), cm = now.getMonth() + 1;
      for (var ii = 0; ii < validRows.length; ii++) {
        var item = validRows[ii], r = 4 + ii;
        var expObj = savedExps[item.name] || { exp: '', dur: 0 };
        var expTxt = expObj.exp || '', warn = false;
        if (expObj.exp && expObj.dur > 0) {
          var pts = expObj.exp.split('/');
          var ey = parseInt(pts[0], 10), em = parseInt(pts[1], 10);
          if ((ey - cy) * 12 + (em - cm) <= expObj.dur / 6) {
            warn = true;
            expTxt = expTxt + '\n(需換貨)';
          }
        }
        sc(r, 0, { t: 's', v: expTxt, s: warn ? 6 : 7 });
        sc(r, 1, { t: 's', v: item.name, s: 3 });
        sc(r, 2, { t: 'n', v: item.val, s: 5 });
        sc(r, 3, { t: 'e', s: 4 });
        sc(r, 4, { t: 'e', s: 4 });
        sc(r, 5, { t: 'e', s: 4 });
        sc(r, 6, { t: 'f', f: 'IF(COUNT(D' + r + ':F' + r + ')=0,"",SUM(D' + r + ':F' + r + ')-C' + r + ')', s: 4 });
        sh(r, warn ? 28 : 21);
      }

      for (var di = 0; di < dailyTasks.length; di++) {
        var dr = 4 + di, dt = dailyTasks[di], dv = String(dt.v || '').replace(/<br\s*\/?>/gi, '\n');
        sc(dr, 8, { t: 's', v: dt.n, s: 3 }); sc(dr, 9, { t: 'e', s: 3 });
        merges.push('I' + dr + ':J' + dr);
        sc(dr, 10, { t: 's', v: dv, s: 13 });
        sh(dr, dv.indexOf('\n') !== -1 ? 28 : 21);
      }

      var extStart = 4 + dailyTasks.length + 1;
      sc(extStart, 8, { t: 's', v: '🧯 滅火器位置', s: 14 });
      sc(extStart, 9, { t: 'e', s: 14 }); sc(extStart, 10, { t: 'e', s: 14 });
      merges.push('I' + extStart + ':K' + extStart); sh(extStart, 22);

      var extSub = extStart + 1;
      sc(extSub, 8, { t: 's', v: '位置', s: 2 }); sc(extSub, 9, { t: 's', v: '效期', s: 2 }); sc(extSub, 10, { t: 's', v: '檢查', s: 2 });
      sh(extSub, 20);

      for (var ei = 0; ei < extList.length; ei++) {
        var er = extSub + 1 + ei, ex = extList[ei];
        sc(er, 8, { t: 's', v: ex.l, s: 11 });
        sc(er, 9, { t: 's', v: ex.d, s: 12 });
        sc(er, 10, { t: 's', v: ex.chk || '', s: 13 });
        sh(er, 20);
      }

      var maxR = Math.max(3 + validRows.length, extSub + extList.length, 33);
      var rowsXml = '';
      for (var rr = 1; rr <= maxR; rr++) {
        var cols = rowMap[rr], ht = rowH[rr];
        if (!cols && !ht) continue;
        var cx = '';
        if (cols) {
          var ks = Object.keys(cols).map(Number).sort(function (a, b) { return a - b; });
          for (var ki = 0; ki < ks.length; ki++) {
            var cc2 = ks[ki], sp = cols[cc2], rf = colL(cc2) + rr, sa = sp.s ? ' s="' + sp.s + '"' : '';
            if (sp.t === 'e') cx += '<c r="' + rf + '"' + sa + '/>';
            else if (sp.t === 'n') cx += '<c r="' + rf + '"' + sa + '><v>' + sp.v + '</v></c>';
            else if (sp.t === 'f') cx += '<c r="' + rf + '"' + sa + '><f>' + esc(sp.f) + '</f></c>';
            else cx += '<c r="' + rf + '"' + sa + ' t="inlineStr"><is><t xml:space="preserve">' + esc(sp.v) + '</t></is></c>';
          }
        }
        rowsXml += '<row r="' + rr + '"' + (ht ? ' ht="' + ht + '" customHeight="1"' : '') + '>' + cx + '</row>';
      }

      var mXml = '<mergeCells count="' + merges.length + '">' + merges.map(function (x) { return '<mergeCell ref="' + x + '"/>'; }).join('') + '</mergeCells>';
      var sheetXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:K' + maxR + '"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="20"/><cols><col min="1" max="1" width="12.5" customWidth="1"/><col min="2" max="2" width="31" customWidth="1"/><col min="3" max="3" width="8.5" customWidth="1"/><col min="4" max="4" width="11.5" customWidth="1"/><col min="5" max="5" width="8.5" customWidth="1"/><col min="6" max="6" width="8.5" customWidth="1"/><col min="7" max="7" width="9.5" customWidth="1"/><col min="8" max="8" width="2.5" customWidth="1"/><col min="9" max="9" width="15" customWidth="1"/><col min="10" max="10" width="9.5" customWidth="1"/><col min="11" max="11" width="11" customWidth="1"/></cols><sheetData>' + rowsXml + '</sheetData>' + mXml + '<pageMargins left="0.2" right="0.2" top="0.25" bottom="0.25" header="0.1" footer="0.1"/><pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/></worksheet>';

      var stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="9"><font><sz val="10"/><color rgb="FF1D1D1F"/><name val="Microsoft JhengHei"/></font><font><b/><sz val="13"/><color rgb="FF1D1D1F"/><name val="Microsoft JhengHei"/></font><font><b/><sz val="10"/><color rgb="FF1D1D1F"/><name val="Microsoft JhengHei"/></font><font><b/><sz val="9"/><color rgb="FFD90000"/><name val="Microsoft JhengHei"/></font><font><sz val="9"/><color rgb="FF1D1D1F"/><name val="Microsoft JhengHei"/></font><font><b/><sz val="10"/><color rgb="FF15803D"/><name val="Microsoft JhengHei"/></font><font><b/><sz val="10"/><color rgb="FFDC2626"/><name val="Microsoft JhengHei"/></font><font><b/><sz val="10"/><color rgb="FFB45309"/><name val="Microsoft JhengHei"/></font><font><b/><sz val="9.5"/><color rgb="FF1D1D1F"/><name val="Microsoft JhengHei"/></font></fonts><fills count="7"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF0F0F0"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEDFBF0"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFEF2F2"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFBEB"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8EEF5"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FF666666"/></left><right style="thin"><color rgb="FF666666"/></right><top style="thin"><color rgb="FF666666"/></top><bottom style="thin"><color rgb="FF666666"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="15"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="5" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="6" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="7" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="8" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="2" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf></cellXfs></styleSheet>';

      var files = [
        { n: '[Content_Types].xml', c: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>' },
        { n: '_rels/.rels', c: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
        { n: 'xl/workbook.xml', c: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="庫存盤點表" sheetId="1" r:id="rId1"/></sheets></workbook>' },
        { n: 'xl/_rels/workbook.xml.rels', c: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
        { n: 'xl/styles.xml', c: stylesXml },
        { n: 'xl/worksheets/sheet1.xml', c: sheetXml }
      ];

      var enc = new TextEncoder(), lp = [], cp = [], off = 0;
      var dt2 = ((now.getHours() & 31) << 11) | ((now.getMinutes() & 63) << 5) | ((now.getSeconds() >> 1) & 31);
      var dd2 = (((Math.max(1980, y) - 1980) & 127) << 9) | (((now.getMonth() + 1) & 15) << 5) | (d & 31);
      for (var fi = 0; fi < files.length; fi++) {
        var nb = enc.encode(files[fi].n), db = enc.encode(files[fi].c), cr = crc32(db), sz = db.length;
        var lh2 = new Uint8Array(30 + nb.length), lv = new DataView(lh2.buffer);
        lv.setUint32(0, 0x04034b50, true); lv.setUint16(4, 20, true); lv.setUint16(6, 0x0800, true);
        lv.setUint16(10, dt2, true); lv.setUint16(12, dd2, true); lv.setUint32(14, cr, true);
        lv.setUint32(18, sz, true); lv.setUint32(22, sz, true); lv.setUint16(26, nb.length, true);
        lh2.set(nb, 30); lp.push(lh2, db);

        var ch2 = new Uint8Array(46 + nb.length), cv = new DataView(ch2.buffer);
        cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); cv.setUint16(6, 20, true); cv.setUint16(8, 0x0800, true);
        cv.setUint16(12, dt2, true); cv.setUint16(14, dd2, true); cv.setUint32(16, cr, true);
        cv.setUint32(20, sz, true); cv.setUint32(24, sz, true); cv.setUint16(28, nb.length, true);
        cv.setUint32(42, off, true); ch2.set(nb, 46); cp.push(ch2);
        off += lh2.length + sz;
      }
      var cs = 0; for (var ci2 = 0; ci2 < cp.length; ci2++) cs += cp[ci2].length;
      var eo = new Uint8Array(22), ev = new DataView(eo.buffer);
      ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, files.length, true); ev.setUint16(10, files.length, true);
      ev.setUint32(12, cs, true); ev.setUint32(16, off, true);

      var out = new Uint8Array(off + cs + 22), pos = 0;
      for (var li = 0; li < lp.length; li++) { out.set(lp[li], pos); pos += lp[li].length; }
      for (var ci3 = 0; ci3 < cp.length; ci3++) { out.set(cp[ci3], pos); pos += cp[ci3].length; }
      out.set(eo, pos);
      return out;
    }

    if (!document.getElementById('bk_apple_style')) {
      var style = document.createElement('style');
      style.id = 'bk_apple_style';
      style.textContent =
        '.bk-apple-wrap{position:fixed;top:0;left:0;width:100%;height:100%;background:rgba(0,0,0,0.48);backdrop-filter:blur(8px);-webkit-backdrop-filter:blur(8px);z-index:999999;display:flex;align-items:center;justify-content:center;font-family:-apple-system,BlinkMacSystemFont,"SF Pro TC","PingFang TC","Microsoft JhengHei",sans-serif;}' +
        '.bk-apple-modal{background:#fff;padding:28px 34px;border-radius:24px;box-shadow:0 24px 48px rgba(0,0,0,0.25);width:860px;max-width:96vw;max-height:95vh;overflow-y:auto;box-sizing:border-box;color:#1d1d1f;}' +
        '.bk-apple-title{margin:0;font-size:21px;font-weight:700;color:#1d1d1f;letter-spacing:-0.4px;}' +
        '.bk-apple-card{background:#f5f5f7;padding:16px 20px;border-radius:16px;border:1px solid rgba(0,0,0,0.04);}' +
        '.bk-apple-card-title{font-weight:600;font-size:15px;color:#1d1d1f;margin-bottom:14px;display:flex;align-items:center;gap:6px;}' +
        '.bk-apple-grid{display:grid;grid-template-columns:1fr 1fr;gap:14px 12px;}' +
        '.bk-apple-label{display:flex;justify-content:space-between;align-items:center;margin-bottom:5px;font-size:13px;color:#6e6e73;font-weight:500;}' +
        '.bk-apple-sel{width:100%;padding:9px 28px 9px 12px;border:1px solid #d2d2d7;border-radius:10px;font-size:14px;background:#fff;color:#1d1d1f;outline:none;box-sizing:border-box;cursor:pointer;}' +
        '.bk-apple-sel:focus{border-color:#0071e3;box-shadow:0 0 0 3px rgba(0,113,227,0.16);}' +
        '.bk-apple-sel:disabled{background:#e5e5ea;color:#86868b;cursor:not-allowed;border-color:transparent;}' +
        '.bk-apple-input{width:100%;padding:9px 12px;border:1px solid #d2d2d7;border-radius:10px;font-size:14px;outline:none;background:#f5f5f7;box-sizing:border-box;color:#1d1d1f;font-weight:600;}' +
        '.bk-apple-input:focus{border-color:#0071e3;background:#fff;box-shadow:0 0 0 3px rgba(0,113,227,0.16);}' +
        '.bk-apple-btn{padding:11px 20px;border:none;border-radius:12px;font-size:14px;font-weight:600;cursor:pointer;transition:transform 0.15s,background 0.15s;display:inline-flex;align-items:center;justify-content:center;gap:6px;}' +
        '.bk-apple-btn:active{transform:scale(0.97);}' +
        '.bk-btn-primary{background:#16a34a;color:#fff;box-shadow:0 4px 14px rgba(22,163,74,0.3);}' +
        '.bk-btn-primary:hover{background:#15803d;}' +
        '.bk-btn-secondary{background:#e5e5ea;color:#1d1d1f;}' +
        '.bk-btn-warning{background:#fff1e5;color:#d97706;}' +
        '.bk-btn-info{background:#e5f0ff;color:#0071e3;}' +
        '.bk-btn-success{background:#0071e3;color:#fff;}' +
        '.pill-tag{color:#ff3b30;font-size:11px;padding:2px 7px;background:#ffe5e5;border-radius:8px;font-weight:600;}';
      document.head.appendChild(style);
    }

    var oldModal = document.getElementById('bk_modal_wrap');
    if (oldModal) oldModal.remove();

    var div = document.createElement('div');
    div.id = 'bk_modal_wrap';
    div.className = 'bk-apple-wrap';
    div.innerHTML =
      '<div class="bk-apple-modal">' +
      '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:20px;flex-wrap:wrap;gap:12px;">' +
      '<div><h3 class="bk-apple-title">📊 匯出盤點 Excel 設定</h3><div style="font-size:12px;color:#6e6e73;margin-top:4px;">匯出單一工作表 .xlsx 後，即可直接上傳到手機 PWA 進行盤點</div></div>' +
      '<div style="display:flex;align-items:center;gap:10px;"><label style="font-weight:600;font-size:14px;color:#1d1d1f;">👨‍💼 盤點人員</label><input type="text" id="bk_user" value="' + svUser.replace(/"/g, '&quot;') + '" class="bk-apple-input" style="width:130px;"></div>' +
      '</div>' +
      '<div style="display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-bottom:18px;">' +
      '<div class="bk-apple-card"><div class="bk-apple-card-title">🛡️ 陰井蓋檢查 <span style="font-size:12px;color:#86868b;font-weight:normal;">(每週一次)</span></div><div class="bk-apple-grid">' +
      '<div><label class="bk-apple-label"><span>第1次</span><span id="tag_w1"></span></label><select id="bk_w1" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第2次</span><span id="tag_w2"></span></label><select id="bk_w2" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第3次</span><span id="tag_w3"></span></label><select id="bk_w3" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第4次</span><span id="tag_w4"></span></label><select id="bk_w4" class="bk-apple-sel"></select></div>' +
      '</div></div>' +
      '<div class="bk-apple-card"><div class="bk-apple-card-title">🌬️ 土壤氣體通風 <span style="font-size:12px;color:#86868b;font-weight:normal;">(每週一次)</span></div><div class="bk-apple-grid">' +
      '<div><label class="bk-apple-label"><span>第1次</span><span id="tag_s1"></span></label><select id="bk_s1" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第2次</span><span id="tag_s2"></span></label><select id="bk_s2" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第3次</span><span id="tag_s3"></span></label><select id="bk_s3" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第4次</span><span id="tag_s4"></span></label><select id="bk_s4" class="bk-apple-sel"></select></div>' +
      '</div></div>' +
      '<div class="bk-apple-card"><div class="bk-apple-card-title">⛽ 檢查加油機內部 <span style="font-size:12px;color:#86868b;font-weight:normal;">(每週一次)</span></div><div class="bk-apple-grid">' +
      '<div><label class="bk-apple-label"><span>第1次</span><span id="tag_m1"></span></label><select id="bk_m1" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第2次</span><span id="tag_m2"></span></label><select id="bk_m2" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第3次</span><span id="tag_m3"></span></label><select id="bk_m3" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第4次</span><span id="tag_m4"></span></label><select id="bk_m4" class="bk-apple-sel"></select></div>' +
      '</div></div>' +
      '<div class="bk-apple-card"><div class="bk-apple-card-title">📅 每週四土壤氣體</div><div class="bk-apple-grid">' +
      '<div><label class="bk-apple-label"><span>第1次</span><span id="tag_t1"></span></label><select id="bk_t1" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第2次</span><span id="tag_t2"></span></label><select id="bk_t2" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第3次</span><span id="tag_t3"></span></label><select id="bk_t3" class="bk-apple-sel"></select></div>' +
      '<div><label class="bk-apple-label"><span>第4次</span><span id="tag_t4"></span></label><select id="bk_t4" class="bk-apple-sel"></select></div>' +
      '</div></div></div>' +
      '<div style="display:grid;grid-template-columns:repeat(3,1fr);gap:16px;margin-bottom:24px;">' +
      '<div class="bk-apple-card"><label class="bk-apple-label" style="font-size:14px;font-weight:600;color:#1d1d1f;margin-bottom:10px;"><span>🛢️ 試桶第一次</span><span id="tag_c1"></span></label><select id="bk_cal1" class="bk-apple-sel"></select></div>' +
      '<div class="bk-apple-card"><label class="bk-apple-label" style="font-size:14px;font-weight:600;color:#1d1d1f;margin-bottom:10px;"><span>🛢️ 試桶第二次</span><span id="tag_c2"></span></label><select id="bk_cal2" class="bk-apple-sel"></select></div>' +
      '<div class="bk-apple-card"><label class="bk-apple-label" style="font-size:14px;font-weight:600;color:#1d1d1f;margin-bottom:10px;"><span>🧯 滅火器檢查</span><span id="tag_e"></span></label><select id="bk_ext" class="bk-apple-sel"></select></div>' +
      '</div>' +
      '<div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;">' +
      '<div style="display:flex;gap:10px;"><button type="button" id="bk_unlock" class="bk-apple-btn bk-btn-warning">🔓 解鎖</button><button type="button" id="bk_set_exp" class="bk-apple-btn bk-btn-info">⏱️ 設定效期</button></div>' +
      '<div style="display:flex;gap:10px;"><button type="button" id="bk_cancel" class="bk-apple-btn bk-btn-secondary">取消</button><button type="button" id="bk_submit" class="bk-apple-btn bk-btn-primary">📥 匯出 Excel (.xlsx)</button></div>' +
      '</div></div>';
    document.body.appendChild(div);

    var $ = function (id) { return document.getElementById(id); };
    var sel1 = $('bk_cal1'), sel2 = $('bk_cal2'), selE = $('bk_ext');
    var selW1 = $('bk_w1'), selW2 = $('bk_w2'), selW3 = $('bk_w3'), selW4 = $('bk_w4');
    var selS1 = $('bk_s1'), selS2 = $('bk_s2'), selS3 = $('bk_s3'), selS4 = $('bk_s4');
    var selT1 = $('bk_t1'), selT2 = $('bk_t2'), selT3 = $('bk_t3'), selT4 = $('bk_t4');
    var selM1 = $('bk_m1'), selM2 = $('bk_m2'), selM3 = $('bk_m3'), selM4 = $('bk_m4');

    function refreshUI() {
      var arr = [
        { s: sel1, t: $('tag_c1'), v: svC1 }, { s: sel2, t: $('tag_c2'), v: svC2 }, { s: selE, t: $('tag_e'), v: svE },
        { s: selW1, t: $('tag_w1'), v: svW1 }, { s: selW2, t: $('tag_w2'), v: svW2 }, { s: selW3, t: $('tag_w3'), v: svW3 }, { s: selW4, t: $('tag_w4'), v: svW4 },
        { s: selS1, t: $('tag_s1'), v: svS1 }, { s: selS2, t: $('tag_s2'), v: svS2 }, { s: selS3, t: $('tag_s3'), v: svS3 }, { s: selS4, t: $('tag_s4'), v: svS4 },
        { s: selT1, t: $('tag_t1'), v: svT1 }, { s: selT2, t: $('tag_t2'), v: svT2 }, { s: selT3, t: $('tag_t3'), v: svT3 }, { s: selT4, t: $('tag_t4'), v: svT4 },
        { s: selM1, t: $('tag_m1'), v: svM1 }, { s: selM2, t: $('tag_m2'), v: svM2 }, { s: selM3, t: $('tag_m3'), v: svM3 }, { s: selM4, t: $('tag_m4'), v: svM4 }
      ];
      arr.forEach(function (x) {
        x.s.innerHTML = getOpts(x.v);
        x.s.disabled = !!x.v;
        x.t.innerHTML = x.v ? '<span class="pill-tag">已鎖定</span>' : '';
      });
    }
    refreshUI();

    $('bk_set_exp').onclick = function (e) {
      e.preventDefault();
      var tb = extractTableData();
      if (!tb || tb.error) return alert(tb ? tb.error : '找不到表格資料！');
      div.style.display = 'none';
      var expModal = document.createElement('div');
      expModal.id = 'bk_exp_modal_wrap';
      expModal.className = 'bk-apple-wrap';
      var h = '<div class="bk-apple-modal" style="width:720px;max-height:85vh;display:flex;flex-direction:column;padding:28px;overflow:hidden;"><h3 class="bk-apple-title" style="margin-bottom:18px;">⏱️ 設定品項效期與保存長度</h3><div style="overflow-y:auto;flex:1;margin-bottom:20px;padding-right:6px;display:flex;flex-direction:column;gap:10px;">';
      tb.data.forEach(function (item) {
        var obj = savedExps[item.name] || { exp: '', dur: 0 };
        var dy = Math.floor(obj.dur / 12), dm = obj.dur % 12;
        var safeN = item.name.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
        h += '<div style="display:flex;justify-content:space-between;align-items:center;background:#f5f5f7;padding:12px 14px;border-radius:12px;"><div style="width:38%;font-size:14px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;" title="' + safeN + '">' + safeN + '</div><div style="display:flex;gap:8px;width:62%;"><select class="bk_exp_sel bk-apple-sel" data-name="' + safeN + '" style="flex:2;">' + getExpSelect(obj.exp) + '</select><select class="bk_dur_y bk-apple-sel" style="flex:1;">' + getDurY(dy) + '</select><select class="bk_dur_m bk-apple-sel" style="flex:1;">' + getDurM(dm) + '</select></div></div>';
      });
      h += '</div><div style="display:flex;justify-content:flex-end;gap:10px;"><button id="bk_exp_cancel" class="bk-apple-btn bk-btn-secondary">取消</button><button id="bk_exp_save" class="bk-apple-btn bk-btn-success">儲存設定</button></div></div>';
      expModal.innerHTML = h;
      document.body.appendChild(expModal);
      $('bk_exp_cancel').onclick = function () { expModal.remove(); div.style.display = 'flex'; };
      $('bk_exp_save').onclick = function () {
        var es = expModal.querySelectorAll('.bk_exp_sel'), ys = expModal.querySelectorAll('.bk_dur_y'), ms = expModal.querySelectorAll('.bk_dur_m');
        es.forEach(function (s, idx) {
          var n = s.getAttribute('data-name'), v = s.value;
          var dur = (parseInt(ys[idx].value, 10) || 0) * 12 + (parseInt(ms[idx].value, 10) || 0);
          if (v) savedExps[n] = { exp: v, dur: dur }; else delete savedExps[n];
        });
        localStorage.setItem(expStoreKey, JSON.stringify(savedExps));
        expModal.remove(); div.style.display = 'flex';
      };
    };

    $('bk_unlock').onclick = function (e) {
      e.preventDefault();
      var pw = prompt('請輸入密碼解鎖：', '');
      if (pw === '1155') {
        [kC1, kC2, kE, kW1, kW2, kW3, kW4, kS1, kS2, kS3, kS4, kT1, kT2, kT3, kT4, kM1, kM2, kM3, kM4].forEach(function (k) { localStorage.removeItem(k); });
        svC1 = svC2 = svE = svW1 = svW2 = svW3 = svW4 = svS1 = svS2 = svS3 = svS4 = svT1 = svT2 = svT3 = svT4 = svM1 = svM2 = svM3 = svM4 = '';
        refreshUI();
        alert('✅ 已成功解鎖並清除本月日期紀錄！');
      } else if (pw !== null) {
        alert('❌ 密碼錯誤！');
      }
    };

    $('bk_cancel').onclick = function (e) { e.preventDefault(); div.remove(); };

    $('bk_submit').onclick = function (e) {
      e.preventDefault();
      var tb = extractTableData();
      if (!tb || tb.error) return alert(tb ? tb.error : '找不到表格資料！');

      var u = $('bk_user').value.trim();
      if (u) localStorage.setItem(userKey, u); else u = '__________';

      var pairs = [
        [kC1, svC1, sel1], [kC2, svC2, sel2], [kE, svE, selE],
        [kW1, svW1, selW1], [kW2, svW2, selW2], [kW3, svW3, selW3], [kW4, svW4, selW4],
        [kS1, svS1, selS1], [kS2, svS2, selS2], [kS3, svS3, selS3], [kS4, svS4, selS4],
        [kT1, svT1, selT1], [kT2, svT2, selT2], [kT3, svT3, selT3], [kT4, svT4, selT4],
        [kM1, svM1, selM1], [kM2, svM2, selM2], [kM3, svM3, selM3], [kM4, svM4, selM4]
      ];
      var vals = pairs.map(function (p) {
        var v = p[1] || p[2].value;
        if (v && !p[1]) localStorage.setItem(p[0], v);
        return v;
      });

      function fmt4(a) {
        var f = a.filter(Boolean);
        return f.length > 2 ? f.slice(0, 2).join(', ') + '\n' + f.slice(2).join(', ') : f.join(', ');
      }
      var c1 = vals[0], c2 = vals[1], ext = vals[2];
      var wStr = fmt4(vals.slice(3, 7)), sStr = fmt4(vals.slice(7, 11)), tStr = fmt4(vals.slice(11, 15)), mStr = fmt4(vals.slice(15, 19));

      var dailyTasks = [
        { n: '每周一次開陰井蓋', v: wStr }, { n: '開土壤氣體通風', v: sStr }, { n: '檢查加油機內部', v: mStr },
        { n: '拉地墊', v: '' }, { n: '打掃戶外環境', v: '' }, { n: '清垃圾', v: '' },
        { n: '試桶第一次', v: c1 }, { n: '試桶第二次', v: c2 }, { n: '檢查滅火器時間', v: ext },
        { n: '盤點贈品', v: '' }, { n: '每周四土壤氣體', v: tStr }, { n: '打掃贈品室環境', v: '' }
      ];
      var extList = [
        { l: '辦公室', d: '11605', chk: ext }, { l: '辦公室門口', d: '11605', chk: ext }, { l: '辦公室門口(2)', d: '11605', chk: ext },
        { l: '電器室', d: '11605', chk: ext }, { l: '油品室', d: '11806', chk: ext }, { l: '贈品室', d: '11602', chk: ext },
        { l: '一島(1)', d: '11606', chk: ext }, { l: '一島(2)', d: '11605', chk: ext }, { l: '一島(3)', d: '11605', chk: ext }, { l: '一島(4)', d: '11605', chk: ext },
        { l: '二島(1)', d: '11706', chk: ext }, { l: '二島(2)', d: '11605', chk: ext }, { l: '二島(3)', d: '11707', chk: ext }, { l: '二島(4)', d: '11605', chk: ext },
        { l: '卸油口', d: '11606', chk: ext }
      ];

      var ts = y + '/' + m + '/' + String(d).padStart(2, '0') + ' ' + String(now.getHours()).padStart(2, '0') + ':' + String(now.getMinutes()).padStart(2, '0');
      var xlsxBytes = buildXlsxBytes(u, ts, tb.data, dailyTasks, extList);
      var blob = new Blob([xlsxBytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url;
      a.download = '庫存盤點表_' + y + '-' + m + '-' + String(d).padStart(2, '0') + '.xlsx';
      document.body.appendChild(a);
      a.click();
      setTimeout(function () { document.body.removeChild(a); URL.revokeObjectURL(url); }, 600);
      div.remove();
    };
  }

  function getMinifiedSource() {
    var src = '(' + bookmarkletPayload.toString() + ')();';
    // Safe minification: remove block comments and collapse newlines/leading indentation without breaking strings
    src = src.replace(/\/\*[\s\S]*?\*\//g, '');
    src = src.replace(/^\s+/gm, '').replace(/\r?\n/g, ' ');
    return src;
  }

  function getBookmarkletHref() {
    return 'javascript:' + encodeURI(getMinifiedSource()).replace(/#/g, '%23');
  }

  global.InventoryBookmarklet = {
    runDirectly: bookmarkletPayload,
    getMinifiedSource: getMinifiedSource,
    getBookmarkletHref: getBookmarkletHref
  };
})(typeof window !== 'undefined' ? window : globalThis);
