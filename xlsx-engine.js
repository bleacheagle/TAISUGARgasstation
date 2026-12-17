/**
 * Pure-JS, zero-dependency Excel (.xlsx) Reader & Writer Engine
 * - Writer: generates genuine OOXML .xlsx (stored ZIP, A4 portrait single-sheet layout)
 *   compatible with Microsoft Excel, LibreOffice, Google Sheets, and Apple Numbers.
 * - Reader: parses both stored (method 0) and deflated (method 8 via DecompressionStream)
 *   .xlsx files, CSV/TSV files, and pasted internal HTML tables.
 */
(function (global) {
  'use strict';

  const DEFAULT_EXT_LIST = [
    { l: '辦公室', d: '11605', chk: '' },
    { l: '辦公室門口', d: '11605', chk: '' },
    { l: '辦公室門口(2)', d: '11605', chk: '' },
    { l: '電器室', d: '11605', chk: '' },
    { l: '油品室', d: '11806', chk: '' },
    { l: '贈品室', d: '11602', chk: '' },
    { l: '一島(1)', d: '11606', chk: '' },
    { l: '一島(2)', d: '11605', chk: '' },
    { l: '一島(3)', d: '11605', chk: '' },
    { l: '一島(4)', d: '11605', chk: '' },
    { l: '二島(1)', d: '11706', chk: '' },
    { l: '二島(2)', d: '11605', chk: '' },
    { l: '二島(3)', d: '11707', chk: '' },
    { l: '二島(4)', d: '11605', chk: '' },
    { l: '卸油口', d: '11606', chk: '' }
  ];

  const DEFAULT_DAILY_TASK_NAMES = [
    '每周一次開陰井蓋',
    '開土壤氣體通風',
    '檢查加油機內部',
    '拉地墊',
    '打掃戶外環境',
    '清垃圾',
    '試桶第一次',
    '試桶第二次',
    '檢查滅火器時間',
    '盤點贈品',
    '每周四土壤氣體',
    '打掃贈品室環境'
  ];

  /* -------------------- CRC-32 & Stored ZIP Builder -------------------- */
  const CRC_TABLE = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    }
    CRC_TABLE[i] = c >>> 0;
  }

  function crc32(bytes) {
    let crc = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
    }
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  function buildStoredZip(files) {
    const enc = new TextEncoder();
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    const now = new Date();
    const dosTime = ((now.getHours() & 0x1F) << 11) | ((now.getMinutes() & 0x3F) << 5) | ((now.getSeconds() >> 1) & 0x1F);
    const dosDate = (((Math.max(1980, now.getFullYear()) - 1980) & 0x7F) << 9) | (((now.getMonth() + 1) & 0x0F) << 5) | (now.getDate() & 0x1F);

    for (let i = 0; i < files.length; i++) {
      const nameBytes = enc.encode(files[i].name);
      const dataBytes = typeof files[i].content === 'string'
        ? enc.encode(files[i].content)
        : files[i].content;
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local file header (30 bytes + name)
      const lh = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);          // version needed
      lv.setUint16(6, 0x0800, true);      // UTF-8 flag
      lv.setUint16(8, 0, true);           // method 0 = stored
      lv.setUint16(10, dosTime, true);
      lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      localParts.push(lh, dataBytes);

      // Central directory header (46 bytes + name)
      const ch = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, dosTime, true);
      cv.setUint16(14, dosDate, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);

      centralParts.push(ch);
      offset += lh.length + dataBytes.length;
    }

    let centralSize = 0;
    for (let i = 0; i < centralParts.length; i++) centralSize += centralParts[i].length;

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    const totalLen = offset + centralSize + eocd.length;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    for (let i = 0; i < localParts.length; i++) {
      out.set(localParts[i], pos);
      pos += localParts[i].length;
    }
    for (let i = 0; i < centralParts.length; i++) {
      out.set(centralParts[i], pos);
      pos += centralParts[i].length;
    }
    out.set(eocd, pos);
    return out;
  }

  /* -------------------- XML Helpers -------------------- */
  function xmlEsc(str) {
    return String(str == null ? '' : str)
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function colToLetter(colIdx) {
    let s = '';
    let n = colIdx + 1;
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function letterToCol(letters) {
    let n = 0;
    for (let i = 0; i < letters.length; i++) {
      n = n * 26 + (letters.charCodeAt(i) - 64);
    }
    return n - 1;
  }

  function cellRef(r, c) {
    return colToLetter(c) + String(r);
  }

  /* -------------------- Expiry Warning Calculator -------------------- */
  function checkExpiryWarning(expStr, durMonths, refDate) {
    if (!expStr || !durMonths || durMonths <= 0) return false;
    const parts = String(expStr).split('/');
    if (parts.length < 2) return false;
    const ey = parseInt(parts[0], 10);
    const em = parseInt(parts[1], 10);
    if (isNaN(ey) || isNaN(em)) return false;
    const now = refDate || new Date();
    const cy = now.getFullYear();
    const cm = now.getMonth() + 1;
    const diffMonths = (ey - cy) * 12 + (em - cm);
    const threshold = durMonths / 6;
    return diffMonths <= threshold;
  }

  /* -------------------- XLSX Single-Sheet A4 Generator -------------------- */
  /**
   * payload: {
   *   user: string,
   *   exportedAt: string (e.g. '2026/12/16 13:20'),
   *   items: [{ name, bookQty, exp, dur, needsReplace, warehouse, island1, island2 }],
   *   dailyTasks: [{ n, v }],
   *   extList: [{ l, d, chk }]
   * }
   */
  function generateInventoryXlsx(payload) {
    const user = payload.user || '__________';
    const now = new Date();
    const pad2 = (n) => String(n).padStart(2, '0');
    const ts = payload.exportedAt || (
      now.getFullYear() + '/' + pad2(now.getMonth() + 1) + '/' + pad2(now.getDate()) +
      ' ' + pad2(now.getHours()) + ':' + pad2(now.getMinutes())
    );
    const items = Array.isArray(payload.items) ? payload.items : [];
    const dailyTasks = Array.isArray(payload.dailyTasks) && payload.dailyTasks.length > 0
      ? payload.dailyTasks
      : DEFAULT_DAILY_TASK_NAMES.map((n) => ({ n, v: '' }));
    const extList = Array.isArray(payload.extList) && payload.extList.length > 0
      ? payload.extList
      : DEFAULT_EXT_LIST;

    // Sparse grid: rowMap[rowNumber(1-based)][colIdx(0-based)] = cellSpec
    const rowMap = Object.create(null);
    const rowHeights = Object.create(null);
    const merges = [];

    function setCell(r, c, spec) {
      if (!rowMap[r]) rowMap[r] = Object.create(null);
      rowMap[r][c] = spec;
    }

    function setRowHeight(r, h) {
      if (!rowHeights[r] || h > rowHeights[r]) rowHeights[r] = h;
    }

    // Row 1: Title banner A1:K1
    setCell(1, 0, { t: 's', v: '盤點人員：' + user + '      匯出時間：' + ts, s: 1 });
    for (let c = 1; c <= 10; c++) setCell(1, c, { t: 'empty', s: 1 });
    merges.push('A1:K1');
    setRowHeight(1, 28);

    // Row 2: Spacer
    setRowHeight(2, 8);

    // Row 3: Left headers A3:G3
    const leftHeaders = ['效期', '品項', '期末', '實地(倉庫)', '1島', '2島', '差異'];
    for (let c = 0; c < leftHeaders.length; c++) {
      setCell(3, c, { t: 's', v: leftHeaders[c], s: 2 });
    }
    // Row 3: Right header I3:K3
    setCell(3, 8, { t: 's', v: '每日應做', s: 14 });
    setCell(3, 9, { t: 'empty', s: 14 });
    setCell(3, 10, { t: 'empty', s: 14 });
    merges.push('I3:K3');
    setRowHeight(3, 24);

    // Left table rows (Row 4 .. 3 + items.length)
    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      const r = 4 + i;
      const warn = item.needsReplace === true || checkExpiryWarning(item.exp, item.dur, now);
      let expText = item.exp ? String(item.exp) : '';
      if (expText && warn) {
        expText = expText + '\n(需換貨)';
      }

      setCell(r, 0, { t: 's', v: expText, s: warn ? 6 : 7 });
      setCell(r, 1, { t: 's', v: item.name || '', s: 3 });

      const bookVal = Number(item.bookQty);
      setCell(r, 2, isNaN(bookVal) ? { t: 's', v: String(item.bookQty || ''), s: 5 } : { t: 'n', v: bookVal, s: 5 });

      const hasW = item.warehouse !== '' && item.warehouse !== null && item.warehouse !== undefined && !isNaN(Number(item.warehouse));
      const hasI1 = item.island1 !== '' && item.island1 !== null && item.island1 !== undefined && !isNaN(Number(item.island1));
      const hasI2 = item.island2 !== '' && item.island2 !== null && item.island2 !== undefined && !isNaN(Number(item.island2));

      setCell(r, 3, hasW ? { t: 'n', v: Number(item.warehouse), s: 4 } : { t: 'empty', s: 4 });
      setCell(r, 4, hasI1 ? { t: 'n', v: Number(item.island1), s: 4 } : { t: 'empty', s: 4 });
      setCell(r, 5, hasI2 ? { t: 'n', v: Number(item.island2), s: 4 } : { t: 'empty', s: 4 });

      // Difference formula: IF(COUNT(D{r}:F{r})=0,"",SUM(D{r}:F{r})-C{r})
      const formula = 'IF(COUNT(D' + r + ':F' + r + ')=0,"",SUM(D' + r + ':F' + r + ')-C' + r + ')';
      if (hasW || hasI1 || hasI2) {
        const actual = (hasW ? Number(item.warehouse) : 0) + (hasI1 ? Number(item.island1) : 0) + (hasI2 ? Number(item.island2) : 0);
        const diff = Math.round((actual - (isNaN(bookVal) ? 0 : bookVal)) * 1000) / 1000;
        const diffStyle = diff === 0 ? 8 : (diff < 0 ? 9 : 10);
        setCell(r, 6, { t: 'f', f: formula, v: diff, s: diffStyle });
      } else {
        setCell(r, 6, { t: 'f', f: formula, s: 4 });
      }

      setRowHeight(r, warn ? 28 : 21);
    }

    // Right table 1: Daily tasks (Row 4 .. 3 + dailyTasks.length)
    for (let i = 0; i < dailyTasks.length; i++) {
      const r = 4 + i;
      const task = dailyTasks[i];
      const valStr = String(task.v || '').replace(/<br\s*\/?>/gi, '\n');
      setCell(r, 8, { t: 's', v: task.n || '', s: 3 });
      setCell(r, 9, { t: 'empty', s: 3 });
      merges.push('I' + r + ':J' + r);
      setCell(r, 10, { t: 's', v: valStr, s: 13 });
      if (valStr.indexOf('\n') !== -1) {
        setRowHeight(r, 28);
      } else {
        setRowHeight(r, 21);
      }
    }

    // Right table 2: Fire extinguishers (starts 2 rows after daily tasks)
    const extStart = 4 + dailyTasks.length + 1; // e.g., row 17 when 12 tasks
    setCell(extStart, 8, { t: 's', v: '🧯 滅火器位置', s: 14 });
    setCell(extStart, 9, { t: 'empty', s: 14 });
    setCell(extStart, 10, { t: 'empty', s: 14 });
    merges.push('I' + extStart + ':K' + extStart);
    setRowHeight(extStart, 22);

    const extSubHeader = extStart + 1;
    setCell(extSubHeader, 8, { t: 's', v: '位置', s: 2 });
    setCell(extSubHeader, 9, { t: 's', v: '效期', s: 2 });
    setCell(extSubHeader, 10, { t: 's', v: '檢查', s: 2 });
    setRowHeight(extSubHeader, 20);

    for (let i = 0; i < extList.length; i++) {
      const r = extSubHeader + 1 + i;
      const e = extList[i];
      setCell(r, 8, { t: 's', v: e.l || '', s: 11 });
      setCell(r, 9, { t: 's', v: e.d || '', s: 12 });
      setCell(r, 10, { t: 's', v: e.chk || '', s: 13 });
      setRowHeight(r, 20);
    }

    const maxRow = Math.max(3 + items.length, extSubHeader + extList.length, 33);

    // Serialize sheetData in ascending row & col order
    let sheetRowsXml = '';
    for (let r = 1; r <= maxRow; r++) {
      const cols = rowMap[r];
      const ht = rowHeights[r];
      if (!cols && !ht) continue;
      const htAttr = ht ? ' ht="' + ht + '" customHeight="1"' : '';
      let cellsXml = '';
      if (cols) {
        const colNums = Object.keys(cols).map(Number).sort((a, b) => a - b);
        for (let k = 0; k < colNums.length; k++) {
          const c = colNums[k];
          const spec = cols[c];
          const ref = cellRef(r, c);
          const sAttr = spec.s ? ' s="' + spec.s + '"' : '';
          if (spec.t === 'empty') {
            cellsXml += '<c r="' + ref + '"' + sAttr + '/>';
          } else if (spec.t === 'n') {
            cellsXml += '<c r="' + ref + '"' + sAttr + '><v>' + spec.v + '</v></c>';
          } else if (spec.t === 'f') {
            const vTag = (spec.v !== undefined && spec.v !== '') ? '<v>' + spec.v + '</v>' : '';
            cellsXml += '<c r="' + ref + '"' + sAttr + '><f>' + xmlEsc(spec.f) + '</f>' + vTag + '</c>';
          } else {
            const txt = String(spec.v == null ? '' : spec.v);
            cellsXml += '<c r="' + ref + '"' + sAttr + ' t="inlineStr"><is><t xml:space="preserve">' + xmlEsc(txt) + '</t></is></c>';
          }
        }
      }
      sheetRowsXml += '<row r="' + r + '"' + htAttr + '>' + cellsXml + '</row>';
    }

    const mergeXml = merges.length
      ? '<mergeCells count="' + merges.length + '">' + merges.map((m) => '<mergeCell ref="' + m + '"/>').join('') + '</mergeCells>'
      : '';

    const sheetXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' +
      '<dimension ref="A1:K' + maxRow + '"/>' +
      '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="20"/>' +
      '<cols>' +
      '<col min="1" max="1" width="12.5" customWidth="1"/>' +
      '<col min="2" max="2" width="31" customWidth="1"/>' +
      '<col min="3" max="3" width="8.5" customWidth="1"/>' +
      '<col min="4" max="4" width="11.5" customWidth="1"/>' +
      '<col min="5" max="5" width="8.5" customWidth="1"/>' +
      '<col min="6" max="6" width="8.5" customWidth="1"/>' +
      '<col min="7" max="7" width="9.5" customWidth="1"/>' +
      '<col min="8" max="8" width="2.5" customWidth="1"/>' +
      '<col min="9" max="9" width="15" customWidth="1"/>' +
      '<col min="10" max="10" width="9.5" customWidth="1"/>' +
      '<col min="11" max="11" width="11" customWidth="1"/>' +
      '</cols>' +
      '<sheetData>' + sheetRowsXml + '</sheetData>' +
      mergeXml +
      '<pageMargins left="0.2" right="0.2" top="0.25" bottom="0.25" header="0.1" footer="0.1"/>' +
      '<pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/>' +
      '</worksheet>';

    const stylesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="9">' +
      '<font><sz val="10"/><color rgb="FF1D1D1F"/><name val="Microsoft JhengHei"/></font>' +            // 0: normal 10
      '<font><b/><sz val="13"/><color rgb="FF1D1D1F"/><name val="Microsoft JhengHei"/></font>' +       // 1: title 13 bold
      '<font><b/><sz val="10"/><color rgb="FF1D1D1F"/><name val="Microsoft JhengHei"/></font>' +       // 2: bold 10
      '<font><b/><sz val="9"/><color rgb="FFD90000"/><name val="Microsoft JhengHei"/></font>' +        // 3: red bold 9 (warning)
      '<font><sz val="9"/><color rgb="FF1D1D1F"/><name val="Microsoft JhengHei"/></font>' +            // 4: normal 9
      '<font><b/><sz val="10"/><color rgb="FF15803D"/><name val="Microsoft JhengHei"/></font>' +       // 5: green bold 10
      '<font><b/><sz val="10"/><color rgb="FFDC2626"/><name val="Microsoft JhengHei"/></font>' +       // 6: red bold 10
      '<font><b/><sz val="10"/><color rgb="FFB45309"/><name val="Microsoft JhengHei"/></font>' +       // 7: amber bold 10
      '<font><b/><sz val="9.5"/><color rgb="FF1D1D1F"/><name val="Microsoft JhengHei"/></font>' +      // 8: bold 9.5
      '</fonts>' +
      '<fills count="7">' +
      '<fill><patternFill patternType="none"/></fill>' +                                                // 0
      '<fill><patternFill patternType="gray125"/></fill>' +                                             // 1 (Excel reserved)
      '<fill><patternFill patternType="solid"><fgColor rgb="FFF0F0F0"/></patternFill></fill>' +         // 2: light gray header
      '<fill><patternFill patternType="solid"><fgColor rgb="FFEDFBF0"/></patternFill></fill>' +         // 3: green tint
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF2F2"/></patternFill></fill>' +         // 4: red tint
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFBEB"/></patternFill></fill>' +         // 5: amber tint
      '<fill><patternFill patternType="solid"><fgColor rgb="FFE8EEF5"/></patternFill></fill>' +         // 6: blue-gray section header
      '</fills>' +
      '<borders count="2">' +
      '<border><left/><right/><top/><bottom/><diagonal/></border>' +                                    // 0: none
      '<border>' +                                                                                      // 1: thin box
      '<left style="thin"><color rgb="FF666666"/></left>' +
      '<right style="thin"><color rgb="FF666666"/></right>' +
      '<top style="thin"><color rgb="FF666666"/></top>' +
      '<bottom style="thin"><color rgb="FF666666"/></bottom>' +
      '<diagonal/>' +
      '</border>' +
      '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="15">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +                                                                                               // 0: default
      '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +         // 1: title
      '<xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' + // 2: header
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>' +   // 3: left cell
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' + // 4: center cell
      '<xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' + // 5: bold center
      '<xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' + // 6: warning expiry
      '<xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' + // 7: normal expiry
      '<xf numFmtId="0" fontId="5" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' + // 8: diff ok
      '<xf numFmtId="0" fontId="6" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' + // 9: diff short
      '<xf numFmtId="0" fontId="7" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' + // 10: diff over
      '<xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>' +   // 11: small left
      '<xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +               // 12: small center
      '<xf numFmtId="0" fontId="8" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' + // 13: small bold center
      '<xf numFmtId="0" fontId="2" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' + // 14: section header
      '</cellXfs>' +
      '</styleSheet>';

    const contentTypesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '</Types>';

    const rootRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';

    const workbookXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="庫存盤點表" sheetId="1" r:id="rId1"/></sheets>' +
      '</workbook>';

    const workbookRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';

    return buildStoredZip([
      { name: '[Content_Types].xml', content: contentTypesXml },
      { name: '_rels/.rels', content: rootRelsXml },
      { name: 'xl/workbook.xml', content: workbookXml },
      { name: 'xl/_rels/workbook.xml.rels', content: workbookRelsXml },
      { name: 'xl/styles.xml', content: stylesXml },
      { name: 'xl/worksheets/sheet1.xml', content: sheetXml }
    ]);
  }

  /* -------------------- Pure-JS ZIP & XLSX Reader -------------------- */
  async function inflateRaw(compressedBytes) {
    if (typeof DecompressionStream !== 'undefined') {
      const ds = new DecompressionStream('deflate-raw');
      const writer = ds.writable.getWriter();
      writer.write(compressedBytes);
      writer.close();
      const chunks = [];
      const reader = ds.readable.getReader();
      let total = 0;
      while (true) {
        const res = await reader.read();
        if (res.done) break;
        chunks.push(res.value);
        total += res.value.length;
      }
      const out = new Uint8Array(total);
      let off = 0;
      for (let i = 0; i < chunks.length; i++) {
        out.set(chunks[i], off);
        off += chunks[i].length;
      }
      return out;
    }
    throw new Error('此瀏覽器不支援解壓縮 Deflate Excel 檔案，請升級瀏覽器或重新匯出。');
  }

  async function unzipEntries(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const dv = new DataView(arrayBuffer);

    // Locate EOCD signature 0x06054b50 from end
    let eocdOffset = -1;
    const minPos = Math.max(0, bytes.length - 65557);
    for (let i = bytes.length - 22; i >= minPos; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) {
        eocdOffset = i;
        break;
      }
    }
    if (eocdOffset === -1) {
      throw new Error('無法解析檔案：不是有效的 .xlsx 壓縮格式。');
    }

    const totalEntries = dv.getUint16(eocdOffset + 10, true);
    const cdOffset = dv.getUint32(eocdOffset + 16, true);
    const dec = new TextDecoder('utf-8');
    const entries = Object.create(null);

    let ptr = cdOffset;
    for (let i = 0; i < totalEntries; i++) {
      if (dv.getUint32(ptr, true) !== 0x02014b50) break;
      const method = dv.getUint16(ptr + 10, true);
      const compSize = dv.getUint32(ptr + 20, true);
      const nameLen = dv.getUint16(ptr + 28, true);
      const extraLen = dv.getUint16(ptr + 30, true);
      const commentLen = dv.getUint16(ptr + 32, true);
      const localHeaderOffset = dv.getUint32(ptr + 42, true);
      const name = dec.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
      ptr += 46 + nameLen + extraLen + commentLen;

      if (name.endsWith('/')) continue;

      // Read local header to find actual data start
      const lhNameLen = dv.getUint16(localHeaderOffset + 26, true);
      const lhExtraLen = dv.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + lhNameLen + lhExtraLen;
      const rawSlice = bytes.subarray(dataStart, dataStart + compSize);

      if (method === 0) {
        entries[name] = rawSlice;
      } else if (method === 8) {
        entries[name] = await inflateRaw(rawSlice);
      }
    }
    return entries;
  }

  function parseXmlString(xmlStr) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(xmlStr, 'application/xml');
    return doc;
  }

  function getTextContentAll(el) {
    // Handles both plain <t> and rich-text <r><t> elements
    const ts = el.getElementsByTagName('t');
    if (ts.length === 0) return el.textContent || '';
    let out = '';
    for (let i = 0; i < ts.length; i++) {
      out += ts[i].textContent || '';
    }
    return out;
  }

  async function readXlsxToGrid(arrayBuffer) {
    const entries = await unzipEntries(arrayBuffer);
    const dec = new TextDecoder('utf-8');

    // Parse shared strings if present
    const sharedStrings = [];
    if (entries['xl/sharedStrings.xml']) {
      const ssDoc = parseXmlString(dec.decode(entries['xl/sharedStrings.xml']));
      const sis = ssDoc.getElementsByTagName('si');
      for (let i = 0; i < sis.length; i++) {
        sharedStrings.push(getTextContentAll(sis[i]));
      }
    }

    // Find first worksheet path
    let sheetPath = 'xl/worksheets/sheet1.xml';
    if (!entries[sheetPath]) {
      const sheetKey = Object.keys(entries).find((k) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k));
      if (sheetKey) sheetPath = sheetKey;
    }
    if (!entries[sheetPath]) {
      throw new Error('找不到工作表資料（xl/worksheets/sheet1.xml）。');
    }

    const sheetDoc = parseXmlString(dec.decode(entries[sheetPath]));
    const rows = sheetDoc.getElementsByTagName('row');
    const grid = [];

    for (let i = 0; i < rows.length; i++) {
      const rowEl = rows[i];
      const rAttr = parseInt(rowEl.getAttribute('r'), 10);
      const rIdx = !isNaN(rAttr) ? rAttr - 1 : i;
      if (!grid[rIdx]) grid[rIdx] = [];

      const cells = rowEl.getElementsByTagName('c');
      let fallbackCol = 0;
      for (let j = 0; j < cells.length; j++) {
        const cEl = cells[j];
        const ref = cEl.getAttribute('r') || '';
        const match = ref.match(/^([A-Z]+)(\d+)$/i);
        const cIdx = match ? letterToCol(match[1].toUpperCase()) : fallbackCol;
        fallbackCol = cIdx + 1;

        const type = cEl.getAttribute('t') || '';
        let val = '';
        if (type === 's') {
          const vEl = cEl.getElementsByTagName('v')[0];
          const idx = vEl ? parseInt(vEl.textContent, 10) : -1;
          val = (idx >= 0 && idx < sharedStrings.length) ? sharedStrings[idx] : '';
        } else if (type === 'inlineStr') {
          const isEl = cEl.getElementsByTagName('is')[0];
          val = isEl ? getTextContentAll(isEl) : '';
        } else if (type === 'str' || type === 'b') {
          const vEl = cEl.getElementsByTagName('v')[0];
          val = vEl ? vEl.textContent : '';
        } else {
          const vEl = cEl.getElementsByTagName('v')[0];
          val = vEl ? vEl.textContent : '';
        }

        grid[rIdx][cIdx] = val;
      }
    }

    // Normalize sparse rows
    for (let r = 0; r < grid.length; r++) {
      if (!grid[r]) grid[r] = [];
    }
    return grid;
  }

  function parseCsvOrTsvToGrid(text) {
    const clean = text.replace(/^\uFEFF/, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    const firstLine = clean.split('\n')[0] || '';
    const sep = (firstLine.split('\t').length > firstLine.split(',').length) ? '\t' : ',';
    const rows = [];
    let row = [];
    let cur = '';
    let inQuotes = false;

    for (let i = 0; i < clean.length; i++) {
      const ch = clean[i];
      if (inQuotes) {
        if (ch === '"' && clean[i + 1] === '"') {
          cur += '"';
          i++;
        } else if (ch === '"') {
          inQuotes = false;
        } else {
          cur += ch;
        }
      } else {
        if (ch === '"') {
          inQuotes = true;
        } else if (ch === sep) {
          row.push(cur.trim());
          cur = '';
        } else if (ch === '\n') {
          row.push(cur.trim());
          rows.push(row);
          row = [];
          cur = '';
        } else {
          cur += ch;
        }
      }
    }
    if (cur.length > 0 || row.length > 0) {
      row.push(cur.trim());
      rows.push(row);
    }
    return rows;
  }

  function parseHtmlTableToGrid(htmlStr) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(htmlStr, 'text/html');
    const t = doc.querySelector('table');
    if (!t) return null;
    const rs = t.querySelectorAll('tr');
    const g = [];
    for (let i = 0; i < rs.length; i++) {
      const cs = rs[i].querySelectorAll('td, th');
      if (!g[i]) g[i] = [];
      let cIdx = 0;
      for (let j = 0; j < cs.length; j++) {
        while (g[i][cIdx] !== undefined) cIdx++;
        const c = cs[j];
        const txt = (c.innerText || c.textContent || '').trim();
        const rSpan = parseInt(c.getAttribute('rowspan'), 10) || 1;
        const cSpan = parseInt(c.getAttribute('colspan'), 10) || 1;
        for (let r = 0; r < rSpan; r++) {
          for (let cl = 0; cl < cSpan; cl++) {
            if (!g[i + r]) g[i + r] = [];
            g[i + r][cIdx + cl] = txt;
          }
        }
        cIdx += cSpan;
      }
    }
    return g;
  }

  /* -------------------- Smart Grid Interpreter -------------------- */
  function parseGridToAppData(grid, savedExps) {
    const exps = savedExps || {};
    const safeCell = (r, c) => (grid[r] && grid[r][c] != null) ? String(grid[r][c]).trim() : '';

    // 1) Detect our A4 盤點表 format (Row 3 has 效期 / 品項 / 期末)
    let headerRow = -1;
    for (let r = 0; r < Math.min(6, grid.length); r++) {
      const rowStr = (grid[r] || []).map((x) => String(x || '').trim());
      if (rowStr.indexOf('品項') !== -1 && rowStr.indexOf('期末') !== -1) {
        headerRow = r;
        break;
      }
    }

    if (headerRow !== -1) {
      const hdr = grid[headerRow].map((x) => String(x || '').trim());
      const cExp = hdr.indexOf('效期');
      const cName = hdr.indexOf('品項');
      const cBook = hdr.indexOf('期末');
      const cWh = hdr.findIndex((h) => h.includes('實地'));
      const cI1 = hdr.indexOf('1島');
      const cI2 = hdr.indexOf('2島');

      // Parse user & timestamp from row 0
      let user = '';
      let exportedAt = '';
      const banner = safeCell(0, 0);
      const uMatch = banner.match(/盤點人員[：:]\s*([^\s]+)/);
      if (uMatch && uMatch[1] !== '__________') user = uMatch[1];
      const tMatch = banner.match(/(?:匯出時間|列印時間)[：:]\s*([\d\/]+\s*[\d:]*)/);
      if (tMatch) exportedAt = tMatch[1].trim();

      // Parse items
      const items = [];
      for (let r = headerRow + 1; r < grid.length; r++) {
        const name = safeCell(r, cName);
        const bookStr = safeCell(r, cBook);
        if (!name && !bookStr) continue;
        if (!name || name === '合計') continue;
        const bookQty = parseFloat(bookStr.replace(/,/g, ''));
        if (isNaN(bookQty)) continue;

        const rawExp = cExp >= 0 ? safeCell(r, cExp) : '';
        const expMatch = rawExp.match(/(\d{4}\/\d{2})/);
        const exp = expMatch ? expMatch[1] : (exps[name] ? exps[name].exp : '');
        const dur = exps[name] ? (exps[name].dur || 0) : 0;
        const needsReplace = rawExp.includes('需換貨') || checkExpiryWarning(exp, dur);

        const parseNumOrBlank = (colIdx) => {
          if (colIdx < 0) return '';
          const raw = safeCell(r, colIdx).replace(/,/g, '');
          if (raw === '') return '';
          const n = parseFloat(raw);
          return isNaN(n) ? '' : n;
        };

        items.push({
          name,
          bookQty,
          exp,
          dur,
          needsReplace,
          warehouse: parseNumOrBlank(cWh),
          island1: parseNumOrBlank(cI1),
          island2: parseNumOrBlank(cI2)
        });
      }

      // Parse right-side daily tasks & fire extinguishers
      let dailyTasks = null;
      let extList = null;

      let dailyHeaderR = -1, dailyCol = -1;
      let extHeaderR = -1, extCol = -1;
      for (let r = 0; r < grid.length; r++) {
        for (let c = Math.max(cBook + 1, 6); c < (grid[r] || []).length; c++) {
          const v = safeCell(r, c);
          if (v === '每日應做' && dailyHeaderR === -1) {
            dailyHeaderR = r;
            dailyCol = c;
          }
          if (v.includes('滅火器位置') && extHeaderR === -1) {
            extHeaderR = r;
            extCol = c;
          }
        }
      }

      if (dailyHeaderR !== -1) {
        const parsedTasks = [];
        const endR = extHeaderR !== -1 ? extHeaderR : Math.min(grid.length, dailyHeaderR + 20);
        for (let r = dailyHeaderR + 1; r < endR; r++) {
          const tn = safeCell(r, dailyCol);
          if (!tn) continue;
          // Value is in dailyCol + 2 (because I:J merged, K has value) or dailyCol + 1
          const tv = safeCell(r, dailyCol + 2) || safeCell(r, dailyCol + 1);
          parsedTasks.push({ n: tn, v: tv });
        }
        if (parsedTasks.length > 0) dailyTasks = parsedTasks;
      }

      if (extHeaderR !== -1) {
        const parsedExts = [];
        for (let r = extHeaderR + 1; r < grid.length; r++) {
          const loc = safeCell(r, extCol);
          if (!loc || loc === '位置') continue;
          const d = safeCell(r, extCol + 1);
          const chk = safeCell(r, extCol + 2);
          parsedExts.push({ l: loc, d, chk });
        }
        if (parsedExts.length > 0) extList = parsedExts;
      }

      return {
        format: 'inventory_a4',
        user,
        exportedAt,
        items,
        dailyTasks,
        extList
      };
    }

    // 2) Fallback: Raw internal website table (finds "期末存貨" column)
    let eCol = -1;
    let hLim = 0;
    for (let r = 0; r < Math.min(6, grid.length); r++) {
      for (let c = 0; c < (grid[r] || []).length; c++) {
        const cell = safeCell(r, c);
        if (cell.includes('期末存貨')) {
          eCol = c;
          hLim = r + 1;
          break;
        }
      }
      if (eCol !== -1) break;
    }

    if (eCol === -1) {
      throw new Error('找不到「期末存貨」或「品項 / 期末」欄位，請確認上傳的是正確的盤點 Excel 檔案。');
    }

    // Detect item name column (default col 2 per internal site, or header containing 品名/品項/名稱)
    let nameCol = 2;
    for (let r = 0; r < hLim; r++) {
      for (let c = 0; c < (grid[r] || []).length; c++) {
        const cell = safeCell(r, c);
        if (cell.includes('品項') || cell.includes('品名') || cell.includes('商品名稱')) {
          nameCol = c;
          break;
        }
      }
    }

    const items = [];
    for (let r = hLim; r < grid.length; r++) {
      const v = parseFloat(safeCell(r, eCol).replace(/,/g, '')) || 0;
      const n = safeCell(r, nameCol) || safeCell(r, 2);
      const ex = n.includes('洗車210元') || n.includes('散裝尿素水') || n.includes('洗車');
      if (v > 0 && n !== '合計' && n !== '' && !ex) {
        const expObj = exps[n] || { exp: '', dur: 0 };
        items.push({
          name: n,
          bookQty: v,
          exp: expObj.exp || '',
          dur: expObj.dur || 0,
          needsReplace: checkExpiryWarning(expObj.exp, expObj.dur),
          warehouse: '',
          island1: '',
          island2: ''
        });
      }
    }
    items.sort((a, b) => b.bookQty - a.bookQty);

    return {
      format: 'raw_internal',
      user: '',
      exportedAt: '',
      items,
      dailyTasks: null,
      extList: null
    };
  }

  function downloadUint8Array(uint8Array, filename) {
    const blob = new Blob([uint8Array], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 500);
  }

  global.XlsxEngine = {
    DEFAULT_EXT_LIST,
    DEFAULT_DAILY_TASK_NAMES,
    checkExpiryWarning,
    generateInventoryXlsx,
    readXlsxToGrid,
    parseCsvOrTsvToGrid,
    parseHtmlTableToGrid,
    parseGridToAppData,
    downloadUint8Array
  };
})(typeof window !== 'undefined' ? window : globalThis);
