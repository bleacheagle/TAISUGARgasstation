/**
 * Gas Station Inventory PWA Application Logic (iPhone-First Edition)
 * - Zone Mode (全部三區 / 倉庫 / 1島 / 2島) for rapid walking-around counting
 * - Custom iPhone Touch Numpad Sheet (no iOS keyboard jump, +6/+12 box, fill-remainder, next-item flow)
 * - Screen Wake Lock toggle so iPhone stays awake while counting
 * - iPhone Web Share API (.xlsx direct share to LINE / Files / AirDrop) with desktop download fallback
 * - Full daily routine checklist, locked weekly/monthly dates (unlock: 1155), and 15 fire extinguishers
 */
(function () {
  'use strict';

  const STORAGE_KEY = 'station_inv_pwa_state_v1';
  const EXP_STORE_KEY = 'bk_exp_dates';
  const IOS_BANNER_KEY = 'station_inv_ios_banner_dismissed';

  const ZONE_LABELS = {
    warehouse: '實地(倉庫)',
    island1: '1島',
    island2: '2島'
  };

  const WEEKLY_GROUPS = [
    { key: 'w', title: '🛡️ 陰井蓋檢查', sub: '(每週一次)', taskName: '每周一次開陰井蓋' },
    { key: 's', title: '🌬️ 土壤氣體通風', sub: '(每週一次)', taskName: '開土壤氣體通風' },
    { key: 'm', title: '⛽ 檢查加油機內部', sub: '(每週一次)', taskName: '檢查加油機內部' },
    { key: 't', title: '📅 每週四土壤氣體', sub: '', taskName: '每周四土壤氣體' }
  ];

  const SINGLE_MONTHLY = [
    { key: 'cal1', title: '🛢️ 試桶第一次', taskName: '試桶第一次' },
    { key: 'cal2', title: '🛢️ 試桶第二次', taskName: '試桶第二次' },
    { key: 'ext', title: '🧯 滅火器檢查', taskName: '檢查滅火器時間' }
  ];

  const DAILY_ROUTINES = [
    '拉地墊',
    '打掃戶外環境',
    '清垃圾',
    '盤點贈品',
    '打掃贈品室環境'
  ];

  const DEMO_ITEMS = [
    { name: '國光牌 9000 SJ 10W/40 機油 (1L)', bookQty: 48, exp: '2027/06', dur: 60 },
    { name: '國光牌 賽車級 5W/40 全合成機油', bookQty: 36, exp: '2027/02', dur: 60 },
    { name: '國光牌 二行程環保機油 (0.7L)', bookQty: 32, exp: '2028/08', dur: 60 },
    { name: '中油生技 洗可麗環保洗衣精 (2000g)', bookQty: 24, exp: '2027/01', dur: 36 },
    { name: '中油生技 洗可麗環保洗碗精 (800g)', bookQty: 20, exp: '2027/03', dur: 36 },
    { name: '國光牌 超優齒輪油 85W/140 (120cc)', bookQty: 18, exp: '2029/05', dur: 60 },
    { name: '雨刷精 濃縮配方 (2L)', bookQty: 15, exp: '2027/02', dur: 24 },
    { name: '中油 抽取式衛生紙 (串)', bookQty: 12, exp: '', dur: 0 },
    { name: '柴油清淨劑 (300ml)', bookQty: 10, exp: '2027/11', dur: 36 },
    { name: '汽油清淨劑 (300ml)', bookQty: 8, exp: '2027/01', dur: 36 }
  ];

  /* -------------------- Date Helpers -------------------- */
  function getTodayParts() {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, '0');
    const d = now.getDate();
    return {
      now,
      y,
      m,
      d,
      ym: y + '-' + m,
      mmdd: m + '/' + String(d).padStart(2, '0'),
      ts: y + '/' + m + '/' + String(d).padStart(2, '0') + ' ' +
        String(now.getHours()).padStart(2, '0') + ':' + String(now.getMinutes()).padStart(2, '0')
    };
  }

  function isRocExpirySoon(rocYyyMm) {
    const s = String(rocYyyMm || '').trim();
    if (!/^\d{5}$/.test(s)) return false;
    const rocY = parseInt(s.slice(0, 3), 10);
    const mm = parseInt(s.slice(3, 5), 10);
    const now = new Date();
    const curRocY = now.getFullYear() - 1911;
    const curM = now.getMonth() + 1;
    return (rocY - curRocY) * 12 + (mm - curM) <= 3;
  }

  /* -------------------- State Management -------------------- */
  function createDefaultMonthly(ym) {
    return { ym, locked: {}, draft: {} };
  }

  function loadExps() {
    try {
      const raw = JSON.parse(localStorage.getItem(EXP_STORE_KEY) || '{}');
      Object.keys(raw).forEach((k) => {
        if (typeof raw[k] === 'string') raw[k] = { exp: raw[k], dur: 0 };
      });
      return raw;
    } catch (e) {
      return {};
    }
  }

  function saveExps(exps) {
    localStorage.setItem(EXP_STORE_KEY, JSON.stringify(exps));
  }

  const DEFAULT_EMAIL_TO = 'a64661@taisugar.com.tw';

  function createInitialState() {
    const { ym } = getTodayParts();
    return {
      user: '郭尚宜',
      emailTo: DEFAULT_EMAIL_TO,
      importedAt: '',
      sourceFileName: '',
      items: [],
      routines: {},
      monthly: createDefaultMonthly(ym),
      extList: XlsxEngine.DEFAULT_EXT_LIST.map((x) => ({ ...x }))
    };
  }

  function loadState() {
    const { ym } = getTodayParts();
    try {
      const saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || 'null');
      if (!saved) return createInitialState();
      if (!saved.emailTo) saved.emailTo = DEFAULT_EMAIL_TO;
      if (!saved.monthly || saved.monthly.ym !== ym) saved.monthly = createDefaultMonthly(ym);
      if (!Array.isArray(saved.extList) || saved.extList.length === 0) {
        saved.extList = XlsxEngine.DEFAULT_EXT_LIST.map((x) => ({ ...x }));
      }
      if (!saved.routines) saved.routines = {};
      if (!Array.isArray(saved.items)) saved.items = [];
      return saved;
    } catch (e) {
      return createInitialState();
    }
  }

  let state = loadState();
  let savedExps = loadExps();
  let activeZone = 'all';      // 'all' | 'warehouse' | 'island1' | 'island2'
  let activeFilter = 'all';    // 'all' | 'uncounted' | 'diff' | 'replace' | 'matched'
  let searchQuery = '';
  let editingExpItemIdx = -1;
  let deferredInstallPrompt = null;

  // Custom Numpad state
  let npIdx = -1;
  let npField = 'warehouse';
  let npBuffer = '';
  let npFresh = true;          // Next digit replaces initial display for super-fast overwrite

  // Wake Lock state
  let wakeLockSentinel = null;
  let wakeLockDesired = false;

  function persistState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (e) {
      showToast('⚠️ 無法寫入本機儲存空間');
    }
  }

  /* -------------------- Calculations -------------------- */
  function isNumEntered(val) {
    return val !== '' && val !== null && val !== undefined && !isNaN(Number(val));
  }

  function calcItemMetrics(item) {
    const counted = isNumEntered(item.warehouse) || isNumEntered(item.island1) || isNumEntered(item.island2);
    if (!counted) {
      return { counted: false, actual: 0, diff: null, status: 'uncounted' };
    }
    const w = isNumEntered(item.warehouse) ? Number(item.warehouse) : 0;
    const i1 = isNumEntered(item.island1) ? Number(item.island1) : 0;
    const i2 = isNumEntered(item.island2) ? Number(item.island2) : 0;
    const actual = Math.round((w + i1 + i2) * 1000) / 1000;
    const diff = Math.round((actual - Number(item.bookQty || 0)) * 1000) / 1000;
    const status = diff === 0 ? 'ok' : (diff < 0 ? 'short' : 'over');
    return { counted: true, actual, diff, status };
  }

  function isItemNeedsReplace(item) {
    if (item.exp && item.dur > 0) return XlsxEngine.checkExpiryWarning(item.exp, item.dur);
    return !!item.needsReplace;
  }

  function getFilteredIndices() {
    const q = searchQuery.trim().toLowerCase();
    const out = [];
    for (let idx = 0; idx < state.items.length; idx++) {
      const item = state.items[idx];
      const m = calcItemMetrics(item);
      const warn = isItemNeedsReplace(item);
      if (q && !item.name.toLowerCase().includes(q)) continue;
      if (activeFilter === 'uncounted' && m.counted) continue;
      if (activeFilter === 'diff' && (!m.counted || m.status === 'ok')) continue;
      if (activeFilter === 'replace' && !warn) continue;
      if (activeFilter === 'matched' && m.status !== 'ok') continue;
      out.push(idx);
    }
    return out;
  }

  function formatWeeklyDisplay(prefix) {
    const vals = [1, 2, 3, 4]
      .map((i) => state.monthly.locked[prefix + i] || state.monthly.draft[prefix + i] || '')
      .filter(Boolean);
    return vals.length > 2
      ? vals.slice(0, 2).join(', ') + '\n' + vals.slice(2).join(', ')
      : vals.join(', ');
  }

  function getMonthlyVal(key) {
    return state.monthly.locked[key] || state.monthly.draft[key] || '';
  }

  function buildDailyTasksForExport() {
    const routineVal = (name) => (state.routines[name] ? '✓' : '');
    return [
      { n: '每周一次開陰井蓋', v: formatWeeklyDisplay('w') },
      { n: '開土壤氣體通風', v: formatWeeklyDisplay('s') },
      { n: '檢查加油機內部', v: formatWeeklyDisplay('m') },
      { n: '拉地墊', v: routineVal('拉地墊') },
      { n: '打掃戶外環境', v: routineVal('打掃戶外環境') },
      { n: '清垃圾', v: routineVal('清垃圾') },
      { n: '試桶第一次', v: getMonthlyVal('cal1') },
      { n: '試桶第二次', v: getMonthlyVal('cal2') },
      { n: '檢查滅火器時間', v: getMonthlyVal('ext') },
      { n: '盤點贈品', v: routineVal('盤點贈品') },
      { n: '每周四土壤氣體', v: formatWeeklyDisplay('t') },
      { n: '打掃贈品室環境', v: routineVal('打掃贈品室環境') }
    ];
  }

  /* -------------------- DOM Helpers -------------------- */
  const $ = (id) => document.getElementById(id);

  let toastTimer = null;
  function showToast(msg) {
    const el = $('toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.remove('show'), 2500);
  }

  function escHtml(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  /* -------------------- Wake Lock (iPhone Screen Stay Awake) -------------------- */
  async function requestWakeLock() {
    if (!('wakeLock' in navigator)) {
      showToast('此瀏覽器不支援螢幕常亮 API');
      return;
    }
    try {
      wakeLockSentinel = await navigator.wakeLock.request('screen');
      wakeLockDesired = true;
      $('btnWakeLock').classList.add('active');
      wakeLockSentinel.addEventListener('release', () => {
        if (!wakeLockDesired) $('btnWakeLock').classList.remove('active');
      });
      showToast('☀️ 已開啟螢幕常亮（盤點不鎖屏）');
    } catch (err) {
      showToast('無法啟用螢幕常亮');
    }
  }

  async function releaseWakeLock() {
    wakeLockDesired = false;
    $('btnWakeLock').classList.remove('active');
    if (wakeLockSentinel) {
      try { await wakeLockSentinel.release(); } catch (e) {}
      wakeLockSentinel = null;
    }
    showToast('已關閉螢幕常亮');
  }

  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible' && wakeLockDesired && 'wakeLock' in navigator) {
      navigator.wakeLock.request('screen').then((s) => { wakeLockSentinel = s; }).catch(() => {});
    }
  });

  /* -------------------- iPhone Install Banner Detection -------------------- */
  function initIosInstallBanner() {
    const ua = navigator.userAgent || '';
    const isIos = /iPhone|iPad|iPod/i.test(ua);
    const isStandalone = window.navigator.standalone === true || window.matchMedia('(display-mode: standalone)').matches;
    const dismissed = localStorage.getItem(IOS_BANNER_KEY) === '1';
    if (isIos && !isStandalone && !dismissed) {
      $('iosInstallBanner').classList.add('show');
    }
  }

  /* -------------------- Apply Imported Data -------------------- */
  function applyParsedData(parsed, sourceName) {
    if (!parsed.items || parsed.items.length === 0) {
      showToast('⚠️ 檔案中沒有符合條件的盤點品項');
      return;
    }

    if (parsed.user) state.user = parsed.user;
    state.importedAt = parsed.exportedAt || getTodayParts().ts;
    state.sourceFileName = sourceName || '';

    state.items = parsed.items.map((it) => {
      const stored = savedExps[it.name];
      const exp = it.exp || (stored ? stored.exp : '');
      const dur = it.dur || (stored ? stored.dur : 0);
      if (exp && (!stored || stored.exp !== exp)) {
        savedExps[it.name] = { exp, dur };
      }
      return {
        name: it.name,
        bookQty: it.bookQty,
        exp,
        dur,
        needsReplace: it.needsReplace || XlsxEngine.checkExpiryWarning(exp, dur),
        warehouse: it.warehouse !== undefined ? it.warehouse : '',
        island1: it.island1 !== undefined ? it.island1 : '',
        island2: it.island2 !== undefined ? it.island2 : ''
      };
    });
    saveExps(savedExps);

    if (Array.isArray(parsed.dailyTasks)) {
      const taskMap = {};
      parsed.dailyTasks.forEach((t) => { taskMap[t.n] = String(t.v || '').trim(); });
      DAILY_ROUTINES.forEach((name) => { if (taskMap[name]) state.routines[name] = true; });
      const parseDatesList = (str) => {
        if (!str) return [];
        return str.split(/[\n,，]+/).map((s) => s.trim()).filter((s) => /^\d{2}\/\d{2}$/.test(s));
      };
      WEEKLY_GROUPS.forEach((g) => {
        parseDatesList(taskMap[g.taskName]).slice(0, 4).forEach((dt, idx) => {
          state.monthly.locked[g.key + (idx + 1)] = dt;
          state.monthly.draft[g.key + (idx + 1)] = dt;
        });
      });
      SINGLE_MONTHLY.forEach((s) => {
        const dates = parseDatesList(taskMap[s.taskName]);
        if (dates[0]) {
          state.monthly.locked[s.key] = dates[0];
          state.monthly.draft[s.key] = dates[0];
        }
      });
    }

    if (Array.isArray(parsed.extList) && parsed.extList.length > 0) {
      state.extList = parsed.extList.map((e) => ({ l: e.l || '', d: e.d || '', chk: e.chk || '' }));
    }

    persistState();
    switchTab('inventory');
    renderAll();
    showToast('✅ 已載入 ' + state.items.length + ' 項盤點品項！');
  }

  /* -------------------- File Upload Handler -------------------- */
  async function handleFileUpload(file) {
    if (!file) return;
    try {
      const nameLower = (file.name || '').toLowerCase();
      const buf = await file.arrayBuffer();
      const head = new Uint8Array(buf, 0, Math.min(4, buf.byteLength));
      const isZipXlsx = head.length >= 2 && head[0] === 0x50 && head[1] === 0x4B; // 'PK'

      let grid;
      if (isZipXlsx || nameLower.endsWith('.xlsx') || (file.type || '').includes('spreadsheetml')) {
        grid = await XlsxEngine.readXlsxToGrid(buf);
      } else {
        const txt = new TextDecoder('utf-8').decode(buf);
        if (nameLower.endsWith('.html') || nameLower.endsWith('.htm') || txt.includes('<table')) {
          grid = XlsxEngine.parseHtmlTableToGrid(txt);
          if (!grid) throw new Error('HTML 檔案中找不到 <table> 表格資料。');
        } else {
          grid = XlsxEngine.parseCsvOrTsvToGrid(txt);
        }
      }
      const parsed = XlsxEngine.parseGridToAppData(grid, savedExps);
      applyParsedData(parsed, file.name);
    } catch (err) {
      console.error(err);
      alert('匯入失敗：' + (err.message || err));
    }
  }

  /* -------------------- Export / iPhone Share Excel Handler -------------------- */
  async function handleExportExcel() {
    if (state.items.length === 0) {
      showToast('請先上傳盤點資料再匯出');
      return;
    }
    const { y, m, d, ts } = getTodayParts();
    const bytes = XlsxEngine.generateInventoryXlsx({
      user: state.user || '__________',
      exportedAt: ts,
      items: state.items.map((it) => ({ ...it, needsReplace: isItemNeedsReplace(it) })),
      dailyTasks: buildDailyTasksForExport(),
      extList: state.extList
    });
    const filename = '庫存盤點表_' + y + '-' + m + '-' + String(d).padStart(2, '0') + '.xlsx';
    const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

    // On iPhone / mobile browsers supporting Web Share API with files, offer native Share Sheet (LINE / Files / AirDrop)
    const isMobile = /iPhone|iPad|iPod|Android/i.test(navigator.userAgent || '');
    if (isMobile && navigator.share && typeof File !== 'undefined') {
      try {
        const file = new File([bytes], filename, { type: mime });
        if (!navigator.canShare || navigator.canShare({ files: [file] })) {
          await navigator.share({
            files: [file],
            title: filename
          });
          showToast('✅ 已分享 ' + filename);
          return;
        }
      } catch (err) {
        if (err && err.name === 'AbortError') return; // User cancelled share sheet
      }
    }

    XlsxEngine.downloadUint8Array(bytes, filename);
    showToast('📥 已匯出 ' + filename);
  }

  /* -------------------- Custom iPhone Numpad Controller -------------------- */
  function openNumpad(idx, field) {
    const item = state.items[idx];
    if (!item) return;
    npIdx = idx;
    npField = field || (activeZone === 'all' ? 'warehouse' : activeZone);
    const curVal = item[npField];
    npBuffer = isNumEntered(curVal) ? String(curVal) : '';
    npFresh = true;
    renderNumpad();
    $('numpadModal').classList.add('open');
  }

  function closeNumpad() {
    commitNumpadBuffer();
    $('numpadModal').classList.remove('open');
    npIdx = -1;
    renderHeaderAndStats();
    renderInventoryList();
  }

  function commitNumpadBuffer() {
    if (npIdx < 0 || !state.items[npIdx]) return;
    const trimmed = npBuffer.trim();
    if (trimmed === '') {
      state.items[npIdx][npField] = '';
    } else {
      const n = parseFloat(trimmed);
      state.items[npIdx][npField] = isNaN(n) ? '' : Math.max(0, Math.round(n * 1000) / 1000);
    }
    persistState();
  }

  function getRemainingForCurrentField(item, field) {
    const otherFields = ['warehouse', 'island1', 'island2'].filter((f) => f !== field);
    let otherSum = 0;
    otherFields.forEach((f) => {
      if (isNumEntered(item[f])) otherSum += Number(item[f]);
    });
    return Math.max(0, Math.round((Number(item.bookQty || 0) - otherSum) * 1000) / 1000);
  }

  function renderNumpad() {
    if (npIdx < 0 || !state.items[npIdx]) return;
    const item = state.items[npIdx];
    const previewItem = { ...item };
    previewItem[npField] = npBuffer === '' ? '' : parseFloat(npBuffer);
    const m = calcItemMetrics(previewItem);

    $('numpadItemName').textContent = item.name;
    $('numpadMeta').textContent = '帳面期末：' + item.bookQty + (item.exp ? '  ・  效期：' + item.exp : '');

    // Zone tabs inside numpad
    document.querySelectorAll('.numpad-zone-tab').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.npField === npField);
    });
    $('npValWarehouse').textContent = isNumEntered(previewItem.warehouse) ? String(previewItem.warehouse) : '-';
    $('npValIsland1').textContent = isNumEntered(previewItem.island1) ? String(previewItem.island1) : '-';
    $('npValIsland2').textContent = isNumEntered(previewItem.island2) ? String(previewItem.island2) : '-';

    $('npActiveLabel').textContent = '輸入：' + ZONE_LABELS[npField];
    $('npDisplay').textContent = npBuffer === '' ? '0' : npBuffer;
    $('npDisplay').style.opacity = npBuffer === '' ? '0.35' : '1';

    const diffEl = $('npLiveDiff');
    if (!m.counted) {
      diffEl.textContent = '尚未輸入';
      diffEl.style.color = 'var(--text-muted)';
    } else if (m.status === 'ok') {
      diffEl.textContent = '✓ 合計 ' + m.actual + '（帳實相符）';
      diffEl.style.color = 'var(--green)';
    } else if (m.status === 'short') {
      diffEl.textContent = '合計 ' + m.actual + '（短少 ' + m.diff + '）';
      diffEl.style.color = 'var(--red)';
    } else {
      diffEl.textContent = '合計 ' + m.actual + '（溢餘 +' + m.diff + '）';
      diffEl.style.color = 'var(--amber)';
    }

    const remain = getRemainingForCurrentField(item, npField);
    $('btnNpFillRemain').textContent = '補齊=' + remain;

    // Check if there is a next item in current filtered view
    const list = getFilteredIndices();
    const pos = list.indexOf(npIdx);
    const hasNext = pos !== -1 && pos < list.length - 1;
    $('btnNpNext').textContent = hasNext ? '確認並跳下一項 ➔' : '✓ 確認完成（最後一項）';
  }

  function handleNumpadKey(key) {
    if (npIdx < 0) return;
    if (key === 'clear') {
      npBuffer = '';
      npFresh = false;
    } else if (key === 'back') {
      if (npFresh) {
        npBuffer = '';
        npFresh = false;
      } else {
        npBuffer = npBuffer.slice(0, -1);
      }
    } else {
      if (npFresh) {
        npBuffer = key;
        npFresh = false;
      } else {
        if (npBuffer === '0') npBuffer = key;
        else if (npBuffer.length < 6) npBuffer += key;
      }
    }
    commitNumpadBuffer();
    renderNumpad();
    updateSingleCardUI(npIdx);
    renderHeaderAndStats();
  }

  function handleNumpadAdd(delta) {
    if (npIdx < 0) return;
    const cur = npBuffer === '' ? 0 : (parseFloat(npBuffer) || 0);
    const next = Math.max(0, Math.round((cur + delta) * 1000) / 1000);
    npBuffer = String(next);
    npFresh = false;
    commitNumpadBuffer();
    renderNumpad();
    updateSingleCardUI(npIdx);
    renderHeaderAndStats();
  }

  function handleNumpadNext() {
    commitNumpadBuffer();
    const list = getFilteredIndices();
    const pos = list.indexOf(npIdx);
    if (pos !== -1 && pos < list.length - 1) {
      const nextIdx = list[pos + 1];
      renderHeaderAndStats();
      renderInventoryList();
      openNumpad(nextIdx, activeZone === 'all' ? npField : activeZone);
      // Scroll next card gently into view behind sheet
      const nextCard = $('itemList').querySelector('.inv-card[data-idx="' + nextIdx + '"]');
      if (nextCard) nextCard.scrollIntoView({ behavior: 'smooth', block: 'center' });
    } else {
      closeNumpad();
      showToast('🎉 本清單最後一項已完成！');
    }
  }

  /* -------------------- Render Functions -------------------- */
  function renderHeaderAndStats() {
    const total = state.items.length;
    let counted = 0, matched = 0, diff = 0, replace = 0;

    for (let i = 0; i < total; i++) {
      const it = state.items[i];
      const m = calcItemMetrics(it);
      if (m.counted) {
        counted++;
        if (m.status === 'ok') matched++;
        else diff++;
      }
      if (isItemNeedsReplace(it)) replace++;
    }

    const uncounted = total - counted;
    $('btnExportTop').disabled = total === 0;

    if (total === 0) {
      $('headerSubtitle').textContent = '上傳 Excel 開始';
      $('progressFill').style.width = '0%';
      $('badgeInventory').classList.remove('show');
    } else {
      $('headerSubtitle').textContent = (state.user || '未設人員') + '・已盤 ' + counted + '/' + total + ' 項';
      $('progressFill').style.width = Math.round((counted / total) * 100) + '%';
      const badge = $('badgeInventory');
      if (uncounted > 0) {
        badge.textContent = uncounted > 99 ? '99+' : String(uncounted);
        badge.classList.add('show');
      } else {
        badge.classList.remove('show');
      }
    }

    $('statCounted').textContent = counted + '/' + total;
    $('statMatched').textContent = String(matched);
    $('statDiff').textContent = String(diff);
    $('statReplace').textContent = String(replace);

    $('cntAll').textContent = String(total);
    $('cntUncounted').textContent = String(uncounted);
    $('cntDiff').textContent = String(diff);
    $('cntReplace').textContent = String(replace);
    $('cntMatched').textContent = String(matched);
  }

  function renderInventoryList() {
    const hasItems = state.items.length > 0;
    $('emptyState').style.display = hasItems ? 'none' : 'block';
    $('inventoryWorkspace').style.display = hasItems ? 'block' : 'none';
    if (!hasItems) return;

    const indices = getFilteredIndices();
    const listEl = $('itemList');
    let html = '';

    for (let k = 0; k < indices.length; k++) {
      const idx = indices[k];
      const item = state.items[idx];
      const m = calcItemMetrics(item);
      const warn = isItemNeedsReplace(item);
      const cardClass = m.status === 'ok' ? 'state-ok' : (m.status === 'short' || m.status === 'over' ? 'state-diff' : '');

      let expLabel = item.exp ? ('效期 ' + escHtml(item.exp)) : '+ 效期';
      if (warn) expLabel = '⚠️ ' + (item.exp ? escHtml(item.exp) + ' ' : '') + '需換貨';

      let diffBadge = '<span class="diff-pill uncounted">尚未盤點</span>';
      if (m.status === 'ok') diffBadge = '<span class="diff-pill ok">✓ 相符</span>';
      else if (m.status === 'short') diffBadge = '<span class="diff-pill short tabular">差異 ' + m.diff + '</span>';
      else if (m.status === 'over') diffBadge = '<span class="diff-pill over tabular">差異 +' + m.diff + '</span>';

      let controlsHtml = '';
      if (activeZone === 'all') {
        controlsHtml =
          '<div class="count-grid">' +
          renderCountBox(idx, 'warehouse', '實地(倉庫)', item.warehouse) +
          renderCountBox(idx, 'island1', '1島', item.island1) +
          renderCountBox(idx, 'island2', '2島', item.island2) +
          '</div>';
      } else {
        const val = item[activeZone];
        const hasVal = isNumEntered(val);
        const others = ['warehouse', 'island1', 'island2']
          .filter((f) => f !== activeZone)
          .map((f) => ZONE_LABELS[f].replace('實地(', '').replace(')', '') + '：' + (isNumEntered(item[f]) ? item[f] : '-'))
          .join('　');

        controlsHtml =
          '<div class="zone-single-row">' +
          '<button type="button" class="zone-big-step" data-action="step" data-delta="-1" data-idx="' + idx + '" data-field="' + activeZone + '" aria-label="減少 1">−</button>' +
          '<button type="button" class="zone-big-val tabular ' + (hasVal ? '' : 'empty') + '" data-action="open-numpad" data-idx="' + idx + '" data-field="' + activeZone + '">' +
          (hasVal ? String(val) : '點此輸入 ' + ZONE_LABELS[activeZone]) +
          '</button>' +
          '<button type="button" class="zone-big-step" data-action="step" data-delta="1" data-idx="' + idx + '" data-field="' + activeZone + '" aria-label="增加 1">＋</button>' +
          '</div>' +
          '<div class="zone-other-summary tabular"><span>其他區｜' + others + '</span></div>';
      }

      const quickBtnLabel = activeZone === 'all' ? '⚡ 同帳面' : '⚡ 補齊差額';

      html +=
        '<article class="inv-card ' + cardClass + '" data-idx="' + idx + '">' +
        '<div class="inv-top">' +
        '<div class="inv-name">' + escHtml(item.name) + '</div>' +
        '<div class="book-badge tabular"><span class="book-badge-lbl">期末</span><span class="book-badge-val">' + item.bookQty + '</span></div>' +
        '</div>' +
        '<div class="inv-meta">' +
        '<button type="button" class="exp-pill ' + (warn ? 'is-warn' : '') + '" data-action="edit-exp" data-idx="' + idx + '">' + expLabel + '</button>' +
        '<button type="button" class="quick-match-btn" data-action="quick-match" data-idx="' + idx + '">' + quickBtnLabel + '</button>' +
        '</div>' +
        controlsHtml +
        '<div class="inv-foot tabular">' +
        '<span>三區合計：<strong class="js-actual">' + (m.counted ? m.actual : '-') + '</strong></span>' +
        '<span class="js-diff-wrap">' + diffBadge + '</span>' +
        '</div>' +
        '</article>';
    }

    if (indices.length === 0) {
      html = '<div class="card" style="grid-column:1/-1;text-align:center;color:var(--text-sub);padding:28px 16px;">沒有符合目前篩選條件的品項</div>';
    }
    listEl.innerHTML = html;
  }

  function renderCountBox(idx, field, label, val) {
    const hasVal = isNumEntered(val);
    return (
      '<div class="count-box ' + (hasVal ? 'has-val' : '') + '">' +
      '<span class="count-label">' + label + '</span>' +
      '<button type="button" class="count-display-btn tabular ' + (hasVal ? '' : 'empty') + '" data-action="open-numpad" data-idx="' + idx + '" data-field="' + field + '" id="disp_' + field + '_' + idx + '">' +
      (hasVal ? String(val) : '0') +
      '</button>' +
      '<div class="stepper-row">' +
      '<button type="button" class="step-btn" data-action="step" data-delta="-1" data-idx="' + idx + '" data-field="' + field + '" aria-label="減少 1">−</button>' +
      '<button type="button" class="step-btn" data-action="step" data-delta="1" data-idx="' + idx + '" data-field="' + field + '" aria-label="增加 1">＋</button>' +
      '</div>' +
      '</div>'
    );
  }

  function updateSingleCardUI(idx) {
    const card = $('itemList').querySelector('.inv-card[data-idx="' + idx + '"]');
    if (!card) return;
    const item = state.items[idx];
    const m = calcItemMetrics(item);

    card.classList.remove('state-ok', 'state-diff');
    if (m.status === 'ok') card.classList.add('state-ok');
    else if (m.status === 'short' || m.status === 'over') card.classList.add('state-diff');

    if (activeZone === 'all') {
      ['warehouse', 'island1', 'island2'].forEach((f) => {
        const disp = $('disp_' + f + '_' + idx);
        if (disp) {
          const hasV = isNumEntered(item[f]);
          disp.textContent = hasV ? String(item[f]) : '0';
          disp.classList.toggle('empty', !hasV);
          disp.parentElement.classList.toggle('has-val', hasV);
        }
      });
    } else {
      const bigBtn = card.querySelector('.zone-big-val');
      if (bigBtn) {
        const hasV = isNumEntered(item[activeZone]);
        bigBtn.textContent = hasV ? String(item[activeZone]) : ('點此輸入 ' + ZONE_LABELS[activeZone]);
        bigBtn.classList.toggle('empty', !hasV);
      }
    }

    const actualEl = card.querySelector('.js-actual');
    if (actualEl) actualEl.textContent = m.counted ? String(m.actual) : '-';

    const diffWrap = card.querySelector('.js-diff-wrap');
    if (diffWrap) {
      if (m.status === 'ok') diffWrap.innerHTML = '<span class="diff-pill ok">✓ 相符</span>';
      else if (m.status === 'short') diffWrap.innerHTML = '<span class="diff-pill short tabular">差異 ' + m.diff + '</span>';
      else if (m.status === 'over') diffWrap.innerHTML = '<span class="diff-pill over tabular">差異 +' + m.diff + '</span>';
      else diffWrap.innerHTML = '<span class="diff-pill uncounted">尚未盤點</span>';
    }
  }

  function getDateOptionsHtml(selectedVal) {
    const { m, d } = getTodayParts();
    let opt = '<option value="">-- 留空 --</option>';
    let hasSelected = false;
    for (let i = 1; i <= d; i++) {
      const v = m + '/' + String(i).padStart(2, '0');
      if (v === selectedVal) hasSelected = true;
      opt += '<option value="' + v + '"' + (v === selectedVal ? ' selected' : '') + '>' + v + '</option>';
    }
    if (selectedVal && !hasSelected) {
      opt += '<option value="' + escHtml(selectedVal) + '" selected>' + escHtml(selectedVal) + '</option>';
    }
    return opt;
  }

  function renderDailyView() {
    let rHtml = '';
    DAILY_ROUTINES.forEach((name) => {
      const done = !!state.routines[name];
      rHtml +=
        '<div class="routine-item ' + (done ? 'done' : '') + '" data-routine="' + escHtml(name) + '">' +
        '<div class="routine-left">' +
        '<div class="check-circle">' + (done ? '✓' : '') + '</div>' +
        '<span>' + escHtml(name) + '</span>' +
        '</div>' +
        '<span style="font-size:12.5px;font-weight:700;color:' + (done ? 'var(--green)' : 'var(--text-muted)') + ';">' + (done ? '已完成' : '待完成') + '</span>' +
        '</div>';
    });
    $('routineList').innerHTML = rHtml;

    const allDone = DAILY_ROUTINES.every((n) => !!state.routines[n]);
    $('btnToggleAllRoutine').textContent = allDone ? '全部取消' : '全部完成';

    let wHtml = '';
    WEEKLY_GROUPS.forEach((g) => {
      let slotsHtml = '';
      for (let i = 1; i <= 4; i++) {
        const key = g.key + i;
        const lockedVal = state.monthly.locked[key] || '';
        const val = lockedVal || state.monthly.draft[key] || '';
        slotsHtml +=
          '<div>' +
          '<div class="slot-label"><span>第' + i + '次</span>' + (lockedVal ? '<span class="lock-tag">已鎖定</span>' : '') + '</div>' +
          '<select class="field-select js-monthly-sel" data-mkey="' + key + '"' + (lockedVal ? ' disabled' : '') + '>' +
          getDateOptionsHtml(val) +
          '</select>' +
          '</div>';
      }
      wHtml +=
        '<div class="sub-card">' +
        '<div class="sub-card-title"><span>' + g.title + ' <small style="color:var(--text-sub);font-weight:500;">' + g.sub + '</small></span>' +
        '<button type="button" class="btn btn-sm btn-soft-blue js-fill-today-group" data-gkey="' + g.key + '" style="min-height:32px;padding:4px 10px;font-size:12px;">+ 填今天</button>' +
        '</div>' +
        '<div class="date-slots">' + slotsHtml + '</div>' +
        '</div>';
    });
    $('weeklyCards').innerHTML = wHtml;

    let sHtml = '';
    SINGLE_MONTHLY.forEach((s) => {
      const lockedVal = state.monthly.locked[s.key] || '';
      const val = lockedVal || state.monthly.draft[s.key] || '';
      sHtml +=
        '<div class="sub-card">' +
        '<div class="sub-card-title"><span>' + s.title + '</span>' +
        (lockedVal
          ? '<span class="lock-tag">已鎖定</span>'
          : '<button type="button" class="btn btn-sm btn-soft-blue js-fill-today-single" data-mkey="' + s.key + '" style="min-height:32px;padding:4px 10px;font-size:12px;">填今天</button>') +
        '</div>' +
        '<select class="field-select js-monthly-sel" data-mkey="' + s.key + '"' + (lockedVal ? ' disabled' : '') + '>' +
        getDateOptionsHtml(val) +
        '</select>' +
        '</div>';
    });
    $('singleMonthlyCards').innerHTML = sHtml;
  }

  function renderExtinguisherView() {
    const checkedCount = state.extList.filter((e) => !!e.chk).length;
    $('extSummarySub').textContent = '已檢查 ' + checkedCount + ' / ' + state.extList.length + ' 支・點擊即可切換今日檢查日期';

    let html = '';
    state.extList.forEach((e, idx) => {
      const checked = !!e.chk;
      const soon = isRocExpirySoon(e.d);
      html +=
        '<div class="ext-row ' + (checked ? 'checked' : '') + '">' +
        '<div class="ext-main" data-action="toggle-ext" data-idx="' + idx + '">' +
        '<div class="check-circle">' + (checked ? '✓' : '') + '</div>' +
        '<div>' +
        '<div class="ext-loc">' + escHtml(e.l) + '</div>' +
        '<div class="ext-exp tabular ' + (soon ? 'near-exp' : '') + '">民國效期：' + escHtml(e.d) + (soon ? ' ⚠️ 快到期' : '') + '</div>' +
        '</div>' +
        '</div>' +
        '<div class="ext-right">' +
        '<span class="ext-date-pill tabular">' + escHtml(e.chk || '未檢') + '</span>' +
        '<button type="button" class="btn btn-sm btn-soft" data-action="edit-ext-exp" data-idx="' + idx + '" style="min-height:34px;padding:5px 9px;font-size:12.5px;">改效期</button>' +
        '</div>' +
        '</div>';
    });
    $('extListContainer').innerHTML = html;
  }

  function renderToolsView() {
    const email = state.emailTo || DEFAULT_EMAIL_TO;
    $('staffNameInput').value = state.user || '';
    if ($('emailToInput')) $('emailToInput').value = email;
    if ($('emailTargetDisplay')) $('emailTargetDisplay').textContent = '收件人：' + email;
    const href = InventoryBookmarklet.getBookmarkletHref();
    $('bookmarkletDragLink').setAttribute('href', href);
    $('bookmarkletCodeBox').value = href;
  }

  function renderAll() {
    renderHeaderAndStats();
    renderInventoryList();
    renderDailyView();
    renderExtinguisherView();
    renderToolsView();
  }

  /* -------------------- Email Completion Report & Sending -------------------- */
  function buildCurrentXlsxPayload() {
    const { y, m, d, ts } = getTodayParts();
    const bytes = XlsxEngine.generateInventoryXlsx({
      user: state.user || '__________',
      exportedAt: ts,
      items: state.items.map((it) => ({ ...it, needsReplace: isItemNeedsReplace(it) })),
      dailyTasks: buildDailyTasksForExport(),
      extList: state.extList
    });
    const filename = '庫存盤點表_' + y + '-' + m + '-' + String(d).padStart(2, '0') + '.xlsx';
    return { bytes, filename, mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
  }

  function buildEmailReport(compact) {
    const { y, m, d, ts } = getTodayParts();
    const dateStr = y + '/' + m + '/' + String(d).padStart(2, '0');
    const user = state.user || '未填寫';
    const total = state.items.length;

    let counted = 0, matched = 0;
    const diffLines = [];
    const replaceLines = [];
    const allLines = [];

    state.items.forEach((it, idx) => {
      const mt = calcItemMetrics(it);
      const warn = isItemNeedsReplace(it);
      const wTxt = isNumEntered(it.warehouse) ? it.warehouse : 0;
      const i1Txt = isNumEntered(it.island1) ? it.island1 : 0;
      const i2Txt = isNumEntered(it.island2) ? it.island2 : 0;

      if (mt.counted) {
        counted++;
        if (mt.status === 'ok') {
          matched++;
        } else {
          const sign = mt.diff > 0 ? '+' : '';
          diffLines.push('• ' + it.name + '\n  帳面:' + it.bookQty + '｜實盤:' + mt.actual + ' (倉' + wTxt + '/1島' + i1Txt + '/2島' + i2Txt + ')｜差異:' + sign + mt.diff);
        }
      }
      if (warn) {
        replaceLines.push('• ' + it.name + (it.exp ? '（效期：' + it.exp + '）' : ''));
      }
      if (!compact) {
        const diffStr = !mt.counted ? '未盤' : (mt.diff === 0 ? '0' : (mt.diff > 0 ? '+' + mt.diff : String(mt.diff)));
        allLines.push((idx + 1) + '. ' + it.name + '｜期末:' + it.bookQty + '｜實盤:' + (mt.counted ? mt.actual : '-') + ' (倉' + wTxt + '/1島' + i1Txt + '/2島' + i2Txt + ')｜差異:' + diffStr);
      }
    });

    const lines = [
      '【加油站庫存盤點回報】',
      '盤點人員：' + user,
      '盤點時間：' + ts,
      '盤點進度：已盤 ' + counted + ' / ' + total + ' 項（相符 ' + matched + ' 項、有差異 ' + diffLines.length + ' 項、需換貨 ' + replaceLines.length + ' 項）',
      ''
    ];

    if (diffLines.length > 0) {
      lines.push('━━ ⚠️ 有差異品項 (' + diffLines.length + ') ━━');
      lines.push(diffLines.join('\n'));
      lines.push('');
    } else if (total > 0 && counted === total) {
      lines.push('✓ 所有品項帳實相符，無差異。');
      lines.push('');
    }

    if (replaceLines.length > 0) {
      lines.push('━━ ⚠️ 需換貨品項 (' + replaceLines.length + ') ━━');
      lines.push(replaceLines.join('\n'));
      lines.push('');
    }

    const dailyTasks = buildDailyTasksForExport().filter((t) => t.v && t.v.trim() !== '');
    if (dailyTasks.length > 0) {
      lines.push('━━ ✅ 每日應做與週/月檢紀錄 ━━');
      dailyTasks.forEach((t) => {
        lines.push('• ' + t.n + '：' + t.v.replace(/\n/g, ', '));
      });
      lines.push('');
    }

    const extChecked = state.extList.filter((e) => !!e.chk);
    lines.push('━━ 🧯 滅火器巡檢 ━━');
    lines.push('已檢查：' + extChecked.length + ' / ' + state.extList.length + ' 支' + (extChecked[0] ? '（日期：' + extChecked[0].chk + '）' : ''));

    if (!compact && allLines.length > 0) {
      lines.push('');
      lines.push('━━ 📦 完整盤點明細 ━━');
      lines.push(allLines.join('\n'));
    } else if (compact) {
      lines.push('');
      lines.push('（完整品項明細詳見附加之 Excel 盤點表）');
    }

    return {
      to: state.emailTo || DEFAULT_EMAIL_TO,
      subject: '【庫存盤點回報】' + dateStr + ' - ' + user,
      body: lines.join('\n')
    };
  }

  function openEmailModal() {
    if (state.items.length === 0) {
      showToast('請先上傳或載入盤點資料再寄信');
      return;
    }
    const report = buildEmailReport(false);
    $('modalEmailTo').value = report.to;
    $('modalEmailSubject').value = report.subject;
    $('modalEmailBody').value = report.body;
    $('emailModal').classList.add('open');
  }

  function closeEmailModal() {
    $('emailModal').classList.remove('open');
  }

  async function copyTextQuietly(text) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch (e) {
      return false;
    }
  }

  async function handleEmailShareWithXlsx() {
    const to = $('modalEmailTo').value.trim() || DEFAULT_EMAIL_TO;
    const subject = $('modalEmailSubject').value.trim();
    const body = $('modalEmailBody').value;
    state.emailTo = to;
    persistState();
    renderToolsView();

    // Auto-copy recipient so on iPhone Mail it's just 1-tap paste!
    const copied = await copyTextQuietly(to);
    const { bytes, filename, mime } = buildCurrentXlsxPayload();

    if (navigator.share && typeof File !== 'undefined') {
      try {
        const file = new File([bytes], filename, { type: mime });
        if (!navigator.canShare || navigator.canShare({ files: [file] })) {
          if (copied) showToast('📋 已複製收件人 ' + to + '，選「郵件」貼上即可寄出');
          await navigator.share({
            files: [file],
            title: subject,
            text: '收件人：' + to + '\n\n' + body
          });
          closeEmailModal();
          return;
        }
      } catch (err) {
        if (err && err.name === 'AbortError') return;
      }
    }

    // Desktop / non-share fallback: download Excel + open default mail client directly
    XlsxEngine.downloadUint8Array(bytes, filename);
    showToast('📥 已下載 Excel 附檔，正在開啟郵件程式...');
    setTimeout(() => handleEmailOpenMailto(), 400);
  }

  function handleEmailOpenMailto() {
    const to = $('modalEmailTo').value.trim() || DEFAULT_EMAIL_TO;
    const subject = $('modalEmailSubject').value.trim();
    let body = $('modalEmailBody').value;
    state.emailTo = to;
    persistState();
    renderToolsView();

    let mailtoUrl = 'mailto:' + encodeURIComponent(to) + '?subject=' + encodeURIComponent(subject) + '&body=' + encodeURIComponent(body);
    // Safeguard iOS Mail URL length limit (~4500 chars encoded)
    if (mailtoUrl.length > 4500) {
      const compactReport = buildEmailReport(true);
      body = compactReport.body;
      mailtoUrl = 'mailto:' + encodeURIComponent(to) + '?subject=' + encodeURIComponent(subject) + '&body=' + encodeURIComponent(body);
      showToast('品項較多，已自動精簡內文以確保 iPhone 郵件可順利開啟');
    }
    window.location.href = mailtoUrl;
  }

  /* -------------------- Expiry Modal -------------------- */
  function openExpiryModal(idx) {
    const item = state.items[idx];
    if (!item) return;
    editingExpItemIdx = idx;
    $('expModalItemName').textContent = item.name;

    const cy = new Date().getFullYear();
    let expOpt = '<option value="">- 無 / 未設定 -</option>';
    for (let yy = cy - 2; yy <= cy + 5; yy++) {
      for (let mm = 1; mm <= 12; mm++) {
        const v = yy + '/' + String(mm).padStart(2, '0');
        expOpt += '<option value="' + v + '"' + (v === item.exp ? ' selected' : '') + '>' + v + '</option>';
      }
    }
    $('modalExpDate').innerHTML = expOpt;

    const dy = Math.floor((item.dur || 0) / 12);
    const dm = (item.dur || 0) % 12;
    let yOpt = '<option value="0">0 年</option>';
    for (let i = 1; i <= 10; i++) yOpt += '<option value="' + i + '"' + (i === dy ? ' selected' : '') + '>' + i + ' 年</option>';
    $('modalDurY').innerHTML = yOpt;

    let mOpt = '<option value="0">0 個月</option>';
    for (let i = 1; i <= 11; i++) mOpt += '<option value="' + i + '"' + (i === dm ? ' selected' : '') + '>' + i + ' 個月</option>';
    $('modalDurM').innerHTML = mOpt;

    $('expiryModal').classList.add('open');
  }

  function closeExpiryModal() {
    $('expiryModal').classList.remove('open');
    editingExpItemIdx = -1;
  }

  /* -------------------- Navigation -------------------- */
  function switchTab(tabName) {
    document.querySelectorAll('.view-section').forEach((s) => s.classList.remove('active'));
    document.querySelectorAll('.tab-btn').forEach((b) => b.classList.remove('active'));
    const sec = $('view-' + tabName);
    if (sec) sec.classList.add('active');
    const btn = document.querySelector('.tab-btn[data-tab="' + tabName + '"]');
    if (btn) btn.classList.add('active');
    window.scrollTo({ top: 0, behavior: 'instant' });
  }

  /* -------------------- Event Listeners -------------------- */
  function bindEvents() {
    // Tabs
    document.querySelectorAll('.tab-btn').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });

    // Wake Lock button
    $('btnWakeLock').addEventListener('click', () => {
      if (wakeLockDesired) releaseWakeLock();
      else requestWakeLock();
    });

    // Dismiss iOS banner
    $('btnDismissIosBanner').addEventListener('click', () => {
      $('iosInstallBanner').classList.remove('show');
      localStorage.setItem(IOS_BANNER_KEY, '1');
    });

    // Zone switcher
    document.querySelectorAll('.zone-btn[data-zone]').forEach((btn) => {
      btn.addEventListener('click', () => {
        activeZone = btn.dataset.zone;
        document.querySelectorAll('.zone-btn').forEach((b) => b.classList.remove('active'));
        btn.classList.add('active');
        renderInventoryList();
      });
    });

    // Native direct-tap file inputs (iOS Safari / PWA safe — no programmatic .click())
    document.querySelectorAll('.native-file-overlay').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const file = e.target.files && e.target.files[0];
        if (file) {
          handleFileUpload(file).finally(() => {
            try { e.target.value = ''; } catch (err) {}
          });
        }
      });
    });

    // Drag & drop upload
    const hero = $('emptyState');
    ['dragenter', 'dragover'].forEach((evt) => {
      hero.addEventListener(evt, (e) => { e.preventDefault(); hero.classList.add('dragover'); });
    });
    ['dragleave', 'drop'].forEach((evt) => {
      hero.addEventListener(evt, (e) => { e.preventDefault(); hero.classList.remove('dragover'); });
    });
    hero.addEventListener('drop', (e) => {
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleFileUpload(e.dataTransfer.files[0]);
      }
    });

    // Demo data button
    $('btnLoadDemo').addEventListener('click', () => {
      const { ts } = getTodayParts();
      applyParsedData({
        user: state.user || '郭尚宜',
        exportedAt: ts,
        items: DEMO_ITEMS.map((d) => ({
          ...d,
          needsReplace: XlsxEngine.checkExpiryWarning(d.exp, d.dur),
          warehouse: '',
          island1: '',
          island2: ''
        }))
      }, '範例盤點資料');
    });

    // Export / Share button
    $('btnExportTop').addEventListener('click', handleExportExcel);

    // Search & filter
    $('searchInput').addEventListener('input', (e) => {
      searchQuery = e.target.value;
      $('btnClearSearch').classList.toggle('show', searchQuery.length > 0);
      renderInventoryList();
    });
    $('btnClearSearch').addEventListener('click', () => {
      searchQuery = '';
      $('searchInput').value = '';
      $('btnClearSearch').classList.remove('show');
      renderInventoryList();
    });
    document.querySelectorAll('.chip[data-filter]').forEach((chip) => {
      chip.addEventListener('click', () => {
        activeFilter = chip.dataset.filter;
        document.querySelectorAll('.chip[data-filter]').forEach((c) => c.classList.remove('active'));
        chip.classList.add('active');
        renderInventoryList();
      });
    });

    // Inventory card button actions
    $('itemList').addEventListener('click', (e) => {
      const btn = e.target.closest('button[data-action]');
      if (!btn) return;
      const action = btn.dataset.action;
      const idx = parseInt(btn.dataset.idx, 10);
      const item = state.items[idx];
      if (!item) return;

      if (action === 'open-numpad') {
        openNumpad(idx, btn.dataset.field);
      } else if (action === 'step') {
        const field = btn.dataset.field;
        const delta = parseInt(btn.dataset.delta, 10);
        const cur = isNumEntered(item[field]) ? Number(item[field]) : 0;
        item[field] = Math.max(0, Math.round((cur + delta) * 1000) / 1000);
        persistState();
        updateSingleCardUI(idx);
        renderHeaderAndStats();
      } else if (action === 'quick-match') {
        if (activeZone === 'all') {
          item.warehouse = item.bookQty;
          item.island1 = 0;
          item.island2 = 0;
          showToast('⚡ 已套用帳面數量 (' + item.bookQty + ')');
        } else {
          const remain = getRemainingForCurrentField(item, activeZone);
          item[activeZone] = remain;
          showToast('⚡ ' + ZONE_LABELS[activeZone] + ' 已補齊為 ' + remain);
        }
        persistState();
        renderHeaderAndStats();
        renderInventoryList();
      } else if (action === 'edit-exp') {
        openExpiryModal(idx);
      }
    });

    // Numpad Sheet Events
    $('btnNumpadClose').addEventListener('click', closeNumpad);
    $('btnNpDone').addEventListener('click', closeNumpad);
    $('btnNpNext').addEventListener('click', handleNumpadNext);
    $('numpadModal').addEventListener('click', (e) => {
      if (e.target === $('numpadModal')) closeNumpad();
    });

    document.querySelectorAll('.numpad-zone-tab').forEach((tab) => {
      tab.addEventListener('click', () => {
        commitNumpadBuffer();
        npField = tab.dataset.npField;
        const curVal = state.items[npIdx][npField];
        npBuffer = isNumEntered(curVal) ? String(curVal) : '';
        npFresh = true;
        renderNumpad();
      });
    });

    document.querySelectorAll('.nk-btn[data-np-key]').forEach((btn) => {
      btn.addEventListener('click', () => handleNumpadKey(btn.dataset.npKey));
    });

    document.querySelectorAll('.numpad-quick-btn[data-np-add]').forEach((btn) => {
      btn.addEventListener('click', () => handleNumpadAdd(parseInt(btn.dataset.npAdd, 10)));
    });

    $('btnNpFillRemain').addEventListener('click', () => {
      if (npIdx < 0) return;
      const remain = getRemainingForCurrentField(state.items[npIdx], npField);
      npBuffer = String(remain);
      npFresh = true;
      commitNumpadBuffer();
      renderNumpad();
      updateSingleCardUI(npIdx);
      renderHeaderAndStats();
    });

    // Desktop keyboard support while numpad is open
    document.addEventListener('keydown', (e) => {
      if (npIdx < 0) return;
      if (/^[0-9]$/.test(e.key)) { e.preventDefault(); handleNumpadKey(e.key); }
      else if (e.key === 'Backspace') { e.preventDefault(); handleNumpadKey('back'); }
      else if (e.key === 'Escape') { e.preventDefault(); closeNumpad(); }
      else if (e.key === 'Enter') { e.preventDefault(); handleNumpadNext(); }
    });

    // Expiry modal buttons
    $('btnModalExpCancel').addEventListener('click', closeExpiryModal);
    $('expiryModal').addEventListener('click', (e) => {
      if (e.target === $('expiryModal')) closeExpiryModal();
    });
    $('btnModalExpClear').addEventListener('click', () => {
      if (editingExpItemIdx < 0) return;
      const item = state.items[editingExpItemIdx];
      item.exp = '';
      item.dur = 0;
      item.needsReplace = false;
      delete savedExps[item.name];
      saveExps(savedExps);
      persistState();
      closeExpiryModal();
      renderHeaderAndStats();
      renderInventoryList();
      showToast('已清除效期設定');
    });
    $('btnModalExpSave').addEventListener('click', () => {
      if (editingExpItemIdx < 0) return;
      const item = state.items[editingExpItemIdx];
      const exp = $('modalExpDate').value;
      const dur = (parseInt($('modalDurY').value, 10) || 0) * 12 + (parseInt($('modalDurM').value, 10) || 0);
      item.exp = exp;
      item.dur = dur;
      item.needsReplace = XlsxEngine.checkExpiryWarning(exp, dur);
      if (exp) savedExps[item.name] = { exp, dur };
      else delete savedExps[item.name];
      saveExps(savedExps);
      persistState();
      closeExpiryModal();
      renderHeaderAndStats();
      renderInventoryList();
      showToast('✅ 已更新品項效期');
    });

    // Daily routines
    $('routineList').addEventListener('click', (e) => {
      const row = e.target.closest('.routine-item');
      if (!row) return;
      const name = row.dataset.routine;
      state.routines[name] = !state.routines[name];
      persistState();
      renderDailyView();
    });

    $('btnToggleAllRoutine').addEventListener('click', () => {
      const allDone = DAILY_ROUTINES.every((n) => !!state.routines[n]);
      DAILY_ROUTINES.forEach((n) => { state.routines[n] = !allDone; });
      persistState();
      renderDailyView();
    });

    // Monthly date selects
    $('view-daily').addEventListener('change', (e) => {
      const sel = e.target.closest('.js-monthly-sel');
      if (!sel) return;
      state.monthly.draft[sel.dataset.mkey] = sel.value;
      persistState();
    });

    $('view-daily').addEventListener('click', (e) => {
      const { mmdd } = getTodayParts();
      const gBtn = e.target.closest('.js-fill-today-group');
      if (gBtn) {
        const gkey = gBtn.dataset.gkey;
        for (let i = 1; i <= 4; i++) {
          const k = gkey + i;
          if (!state.monthly.locked[k] && !state.monthly.draft[k]) {
            state.monthly.draft[k] = mmdd;
            persistState();
            renderDailyView();
            showToast('已填入今天 ' + mmdd);
            return;
          }
        }
        showToast('此項目 4 次欄位皆已填滿');
        return;
      }
      const sBtn = e.target.closest('.js-fill-today-single');
      if (sBtn) {
        const k = sBtn.dataset.mkey;
        if (!state.monthly.locked[k]) {
          state.monthly.draft[k] = mmdd;
          if (k === 'ext') {
            state.extList.forEach((x) => { if (!x.chk) x.chk = mmdd; });
            renderExtinguisherView();
          }
          persistState();
          renderDailyView();
          showToast('已填入今天 ' + mmdd);
        }
      }
    });

    $('btnSaveMonthly').addEventListener('click', () => {
      let newlyLocked = 0;
      Object.keys(state.monthly.draft).forEach((k) => {
        if (state.monthly.draft[k] && !state.monthly.locked[k]) {
          state.monthly.locked[k] = state.monthly.draft[k];
          newlyLocked++;
        }
      });
      persistState();
      renderDailyView();
      showToast(newlyLocked > 0 ? '🔒 已鎖定並儲存 ' + newlyLocked + ' 筆日期' : '目前沒有新增的未鎖定日期');
    });

    $('btnUnlockMonthly').addEventListener('click', () => {
      const pw = prompt('請輸入密碼解鎖本月日期紀錄：', '');
      if (pw === '1155') {
        state.monthly = createDefaultMonthly(getTodayParts().ym);
        persistState();
        renderDailyView();
        showToast('🔓 已成功解鎖並清除本月紀錄');
      } else if (pw !== null) {
        alert('❌ 密碼錯誤！');
      }
    });

    // Fire extinguishers
    $('extListContainer').addEventListener('click', (e) => {
      const target = e.target.closest('[data-action]');
      if (!target) return;
      const idx = parseInt(target.dataset.idx, 10);
      const ext = state.extList[idx];
      if (!ext) return;

      if (target.dataset.action === 'toggle-ext') {
        const { mmdd } = getTodayParts();
        ext.chk = ext.chk ? '' : mmdd;
        persistState();
        renderExtinguisherView();
      } else if (target.dataset.action === 'edit-ext-exp') {
        const nextExp = prompt('修改「' + ext.l + '」的民國效期（例如 11605）：', ext.d);
        if (nextExp !== null && nextExp.trim() !== '') {
          ext.d = nextExp.trim();
          persistState();
          renderExtinguisherView();
          showToast('✅ 已更新滅火器效期');
        }
      }
    });

    $('btnCheckAllExt').addEventListener('click', () => {
      const { mmdd } = getTodayParts();
      state.extList.forEach((x) => { x.chk = mmdd; });
      if (!state.monthly.locked.ext) state.monthly.draft.ext = mmdd;
      persistState();
      renderExtinguisherView();
      renderDailyView();
      showToast('✅ 全部滅火器已壓上 ' + mmdd);
    });

    $('btnClearAllExt').addEventListener('click', () => {
      state.extList.forEach((x) => { x.chk = ''; });
      persistState();
      renderExtinguisherView();
      showToast('已清除滅火器勾選');
    });

    // Bookmarklet tools
    $('bookmarkletDragLink').addEventListener('click', (e) => {
      e.preventDefault();
      showToast('請按住拖曳到電腦書籤列，或點「複製書籤程式碼」');
    });

    $('btnCopyBookmarklet').addEventListener('click', async () => {
      const code = InventoryBookmarklet.getBookmarkletHref();
      try {
        await navigator.clipboard.writeText(code);
        showToast('📋 已複製書籤程式碼！');
      } catch (err) {
        const box = $('bookmarkletCodeBox');
        box.parentElement.open = true;
        box.select();
        document.execCommand('copy');
        showToast('📋 已複製書籤程式碼！');
      }
    });

    $('btnTestBookmarklet').addEventListener('click', () => {
      let mock = document.getElementById('mock_internal_table');
      if (!mock) {
        mock = document.createElement('table');
        mock.id = 'mock_internal_table';
        mock.style.display = 'none';
        let rows = '<tr><th>代號</th><th>類別</th><th>品項名稱</th><th>期初</th><th>進貨</th><th>銷售</th><th>期末存貨</th></tr>';
        DEMO_ITEMS.forEach((d, i) => {
          rows += '<tr><td>A0' + (i + 1) + '</td><td>油品</td><td>' + escHtml(d.name) + '</td><td>50</td><td>0</td><td>2</td><td>' + d.bookQty + '</td></tr>';
        });
        rows += '<tr><td>X01</td><td>服務</td><td>洗車210元</td><td>0</td><td>0</td><td>0</td><td>99</td></tr>';
        mock.innerHTML = rows;
        document.body.appendChild(mock);
      }
      InventoryBookmarklet.runDirectly();
    });

    // Paste table fallback
    $('btnImportPasted').addEventListener('click', () => {
      const txt = $('pasteTableInput').value.trim();
      if (!txt) {
        showToast('請先貼上內部網站複製的表格文字');
        return;
      }
      try {
        const grid = txt.includes('<table')
          ? XlsxEngine.parseHtmlTableToGrid(txt)
          : XlsxEngine.parseCsvOrTsvToGrid(txt);
        const parsed = XlsxEngine.parseGridToAppData(grid, savedExps);
        applyParsedData(parsed, '貼上匯入');
        $('pasteTableInput').value = '';
      } catch (err) {
        alert('解析失敗：' + (err.message || err));
      }
    });

    // Staff & Email Recipient Management
    $('btnSaveStaff').addEventListener('click', () => {
      state.user = $('staffNameInput').value.trim() || '郭尚宜';
      persistState();
      renderHeaderAndStats();
      showToast('✅ 盤點人員已更新為「' + state.user + '」');
    });

    $('btnSaveEmailTo').addEventListener('click', () => {
      const nextEmail = $('emailToInput').value.trim() || DEFAULT_EMAIL_TO;
      state.emailTo = nextEmail;
      persistState();
      renderToolsView();
      showToast('✅ 預設收件人已更新為 ' + nextEmail);
    });

    // Email Completion Modal Triggers & Actions
    $('btnOpenEmailModal').addEventListener('click', openEmailModal);
    $('btnOpenEmailFromTools').addEventListener('click', openEmailModal);
    $('btnExportBottom').addEventListener('click', handleExportExcel);
    $('btnEmailClose').addEventListener('click', closeEmailModal);
    $('emailModal').addEventListener('click', (e) => {
      if (e.target === $('emailModal')) closeEmailModal();
    });
    $('btnEmailShareWithXlsx').addEventListener('click', handleEmailShareWithXlsx);
    $('btnEmailOpenMailto').addEventListener('click', handleEmailOpenMailto);
    $('btnEmailDownloadXlsx').addEventListener('click', () => {
      const { bytes, filename } = buildCurrentXlsxPayload();
      XlsxEngine.downloadUint8Array(bytes, filename);
      showToast('📥 已下載 ' + filename);
    });
    $('btnEmailCopyBody').addEventListener('click', async () => {
      const fullText = '收件人：' + $('modalEmailTo').value.trim() + '\n主旨：' + $('modalEmailSubject').value.trim() + '\n\n' + $('modalEmailBody').value;
      const ok = await copyTextQuietly(fullText);
      if (ok) showToast('📋 已複製完整盤點信件內容！');
      else {
        $('modalEmailBody').select();
        document.execCommand('copy');
        showToast('📋 已複製信件內文！');
      }
    });

    $('btnClearCounts').addEventListener('click', () => {
      if (state.items.length === 0) return;
      if (!confirm('確定要清除所有品項的實地/1島/2島數字嗎？（品項清單與效期會保留）')) return;
      state.items.forEach((it) => { it.warehouse = ''; it.island1 = ''; it.island2 = ''; });
      persistState();
      renderHeaderAndStats();
      renderInventoryList();
      showToast('已清除所有實盤數字');
    });

    $('btnResetAll').addEventListener('click', () => {
      if (!confirm('確定要清空目前匯入的盤點資料嗎？（效期資料庫會保留）')) return;
      state.items = [];
      state.routines = {};
      state.importedAt = '';
      state.sourceFileName = '';
      persistState();
      renderAll();
      switchTab('inventory');
      showToast('已清空目前盤點資料');
    });

    // PWA Install Prompt (Android/Desktop)
    window.addEventListener('beforeinstallprompt', (e) => {
      e.preventDefault();
      deferredInstallPrompt = e;
      $('btnInstallPwa').style.display = 'inline-flex';
    });
    $('btnInstallPwa').addEventListener('click', async () => {
      if (!deferredInstallPrompt) return;
      deferredInstallPrompt.prompt();
      await deferredInstallPrompt.userChoice;
      deferredInstallPrompt = null;
      $('btnInstallPwa').style.display = 'none';
    });
  }

  /* -------------------- Register Service Worker -------------------- */
  function registerSW() {
    if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost')) {
      navigator.serviceWorker.register('./sw.js').catch(() => {});
    }
  }

  /* -------------------- Init -------------------- */
  bindEvents();
  initIosInstallBanner();
  renderAll();
  registerSW();
})();
