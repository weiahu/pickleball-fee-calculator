/* =========================================================
   常數與預設資料定義
   ========================================================= */
const STORAGE_KEY = 'pickleball_split_data_v2_halfhour';
const CLOUD_URL_STORAGE_KEY = 'pickleball_cloud_api_url_v1';
const CLOUD_LAST_SYNC_KEY = 'pickleball_cloud_last_sync_v1';
const GOOGLE_ACCOUNT_STORAGE_KEY = 'pickleball_google_account_v1';
const THEME_STORAGE_KEY = 'pickleball_theme_v1';
const FONT_SIZE_STORAGE_KEY = 'pickleball_font_size_v2';
const FONT_SIZE_PRESETS = { sm: 14, md: 16, lg: 18, xl: 20 };
let currentFontSizeKey = 'lg';
const REVISIONS_STORAGE_KEY = 'pickleball_revisions_v1';

const DEFAULT_CLOUD_API_URL = 'https://script.google.com/macros/s/AKfycbzlIzQKmdOci1S0onzvF1bD1REGYTe2YvNM-IrJVEK8UOGITDndk_K7PrGN8GSMAfQ/exec';
const DEFAULT_LOCATIONS = ['大里-下羽天球館', '日落匹克球場'];
const FREQUENT_PLAYERS = ['ahu', 'ERI', '大麥', '小麥', 'PM', 'PM女友', '水牛'];
const DEFAULT_PLAYERS = ['ahu', 'ERI', '大麥', '小麥', 'PM', 'PM女友', '水牛', '小V', 'KEN', 'gay', '宇則', '邑儒', '顏大姊', '米球', '奕程'];
const NO_DEPOSIT_NOTE_TAG = '不使用儲值金';
const APP_VERSION = 'V3.1';
const MAX_REVISIONS = 30;
const DEFAULT_SESSION_START = 10;
const DEFAULT_SESSION_END = 13;
const DEFAULT_COURT_COUNT = 1;
const VALID_FEE_BILLING_UNITS = ['full', '60', '30', '15', 'custom'];
const DEFAULT_FEE_BILLING_UNIT = '30';
const TIMELINE_DRAG_STEP = 1; // 1 分鐘自由無段拉動

// 程式版本更新日誌（保留最近版本）
const APP_CHANGELOG = [
    {
        version: 'V3.1',
        date: '2026-12-27',
        tag: '目前版本',
        title: '行動精簡流暢版：30分鐘開團、自訂收費、紀錄明細修改與 GitHub Pages 託管',
        items: [
            '開團開始與結束時間改為每 30 分鐘為單位，每次開啟頁面自動帶入雲端資料（若已開始編輯則防呆提示不覆寫）。',
            '新增「自訂收費」計算選項，可獨立修改每位球友收取金額；預設字體調整為「大」，並強化深色模式選項底色與手機排版。',
            '「2. 紀錄」明細支援單獨修改金額、收款狀態、進出時間與備註，並於記錄人員後方顯示「修」標記及修改內容下拉選單。',
            '精簡頂部與選單介面：將「備份與雲端」整合至右上方「☰ 功能 ▾」收合面板，並於紀錄與結算區提供快速上傳雲端按鈕。'
        ]
    },
    {
        version: 'v2.28',
        date: '2026-12-18',
        tag: '基礎版本',
        title: '同步瀏覽器頂部狀態列主題色（theme-color）與深色根背景',
        items: [
            '新增動態 <meta name="theme-color"> 與 html.dark 根元素深色背景（#070c16），切換深色模式時同步變更頂部狀態列顏色。'
        ]
    }
];

// Google Apps Script 範例程式碼（含 45,000 字自動分段儲存，避免試算表單格上限）
const GAS_SCRIPT_CODE = [
    '/**',
    ' * 匹克球團費分攤計算機 - Google 試算表後端 API (支援分段儲存)',
    ' */',
    'const SHEET_NAME = "PickleballData";',
    'const CHUNK_SIZE = 45000;',
    '',
    'function getSheet_() {',
    '  const ss = SpreadsheetApp.getActiveSpreadsheet();',
    '  let sheet = ss.getSheetByName(SHEET_NAME);',
    '  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);',
    '  return sheet;',
    '}',
    '',
    'function jsonResponse_(obj) {',
    '  return ContentService',
    '    .createTextOutput(JSON.stringify(obj))',
    '    .setMimeType(ContentService.MimeType.JSON);',
    '}',
    '',
    'function doGet(e) {',
    '  try {',
    '    const sheet = getSheet_();',
    '    const updatedAt = sheet.getRange(1, 1).getValue() || null;',
    '    const chunkCount = Number(sheet.getRange(1, 2).getValue() || 0);',
    '    let raw = "";',
    '    if (chunkCount > 0) {',
    '      const values = sheet.getRange(2, 1, chunkCount, 1).getValues();',
    '      raw = values.map(function(r) { return r[0] || ""; }).join("");',
    '    }',
    '    const data = raw ? JSON.parse(raw) : null;',
    '    return jsonResponse_({ ok: true, updatedAt: updatedAt, data: data });',
    '  } catch (err) {',
    '    return jsonResponse_({ ok: false, error: String(err) });',
    '  }',
    '}',
    '',
    'function doPost(e) {',
    '  const lock = LockService.getScriptLock();',
    '  try {',
    '    lock.waitLock(15000);',
    '    const body = (e && e.postData && e.postData.contents) ? e.postData.contents : "";',
    '    const payload = JSON.parse(body);',
    '    const dataStr = JSON.stringify(payload.data || payload);',
    '    const chunks = [];',
    '    for (let i = 0; i < dataStr.length; i += CHUNK_SIZE) {',
    '      chunks.push([dataStr.slice(i, i + CHUNK_SIZE)]);',
    '    }',
    '    const sheet = getSheet_();',
    '    sheet.clearContents();',
    '    const nowIso = new Date().toISOString();',
    '    sheet.getRange(1, 1).setValue(nowIso);',
    '    sheet.getRange(1, 2).setValue(chunks.length);',
    '    if (chunks.length > 0) {',
    '      sheet.getRange(2, 1, chunks.length, 1).setValues(chunks);',
    '    }',
    '    return jsonResponse_({ ok: true, updatedAt: nowIso });',
    '  } catch (err) {',
    '    return jsonResponse_({ ok: false, error: String(err) });',
    '  } finally {',
    '    lock.releaseLock();',
    '  }',
    '}'
].join('\n');

/* =========================================================
   執行期狀態變數
   ========================================================= */
let activePageTab = 'calc';            // 'calc' | 'records' | 'deposits' | 'ledger'
let state = createDefaultState();
let hasUserEditedSinceLoad = false;
let isApplyingCloudState = false;
let lastCalcResult = null;
let toastTimer = null;

let activeTimelineDrag = null;         // 拖曳中的狀態物件

let isMobileHeaderToolsOpen = false;   // 手機版頂部功能列收合狀態
let expensesVenueFilter = 'all';       // 'all' | '__general__' | venueName
let historyFilterMode = 'all';         // 'all' | 'session' | 'expense'
let historyVenueFilter = 'all';        // 'all' | '__general__' | venueName
let expandedHistoryIds = new Set();

let selectedDepositVenue = DEFAULT_LOCATIONS[0];
let depositTableScope = 'venue';       // 'venue' | 'all'
let recoveryBatchSelection = 'active'; // 'active' | 'all' | depositId

let ledgerVenueFilter = 'all';         // 'all' | '__general__' | venueName
let ledgerMonthFilter = 'all';         // 'all' | 'YYYY-MM'
let ledgerTypeFilter = 'all';          // 'all' | 'income' | 'deposit' | 'expense'
let ledgerPlayerSort = 'rate';         // 'rate' | 'total' | 'unpaid' | 'duration'
let expandedLedgerPlayerKeys = new Set();

let pendingClearHistory = false;
let pendingClearDeposits = false;
let pendingRollbackId = null;

let revisions = [];
let cloudApiUrl = DEFAULT_CLOUD_API_URL;
let currentTheme = 'light';

/* =========================================================
   通用工具函式
   ========================================================= */
function generateId(prefix) {
    return (prefix || 'id') + '_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 8);
}

function getTodayString() {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, '0');
    const d = String(now.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
}

function formatDateTimeLabel(ts) {
    const d = new Date(ts || Date.now());
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    const hh = String(d.getHours()).padStart(2, '0');
    const mm = String(d.getMinutes()).padStart(2, '0');
    const ss = String(d.getSeconds()).padStart(2, '0');
    return `${y}-${m}-${day} ${hh}:${mm}:${ss}`;
}

function escapeHtml(str) {
    return String(str === null || str === undefined ? '' : str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function showToast(msg) {
    const toast = document.getElementById('toast');
    if (!toast) return;
    toast.textContent = msg;
    toast.classList.remove('opacity-0');
    toast.classList.add('opacity-100');
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
        toast.classList.remove('opacity-100');
        toast.classList.add('opacity-0');
    }, 2800);
}

function copyTextToClipboard(text) {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.left = '-9999px';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    ta.setSelectionRange(0, text.length);
    let ok = false;
    try {
        ok = document.execCommand('copy');
    } catch (err) {
        ok = false;
    }
    document.body.removeChild(ta);
    return ok;
}

function timeToMinutes(timeStr) {
    if (!timeStr || typeof timeStr !== 'string') return 0;
    const parts = timeStr.split(':').map(Number);
    if (parts.length < 2 || Number.isNaN(parts[0]) || Number.isNaN(parts[1])) return 0;
    return parts[0] * 60 + parts[1];
}

function minutesToTime(totalMin) {
    const clamped = Math.max(0, Math.min(24 * 60, Math.round(totalMin)));
    const h = Math.floor(clamped / 60);
    const m = clamped % 60;
    return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}`;
}

function formatDurationText(mins) {
    const m = Math.max(0, Math.round(mins || 0));
    if (m < 60) return `${m} 分鐘`;
    if (m % 60 === 0) return `${m / 60} 小時`;
    if (m % 30 === 0) return `${m / 60} 小時`;
    return `${Math.floor(m / 60)}小時${m % 60}分`;
}

function normalizeFeeBillingUnit(val) {
    const s = String(val === null || val === undefined ? '' : val).trim();
    return VALID_FEE_BILLING_UNITS.includes(s) ? s : DEFAULT_FEE_BILLING_UNIT;
}

function getFeeBillingUnitLabel(unit) {
    switch (normalizeFeeBillingUnit(unit)) {
        case 'full':   return '全時段';
        case '60':     return '一小時';
        case '15':     return '15分鐘';
        case 'custom': return '自訂收費';
        case '30':
        default:       return '30分鐘';
    }
}

function applyRounding(amount, mode) {
    switch (mode) {
        case 'round10': return Math.round(amount / 10) * 10;
        case 'ceil10':  return Math.ceil(amount / 10) * 10;
        case 'floor10':
        default:        return Math.floor(amount / 10) * 10;
    }
}

function getPlanLabel(paid, bonus) {
    const p = Math.round(Number(paid) || 0);
    const b = Math.round(Number(bonus) || 0);
    if (p === 5000 && b === 600) return '方案 1：儲值 5,000 送 600';
    if (p === 10000 && b === 1500) return '方案 2：儲值 10,000 送 1,500';
    if (p === 30000 && b === 6000) return '方案 3：儲值 30,000 送 6,000';
    return `自訂方案：儲值 ${p.toLocaleString()} 送 ${b.toLocaleString()}`;
}

function deepClone(obj) {
    return JSON.parse(JSON.stringify(obj));
}

function getActiveState() {
    return state;
}

function uniqueNonEmptyStrings(arr) {
    const out = [];
    const seen = new Set();
    (arr || []).forEach(item => {
        const s = String(item || '').trim();
        if (!s || s === '自訂' || s === '__custom__' || seen.has(s)) return;
        seen.add(s);
        out.push(s);
    });
    return out;
}

function getKnownLocations() {
    const depLocs = (state.deposits || []).map(d => d && d.location);
    const histLocs = (state.history || []).map(h => h && h.location);
    return uniqueNonEmptyStrings([
        ...DEFAULT_LOCATIONS,
        ...(state.customLocations || []),
        ...depLocs,
        ...histLocs
    ]);
}

function getKnownPlayers() {
    const base = Array.isArray(state && state.builtinPlayers) ? state.builtinPlayers : DEFAULT_PLAYERS;
    const all = uniqueNonEmptyStrings([...base, ...(state.customPlayers || [])]);
    const prioritized = [];
    const usedLower = new Set();
    FREQUENT_PLAYERS.forEach(freq => {
        const freqLower = freq.toLowerCase();
        const found = all.find(n => n.toLowerCase() === freqLower);
        if (found && !usedLower.has(found.toLowerCase())) {
            prioritized.push(found);
            usedLower.add(found.toLowerCase());
        }
    });
    all.forEach(n => {
        if (!usedLower.has(n.toLowerCase())) {
            prioritized.push(n);
            usedLower.add(n.toLowerCase());
        }
    });
    return prioritized;
}

function getCurrentCalcVenue() {
    const st = getActiveState();
    const known = getKnownLocations();
    return String(st.location || '').trim() || known[0] || DEFAULT_LOCATIONS[0];
}

function ensureSelectedDepositVenueValid() {
    const known = getKnownLocations();
    if (selectedDepositVenue && known.includes(selectedDepositVenue)) return selectedDepositVenue;
    const cur = String(state.location || '').trim();
    if (cur && known.includes(cur)) {
        selectedDepositVenue = cur;
    } else {
        selectedDepositVenue = known[0] || DEFAULT_LOCATIONS[0];
    }
    return selectedDepositVenue;
}

/* =========================================================
   狀態初始化與資料正規化（相容舊版紀錄與備份檔）
   ========================================================= */
function createDefaultState() {
    return {
        sessionDate: getTodayString(),
        location: '大里-下羽天球館',
        sessionStart: DEFAULT_SESSION_START,
        sessionEnd: DEFAULT_SESSION_END,
        courtCount: DEFAULT_COURT_COUNT,
        halfHourlyRates: Array(48).fill(200),
        halfHourlyEnabled: Array(48).fill(true),
        extraFee: 0,
        extraFeeDate: getTodayString(),
        extraFeeName: '',
        extraFeeMode: 'equal',
        extraFeeFromDeposit: false,
        roundingMode: 'floor10',
        idleFeeMode: 'equal',
        feeBillingUnit: DEFAULT_FEE_BILLING_UNIT,
        useDepositDiscount: true,
        noDepositForSession: false,
        showAllHours: false,
        customLocations: [],
        builtinPlayers: [...DEFAULT_PLAYERS],
        customPlayers: [],
        players: [
            { id: generateId('p'), name: 'ERI', isCustom: false, start: '10:00', end: '13:00', paid: false },
            { id: generateId('p'), name: 'PM', isCustom: false, start: '10:30', end: '13:00', paid: false },
            { id: generateId('p'), name: '小V', isCustom: false, start: '11:00', end: '12:00', paid: false }
        ],
        history: [],
        deposits: [
            { id: generateId('d'), date: getTodayString(), location: '大里-下羽天球館', paid: 30000, bonus: 6000, note: '首次儲值', createdAt: Date.now() }
        ]
    };
}

function normalizeState(raw) {
    if (!raw || typeof raw !== 'object') return createDefaultState();

    const rawStart = Number(raw.sessionStart !== undefined ? raw.sessionStart : DEFAULT_SESSION_START);
    const sessionStart = Math.max(0, Math.min(23.5, Math.round((Number.isFinite(rawStart) ? rawStart : DEFAULT_SESSION_START) * 2) / 2));
    const rawEnd = Number(raw.sessionEnd !== undefined ? raw.sessionEnd : DEFAULT_SESSION_END);
    const sessionEnd = Math.max(sessionStart + 0.5, Math.min(24, Math.round((Number.isFinite(rawEnd) ? rawEnd : DEFAULT_SESSION_END) * 2) / 2));
    const rates = (Array.isArray(raw.halfHourlyRates) && raw.halfHourlyRates.length === 48)
        ? raw.halfHourlyRates.map(v => Math.max(0, Number(v) || 0))
        : Array(48).fill(200);
    const enabled = (Array.isArray(raw.halfHourlyEnabled) && raw.halfHourlyEnabled.length === 48)
        ? raw.halfHourlyEnabled.map(v => v !== false)
        : Array(48).fill(true);

    const customLocations = uniqueNonEmptyStrings(raw.customLocations || []);
    const builtinPlayers = Array.isArray(raw.builtinPlayers)
        ? uniqueNonEmptyStrings(raw.builtinPlayers)
        : [...DEFAULT_PLAYERS];
    const customPlayers = uniqueNonEmptyStrings(raw.customPlayers || []);
    const knownPlayersSet = new Set([...builtinPlayers, ...customPlayers]);
    const fallbackVenue = (raw.location && String(raw.location).trim()) || DEFAULT_LOCATIONS[0];

    const players = Array.isArray(raw.players) ? raw.players.map(p => {
        const name = p && p.name ? String(p.name) : '';
        const isCustom = Boolean(p && p.isCustom) || (Boolean(name) && !knownPlayersSet.has(name));
        const rawCustomFee = (p && p.customFee !== undefined && p.customFee !== null && p.customFee !== '') ? Number(p.customFee) : null;
        return {
            id: p && p.id ? String(p.id) : generateId('p'),
            name,
            isCustom,
            start: p && p.start ? String(p.start) : minutesToTime(sessionStart * 60),
            end: p && p.end ? String(p.end) : minutesToTime(sessionEnd * 60),
            paid: Boolean(p && p.paid),
            customFee: (rawCustomFee !== null && Number.isFinite(rawCustomFee)) ? Math.max(0, rawCustomFee) : null
        };
    }) : [];

    const history = Array.isArray(raw.history) ? raw.history.map(h => {
        const isExpense = h && h.type === 'expense';
        const rawLoc = h && h.location ? String(h.location).trim() : '';
        const normLoc = isExpense ? rawLoc : (rawLoc || fallbackVenue);
        const feeVal = Math.max(0, Number(h && h.courtFee) || 0);
        const rawCost = Math.max(0, Number(h && h.rawCourtCost !== undefined ? h.rawCourtCost : feeVal) || 0);
        return {
            id: h && h.id ? String(h.id) : generateId(isExpense ? 'e' : 'h'),
            type: isExpense ? 'expense' : 'session',
            itemName: h && h.itemName ? String(h.itemName) : (isExpense && h.session ? String(h.session) : ''),
            date: h && h.date ? String(h.date) : getTodayString(),
            location: normLoc,
            session: h && h.session ? String(h.session) : '',
            courtCount: isExpense ? 0 : Math.max(1, Number(h && h.courtCount) || 1),
            note: h && h.note ? String(h.note) : '',
            recorder: h && h.recorder ? String(h.recorder) : '',
            playerCount: isExpense ? 0 : Math.max(0, Number(h && h.playerCount) || 0),
            courtFee: feeVal,
            rawCourtCost: isExpense ? feeVal : rawCost,
            collected: isExpense ? 0 : Math.max(0, Number(h && h.collected) || 0),
            noDeposit: Boolean(h && h.noDeposit),
            discountBatchLabel: h && h.discountBatchLabel ? String(h.discountBatchLabel) : '',
            playersSnapshot: isExpense ? [] : (Array.isArray(h && h.playersSnapshot) ? h.playersSnapshot : []),
            editLogs: Array.isArray(h && h.editLogs) ? h.editLogs.map(log => ({
                at: Number(log && log.at) || Date.now(),
                summary: log && log.summary ? String(log.summary) : ''
            })).filter(log => log.summary) : [],
            createdAt: Number(h && h.createdAt) || Date.now()
        };
    }) : [];

    const deposits = Array.isArray(raw.deposits) ? raw.deposits.map(d => ({
        id: d && d.id ? String(d.id) : generateId('d'),
        date: d && d.date ? String(d.date) : getTodayString(),
        location: (d && d.location && String(d.location).trim()) ? String(d.location).trim() : fallbackVenue,
        paid: Math.max(0, Number(d && d.paid) || 0),
        bonus: Math.max(0, Number(d && d.bonus) || 0),
        note: d && d.note ? String(d.note) : '',
        createdAt: Number(d && d.createdAt) || Date.now()
    })) : [];

    const noDep = Boolean(raw.noDepositForSession);
    return {
        sessionDate: raw.sessionDate ? String(raw.sessionDate) : getTodayString(),
        location: raw.location !== undefined ? String(raw.location) : DEFAULT_LOCATIONS[0],
        sessionStart,
        sessionEnd,
        courtCount: Math.max(1, Number(raw.courtCount) || DEFAULT_COURT_COUNT),
        halfHourlyRates: rates,
        halfHourlyEnabled: enabled,
        extraFee: Math.max(0, Number(raw.extraFee) || 0),
        extraFeeDate: raw.extraFeeDate ? String(raw.extraFeeDate) : (raw.sessionDate ? String(raw.sessionDate) : getTodayString()),
        extraFeeName: raw.extraFeeName ? String(raw.extraFeeName) : '',
        extraFeeMode: raw.extraFeeMode || 'equal',
        extraFeeFromDeposit: Boolean(raw.extraFeeFromDeposit),
        roundingMode: ['floor10', 'round10', 'ceil10'].includes(raw.roundingMode) ? raw.roundingMode : 'floor10',
        idleFeeMode: raw.idleFeeMode || 'equal',
        feeBillingUnit: normalizeFeeBillingUnit(raw.feeBillingUnit),
        useDepositDiscount: noDep ? false : (raw.useDepositDiscount !== undefined ? Boolean(raw.useDepositDiscount) : true),
        noDepositForSession: noDep,
        showAllHours: Boolean(raw.showAllHours),
        customLocations,
        builtinPlayers,
        customPlayers,
        lastCloudUploadAt: raw.lastCloudUploadAt ? String(raw.lastCloudUploadAt) : '',
        players,
        history,
        deposits
    };
}

function loadFromStorage() {
    try {
        const raw = localStorage.getItem(STORAGE_KEY);
        state = raw ? normalizeState(JSON.parse(raw)) : createDefaultState();
    } catch (err) {
        console.warn('讀取本機主資料失敗:', err);
        state = createDefaultState();
    }
    ensureSelectedDepositVenueValid();
}

function saveToStorage() {
    if (!isApplyingCloudState) {
        hasUserEditedSinceLoad = true;
    }
    try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (err) {
        console.warn('儲存本機資料失敗:', err);
    }
}

/* =========================================================
   深色模式切換
   ========================================================= */
function applyTheme(theme) {
    currentTheme = theme === 'dark' ? 'dark' : 'light';
    document.documentElement.classList.toggle('dark', currentTheme === 'dark');
    const themeMeta = document.getElementById('theme-color-meta');
    if (themeMeta) themeMeta.setAttribute('content', currentTheme === 'dark' ? '#0d1526' : '#ffffff');
    const btn = document.getElementById('theme-toggle-btn');
    if (btn) btn.textContent = currentTheme === 'dark' ? '☀️ 淺色' : '🌙 深色';
    try {
        localStorage.setItem(THEME_STORAGE_KEY, currentTheme);
    } catch (err) {}
}

function toggleDarkMode() {
    applyTheme(currentTheme === 'dark' ? 'light' : 'dark');
}

function initTheme() {
    try {
        const saved = localStorage.getItem(THEME_STORAGE_KEY);
        if (saved === 'dark' || saved === 'light') {
            applyTheme(saved);
            return;
        }
    } catch (err) {}
    const isDarkRoot = document.documentElement.classList.contains('dark');
    applyTheme(isDarkRoot ? 'dark' : 'light');
}

/* =========================================================
   字體大小調整（小 / 標準 / 大 / 特大）
   ========================================================= */
function applyFontSize(sizeKey) {
    const validKey = Object.prototype.hasOwnProperty.call(FONT_SIZE_PRESETS, sizeKey) ? sizeKey : 'lg';
    currentFontSizeKey = validKey;
    const px = FONT_SIZE_PRESETS[validKey];
    if (document.documentElement && document.documentElement.style) {
        document.documentElement.style.fontSize = `${px}px`;
    }
    Object.keys(FONT_SIZE_PRESETS).forEach(k => {
        const btn = document.getElementById(`font-size-btn-${k}`);
        if (!btn) return;
        btn.className = (k === validKey)
            ? 'px-2 py-1 text-xs font-bold rounded-md bg-white text-emerald-700 shadow-sm transition whitespace-nowrap'
            : 'px-2 py-1 text-xs font-semibold rounded-md text-slate-600 hover:text-slate-900 transition whitespace-nowrap';
    });
    try {
        localStorage.setItem(FONT_SIZE_STORAGE_KEY, validKey);
    } catch (err) {}
}

function initFontSize() {
    try {
        const saved = localStorage.getItem(FONT_SIZE_STORAGE_KEY);
        if (saved && Object.prototype.hasOwnProperty.call(FONT_SIZE_PRESETS, saved)) {
            applyFontSize(saved);
            return;
        }
    } catch (err) {}
    applyFontSize('lg');
}

/* =========================================================
   手機版頂部工具收合 & 五分頁切換 & 正式/試算模式切換
   ========================================================= */
function toggleMobileHeaderTools(forceOpen) {
    isMobileHeaderToolsOpen = (typeof forceOpen === 'boolean') ? forceOpen : !isMobileHeaderToolsOpen;
    const row = document.getElementById('header-tools-row');
    const btn = document.getElementById('mobile-header-tools-btn');
    if (row) {
        row.classList.toggle('hidden', !isMobileHeaderToolsOpen);
        row.classList.toggle('flex', isMobileHeaderToolsOpen);
    }
    if (btn) {
        btn.textContent = isMobileHeaderToolsOpen ? '✕ 收合 ▲' : '☰ 功能 ▾';
        btn.setAttribute('aria-expanded', isMobileHeaderToolsOpen ? 'true' : 'false');
    }
}

function closeMobileHeaderTools() {
    toggleMobileHeaderTools(false);
}

function updateNavBadges() {
    const st = getActiveState();
    const calcBadge = document.getElementById('nav-badge-calc');
    const recBadge = document.getElementById('nav-badge-records');
    const depBadge = document.getElementById('nav-badge-deposits');
    const expBadge = document.getElementById('nav-badge-expenses');
    const ledgerBadge = document.getElementById('nav-badge-ledger');

    const calcCount = (st.players || []).length;
    const recCount = (state.history || []).length;
    const depCount = (state.deposits || []).length;
    const expCount = (state.history || []).filter(h => h && h.type === 'expense').length;

    if (calcBadge) calcBadge.textContent = calcCount;
    if (recBadge) recBadge.textContent = recCount;
    if (depBadge) depBadge.textContent = depCount;
    if (expBadge) expBadge.textContent = expCount;

    const summary = computeAllVenuesSummary();
    const net = Math.round(summary.allCashNetBalance);
    const netText = (net >= 0 ? '+$' : '-$') + Math.abs(net).toLocaleString();

    if (ledgerBadge) {
        ledgerBadge.textContent = netText;
        if (activePageTab === 'ledger') {
            ledgerBadge.className = 'text-[10px] sm:text-[11px] px-1.5 sm:px-2 py-0.5 rounded-full bg-white/20 text-white font-mono';
        } else {
            ledgerBadge.className = `text-[10px] sm:text-[11px] px-1.5 sm:px-2 py-0.5 rounded-full font-mono ${net >= 0 ? 'bg-emerald-100 text-emerald-700' : 'bg-amber-100 text-amber-800'}`;
        }
    }
}

function renderMainNavButtons() {
    const tabs = [
        { key: 'calc', btnId: 'main-nav-calc', badgeId: 'nav-badge-calc', badgeIdleCls: 'bg-emerald-100 text-emerald-700' },
        { key: 'records', btnId: 'main-nav-records', badgeId: 'nav-badge-records', badgeIdleCls: 'bg-slate-100 text-slate-700' },
        { key: 'deposits', btnId: 'main-nav-deposits', badgeId: 'nav-badge-deposits', badgeIdleCls: 'bg-amber-100 text-amber-800' },
        { key: 'expenses', btnId: 'main-nav-expenses', badgeId: 'nav-badge-expenses', badgeIdleCls: 'bg-indigo-100 text-indigo-700' },
        { key: 'ledger', btnId: 'main-nav-ledger', badgeId: 'nav-badge-ledger', badgeIdleCls: 'bg-slate-100 text-slate-700' }
    ];

    tabs.forEach(t => {
        const btn = document.getElementById(t.btnId);
        const badge = document.getElementById(t.badgeId);
        const panel = document.getElementById(`tab-panel-${t.key}`);
        const isActive = activePageTab === t.key;

        if (btn) {
            btn.className = isActive
                ? 'flex items-center gap-1.5 sm:gap-2 px-2.5 sm:px-4 py-1.5 sm:py-2.5 rounded-xl text-xs sm:text-sm font-bold bg-emerald-600 text-white shadow-sm transition whitespace-nowrap'
                : 'flex items-center gap-1.5 sm:gap-2 px-2.5 sm:px-4 py-1.5 sm:py-2.5 rounded-xl text-xs sm:text-sm font-semibold text-slate-600 hover:bg-slate-100 transition whitespace-nowrap';
        }
        if (badge && t.key !== 'ledger') {
            badge.className = isActive
                ? 'text-[10px] sm:text-[11px] px-1.5 sm:px-2 py-0.5 rounded-full bg-white/20 text-white font-mono'
                : `text-[10px] sm:text-[11px] px-1.5 sm:px-2 py-0.5 rounded-full font-mono ${t.badgeIdleCls}`;
        }
        if (panel) {
            panel.classList.toggle('hidden', !isActive);
        }
    });

    updateNavBadges();
}

function switchMainPageTab(tab) {
    const valid = ['calc', 'records', 'deposits', 'expenses', 'ledger'];
    const target = valid.includes(tab) ? tab : 'calc';

    activePageTab = target;
    renderMainNavButtons();

    if (activePageTab === 'calc') {
        recalculateAndRender();
    } else if (activePageTab === 'records') {
        renderHistoryTable();
    } else if (activePageTab === 'deposits') {
        renderDepositsTab();
    } else if (activePageTab === 'expenses') {
        const expDate = document.getElementById('expense-date');
        if (expDate && !expDate.value) expDate.value = getTodayString();
        const expBy = document.getElementById('expense-by');
        const savedRec = getActiveRecorderName();
        if (expBy && !expBy.value.trim() && savedRec) expBy.value = savedRec;
        renderExpenseLocationSelect();
        renderExpenseSurplusPreview();
        renderExpensesTab();
    } else if (activePageTab === 'ledger') {
        renderLedgerTab();
    }
}

function jumpToDepositsForVenue(venue) {
    const targetVenue = venue || getCurrentCalcVenue();
    if (targetVenue) {
        selectedDepositVenue = targetVenue;
    }
    switchMainPageTab('deposits');
}

function toggleCloudUrlRow() {
    const row = document.getElementById('cloud-url-row');
    const btn = document.getElementById('toggle-cloud-url-btn');
    if (!row) return;
    const willShow = row.classList.contains('hidden');
    row.classList.toggle('hidden', !willShow);
    if (btn) btn.textContent = willShow ? '✕ 收合網址' : '⚙ 網址設定';
}

/* =========================================================
   Google 記錄人員帳號帶入
   ========================================================= */
function getActiveRecorderName() {
    const quickInput = document.getElementById('quick-record-by');
    const expInput = document.getElementById('expense-by');
    if (quickInput && quickInput.value.trim()) return quickInput.value.trim();
    if (expInput && expInput.value.trim()) return expInput.value.trim();
    try {
        return (localStorage.getItem(GOOGLE_ACCOUNT_STORAGE_KEY) || '').trim();
    } catch (err) {
        return '';
    }
}

function initGoogleAccount() {
    const saved = getActiveRecorderName();
    const quickInput = document.getElementById('quick-record-by');
    const expInput = document.getElementById('expense-by');
    if (quickInput && saved) quickInput.value = saved;
    if (expInput && saved) expInput.value = saved;
}

function saveRecorderPreference(val) {
    const rawStr = String(val || '');
    const clean = rawStr.trim();
    const quickInput = document.getElementById('quick-record-by');
    const expInput = document.getElementById('expense-by');
    if (quickInput && quickInput.value !== rawStr) quickInput.value = rawStr;
    if (expInput && expInput.value !== rawStr) expInput.value = rawStr;
    try {
        localStorage.setItem(GOOGLE_ACCOUNT_STORAGE_KEY, clean);
    } catch (err) {}
}

function openGoogleAccountModal() {
    const modal = document.getElementById('google-account-modal');
    const input = document.getElementById('google-account-input');
    if (input) input.value = getActiveRecorderName();
    if (modal) modal.classList.remove('hidden');
}

function closeGoogleAccountModal() {
    const modal = document.getElementById('google-account-modal');
    if (modal) modal.classList.add('hidden');
}

function saveGoogleAccount() {
    const input = document.getElementById('google-account-input');
    const val = input ? input.value.trim() : '';
    saveRecorderPreference(val);
    closeGoogleAccountModal();
    showToast(val ? `已帶入記錄人員：${val}` : '已清除記錄人員預設值');
}

/* =========================================================
   開團起迄選單與地點控制項同步
   ========================================================= */
function initTimeSelects() {
    const startSel = document.getElementById('session-start');
    const endSel = document.getElementById('session-end');
    if (!startSel || !endSel) return;
    startSel.innerHTML = '';
    endSel.innerHTML = '';

    for (let m = 0; m <= 23 * 60 + 30; m += 30) {
        const opt = document.createElement('option');
        opt.value = m / 60;
        opt.textContent = minutesToTime(m);
        startSel.appendChild(opt);
    }
    for (let m = 30; m <= 24 * 60; m += 30) {
        const opt = document.createElement('option');
        opt.value = m / 60;
        opt.textContent = minutesToTime(m);
        endSel.appendChild(opt);
    }
}

function renderLocationSelect() {
    const st = getActiveState();
    const sel = document.getElementById('session-location-select');
    const customInput = document.getElementById('session-location-custom');
    if (!sel || !customInput) return;

    const known = getKnownLocations();
    const curLoc = String(st.location || '').trim();
    const isKnown = known.includes(curLoc);

    sel.innerHTML = known.map(loc => `<option value="${escapeHtml(loc)}">${escapeHtml(loc)}</option>`).join('') +
        `<option value="__custom__">自訂</option>`;

    if (curLoc && !isKnown) {
        sel.value = '__custom__';
        customInput.value = curLoc;
        customInput.classList.remove('hidden');
    } else if (!curLoc) {
        sel.value = known[0] || '__custom__';
        customInput.value = '';
        customInput.classList.toggle('hidden', sel.value !== '__custom__');
    } else {
        sel.value = curLoc;
        customInput.value = '';
        customInput.classList.add('hidden');
    }
}

function handleSessionDateChange(val) {
    const st = getActiveState();
    st.sessionDate = val || getTodayString();
    const quickRecDate = document.getElementById('quick-record-date');
    if (quickRecDate) {
        quickRecDate.value = st.sessionDate;
    }
    saveToStorage();
}

function handleLocationPresetChange(val) {
    const st = getActiveState();
    const customInput = document.getElementById('session-location-custom');
    if (val === '__custom__') {
        if (customInput) {
            customInput.classList.remove('hidden');
            customInput.focus();
            st.location = customInput.value.trim();
        }
    } else {
        if (customInput) {
            customInput.classList.add('hidden');
            customInput.value = '';
        }
        st.location = val;
    }
    saveToStorage();
    recalculateAndRender();
}

function handleCustomLocationInput(val) {
    const st = getActiveState();
    st.location = String(val || '').trim();
    saveToStorage();
    recalculateAndRender();
}

function syncControlsFromState() {
    const st = getActiveState();
    const dateEl = document.getElementById('session-date');
    if (dateEl) dateEl.value = st.sessionDate || getTodayString();
    const quickDate = document.getElementById('quick-record-date');
    if (quickDate && !quickDate.value) quickDate.value = st.sessionDate || getTodayString();
    renderLocationSelect();

    document.getElementById('session-start').value = st.sessionStart;
    document.getElementById('session-end').value = st.sessionEnd;
    document.getElementById('court-count').value = st.courtCount;
    const bulkRateEl = document.getElementById('bulk-rate');
    if (bulkRateEl && Array.isArray(st.halfHourlyRates)) {
        const slotRate = st.halfHourlyRates[st.sessionStart * 2];
        bulkRateEl.value = slotRate !== undefined ? slotRate : 200;
    }
    document.getElementById('extra-fee').value = st.extraFee;
    const extraDateEl = document.getElementById('extra-fee-date');
    if (extraDateEl) extraDateEl.value = st.extraFeeDate || st.sessionDate || getTodayString();
    const extraNameEl = document.getElementById('extra-fee-name');
    if (extraNameEl) extraNameEl.value = st.extraFeeName || '';
    document.getElementById('extra-fee-mode').value = st.extraFeeMode || 'equal';
    const extraFromDepEl = document.getElementById('extra-fee-from-deposit');
    if (extraFromDepEl) {
        extraFromDepEl.disabled = false;
        extraFromDepEl.checked = Boolean(st.extraFeeFromDeposit);
    }
    document.getElementById('rounding-mode').value = st.roundingMode;
    document.getElementById('idle-fee-mode').value = st.idleFeeMode;
    const feeUnitEl = document.getElementById('fee-calc-unit');
    if (feeUnitEl) feeUnitEl.value = normalizeFeeBillingUnit(st.feeBillingUnit);

    const noDepEl = document.getElementById('no-deposit-session');
    const useDepEl = document.getElementById('use-deposit-discount');
    if (noDepEl) {
        noDepEl.disabled = false;
        noDepEl.checked = Boolean(st.noDepositForSession);
    }
    if (useDepEl) {
        if (st.noDepositForSession) {
            useDepEl.checked = false;
            useDepEl.disabled = true;
        } else {
            useDepEl.disabled = false;
            useDepEl.checked = Boolean(st.useDepositDiscount);
        }
    }

    const toggleBtn = document.getElementById('toggle-hours-btn');
    if (toggleBtn) {
        toggleBtn.textContent = st.showAllHours ? '僅顯示開團時段費率' : '顯示全天 48 個半小時費率';
    }
}

function handleNoDepositToggle(checked) {
    const st = getActiveState();
    st.noDepositForSession = Boolean(checked);

    const useDepEl = document.getElementById('use-deposit-discount');
    const quickNoteEl = document.getElementById('quick-record-note');

    if (st.noDepositForSession) {
        st.useDepositDiscount = false;
        if (useDepEl) {
            useDepEl.checked = false;
            useDepEl.disabled = true;
        }
        if (quickNoteEl) {
            const cur = quickNoteEl.value.trim();
            if (!cur.includes(NO_DEPOSIT_NOTE_TAG)) {
                quickNoteEl.value = cur ? `${cur} ${NO_DEPOSIT_NOTE_TAG}` : NO_DEPOSIT_NOTE_TAG;
            }
        }
    } else {
        if (useDepEl) {
            useDepEl.disabled = false;
        }
        if (quickNoteEl) {
            quickNoteEl.value = quickNoteEl.value.replace(NO_DEPOSIT_NOTE_TAG, '').replace(/\s{2,}/g, ' ').trim();
        }
    }

    saveToStorage();
    recalculateAndRender();
}

function handleUseDepositToggle(checked) {
    const st = getActiveState();
    if (st.noDepositForSession) {
        const useDepEl = document.getElementById('use-deposit-discount');
        if (useDepEl) useDepEl.checked = false;
        return;
    }
    st.useDepositDiscount = Boolean(checked);
    saveToStorage();
    recalculateAndRender();
}

function handleSessionChange() {
    const st = getActiveState();
    let start = Math.max(0, Math.min(23.5, Math.round(Number(document.getElementById('session-start').value) * 2) / 2));
    let end = Math.max(0.5, Math.min(24, Math.round(Number(document.getElementById('session-end').value) * 2) / 2));
    if (end <= start) {
        end = Math.min(24, start + 0.5);
        document.getElementById('session-end').value = end;
    }
    st.sessionStart = start;
    st.sessionEnd = end;

    const minM = start * 60;
    const maxM = end * 60;
    (st.players || []).forEach(p => {
        let sM = Math.max(minM, Math.min(maxM, timeToMinutes(p.start)));
        let eM = Math.max(minM, Math.min(maxM, timeToMinutes(p.end)));
        if (eM < sM) eM = sM;
        p.start = minutesToTime(sM);
        p.end = minutesToTime(eM);
    });

    saveToStorage();
    renderHourlyRates();
    renderPlayersList();
    recalculateAndRender();
}

function updateSettings() {
    const st = getActiveState();
    st.courtCount = Math.max(1, Number(document.getElementById('court-count').value) || 1);
    st.extraFee = Math.max(0, Number(document.getElementById('extra-fee').value) || 0);
    const extraDateEl = document.getElementById('extra-fee-date');
    if (extraDateEl) st.extraFeeDate = extraDateEl.value || getTodayString();
    const extraNameEl = document.getElementById('extra-fee-name');
    if (extraNameEl) st.extraFeeName = extraNameEl.value.trim();
    st.extraFeeMode = document.getElementById('extra-fee-mode').value;
    const extraFromDepEl = document.getElementById('extra-fee-from-deposit');
    if (extraFromDepEl) {
        st.extraFeeFromDeposit = Boolean(extraFromDepEl.checked);
    }
    st.roundingMode = document.getElementById('rounding-mode').value;
    st.idleFeeMode = document.getElementById('idle-fee-mode').value;
    saveToStorage();
    recalculateAndRender();
}

function fillExtraFeePreset(label) {
    const st = getActiveState();
    const nameEl = document.getElementById('extra-fee-name');
    const feeEl = document.getElementById('extra-fee');
    if (nameEl) nameEl.value = label;
    st.extraFeeName = label;
    saveToStorage();
    if (feeEl) feeEl.focus();
}

function toggleSlotRatesPanel(forceOpen) {
    const panel = document.getElementById('slot-rates-panel');
    const arrow = document.getElementById('slot-rates-arrow');
    const toggleBtn = document.getElementById('slot-rates-toggle');
    if (!panel) return;
    const shouldOpen = (typeof forceOpen === 'boolean') ? forceOpen : panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !shouldOpen);
    if (arrow) arrow.textContent = shouldOpen ? '收合 ▲' : '展開 ▼';
    if (toggleBtn) toggleBtn.setAttribute('aria-expanded', shouldOpen ? 'true' : 'false');
}

function toggleSessionAdvancedPanel(forceOpen) {
    const panel = document.getElementById('session-advanced-panel');
    const arrow = document.getElementById('session-advanced-arrow');
    const toggleBtn = document.getElementById('session-advanced-toggle');
    if (!panel) return;
    const shouldOpen = (typeof forceOpen === 'boolean') ? forceOpen : panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !shouldOpen);
    if (arrow) arrow.textContent = shouldOpen ? '收合 ▲' : '展開 ▼';
    if (toggleBtn) toggleBtn.setAttribute('aria-expanded', shouldOpen ? 'true' : 'false');
}

function togglePlayersTimelinePanel(forceOpen) {
    const panel = document.getElementById('players-timeline-panel');
    const arrow = document.getElementById('players-timeline-arrow');
    const toggleBtn = document.getElementById('players-timeline-toggle');
    if (!panel) return;
    const shouldOpen = (typeof forceOpen === 'boolean') ? forceOpen : panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !shouldOpen);
    if (arrow) arrow.textContent = shouldOpen ? '收合 ▲' : '展開明細 ▼';
    if (toggleBtn) toggleBtn.setAttribute('aria-expanded', shouldOpen ? 'true' : 'false');
}

function togglePersonalSummaryPanel(forceOpen) {
    const panel = document.getElementById('personal-summary-panel');
    const arrow = document.getElementById('personal-summary-arrow');
    const toggleBtn = document.getElementById('personal-summary-toggle');
    if (!panel) return;
    const shouldOpen = (typeof forceOpen === 'boolean') ? forceOpen : panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !shouldOpen);
    if (arrow) arrow.textContent = shouldOpen ? '收合 ▲' : '展開明細 ▼';
    if (toggleBtn) toggleBtn.setAttribute('aria-expanded', shouldOpen ? 'true' : 'false');
}

function toggleTimelineHelp(forceOpen) {
    const panel = document.getElementById('timeline-help-panel');
    const arrow = document.getElementById('timeline-help-arrow');
    const toggleBtn = document.getElementById('timeline-help-toggle');
    if (!panel) return;
    const shouldOpen = (typeof forceOpen === 'boolean') ? forceOpen : panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !shouldOpen);
    if (arrow) arrow.textContent = shouldOpen ? '收合 ▲' : '展開 ▼';
    if (toggleBtn) toggleBtn.setAttribute('aria-expanded', shouldOpen ? 'true' : 'false');
}

function toggleVenueDepositHelp(forceOpen) {
    const panel = document.getElementById('venue-deposit-help-panel');
    const arrow = document.getElementById('venue-deposit-help-arrow');
    const toggleBtn = document.getElementById('venue-deposit-help-toggle');
    if (!panel) return;
    const shouldOpen = (typeof forceOpen === 'boolean') ? forceOpen : panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !shouldOpen);
    if (arrow) arrow.textContent = shouldOpen ? '收合 ▲' : '展開 ▼';
    if (toggleBtn) toggleBtn.setAttribute('aria-expanded', shouldOpen ? 'true' : 'false');
}

function isHalfHourlySlotEnabled(st, index) {
    return !st || !Array.isArray(st.halfHourlyEnabled) || st.halfHourlyEnabled[index] !== false;
}

function updateSlotRatesSummaryBadge() {
    const badge = document.getElementById('slot-rates-summary-badge');
    if (!badge) return;
    const st = getActiveState();
    const sIdx = Math.max(0, Math.min(47, st.sessionStart * 2));
    const eIdx = Math.max(sIdx + 1, Math.min(48, st.sessionEnd * 2));
    const slotCount = eIdx - sIdx;
    const enabledRates = [];
    for (let i = sIdx; i < eIdx; i++) {
        if (isHalfHourlySlotEnabled(st, i)) {
            enabledRates.push(Math.max(0, Number(st.halfHourlyRates[i]) || 0));
        }
    }
    if (enabledRates.length === 0) {
        badge.textContent = `0/${slotCount} 段計費（$0）`;
        badge.className = 'text-[10px] font-bold px-2 py-0.5 rounded-full bg-amber-50 text-amber-700 border border-amber-200';
        return;
    }
    const minR = Math.min(...enabledRates);
    const maxR = Math.max(...enabledRates);
    if (enabledRates.length < slotCount) {
        const rangeText = minR === maxR ? `$${minR}` : `$${minR}~$${maxR}`;
        badge.textContent = `${enabledRates.length}/${slotCount} 段計費（${rangeText}）`;
        badge.className = 'text-[10px] font-bold px-2 py-0.5 rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200';
    } else if (minR === maxR) {
        badge.textContent = `開團 ${slotCount} 段皆 $${minR}`;
        badge.className = 'text-[10px] font-semibold px-2 py-0.5 rounded-full bg-slate-100 text-slate-600';
    } else {
        badge.textContent = `$${minR}~$${maxR}（個別時段）`;
        badge.className = 'text-[10px] font-bold px-2 py-0.5 rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200';
    }
}

function toggleShowAllHours() {
    const st = getActiveState();
    st.showAllHours = !st.showAllHours;
    const toggleBtn = document.getElementById('toggle-hours-btn');
    if (toggleBtn) {
        toggleBtn.textContent = st.showAllHours ? '僅顯示開團時段費率' : '顯示全天 48 個半小時費率';
    }
    saveToStorage();
    renderHourlyRates();
}

function applyBulkRate() {
    const st = getActiveState();
    const val = Math.max(0, Number(document.getElementById('bulk-rate').value) || 0);
    for (let i = st.sessionStart * 2; i < st.sessionEnd * 2; i++) {
        st.halfHourlyRates[i] = val;
    }
    saveToStorage();
    renderHourlyRates();
    recalculateAndRender();
    showToast(`已將開團時段統一設為 $${val} / 半小時`);
}

function updateHalfHourlyRate(index, value) {
    const st = getActiveState();
    st.halfHourlyRates[index] = Math.max(0, Number(value) || 0);
    saveToStorage();
    updateSlotRatesSummaryBadge();
    renderTimelineRuler();
    recalculateAndRender();
}

function toggleHalfHourlySlot(index, checked) {
    const st = getActiveState();
    if (!Array.isArray(st.halfHourlyEnabled) || st.halfHourlyEnabled.length !== 48) {
        st.halfHourlyEnabled = Array(48).fill(true);
    }
    st.halfHourlyEnabled[index] = Boolean(checked);
    saveToStorage();
    renderHourlyRates();
    renderTimelineRuler();
    recalculateAndRender();
}

function selectAllSessionSlots() {
    const st = getActiveState();
    if (!Array.isArray(st.halfHourlyEnabled) || st.halfHourlyEnabled.length !== 48) {
        st.halfHourlyEnabled = Array(48).fill(true);
    }
    for (let i = st.sessionStart * 2; i < st.sessionEnd * 2; i++) {
        st.halfHourlyEnabled[i] = true;
    }
    saveToStorage();
    renderHourlyRates();
    renderTimelineRuler();
    recalculateAndRender();
    showToast('已全選開團時段進行計費');
}

function renderHourlyRates() {
    const st = getActiveState();
    const container = document.getElementById('hourly-rates-container');
    if (!container) {
        updateSlotRatesSummaryBadge();
        return;
    }

    const startIdx = st.showAllHours ? 0 : st.sessionStart * 2;
    const endIdx = st.showAllHours ? 48 : st.sessionEnd * 2;
    let html = '';
    for (let i = startIdx; i < endIdx; i++) {
        const startLabel = minutesToTime(i * 30);
        const endLabel = minutesToTime((i + 1) * 30);
        const isSession = i >= st.sessionStart * 2 && i < st.sessionEnd * 2;
        const isEnabled = isHalfHourlySlotEnabled(st, i);
        const cardCls = isSession
            ? (isEnabled ? 'bg-white border-emerald-200' : 'bg-slate-100/80 border-slate-200 opacity-70')
            : (isEnabled ? 'bg-slate-100/70 border-slate-200' : 'bg-slate-100/40 border-slate-200 opacity-55');
        html += `
            <div class="flex flex-col rounded-lg border px-2 py-1.5 transition ${cardCls}">
                <label class="flex items-center justify-between gap-1 cursor-pointer select-none">
                    <span class="text-[10px] font-medium ${isSession && isEnabled ? 'text-emerald-700' : 'text-slate-500'}">${startLabel}-${endLabel}</span>
                    <input type="checkbox" data-slot-enable="${i}" ${isEnabled ? 'checked' : ''}
                        onchange="toggleHalfHourlySlot(${i}, this.checked)"
                        aria-label="點選計費時段 ${startLabel}-${endLabel}"
                        class="w-3.5 h-3.5 accent-emerald-600 rounded cursor-pointer shrink-0">
                </label>
                <div class="flex items-center gap-1 mt-0.5">
                    <input type="number" min="0" step="10" value="${st.halfHourlyRates[i]}"
                        ${isEnabled ? '' : 'disabled'}
                        onchange="updateHalfHourlyRate(${i}, this.value)"
                        class="w-full text-xs font-bold ${isEnabled ? 'text-slate-800' : 'text-slate-400 line-through'} bg-transparent border-0 outline-none p-0">
                    ${isEnabled ? '' : '<span class="text-[9px] font-semibold text-slate-400 shrink-0">不計費</span>'}
                </div>
            </div>
        `;
    }
    container.innerHTML = html;
    updateSlotRatesSummaryBadge();
}

function loadSampleData() {
    recordRevision('載入範例前備份', '載入範例資料前自動保留', state, { dedupe: true });
    state = createDefaultState();
    selectedDepositVenue = state.location || DEFAULT_LOCATIONS[0];
    recordRevision('載入範例', '已載入預設範例資料', state, { force: true });
    saveToStorage();
    syncControlsFromState();
    renderHourlyRates();
    renderPlayersList();
    recalculateAndRender();
    renderHistoryTable();
    renderDepositsTab();
    renderLedgerTab();
    showToast('已載入範例資料！');
}

function clearCurrentSession() {
    const st = getActiveState();
    recordRevision('清空重來前備份', '清空目前場次名單前自動保留', state, { dedupe: true });
    st.players = [];
    st.extraFee = 0;
    st.extraFeeName = '';
    st.extraFeeFromDeposit = false;
    st.noDepositForSession = false;
    saveToStorage();
    syncControlsFromState();
    renderPlayersList();
    recalculateAndRender();
    recordRevision('清空重來', '已清空目前團次球友名單與雜費', state, { force: true });
    showToast('已清空目前團次名單與雜費');
}

/* =========================================================
   球友名單管理（內建 15 位 + 自訂）
   ========================================================= */
function isDefaultPaidPlayerName(name) {
    return String(name || '').trim().toLowerCase() === 'ahu';
}

function addPlayer() {
    const st = getActiveState();
    const known = getKnownPlayers();
    const usedNames = new Set((st.players || []).map(p => p.name));
    const nextPreset = known.find(n => !usedNames.has(n));
    const playerName = nextPreset || '';

    st.players.push({
        id: generateId('p'),
        name: playerName,
        isCustom: !nextPreset,
        start: minutesToTime(st.sessionStart * 60),
        end: minutesToTime(st.sessionEnd * 60),
        paid: isDefaultPaidPlayerName(playerName)
    });
    saveToStorage();
    renderPlayersList();
    recalculateAndRender();
}

function removePlayer(id) {
    const st = getActiveState();
    st.players = (st.players || []).filter(p => p.id !== id);
    saveToStorage();
    renderPlayersList();
    recalculateAndRender();
}

function handlePlayerSelectChange(id, val) {
    const st = getActiveState();
    const p = (st.players || []).find(item => item.id === id);
    if (!p) return;
    if (val === '__custom__') {
        p.isCustom = true;
        if (getKnownPlayers().includes(p.name)) p.name = '';
        p.paid = isDefaultPaidPlayerName(p.name);
    } else {
        p.isCustom = false;
        p.name = val;
        p.paid = isDefaultPaidPlayerName(p.name);
    }
    saveToStorage();
    renderPlayersList();
    recalculateAndRender();
}

function toggleQuickPickPanel(forceOpen) {
    const panel = document.getElementById('quick-pick-players-panel');
    const btn = document.getElementById('quick-pick-toggle-btn');
    if (!panel) return;
    const shouldOpen = (typeof forceOpen === 'boolean') ? forceOpen : panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !shouldOpen);
    if (btn) {
        btn.textContent = shouldOpen ? '✓ 完成點名 ▲' : '＋ 新增球友 ▾';
        btn.setAttribute('aria-expanded', shouldOpen ? 'true' : 'false');
    }
    if (shouldOpen) {
        renderQuickPickPlayers();
    }
}

function renderQuickPickPlayers() {
    const listEl = document.getElementById('quick-pick-pills-list');
    if (!listEl) return;
    const st = getActiveState();
    const known = getKnownPlayers();
    const activeLowerSet = new Set(
        (st.players || [])
            .map(p => String((p && p.name) || '').trim().toLowerCase())
            .filter(Boolean)
    );

    const pillsHtml = known.map(name => {
        const isSelected = activeLowerSet.has(name.toLowerCase());
        const cls = isSelected
            ? 'quick-pick-pill is-selected px-2.5 py-1 rounded-lg text-xs font-bold border border-emerald-400 bg-emerald-100 text-emerald-900 hover:bg-emerald-200 transition whitespace-nowrap shadow-xs'
            : 'quick-pick-pill px-2.5 py-1 rounded-lg text-xs font-semibold border border-slate-300 bg-slate-200/75 text-slate-700 hover:bg-slate-200 transition whitespace-nowrap';
        const prefix = isSelected ? '✓' : '+';
        const encodedName = encodeURIComponent(name);
        return `<button type="button" data-quick-pick-name="${escapeHtml(name)}" onclick="toggleQuickPickPlayer(decodeURIComponent('${encodedName}'))" class="${cls}">${prefix} ${escapeHtml(name)}</button>`;
    }).join('');

    const customBtnHtml = `<button type="button" onclick="addCustomPlayerRow()" class="px-2.5 py-1 rounded-lg text-xs font-bold border border-dashed border-emerald-400 bg-white text-emerald-700 hover:bg-emerald-50 transition whitespace-nowrap">+ 自訂</button>`;

    listEl.innerHTML = pillsHtml + customBtnHtml;
}

function toggleQuickPickPlayer(name) {
    const st = getActiveState();
    const target = String(name || '').trim();
    if (!target) return;
    const targetLower = target.toLowerCase();
    const existingIdx = (st.players || []).findIndex(p => String((p && p.name) || '').trim().toLowerCase() === targetLower);

    if (existingIdx !== -1) {
        st.players.splice(existingIdx, 1);
    } else {
        if (!Array.isArray(st.players)) st.players = [];
        st.players.push({
            id: generateId('p'),
            name: target,
            isCustom: false,
            start: minutesToTime(st.sessionStart * 60),
            end: minutesToTime(st.sessionEnd * 60),
            paid: isDefaultPaidPlayerName(target)
        });
    }
    saveToStorage();
    renderPlayersList();
    recalculateAndRender();
}

function addCustomPlayerRow() {
    const st = getActiveState();
    if (!Array.isArray(st.players)) st.players = [];
    const newId = generateId('p');
    st.players.push({
        id: newId,
        name: '',
        isCustom: true,
        start: minutesToTime(st.sessionStart * 60),
        end: minutesToTime(st.sessionEnd * 60),
        paid: false
    });
    saveToStorage();
    renderPlayersList();
    recalculateAndRender();
    const customInput = document.querySelector(`[data-player-row="${newId}"] input[placeholder="輸入姓名"]`);
    if (customInput) customInput.focus();
}

function handlePlayerCustomNameInput(id, val) {
    const st = getActiveState();
    const p = (st.players || []).find(item => item.id === id);
    if (!p) return;
    p.name = String(val || '').trim();
    saveToStorage();
    renderQuickPickPlayers();
    recalculateAndRender();
}

function ensureBuiltinPlayersArray() {
    if (!Array.isArray(state.builtinPlayers)) {
        state.builtinPlayers = [...DEFAULT_PLAYERS];
    }
    return state.builtinPlayers;
}

function openPlayersRosterModal() {
    ensureBuiltinPlayersArray();
    renderPlayersRosterModal();
    const modal = document.getElementById('players-roster-modal');
    if (modal) modal.classList.remove('hidden');
    const inp = document.getElementById('roster-add-input');
    if (inp) inp.focus();
}

function closePlayersRosterModal() {
    const modal = document.getElementById('players-roster-modal');
    if (modal) modal.classList.add('hidden');
}

function renderPlayersRosterModal() {
    const listEl = document.getElementById('roster-edit-list');
    const badge = document.getElementById('roster-count-badge');
    const base = ensureBuiltinPlayersArray();
    if (badge) badge.textContent = `${base.length} 人`;
    if (!listEl) return;

    if (base.length === 0) {
        listEl.innerHTML = `<div class="text-center py-6 text-xs text-slate-400 bg-slate-50 rounded-xl border border-dashed border-slate-200">目前內建名單為空，請於上方輸入新增或點擊下方「恢復預設名單」。</div>`;
        return;
    }

    listEl.innerHTML = base.map((name, idx) => `
        <div class="flex items-center gap-2 bg-slate-50 rounded-xl border border-slate-200 px-2.5 py-1.5">
            <span class="w-6 text-[11px] font-mono font-semibold text-slate-400 text-right shrink-0">${idx + 1}.</span>
            <input type="text" value="${escapeHtml(name)}"
                data-roster-idx="${idx}"
                onchange="updateBuiltinPlayerName(${idx}, this.value)"
                class="flex-1 min-w-0 rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-semibold text-slate-800 outline-none focus:ring-2 focus:ring-emerald-500">
            <button type="button" onclick="removeBuiltinPlayer(${idx})" title="從內建名單移除"
                class="px-2 py-1 text-xs font-bold text-rose-600 hover:bg-rose-50 rounded-lg transition shrink-0">
                ✕
            </button>
        </div>
    `).join('');
}

function addBuiltinPlayerFromInput() {
    const inp = document.getElementById('roster-add-input');
    const raw = inp ? String(inp.value || '').trim() : '';
    if (!raw) {
        showToast('請輸入球友名稱');
        return;
    }
    const names = uniqueNonEmptyStrings(raw.split(/[,，、\s]+/));
    if (names.length === 0) {
        showToast('請輸入有效球友名稱');
        return;
    }
    const base = ensureBuiltinPlayersArray();
    let added = 0;
    names.forEach(n => {
        if (!base.includes(n)) {
            base.push(n);
            added++;
        }
    });
    if (added === 0) {
        showToast('名單中已包含相同名稱');
        return;
    }
    if (inp) inp.value = '';
    saveToStorage();
    renderPlayersRosterModal();
    renderPlayersList();
    showToast(`已新增 ${added} 位至球友內建名單`);
}

function updateBuiltinPlayerName(index, newName) {
    const base = ensureBuiltinPlayersArray();
    if (index < 0 || index >= base.length) return;
    const trimmed = String(newName || '').trim();
    if (!trimmed) {
        showToast('球友名稱不可空白');
        renderPlayersRosterModal();
        return;
    }
    const oldName = base[index];
    if (oldName === trimmed) return;
    if (base.some((n, idx) => idx !== index && n === trimmed)) {
        showToast(`「${trimmed}」已存在於內建名單`);
        renderPlayersRosterModal();
        return;
    }
    base[index] = trimmed;
    [state].forEach(st => {
        (st.players || []).forEach(p => {
            if (!p.isCustom && p.name === oldName) {
                p.name = trimmed;
            }
        });
    });
    saveToStorage();
    renderPlayersRosterModal();
    renderPlayersList();
    recalculateAndRender();
    showToast(`已將「${oldName}」更新為「${trimmed}」`);
}

function removeBuiltinPlayer(index) {
    const base = ensureBuiltinPlayersArray();
    if (index < 0 || index >= base.length) return;
    const removed = base.splice(index, 1)[0];
    saveToStorage();
    renderPlayersRosterModal();
    renderPlayersList();
    recalculateAndRender();
    showToast(`已從內建名單移除「${removed}」`);
}

function resetBuiltinPlayersToDefault() {
    state.builtinPlayers = [...DEFAULT_PLAYERS];
    saveToStorage();
    renderPlayersRosterModal();
    renderPlayersList();
    recalculateAndRender();
    showToast('已恢復預設球友內建名單');
}

function handleFeeBillingUnitChange(val) {
    const st = getActiveState();
    const nextUnit = normalizeFeeBillingUnit(val);
    st.feeBillingUnit = nextUnit;
    const sel = document.getElementById('fee-calc-unit');
    if (sel && sel.value !== nextUnit) {
        sel.value = nextUnit;
    }
    saveToStorage();
    renderPlayersList();
    recalculateAndRender();
}

function updatePlayerCustomFee(id, val) {
    const st = getActiveState();
    const p = (st.players || []).find(item => item.id === id);
    if (!p) return;
    const trimmed = String(val === null || val === undefined ? '' : val).trim();
    if (trimmed === '') {
        p.customFee = null;
    } else {
        const parsed = Number(trimmed);
        if (!Number.isFinite(parsed) || parsed < 0) {
            showToast('請輸入有效的非負金額');
            renderPlayersList();
            recalculateAndRender();
            return;
        }
        p.customFee = Math.round(parsed);
    }
    saveToStorage();
    renderPlayersList();
    recalculateAndRender();
}

function resetPlayerFullSession(id) {
    const st = getActiveState();
    const p = (st.players || []).find(item => item.id === id);
    if (!p) return;
    p.start = minutesToTime(st.sessionStart * 60);
    p.end = minutesToTime(st.sessionEnd * 60);
    saveToStorage();
    recalculateAndRender();
    showToast(`已將「${p.name || '未命名'}」恢復為全程時段`);
}

function resetAllPlayersFullSession() {
    const st = getActiveState();
    if (!st.players || st.players.length === 0) return;
    const startStr = minutesToTime(st.sessionStart * 60);
    const endStr = minutesToTime(st.sessionEnd * 60);
    st.players.forEach(p => {
        p.start = startStr;
        p.end = endStr;
    });
    saveToStorage();
    renderPlayersList();
    recalculateAndRender();
    showToast(`已將全體球友設為全程 (${startStr}-${endStr})`);
}

function handleTimelineHandleKey(ev, id, edge) {
    if (!ev || (ev.key !== 'ArrowLeft' && ev.key !== 'ArrowRight')) return;
    ev.preventDefault();
    const st = getActiveState();
    const p = (st.players || []).find(item => item.id === id);
    if (!p) return;

    const sessionStartMin = st.sessionStart * 60;
    const sessionEndMin = st.sessionEnd * 60;
    const totalSpan = Math.max(TIMELINE_DRAG_STEP, sessionEndMin - sessionStartMin);
    const stepMin = ev.shiftKey ? 15 : TIMELINE_DRAG_STEP;
    const effStep = Math.min(stepMin, totalSpan);
    const minDur = Math.min(TIMELINE_DRAG_STEP, totalSpan);
    const dir = ev.key === 'ArrowRight' ? 1 : -1;

    let curStart = Math.max(sessionStartMin, Math.min(sessionEndMin, timeToMinutes(p.start)));
    let curEnd = Math.max(sessionStartMin, Math.min(sessionEndMin, timeToMinutes(p.end)));

    if (edge === 'start') {
        const nextStart = Math.max(sessionStartMin, Math.min(curEnd - minDur, curStart + dir * effStep));
        p.start = minutesToTime(nextStart);
    } else {
        const nextEnd = Math.min(sessionEndMin, Math.max(curStart + minDur, curEnd + dir * effStep));
        p.end = minutesToTime(nextEnd);
    }
    saveToStorage();
    recalculateAndRender();
}

function parseFlexibleTimeInput(rawStr) {
    if (rawStr === null || rawStr === undefined) return null;
    const normalized = String(rawStr)
        .trim()
        .replace(/[０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0))
        .replace(/[：；.]/g, ':');
    if (!normalized) return null;

    let h = NaN;
    let m = NaN;
    if (normalized.includes(':')) {
        const parts = normalized.split(':');
        if (parts.length !== 2 || parts[0] === '' || parts[1] === '') return null;
        if (!/^\d{1,2}$/.test(parts[0]) || !/^\d{1,2}$/.test(parts[1])) return null;
        h = Number(parts[0]);
        m = Number(parts[1]);
    } else if (/^\d{4}$/.test(normalized)) {
        h = Number(normalized.slice(0, 2));
        m = Number(normalized.slice(2, 4));
    } else if (/^\d{3}$/.test(normalized)) {
        h = Number(normalized.slice(0, 1));
        m = Number(normalized.slice(1, 3));
    } else if (/^\d{1,2}$/.test(normalized)) {
        h = Number(normalized);
        m = 0;
    } else {
        return null;
    }

    if (Number.isNaN(h) || Number.isNaN(m) || h < 0 || h > 24 || m < 0 || m > 59) return null;
    if (h === 24 && m > 0) return null;
    return h * 60 + m;
}

function updatePlayerTime(id, field, val) {
    const st = getActiveState();
    const p = (st.players || []).find(item => item.id === id);
    if (!p || (field !== 'start' && field !== 'end')) return;

    const parsedMin = parseFlexibleTimeInput(val);
    if (parsedMin === null) {
        const listEl = document.getElementById('players-list');
        if (listEl && typeof listEl.querySelector === 'function') {
            const inp = listEl.querySelector(`[data-player-${field}-input="${id}"]`);
            if (inp) inp.value = p[field];
        }
        showToast('時間格式請輸入 HH:MM（例如 18:30 或 1830）');
        return;
    }

    const minM = st.sessionStart * 60;
    const maxM = st.sessionEnd * 60;
    const totalSpan = Math.max(TIMELINE_DRAG_STEP, maxM - minM);
    const minDur = Math.min(TIMELINE_DRAG_STEP, totalSpan);
    const wasOutOfSession = parsedMin < minM || parsedMin > maxM;

    let curStart = Math.max(minM, Math.min(maxM, timeToMinutes(p.start)));
    let curEnd = Math.max(minM, Math.min(maxM, timeToMinutes(p.end)));

    if (field === 'start') {
        const nextStart = Math.max(minM, Math.min(maxM - minDur, parsedMin));
        p.start = minutesToTime(nextStart);
        if (curEnd < nextStart + minDur) {
            p.end = minutesToTime(Math.min(maxM, nextStart + minDur));
        }
    } else {
        const nextEnd = Math.max(minM + minDur, Math.min(maxM, parsedMin));
        p.end = minutesToTime(nextEnd);
        if (curStart > nextEnd - minDur) {
            p.start = minutesToTime(Math.max(minM, nextEnd - minDur));
        }
    }

    if (wasOutOfSession) {
        showToast(`進出時間已自動校正至開團區間 (${minutesToTime(minM)}-${minutesToTime(maxM)})`);
    }

    saveToStorage();
    recalculateAndRender();
}

function handlePlayerTimeInputKey(ev, id, field) {
    if (!ev) return;
    const st = getActiveState();
    const p = (st.players || []).find(item => item.id === id);
    if (!p) return;

    if (ev.key === 'Enter') {
        ev.preventDefault();
        updatePlayerTime(id, field, ev.target ? ev.target.value : p[field]);
        if (ev.target && typeof ev.target.blur === 'function') ev.target.blur();
        return;
    }
    if (ev.key === 'Escape') {
        ev.preventDefault();
        if (ev.target) {
            ev.target.value = p[field];
            if (typeof ev.target.blur === 'function') ev.target.blur();
        }
        return;
    }
    if (ev.key === 'ArrowUp' || ev.key === 'ArrowDown') {
        ev.preventDefault();
        const step = ev.shiftKey ? 15 : TIMELINE_DRAG_STEP;
        const dir = ev.key === 'ArrowUp' ? 1 : -1;
        const baseRaw = ev.target ? parseFlexibleTimeInput(ev.target.value) : null;
        const curMin = baseRaw !== null ? baseRaw : timeToMinutes(p[field]);
        const minM = st.sessionStart * 60;
        const maxM = st.sessionEnd * 60;
        const nextMin = Math.max(minM, Math.min(maxM, curMin + dir * step));
        updatePlayerTime(id, field, minutesToTime(nextMin));
    }
}

function togglePaid(id) {
    const st = getActiveState();
    const p = (st.players || []).find(item => item.id === id);
    if (!p) return;
    p.paid = !p.paid;
    saveToStorage();
    recalculateAndRender();
}

function renderTimelineRuler() {
    const rulerEl = document.getElementById('timeline-ruler');
    if (!rulerEl) return;
    const st = getActiveState();
    const sessionStartMin = st.sessionStart * 60;
    const sessionEndMin = st.sessionEnd * 60;
    const totalSpan = sessionEndMin - sessionStartMin;

    if (totalSpan <= 0) {
        rulerEl.innerHTML = `<div class="text-center py-4 text-slate-400 text-xs">請確認開團起迄時間</div>`;
        return;
    }

    let ticksHtml = '';
    for (let m = sessionStartMin; m < sessionEndMin; m += 30) {
        const idx = Math.min(47, Math.max(0, Math.floor(m / 30)));
        const rate = st.halfHourlyRates[idx];
        const isEnabled = isHalfHourlySlotEnabled(st, idx);
        const widthPct = (Math.min(30, sessionEndMin - m) / totalSpan) * 100;
        const rateHtml = isEnabled
            ? `<span class="text-[8px] sm:text-[9px] text-slate-400 leading-tight">$${rate}</span>`
            : `<span class="text-[8px] sm:text-[9px] text-slate-400 line-through opacity-60 leading-tight">$${rate}</span>`;
        ticksHtml += `
            <div style="width:${widthPct}%" class="border-l border-slate-200 px-0.5 sm:px-1 flex flex-col justify-end pb-0.5 overflow-hidden">
                <span class="text-[9px] sm:text-[10px] font-bold text-slate-700 leading-none">${minutesToTime(m)}</span>
                ${rateHtml}
            </div>
        `;
    }

    rulerEl.innerHTML = `
        <div class="flex items-end px-2 sm:px-0">
            <div class="hidden sm:flex sm:w-52 shrink-0 pr-2 pb-1 text-[11px] font-semibold text-slate-500">球友 / 進出時段</div>
            <div class="flex-1 min-w-0 relative h-8 flex border-b border-r border-slate-200">
                ${ticksHtml}
                <span class="absolute right-0 -top-0.5 text-[9px] sm:text-[10px] font-bold text-slate-500 bg-white px-0.5 leading-none">${minutesToTime(sessionEndMin)}</span>
            </div>
            <div class="hidden sm:flex sm:w-20 shrink-0 pl-2 pb-1 justify-end text-[11px] font-semibold text-slate-500">狀態</div>
        </div>
    `;
}

function renderPlayersList() {
    const st = getActiveState();
    const container = document.getElementById('players-list');
    const idleWrap = document.getElementById('timeline-idle-wrap');
    const countBadge = document.getElementById('player-count');
    if (countBadge) countBadge.textContent = (st.players || []).length;
    renderQuickPickPlayers();
    renderTimelineRuler();
    if (!container) return;

    if (!st.players || st.players.length === 0) {
        container.innerHTML = `<button type="button" onclick="toggleQuickPickPanel(true)" class="w-full text-center py-8 text-xs sm:text-sm text-slate-400 hover:text-emerald-700 bg-slate-50 hover:bg-emerald-50/40 rounded-xl border border-dashed border-slate-200 transition">尚未新增球友，點此或右上角「＋ 新增球友 ▾」快速點名</button>`;
        if (idleWrap) {
            idleWrap.innerHTML = '';
            idleWrap.classList.add('hidden');
        }
        return;
    }

    const known = getKnownPlayers();
    const sessionStartMin = st.sessionStart * 60;
    const sessionEndMin = st.sessionEnd * 60;
    const totalSpan = Math.max(30, sessionEndMin - sessionStartMin);

    const feeUnit = normalizeFeeBillingUnit(st.feeBillingUnit);
    let gridLinesHtml = '';
    if (feeUnit === '15') {
        for (let m = sessionStartMin + 15; m < sessionEndMin; m += 15) {
            const leftPct = ((m - sessionStartMin) / totalSpan) * 100;
            const cls = (m % 30 === 0)
                ? 'timeline-grid-line absolute top-0 bottom-0 border-l border-slate-200/80 pointer-events-none'
                : 'timeline-grid-line absolute top-0 bottom-0 border-l border-dashed border-slate-200/60 opacity-70 pointer-events-none';
            gridLinesHtml += `<div style="left:${leftPct}%" class="${cls}"></div>`;
        }
    } else if (feeUnit === '60') {
        for (let m = sessionStartMin + 30; m < sessionEndMin; m += 30) {
            const leftPct = ((m - sessionStartMin) / totalSpan) * 100;
            const cls = ((m - sessionStartMin) % 60 === 0)
                ? 'timeline-grid-line absolute top-0 bottom-0 border-l border-slate-200/80 pointer-events-none'
                : 'timeline-grid-line absolute top-0 bottom-0 border-l border-dashed border-slate-200/60 opacity-65 pointer-events-none';
            gridLinesHtml += `<div style="left:${leftPct}%" class="${cls}"></div>`;
        }
    } else {
        for (let m = sessionStartMin + 30; m < sessionEndMin; m += 30) {
            const leftPct = ((m - sessionStartMin) / totalSpan) * 100;
            gridLinesHtml += `<div style="left:${leftPct}%" class="timeline-grid-line absolute top-0 bottom-0 border-l border-slate-200/80 pointer-events-none"></div>`;
        }
    }

    container.innerHTML = st.players.map(p => {
        const isCustom = Boolean(p.isCustom) || (p.name && !known.includes(p.name));
        const optionsHtml = known.map(n =>
            `<option value="${escapeHtml(n)}" ${(!isCustom && p.name === n) ? 'selected' : ''}>${escapeHtml(n)}</option>`
        ).join('') + `<option value="__custom__" ${isCustom ? 'selected' : ''}>自訂</option>`;

        const sMin = Math.max(sessionStartMin, Math.min(sessionEndMin, timeToMinutes(p.start)));
        const eMin = Math.max(sMin, Math.min(sessionEndMin, timeToMinutes(p.end)));
        const leftPct = ((sMin - sessionStartMin) / totalSpan) * 100;
        const widthPct = ((eMin - sMin) / totalSpan) * 100;
        const durMin = Math.max(0, eMin - sMin);
        const paidCls = p.paid ? 'bg-emerald-100 text-emerald-700 hover:bg-emerald-200' : 'bg-sky-100 text-sky-700 hover:bg-sky-200';
        const paidLabel = p.paid ? '已收' : '待收';
        const barBg = p.paid ? 'bg-emerald-600 is-paid' : 'bg-sky-500 is-unpaid';

        return `
            <div data-player-row="${p.id}" class="flex flex-col sm:flex-row sm:items-center gap-1.5 sm:gap-0 bg-slate-50/70 sm:bg-transparent p-2 sm:p-0 rounded-xl sm:rounded-none border border-slate-200 sm:border-0">
                <!-- 左側：球友選擇與進出時間直接輸入 -->
                <div class="sm:w-52 shrink-0 sm:pr-2.5 space-y-1">
                    <div class="flex items-center gap-1.5">
                        <select onchange="handlePlayerSelectChange('${p.id}', this.value)"
                            class="${isCustom ? 'w-[4.6rem] sm:w-16 shrink-0' : 'w-[6.8rem] max-w-[46%] sm:w-auto sm:max-w-none sm:flex-1 sm:min-w-0'} rounded-lg border border-slate-300 bg-white px-1.5 sm:px-2 py-0.5 sm:py-1 text-[11px] sm:text-xs font-semibold outline-none focus:ring-2 focus:ring-emerald-500">
                            ${optionsHtml}
                        </select>
                        ${isCustom ? `
                            <input type="text" value="${escapeHtml(p.name)}" oninput="handlePlayerCustomNameInput('${p.id}', this.value)" placeholder="輸入姓名"
                                class="flex-1 min-w-0 rounded-lg border border-emerald-300 bg-white px-1.5 sm:px-2 py-0.5 sm:py-1 text-[11px] sm:text-xs font-semibold outline-none focus:ring-2 focus:ring-emerald-500">
                        ` : ''}
                        <!-- 手機版右側狀態與刪除按鈕 -->
                        <button type="button" data-player-paid-btn="${p.id}" onclick="togglePaid('${p.id}')"
                            class="sm:hidden ml-auto px-2 py-0.5 rounded-full text-[11px] font-bold transition shrink-0 ${paidCls}">
                            ${paidLabel}
                        </button>
                        <button type="button" onclick="removePlayer('${p.id}')" title="移除球友"
                            class="sm:hidden p-1 text-slate-400 hover:text-rose-600 rounded-lg hover:bg-rose-50 transition shrink-0">
                            <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M6 18L18 6M6 6l12 12"></path></svg>
                        </button>
                    </div>
                    <div class="flex items-center justify-between gap-1 flex-nowrap">
                        <div class="inline-flex items-center gap-0.5 sm:gap-1 shrink-0">
                            <input type="text" inputmode="numeric" maxlength="5"
                                data-player-start-input="${p.id}"
                                aria-label="直接輸入進場時間"
                                title="直接輸入進場時間（如 18:30 或 1830，上下鍵 ±1分、Shift+上下鍵 ±15分）"
                                value="${p.start}"
                                onfocus="this.select()"
                                onchange="updatePlayerTime('${p.id}', 'start', this.value)"
                                onkeydown="handlePlayerTimeInputKey(event, '${p.id}', 'start')"
                                class="w-[46px] sm:w-[52px] rounded-md border border-slate-300 bg-white px-1 sm:px-1.5 py-0.5 text-[11px] font-mono font-semibold text-center text-slate-700 outline-none focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500">
                            <span class="text-[11px] text-slate-400 font-mono select-none">-</span>
                            <input type="text" inputmode="numeric" maxlength="5"
                                data-player-end-input="${p.id}"
                                aria-label="直接輸入離場時間"
                                title="直接輸入離場時間（如 20:00 或 2000，上下鍵 ±1分、Shift+上下鍵 ±15分）"
                                value="${p.end}"
                                onfocus="this.select()"
                                onchange="updatePlayerTime('${p.id}', 'end', this.value)"
                                onkeydown="handlePlayerTimeInputKey(event, '${p.id}', 'end')"
                                class="w-[46px] sm:w-[52px] rounded-md border border-slate-300 bg-white px-1 sm:px-1.5 py-0.5 text-[11px] font-mono font-semibold text-center text-slate-700 outline-none focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500">
                        </div>
                        <span data-player-duration="${p.id}" class="text-[10px] font-mono text-slate-500 whitespace-nowrap shrink-0">${formatDurationText(durMin)}</span>
                        ${feeUnit === 'custom' ? `
                            <div class="sm:hidden inline-flex items-center gap-0.5 ml-auto shrink-0">
                                <span class="text-[10px] font-semibold text-indigo-700 select-none">$</span>
                                <input type="number" min="0" step="1"
                                    data-player-custom-fee-input="${p.id}"
                                    aria-label="自訂收取金額"
                                    placeholder="自動"
                                    value="${p.customFee !== null && p.customFee !== undefined ? p.customFee : ''}"
                                    onfocus="this.select()"
                                    onchange="updatePlayerCustomFee('${p.id}', this.value)"
                                    class="w-[56px] rounded-md border border-indigo-300 bg-white px-1 py-0.5 text-[11px] font-mono font-bold text-emerald-700 text-right outline-none focus:ring-2 focus:ring-indigo-500">
                                ${(p.customFee !== null && p.customFee !== undefined) ? `<button type="button" onclick="updatePlayerCustomFee('${p.id}', '')" title="恢復依時段自動計算" class="text-[11px] font-bold text-slate-400 hover:text-rose-600 px-0.5 rounded hover:bg-rose-50 transition">↺</button>` : ''}
                            </div>
                        ` : `
                            <span data-player-mobile-fee="${p.id}" class="sm:hidden text-xs font-mono font-bold text-emerald-700 ml-auto whitespace-nowrap shrink-0">$0</span>
                        `}
                    </div>
                    ${feeUnit === 'custom' ? `
                        <div class="hidden sm:flex items-center gap-1 pt-0.5">
                            <span class="text-[10px] font-semibold text-indigo-700 whitespace-nowrap">自訂收費 $</span>
                            <input type="number" min="0" step="1"
                                data-player-custom-fee-input="${p.id}"
                                aria-label="自訂收取金額"
                                placeholder="自動"
                                value="${p.customFee !== null && p.customFee !== undefined ? p.customFee : ''}"
                                onfocus="this.select()"
                                onchange="updatePlayerCustomFee('${p.id}', this.value)"
                                class="w-20 rounded-md border border-indigo-300 bg-white px-1.5 py-0.5 text-xs font-mono font-bold text-emerald-700 text-right outline-none focus:ring-2 focus:ring-indigo-500">
                            ${(p.customFee !== null && p.customFee !== undefined) ? `<button type="button" onclick="updatePlayerCustomFee('${p.id}', '')" title="恢復依時段自動計算" class="text-[11px] font-bold text-slate-400 hover:text-rose-600 px-1 rounded hover:bg-rose-50 transition">↺</button>` : ''}
                        </div>
                    ` : ''}
                </div>

                <!-- 中央：可拉動時間軸長條軌道 -->
                <div data-track-player-id="${p.id}" ondblclick="resetPlayerFullSession('${p.id}')"
                    class="timeline-track w-full sm:w-auto sm:flex-1 h-9 sm:h-10 shrink-0 bg-slate-100 rounded-lg relative cursor-pointer border border-slate-200/80">
                    <div class="absolute inset-0 rounded-lg overflow-hidden pointer-events-none">${gridLinesHtml}</div>
                    <div data-player-bar="${p.id}" style="left:min(${leftPct}%, calc(100% - 18px)); width:${Math.max(widthPct, 1.5)}%"
                        class="timeline-bar absolute top-1 bottom-1 ${barBg} rounded-md text-white shadow-sm flex items-stretch transition-colors">
                        <div data-player-tooltip="${p.id}"
                            class="hidden absolute -top-7 left-1/2 -translate-x-1/2 bg-slate-900 text-white text-[10px] font-bold font-mono px-2 py-0.5 rounded shadow-md whitespace-nowrap z-20 pointer-events-none">
                        </div>
                        <div data-drag-mode="start" tabindex="0" role="slider" aria-label="調整進場時間"
                            onkeydown="handleTimelineHandleKey(event, '${p.id}', 'start')"
                            title="拖曳自由調整進場時間（方向鍵 ±1分，Shift+方向鍵 ±15分）"
                            class="timeline-handle w-3 sm:w-3.5 shrink flex items-center justify-center rounded-l-md hover:bg-black/15 focus:outline-none">
                        </div>
                        <div data-drag-mode="move" title="拖曳平移整個時段（雙擊恢復全程）"
                            class="timeline-bar-body flex-1 min-w-0 flex items-center justify-center px-1 overflow-hidden">
                            <span data-player-bar-label="${p.id}" class="pointer-events-none truncate text-[11px] font-bold leading-none">$0</span>
                        </div>
                        <div data-drag-mode="end" tabindex="0" role="slider" aria-label="調整離場時間"
                            onkeydown="handleTimelineHandleKey(event, '${p.id}', 'end')"
                            title="拖曳自由調整離場時間（方向鍵 ±1分，Shift+方向鍵 ±15分）"
                            class="timeline-handle w-3 sm:w-3.5 shrink flex items-center justify-center rounded-r-md hover:bg-black/15 focus:outline-none">
                        </div>
                    </div>
                </div>

                <!-- 桌面版右側：收款狀態與移除 -->
                <div class="hidden sm:flex sm:w-20 shrink-0 pl-2 items-center justify-end gap-1">
                    <button type="button" data-player-paid-btn="${p.id}" onclick="togglePaid('${p.id}')"
                        class="px-2 py-1 rounded-full text-[11px] font-bold transition shrink-0 ${paidCls}">
                        ${paidLabel}
                    </button>
                    <button type="button" onclick="removePlayer('${p.id}')" title="移除球友"
                        class="p-1 text-slate-400 hover:text-rose-600 rounded-lg hover:bg-rose-50 transition shrink-0">
                        <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M6 18L18 6M6 6l12 12"></path></svg>
                    </button>
                </div>
            </div>
        `;
    }).join('');

    if (lastCalcResult) {
        renderGanttChart(lastCalcResult);
    }
}

function snapTimelineMinute(rawMin, sessionStartMin, sessionEndMin, step) {
    const snapped = Math.round((rawMin - sessionStartMin) / step) * step + sessionStartMin;
    return Math.max(sessionStartMin, Math.min(sessionEndMin, snapped));
}

function initTimelineDragListeners() {
    const listEl = document.getElementById('players-list');
    if (!listEl || !listEl.addEventListener) return;

    listEl.addEventListener('pointerdown', (e) => {
        if (e.button !== undefined && e.button !== 0) return;
        if (!e.target || !e.target.closest) return;
        const trackEl = e.target.closest('[data-track-player-id]');
        if (!trackEl) return;

        const playerId = trackEl.getAttribute('data-track-player-id');
        const st = getActiveState();
        const p = (st.players || []).find(item => item.id === playerId);
        if (!p) return;

        const rect = trackEl.getBoundingClientRect();
        if (!rect || rect.width <= 0) return;

        const sessionStartMin = st.sessionStart * 60;
        const sessionEndMin = st.sessionEnd * 60;
        const totalSpan = sessionEndMin - sessionStartMin;
        if (totalSpan <= 0) return;

        e.preventDefault();
        const effStep = Math.min(TIMELINE_DRAG_STEP, totalSpan);
        const handleEl = e.target.closest('[data-drag-mode]');
        let mode = handleEl ? handleEl.getAttribute('data-drag-mode') : '';

        let curStart = Math.max(sessionStartMin, Math.min(sessionEndMin, timeToMinutes(p.start)));
        let curEnd = Math.max(curStart, Math.min(sessionEndMin, timeToMinutes(p.end)));
        if (curEnd - curStart < effStep) {
            if (curStart + effStep <= sessionEndMin) curEnd = curStart + effStep;
            else curStart = Math.max(sessionStartMin, curEnd - effStep);
            p.start = minutesToTime(curStart);
            p.end = minutesToTime(curEnd);
        }

        // 若點擊在空白軌道上，自動將最近的端點吸附至點擊位置並繼續跟隨拖曳
        if (!mode) {
            const ratio = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
            const clickedMin = snapTimelineMinute(sessionStartMin + ratio * totalSpan, sessionStartMin, sessionEndMin, effStep);
            if (clickedMin < curStart) {
                curStart = Math.min(clickedMin, curEnd - effStep);
                p.start = minutesToTime(curStart);
                mode = 'start';
            } else if (clickedMin > curEnd) {
                curEnd = Math.max(clickedMin, curStart + effStep);
                p.end = minutesToTime(curEnd);
                mode = 'end';
            } else {
                if (Math.abs(clickedMin - curStart) <= Math.abs(curEnd - clickedMin)) {
                    curStart = Math.min(clickedMin, curEnd - effStep);
                    p.start = minutesToTime(curStart);
                    mode = 'start';
                } else {
                    curEnd = Math.max(clickedMin, curStart + effStep);
                    p.end = minutesToTime(curEnd);
                    mode = 'end';
                }
            }
        }

        activeTimelineDrag = {
            playerId,
            mode,
            trackEl,
            initClientX: e.clientX,
            initStartMin: timeToMinutes(p.start),
            initEndMin: timeToMinutes(p.end),
            sessionStartMin,
            sessionEndMin,
            totalSpan,
            effStep
        };

        if (document.body && document.body.classList) {
            document.body.classList.add('is-timeline-dragging');
        }
        recalculateAndRender();
    });

    if (!window.addEventListener) return;

    window.addEventListener('pointermove', (e) => {
        if (!activeTimelineDrag) return;
        const d = activeTimelineDrag;
        const st = getActiveState();
        const p = (st.players || []).find(item => item.id === d.playerId);
        if (!p) return;

        const rect = d.trackEl.getBoundingClientRect();
        if (!rect || rect.width <= 0) return;

        const prevStart = p.start;
        const prevEnd = p.end;

        if (d.mode === 'start') {
            const curEnd = Math.max(d.sessionStartMin + d.effStep, Math.min(d.sessionEndMin, timeToMinutes(p.end)));
            const ratio = (e.clientX - rect.left) / rect.width;
            const rawMin = d.sessionStartMin + ratio * d.totalSpan;
            const snapped = snapTimelineMinute(rawMin, d.sessionStartMin, d.sessionEndMin, d.effStep);
            const nextStart = Math.max(d.sessionStartMin, Math.min(curEnd - d.effStep, snapped));
            p.start = minutesToTime(nextStart);
        } else if (d.mode === 'end') {
            const curStart = Math.max(d.sessionStartMin, Math.min(d.sessionEndMin - d.effStep, timeToMinutes(p.start)));
            const ratio = (e.clientX - rect.left) / rect.width;
            const rawMin = d.sessionStartMin + ratio * d.totalSpan;
            const snapped = snapTimelineMinute(rawMin, d.sessionStartMin, d.sessionEndMin, d.effStep);
            const nextEnd = Math.min(d.sessionEndMin, Math.max(curStart + d.effStep, snapped));
            p.end = minutesToTime(nextEnd);
        } else if (d.mode === 'move') {
            const duration = Math.max(d.effStep, d.initEndMin - d.initStartMin);
            const deltaMinRaw = ((e.clientX - d.initClientX) / rect.width) * d.totalSpan;
            const deltaSnapped = Math.round(deltaMinRaw / d.effStep) * d.effStep;
            const nextStart = Math.max(d.sessionStartMin, Math.min(d.sessionEndMin - duration, d.initStartMin + deltaSnapped));
            p.start = minutesToTime(nextStart);
            p.end = minutesToTime(nextStart + duration);
        }

        if (p.start !== prevStart || p.end !== prevEnd) {
            recalculateAndRender();
        }
    });

    const finishDrag = () => {
        if (!activeTimelineDrag) return;
        activeTimelineDrag = null;
        if (document.body && document.body.classList) {
            document.body.classList.remove('is-timeline-dragging');
        }
        saveToStorage();
        recalculateAndRender();
    };

    window.addEventListener('pointerup', finishDrag);
    window.addEventListener('pointercancel', finishDrag);
}

/* =========================================================
   各球館獨立 FIFO 儲值批次與超收計算引擎
   ========================================================= */
function computeVenueFifoBatches(venueName) {
    const targetVenue = String(venueName || '').trim();
    const deposits = (state.deposits || [])
        .filter(d => String(d.location || '').trim() === targetVenue)
        .sort((a, b) => {
            const cmp = String(a.date || '').localeCompare(String(b.date || ''));
            if (cmp !== 0) return cmp;
            return (Number(a.createdAt) || 0) - (Number(b.createdAt) || 0);
        });

    const batches = deposits.map((d, idx) => {
        const paid = Math.max(0, Number(d.paid) || 0);
        const bonus = Math.max(0, Number(d.bonus) || 0);
        const credit = paid + bonus;
        return {
            ...d,
            location: targetVenue,
            order: idx + 1,
            paid,
            bonus,
            credit,
            ratio: credit > 0 ? paid / credit : 1,
            used: 0,
            remaining: credit,
            grossRecovered: 0,
            expenseUsed: 0,
            recovered: 0,
            status: 'pending'
        };
    });

    const totalPaidSum = batches.reduce((s, b) => s + b.paid, 0);
    const totalBonusSum = batches.reduce((s, b) => s + b.bonus, 0);
    const totalCredit = totalPaidSum + totalBonusSum;

    const histChrono = (state.history || [])
        .filter(h => String(h.location || '').trim() === targetVenue)
        .sort((a, b) => {
            const cmp = String(a.date || '').localeCompare(String(b.date || ''));
            if (cmp !== 0) return cmp;
            return (Number(a.createdAt) || 0) - (Number(b.createdAt) || 0);
        });

    let totalUsed = 0;
    let totalGrossRecovered = 0;
    let totalExpenseFromSurplus = 0;
    let sessionCount = 0;
    let noDepositSessionCount = 0;
    let noDepositCollected = 0;
    let expenseCount = 0;
    let expenseMemoOnlyCount = 0;
    let bIdx = 0;

    histChrono.forEach(rec => {
        const isExpense = rec.type === 'expense';
        const targetIdx = bIdx < batches.length ? bIdx : Math.max(0, batches.length - 1);

        if (isExpense) {
            expenseCount++;
            if (rec.noDeposit) {
                expenseMemoOnlyCount++;
                return;
            }
            const expAmount = Math.max(0, Number(rec.courtFee) || 0);
            if (expAmount > 0) {
                totalExpenseFromSurplus += expAmount;
                if (batches[targetIdx]) {
                    batches[targetIdx].expenseUsed += expAmount;
                    batches[targetIdx].recovered -= expAmount;
                }
            }
            return;
        }

        sessionCount++;
        const rawCollected = Math.max(0, Number(rec.collected) || 0);
        if (rec.noDeposit) {
            noDepositSessionCount++;
            noDepositCollected += rawCollected;
            return;
        }

        const fee = Math.max(0, Number(rec.courtFee) || 0);
        if (rawCollected > 0) {
            totalGrossRecovered += rawCollected;
            if (batches[targetIdx]) {
                batches[targetIdx].grossRecovered += rawCollected;
                batches[targetIdx].recovered += rawCollected;
            }
        }

        if (fee <= 0) return;
        totalUsed += fee;

        let leftToDeduct = fee;
        while (leftToDeduct > 0 && bIdx < batches.length) {
            const b = batches[bIdx];
            if (b.remaining <= 0) {
                bIdx++;
                continue;
            }
            const deduct = Math.min(b.remaining, leftToDeduct);
            b.used += deduct;
            b.remaining -= deduct;
            leftToDeduct -= deduct;
            if (b.remaining <= 0) bIdx++;
        }
    });

    let activeBatch = null;
    for (let i = 0; i < batches.length; i++) {
        if (batches[i].remaining > 0) {
            activeBatch = batches[i];
            break;
        }
    }
    if (!activeBatch && batches.length > 0) {
        activeBatch = batches[batches.length - 1];
    }

    batches.forEach(b => {
        if (b.remaining <= 0) b.status = 'depleted';
        else if (activeBatch && b.id === activeBatch.id) b.status = 'active';
        else b.status = 'pending';
    });

    const totalRecovered = totalGrossRecovered - totalExpenseFromSurplus;
    const totalSurplusBalance = totalRecovered - totalPaidSum;
    const totalAllCollected = totalGrossRecovered + noDepositCollected;
    const totalCashNetBalance = totalAllCollected - totalPaidSum - totalExpenseFromSurplus;

    return {
        venue: targetVenue,
        batches,
        activeBatch,
        totalPaidSum,
        totalBonusSum,
        totalCredit,
        totalUsed,
        totalRemaining: totalCredit - totalUsed,
        totalGrossRecovered,
        noDepositCollected,
        totalAllCollected,
        totalExpenseFromSurplus,
        totalRecovered,
        totalSurplusBalance,
        totalCashNetBalance,
        sessionCount,
        noDepositSessionCount,
        expenseCount,
        expenseMemoOnlyCount
    };
}

function computeFifoBatches(venueName) {
    const target = venueName !== undefined ? venueName : getCurrentCalcVenue();
    return computeVenueFifoBatches(target);
}

function computeAllVenuesSummary() {
    const venues = getKnownLocations();
    const byVenue = {};
    let allPaidSum = 0;
    let allBonusSum = 0;
    let allCredit = 0;
    let allUsed = 0;
    let allRemaining = 0;
    let allGrossRecovered = 0;
    let allNoDepositCollected = 0;
    let allVenueExpenseFromSurplus = 0;
    let allSessionCount = 0;

    venues.forEach(loc => {
        const vf = computeVenueFifoBatches(loc);
        byVenue[loc] = vf;
        allPaidSum += vf.totalPaidSum;
        allBonusSum += vf.totalBonusSum;
        allCredit += vf.totalCredit;
        allUsed += vf.totalUsed;
        allRemaining += vf.totalRemaining;
        allGrossRecovered += vf.totalGrossRecovered;
        allNoDepositCollected += vf.noDepositCollected;
        allVenueExpenseFromSurplus += vf.totalExpenseFromSurplus;
        allSessionCount += vf.sessionCount;
    });

    // 公用／未指定球館雜費
    let generalExpenseFromSurplus = 0;
    let generalExpenseMemoOnly = 0;
    let generalExpenseCount = 0;
    (state.history || []).forEach(rec => {
        if (rec.type === 'expense' && !String(rec.location || '').trim()) {
            generalExpenseCount++;
            const amt = Math.max(0, Number(rec.courtFee) || 0);
            if (rec.noDeposit) generalExpenseMemoOnly += amt;
            else generalExpenseFromSurplus += amt;
        }
    });

    const allExpenseFromSurplus = allVenueExpenseFromSurplus + generalExpenseFromSurplus;
    const allNetRecovered = allGrossRecovered - allExpenseFromSurplus;
    const allSurplusBalance = allNetRecovered - allPaidSum;
    const allSessionCollected = allGrossRecovered + allNoDepositCollected;
    const allCashNetBalance = allSessionCollected - allPaidSum - allExpenseFromSurplus;

    return {
        venues,
        byVenue,
        allPaidSum,
        allBonusSum,
        allCredit,
        allUsed,
        allRemaining,
        allGrossRecovered,
        allNoDepositCollected,
        allSessionCollected,
        allVenueExpenseFromSurplus,
        generalExpenseFromSurplus,
        generalExpenseMemoOnly,
        generalExpenseCount,
        allExpenseFromSurplus,
        allNetRecovered,
        allSurplusBalance,
        allCashNetBalance,
        allSessionCount
    };
}

function getDiscountInfoForCurrentState() {
    const st = getActiveState();
    const curVenue = getCurrentCalcVenue();
    const fifo = computeVenueFifoBatches(curVenue);
    if (st.noDepositForSession || !st.useDepositDiscount || !fifo.activeBatch || fifo.activeBatch.credit <= 0) {
        return { active: false, ratio: 1, batch: fifo.activeBatch, fifo, venue: curVenue };
    }
    const b = fifo.activeBatch;
    const ratio = b.paid / b.credit;
    return { active: true, ratio, batch: b, fifo, venue: curVenue };
}

/* =========================================================
   分頁 3（儲值紀錄）球館管理與獨立進度總覽
   ========================================================= */
function addNewVenue() {
    const input = document.getElementById('new-venue-name');
    const name = input ? input.value.trim() : '';
    if (!name || name === '自訂' || name === '__custom__') {
        showToast('請輸入有效的球館名稱');
        if (input) input.focus();
        return;
    }
    const existing = getKnownLocations();
    if (existing.includes(name)) {
        selectedDepositVenue = name;
        if (input) input.value = '';
        renderDepositsTab();
        showToast(`球館「${name}」已存在，已為您切換檢視`);
        return;
    }

    recordRevision('新增球館前備份', `新增球館「${name}」前自動保留`, state, { dedupe: true });
    state.customLocations = uniqueNonEmptyStrings([...(state.customLocations || []), name]);
    selectedDepositVenue = name;
    if (input) input.value = '';

    saveToStorage();
    renderLocationSelect();
    renderDepositsTab();
    renderExpenseLocationSelect();
    renderLedgerTab();
    recordRevision('新增球館', `已新增球館「${name}」（獨立儲值計算）`, state, { force: true });
    showToast(`已新增球館「${name}」並建立獨立儲值帳戶！`);
}

function removeCustomVenue(venueName, ev) {
    if (ev && ev.stopPropagation) ev.stopPropagation();
    const target = String(venueName || '').trim();
    if (!target || DEFAULT_LOCATIONS.includes(target)) {
        showToast('內建預設球館無法移除');
        return;
    }
    const hasDeposits = (state.deposits || []).some(d => String(d.location || '').trim() === target);
    const hasHistory = (state.history || []).some(h => String(h.location || '').trim() === target);
    if (hasDeposits || hasHistory) {
        showToast(`「${target}」尚有儲值或打球紀錄，請先清空後再移除`);
        return;
    }

    recordRevision('移除球館前備份', `移除球館「${target}」前自動保留`, state, { dedupe: true });
    state.customLocations = (state.customLocations || []).filter(loc => loc !== target);
    if (state.location === target) state.location = DEFAULT_LOCATIONS[0];
    if (selectedDepositVenue === target) selectedDepositVenue = DEFAULT_LOCATIONS[0];

    saveToStorage();
    syncControlsFromState();
    recalculateAndRender();
    renderDepositsTab();
    renderLedgerTab();
    recordRevision('移除球館', `已移除空球館「${target}」`, state, { force: true });
    showToast(`已移除球館「${target}」`);
}

function selectDepositVenue(venueName) {
    const known = getKnownLocations();
    if (venueName && known.includes(venueName)) {
        selectedDepositVenue = venueName;
        recoveryBatchSelection = 'active';
        pendingClearDeposits = false;
        renderDepositsTab();
    }
}

function setDepositTableScope(scope) {
    depositTableScope = scope === 'all' ? 'all' : 'venue';
    pendingClearDeposits = false;
    renderDepositsTab();
}

function handleRecoveryBatchChange(val) {
    recoveryBatchSelection = val || 'active';
    renderRecoveryTracker();
}

function renderVenueDepositCards() {
    const container = document.getElementById('venue-deposit-cards');
    const countBadge = document.getElementById('venue-count-badge');
    const summary = computeAllVenuesSummary();
    const curVenue = ensureSelectedDepositVenueValid();

    if (countBadge) countBadge.textContent = `${summary.venues.length} 個球館`;
    if (!container) return;

    container.innerHTML = summary.venues.map(loc => {
        const vf = summary.byVenue[loc];
        const isSelected = loc === curVenue;
        const isCustom = !DEFAULT_LOCATIONS.includes(loc);
        const canDelete = isCustom && vf.batches.length === 0 && vf.sessionCount === 0 && vf.expenseCount === 0;

        let discountBadgeHtml = `<span class="text-[10px] font-bold px-2 py-0.5 rounded-full bg-slate-100 text-slate-500">尚無儲值</span>`;
        if (vf.activeBatch && vf.totalRemaining > 0 && vf.activeBatch.credit > 0) {
            const fold = (vf.activeBatch.ratio * 10).toFixed(2);
            discountBadgeHtml = `<span class="text-[10px] font-bold px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-700">目前約 ${fold} 折</span>`;
        } else if (vf.batches.length > 0 && vf.totalRemaining <= 0) {
            discountBadgeHtml = `<span class="text-[10px] font-bold px-2 py-0.5 rounded-full bg-slate-200 text-slate-600">儲值已用完</span>`;
        }

        const surplus = vf.totalSurplusBalance;
        const surplusLabel = vf.totalPaidSum === 0 && surplus === 0
            ? `<span class="text-slate-400">尚未儲值</span>`
            : (surplus >= 0
                ? `<span class="text-emerald-700 font-bold">超收 +$${Math.round(surplus).toLocaleString()}</span>`
                : `<span class="text-amber-700 font-semibold">待回收 $${Math.round(Math.abs(surplus)).toLocaleString()}</span>`);

        return `
            <div onclick="selectDepositVenue('${escapeHtml(loc).replace(/'/g, "\\'")}')"
                class="cursor-pointer rounded-xl border p-3.5 transition space-y-2.5 ${isSelected ? 'border-amber-400 bg-amber-50/40 ring-2 ring-amber-500/40 shadow-sm' : 'border-slate-200 bg-slate-50 hover:bg-slate-100'}">
                <div class="flex items-start justify-between gap-2">
                    <div class="min-w-0">
                        <div class="font-bold text-sm text-slate-900 truncate" title="${escapeHtml(loc)}">${escapeHtml(loc)}</div>
                        <div class="text-[10px] text-slate-500 mt-0.5">${vf.batches.length} 筆儲值・${vf.sessionCount} 場開團</div>
                    </div>
                    <div class="shrink-0 flex flex-col items-end gap-1">
                        ${discountBadgeHtml}
                        ${isSelected ? `<span class="text-[10px] font-bold text-amber-700">● 檢視中</span>` : ''}
                    </div>
                </div>
                <div class="grid grid-cols-2 gap-2 pt-1 border-t border-slate-200/80 text-xs">
                    <div>
                        <div class="text-[10px] text-slate-500">儲值剩餘額度</div>
                        <div class="font-bold text-sm ${vf.totalRemaining < 0 ? 'text-rose-600' : (vf.totalRemaining > 0 ? 'text-emerald-700' : 'text-slate-500')}">$${Math.round(vf.totalRemaining).toLocaleString()}</div>
                    </div>
                    <div class="text-right">
                        <div class="text-[10px] text-slate-500">本館回本／超收</div>
                        <div class="text-xs mt-0.5">${surplusLabel}</div>
                    </div>
                </div>
                <div class="flex items-center justify-between text-[10px] text-slate-500">
                    <span>實付 $${Math.round(vf.totalPaidSum).toLocaleString()} / 入帳 $${Math.round(vf.totalCredit).toLocaleString()}</span>
                    ${canDelete ? `<button type="button" onclick="removeCustomVenue('${escapeHtml(loc).replace(/'/g, "\\'")}', event)" class="text-rose-600 hover:underline font-semibold">移除球館</button>` : ''}
                </div>
            </div>
        `;
    }).join('');
}

function renderRecoveryTracker() {
    const curVenue = ensureSelectedDepositVenueValid();
    const fifo = computeVenueFifoBatches(curVenue);
    const titleEl = document.getElementById('recovery-venue-title');
    const sel = document.getElementById('recovery-batch-select');
    const badge = document.getElementById('recovery-batch-badge');
    const cardsEl = document.getElementById('recovery-cards');
    const barEl = document.getElementById('recovery-progress-bar');
    const textEl = document.getElementById('recovery-progress-text');
    const extraNoteEl = document.getElementById('recovery-extra-note');
    if (!cardsEl || !sel) return;

    if (titleEl) titleEl.textContent = `【${curVenue}】儲值回收進度總覽`;

    const prevVal = recoveryBatchSelection;
    sel.innerHTML = `<option value="active">本館目前折抵中批次</option><option value="all">本館全部儲值累計</option>` +
        fifo.batches.map(b => `<option value="${escapeHtml(b.id)}">第 ${b.order} 次儲值（${escapeHtml(b.date)}）</option>`).join('');

    const validValues = new Set(['active', 'all', ...fifo.batches.map(b => b.id)]);
    recoveryBatchSelection = validValues.has(prevVal) ? prevVal : 'active';
    sel.value = recoveryBatchSelection;

    let labelPrefix = `${curVenue}・尚無儲值`;
    let targetPaid = 0;
    let targetGrossRecovered = 0;
    let targetExpenseUsed = 0;
    let targetRecovered = 0;

    if (fifo.batches.length === 0) {
        labelPrefix = `${curVenue}・尚無儲值`;
        targetGrossRecovered = fifo.totalGrossRecovered;
        targetExpenseUsed = fifo.totalExpenseFromSurplus;
        targetRecovered = fifo.totalRecovered;
    } else if (recoveryBatchSelection === 'all') {
        labelPrefix = `本館累計（共 ${fifo.batches.length} 次）`;
        targetPaid = fifo.totalPaidSum;
        targetGrossRecovered = fifo.totalGrossRecovered;
        targetExpenseUsed = fifo.totalExpenseFromSurplus;
        targetRecovered = fifo.totalRecovered;
    } else {
        const chosen = recoveryBatchSelection === 'active'
            ? fifo.activeBatch
            : fifo.batches.find(b => b.id === recoveryBatchSelection) || fifo.activeBatch;
        if (chosen) {
            labelPrefix = `第 ${chosen.order} 次儲值（${chosen.date}）`;
            targetPaid = chosen.paid;
            targetGrossRecovered = chosen.grossRecovered;
            targetExpenseUsed = chosen.expenseUsed;
            targetRecovered = chosen.recovered;
        }
    }

    if (badge) badge.textContent = labelPrefix;

    const pending = targetPaid - targetRecovered;
    const ratePct = targetPaid > 0 ? (targetRecovered / targetPaid) * 100 : 0;
    const isBreakEven = targetPaid > 0 && pending <= 0;
    const recoverySub = targetExpenseUsed > 0
        ? `毛實收 $${Math.round(targetGrossRecovered).toLocaleString()} − 該館雜費 $${Math.round(targetExpenseUsed).toLocaleString()}`
        : `回收率 ${ratePct.toFixed(1)}%（尚未扣除雜費）`;

    cardsEl.innerHTML = `
        <div class="bg-slate-50 rounded-xl border border-slate-200 p-3.5">
            <p class="text-[11px] font-semibold text-slate-500">${escapeHtml(labelPrefix)}・儲值總金額</p>
            <p class="text-xl sm:text-2xl font-bold text-slate-900 mt-1">$${Math.round(targetPaid).toLocaleString()}</p>
            <p class="text-[11px] text-slate-400 mt-0.5">ahu付款本金</p>
        </div>
        <div class="bg-emerald-50/70 rounded-xl border border-emerald-200 p-3.5">
            <p class="text-[11px] font-semibold text-emerald-800">${escapeHtml(labelPrefix)}・淨回收總金額</p>
            <p class="text-xl sm:text-2xl font-bold mt-1 ${targetRecovered < 0 ? 'text-rose-600' : 'text-emerald-700'}">$${Math.round(targetRecovered).toLocaleString()}</p>
            <p class="text-[11px] text-emerald-700/90 mt-0.5">${escapeHtml(recoverySub)}</p>
        </div>
        <div class="${isBreakEven ? 'bg-emerald-50/70 border-emerald-200' : 'bg-amber-50/70 border-amber-200'} rounded-xl border p-3.5">
            <p class="text-[11px] font-semibold ${isBreakEven ? 'text-emerald-800' : 'text-amber-900'}">${isBreakEven ? '本館已回本・超收可用餘額' : '本館待回收餘額'}</p>
            <p class="text-xl sm:text-2xl font-bold mt-1 ${isBreakEven ? 'text-emerald-700' : 'text-amber-700'}">${isBreakEven ? '+$' : '$'}${Math.round(Math.abs(pending)).toLocaleString()}</p>
            <p class="text-[11px] ${isBreakEven ? 'text-emerald-700' : 'text-amber-800'} mt-0.5">${isBreakEven ? '可供本館雜費／球具支出' : '與其他球館分開獨立計算'}</p>
        </div>
    `;

    if (barEl) {
        barEl.style.width = `${Math.max(0, Math.min(100, ratePct))}%`;
        barEl.className = `h-full rounded-full transition-all duration-300 ${isBreakEven ? 'bg-emerald-500' : 'bg-amber-500'}`;
    }
    if (textEl) {
        textEl.textContent = targetExpenseUsed > 0
            ? `本館淨回收率 ${ratePct.toFixed(1)}%（實收 $${Math.round(targetGrossRecovered).toLocaleString()} − 雜費支出 $${Math.round(targetExpenseUsed).toLocaleString()}）`
            : `本館淨回收率 ${ratePct.toFixed(1)}%（雜費由超收金額支出，不扣儲值金餘額）`;
    }
    if (extraNoteEl) {
        extraNoteEl.textContent = fifo.batches.length > 0
            ? `本館儲值剩餘額度（僅扣場地費）：$${Math.round(fifo.totalRemaining).toLocaleString()}`
            : '請於下方新增本館第一筆儲值';
    }
}

function renderDepositsTab() {
    ensureSelectedDepositVenueValid();
    const known = getKnownLocations();
    const depVenueSel = document.getElementById('deposit-venue-select');
    if (depVenueSel) {
        depVenueSel.innerHTML = known.map(loc => `<option value="${escapeHtml(loc)}">${escapeHtml(loc)}</option>`).join('');
        depVenueSel.value = selectedDepositVenue;
    }

    const btnVenue = document.getElementById('deposit-scope-venue');
    const btnAll = document.getElementById('deposit-scope-all');
    if (btnVenue) {
        btnVenue.textContent = `僅顯示「${selectedDepositVenue}」`;
        btnVenue.className = depositTableScope === 'venue'
            ? 'px-2.5 py-1 text-[11px] font-bold rounded-md bg-white text-amber-800 shadow-sm transition whitespace-nowrap'
            : 'px-2.5 py-1 text-[11px] font-semibold rounded-md text-slate-600 hover:text-slate-900 transition whitespace-nowrap';
    }
    if (btnAll) {
        btnAll.className = depositTableScope === 'all'
            ? 'px-2.5 py-1 text-[11px] font-bold rounded-md bg-white text-amber-800 shadow-sm transition whitespace-nowrap'
            : 'px-2.5 py-1 text-[11px] font-semibold rounded-md text-slate-600 hover:text-slate-900 transition whitespace-nowrap';
    }

    renderVenueDepositCards();
    renderRecoveryTracker();
    renderDepositHistoryTable();
    updateNavBadges();
}

/* =========================================================
   團費計算頁中的儲值卡片更新（依當前場次球館）
   ========================================================= */
function toggleDepositDetails(forceOpen) {
    const panel = document.getElementById('deposit-details-panel');
    const arrow = document.getElementById('deposit-details-arrow');
    const toggleBtn = document.getElementById('deposit-details-toggle');
    if (!panel) return;
    const shouldOpen = (typeof forceOpen === 'boolean') ? forceOpen : panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !shouldOpen);
    if (arrow) arrow.textContent = shouldOpen ? '收合 ▲' : '詳細 ▼';
    if (toggleBtn) toggleBtn.setAttribute('aria-expanded', shouldOpen ? 'true' : 'false');
}

function renderDepositBalance(discountInfo) {
    const curVenue = discountInfo.venue || getCurrentCalcVenue();
    const fifo = discountInfo.fifo || computeVenueFifoBatches(curVenue);
    const ratioBadge = document.getElementById('deposit-ratio-badge');
    const infoEl = document.getElementById('active-deposit-info');
    const remLabel = document.getElementById('deposit-venue-balance-label');
    const remEl = document.getElementById('deposit-remaining-value');
    const barEl = document.getElementById('deposit-progress-bar');
    const usedEl = document.getElementById('deposit-used-summary');
    const totalEl = document.getElementById('deposit-total-summary');
    const helperEl = document.getElementById('deposit-helper-text');

    if (remLabel) {
        remLabel.textContent = `【${curVenue}】儲值剩餘總額（僅扣場地費）`;
    }

    if (ratioBadge) {
        if (discountInfo.active && discountInfo.batch) {
            const pct = (discountInfo.ratio * 100).toFixed(2);
            const fold = (discountInfo.ratio * 10).toFixed(2);
            ratioBadge.textContent = `${pct}% (約 ${fold} 折)`;
            ratioBadge.className = 'text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-emerald-100 text-emerald-700';
        } else if (fifo.batches.length === 0) {
            ratioBadge.textContent = '該館無儲值・原價';
            ratioBadge.className = 'text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-amber-100 text-amber-800';
        } else {
            ratioBadge.textContent = '未啟用折抵';
            ratioBadge.className = 'text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-slate-200 text-slate-600';
        }
    }

    if (infoEl) {
        if (getActiveState().noDepositForSession) {
            infoEl.innerHTML = `<span class="font-semibold text-amber-700">本次場次已勾選「不使用儲值金」，將以原價計算且不扣抵「${escapeHtml(curVenue)}」餘額。</span>`;
        } else if (!getActiveState().useDepositDiscount) {
            infoEl.innerHTML = `<span class="text-slate-500">已暫停使用儲值折抵，目前以「${escapeHtml(curVenue)}」牌價原價計算。</span>`;
        } else if (!fifo.activeBatch) {
            infoEl.innerHTML = `<span class="text-amber-700 font-semibold">「${escapeHtml(curVenue)}」目前尚無儲值紀錄，以牌價原價計算；可至「3. 儲值紀錄」新增。</span>`;
        } else {
            const b = fifo.activeBatch;
            infoEl.innerHTML = `
                <div class="font-bold text-slate-800">【${escapeHtml(curVenue)}】目前使用：#${b.order} ${escapeHtml(getPlanLabel(b.paid, b.bonus))}</div>
                <div class="text-[11px] text-slate-600 flex flex-wrap gap-x-3 gap-y-0.5">
                    <span>儲值日期：${escapeHtml(b.date)}</span>
                    <span>本批剩餘：<strong class="${b.remaining <= 0 ? 'text-rose-600' : 'text-emerald-700'}">$${Math.round(b.remaining).toLocaleString()}</strong></span>
                    ${b.note ? `<span>備註：${escapeHtml(b.note)}</span>` : ''}
                </div>
            `;
        }
    }

    if (remEl) {
        remEl.textContent = `$${Math.round(fifo.totalRemaining).toLocaleString()}`;
        remEl.className = `font-bold text-sm shrink-0 ${fifo.totalRemaining < 0 ? 'text-rose-600' : 'text-emerald-700'}`;
    }
    if (barEl) {
        const pct = fifo.totalCredit > 0 ? Math.max(0, Math.min(100, (fifo.totalRemaining / fifo.totalCredit) * 100)) : 0;
        barEl.style.width = `${pct}%`;
        barEl.className = `h-full rounded-full transition-all duration-300 ${fifo.totalRemaining < 0 ? 'bg-rose-500' : 'bg-emerald-500'}`;
    }
    if (usedEl) usedEl.textContent = `該館場地已扣 $${Math.round(fifo.totalUsed).toLocaleString()}`;
    if (totalEl) totalEl.textContent = `該館總額度 $${Math.round(fifo.totalCredit).toLocaleString()}`;
    if (helperEl) {
        helperEl.textContent = `僅計算「${curVenue}」之儲值批次（先進先出）；各球館餘額互不混用，雜費由超收金額支出。`;
    }
}

/* =========================================================
   核心計算與渲染（甘特圖、摘要卡、個人表、區間表）
   ========================================================= */
function computeIntervalCourtListPrice(tStart, tEnd, halfHourlyRates, courtCount, halfHourlyEnabled) {
    if (tEnd <= tStart) return 0;
    let total = 0;
    let cursor = tStart;
    while (cursor < tEnd) {
        const slotIdx = Math.min(47, Math.max(0, Math.floor(cursor / 30)));
        const slotBoundaryEnd = Math.min(tEnd, (slotIdx + 1) * 30);
        const mins = slotBoundaryEnd - cursor;
        if (mins <= 0) break;
        const isEnabled = !Array.isArray(halfHourlyEnabled) || halfHourlyEnabled[slotIdx] !== false;
        const halfHourRate = isEnabled ? (Number(halfHourlyRates[slotIdx]) || 0) : 0;
        total += (mins / 30) * halfHourRate * courtCount;
        cursor = slotBoundaryEnd;
    }
    return total;
}

function recalculateAndRender() {
    const st = getActiveState();
    const sessionStartMin = st.sessionStart * 60;
    const sessionEndMin = st.sessionEnd * 60;
    const discountInfo = getDiscountInfoForCurrentState();
    const feeBillingUnit = normalizeFeeBillingUnit(st.feeBillingUnit);
    const feeBillingUnitLabel = getFeeBillingUnitLabel(feeBillingUnit);

    const billingIntervals = [];
    if (sessionEndMin > sessionStartMin) {
        if (feeBillingUnit === 'full') {
            billingIntervals.push({ start: sessionStartMin, end: sessionEndMin });
        } else {
            const stepMin = feeBillingUnit === 'custom' ? 30 : Number(feeBillingUnit);
            for (let m = sessionStartMin; m < sessionEndMin; m += stepMin) {
                billingIntervals.push({ start: m, end: Math.min(sessionEndMin, m + stepMin) });
            }
        }
    }

    const validPlayers = (st.players || []).map(p => {
        const s = timeToMinutes(p.start);
        const e = timeToMinutes(p.end);
        const clippedStart = Math.max(sessionStartMin, Math.min(sessionEndMin, s));
        const clippedEnd = Math.max(sessionStartMin, Math.min(sessionEndMin, e));
        return {
            ...p,
            clippedStart,
            clippedEnd,
            durationMin: Math.max(0, clippedEnd - clippedStart),
            billedDurationMin: 0,
            rawCourtFee: 0,
            rawIdleFee: 0,
            rawExtraFee: 0
        };
    });

    const segments = [];
    let totalCourtListPrice = 0;
    let totalIdleListPrice = 0;

    for (const interval of billingIntervals) {
        const tStart = interval.start;
        const tEnd = interval.end;
        const duration = tEnd - tStart;
        if (duration <= 0) continue;

        const segCost = computeIntervalCourtListPrice(tStart, tEnd, st.halfHourlyRates, st.courtCount, st.halfHourlyEnabled);
        totalCourtListPrice += segCost;

        const presentPlayers = validPlayers.filter(p => p.durationMin > 0 && p.clippedStart < tEnd && p.clippedEnd > tStart);
        const count = presentPlayers.length;
        const perPerson = count > 0 ? segCost / count : 0;
        const perPersonAfterDiscount = perPerson * discountInfo.ratio;
        const discountAmount = perPerson - perPersonAfterDiscount;

        if (count > 0) {
            presentPlayers.forEach(p => {
                p.rawCourtFee += perPerson;
                p.billedDurationMin += duration;
            });
        } else {
            totalIdleListPrice += segCost;
        }

        segments.push({
            start: tStart,
            end: tEnd,
            duration,
            cost: segCost,
            count,
            perPerson,
            discountAmount,
            perPersonAfterDiscount,
            playerNames: presentPlayers.map(p => p.name || '未命名')
        });
    }

    const totalBilledMinutes = validPlayers.reduce((sum, p) => sum + p.billedDurationMin, 0);
    const activePlayerCount = validPlayers.length;

    validPlayers.forEach(p => {
        if (totalIdleListPrice > 0 && activePlayerCount > 0) {
            if (st.idleFeeMode === 'equal') p.rawIdleFee = totalIdleListPrice / activePlayerCount;
            else if (st.idleFeeMode === 'proportional' && totalBilledMinutes > 0) {
                p.rawIdleFee = totalIdleListPrice * (p.billedDurationMin / totalBilledMinutes);
            }
        }
        if (st.extraFee > 0 && activePlayerCount > 0 && st.extraFeeMode !== 'none') {
            if (st.extraFeeMode === 'equal') p.rawExtraFee = st.extraFee / activePlayerCount;
            else if (st.extraFeeMode === 'proportional' && totalBilledMinutes > 0) {
                p.rawExtraFee = st.extraFee * (p.billedDurationMin / totalBilledMinutes);
            }
        }
        const courtSubBefore = p.rawCourtFee + p.rawIdleFee;
        const courtSubAfter = courtSubBefore * discountInfo.ratio;
        p.rawBeforeDiscount = courtSubBefore + p.rawExtraFee;
        p.rawAfterDiscount = courtSubAfter + p.rawExtraFee;
        p.discountSaved = courtSubBefore - courtSubAfter;
        const calculatedFinal = applyRounding(p.rawAfterDiscount, st.roundingMode);
        p.calculatedFinal = calculatedFinal;
        p.isCustomFeeEdited = (feeBillingUnit === 'custom' && p.customFee !== null && p.customFee !== undefined);
        p.finalAmount = p.isCustomFeeEdited ? p.customFee : calculatedFinal;
    });

    const allocatedExtraFee = st.extraFeeMode === 'none' ? 0 : st.extraFee;
    const totalCourtDiscounted = totalCourtListPrice * discountInfo.ratio;
    const totalActualCost = totalCourtDiscounted + allocatedExtraFee;
    const totalCollected = validPlayers.reduce((sum, p) => sum + p.finalAmount, 0);
    const paidAmount = validPlayers.filter(p => p.paid).reduce((sum, p) => sum + p.finalAmount, 0);
    const unpaidAmount = totalCollected - paidAmount;
    const roundingDiff = totalCollected - totalActualCost;

    lastCalcResult = {
        sessionStartMin,
        sessionEndMin,
        feeBillingUnit,
        feeBillingUnitLabel,
        totalCourtListPrice,
        totalCourtDiscounted,
        totalIdleListPrice,
        allocatedExtraFee,
        totalActualCost,
        totalCollected,
        paidAmount,
        unpaidAmount,
        roundingDiff,
        discountInfo,
        players: validPlayers,
        segments
    };

    renderDepositBalance(discountInfo);
    renderExtraFeeStatus(lastCalcResult);
    renderSummaryCards(lastCalcResult);
    renderGanttChart(lastCalcResult);
    renderSummaryTable(lastCalcResult);
    renderBreakdownTable(lastCalcResult);
    renderQuickRecordSummary(lastCalcResult);
    renderExpenseSurplusPreview();
    renderExpensesTab();
    updateNavBadges();
}

function renderQuickRecordSummary(res) {
    const el = document.getElementById('quick-record-summary');
    if (!el || !res) return;
    const st = getActiveState();
    const loc = discountVenueLabel(res);
    const noDep = Boolean(st.noDepositForSession);
    el.textContent = noDep
        ? `【${loc}】本次不扣儲值金｜球友實收 $${Math.round(res.totalCollected).toLocaleString()}`
        : `【${loc}】將扣該館儲值 $${Math.round(res.totalCourtListPrice).toLocaleString()}｜實收 $${Math.round(res.totalCollected).toLocaleString()}`;
}

function discountVenueLabel(res) {
    return (res && res.discountInfo && res.discountInfo.venue) || getCurrentCalcVenue();
}

function renderExtraFeeStatus(res) {
    const st = getActiveState();
    const fee = Math.max(0, Number(st.extraFee) || 0);
    const shortcutEl = document.getElementById('calc-extra-fee-shortcut');
    if (shortcutEl) {
        if (fee <= 0) {
            shortcutEl.textContent = '本場額外雜費：$0（未設定）';
        } else {
            const modeShort = st.extraFeeMode === 'none'
                ? '不分攤'
                : (st.extraFeeMode === 'proportional' ? '依時數比例' : '全員均攤');
            const surplusNote = st.extraFeeFromDeposit ? '・超收支出' : '';
            shortcutEl.textContent = `本場額外雜費：$${Math.round(fee).toLocaleString()}（${modeShort}${surplusNote}）`;
        }
    }

    const infoEl = document.getElementById('extra-fee-deposit-info');
    if (!infoEl) return;

    const curVenue = discountVenueLabel(res);
    const fifo = (res && res.discountInfo && res.discountInfo.fifo) || computeVenueFifoBatches(curVenue);


    const curSurplus = Math.round(fifo.totalSurplusBalance);
    const curStatusText = curSurplus >= 0
        ? `【${escapeHtml(curVenue)}】目前超收可用餘額 <strong>+$${curSurplus.toLocaleString()}</strong>`
        : `【${escapeHtml(curVenue)}】目前尚無超收（待回收 <strong>$${Math.abs(curSurplus).toLocaleString()}</strong>）`;

    if (fee <= 0) {
        infoEl.innerHTML = `設定雜費金額後，可勾選由超收金額支出（不扣儲值金・無優惠折抵）。${curStatusText}。`;
        return;
    }
    if (st.extraFeeFromDeposit) {
        const afterSurplus = Math.round(fifo.totalSurplusBalance - fee);
        const afterText = afterSurplus >= 0
            ? `預計支出後該館剩餘超收 <strong>+$${afterSurplus.toLocaleString()}</strong>`
            : `<span class="font-bold text-amber-700">支出後該館尚缺 $${Math.abs(afterSurplus).toLocaleString()}（待後續補回）</span>`;
        const modeNote = st.extraFeeMode === 'none' ? '，且不計入球友分攤' : '，並依上方設定分攤給球友';
        infoEl.innerHTML = `將由<strong>超收金額支出 $${Math.round(fee).toLocaleString()}</strong>（<strong>不扣儲值金</strong>・無優惠折抵${modeNote}）。${afterText}。`;
    } else {
        const modeNote = st.extraFeeMode === 'none' ? '僅記帳、不計入球友分攤' : '依上方設定分攤給球友';
        infoEl.innerHTML = `本次雜費 <strong>$${Math.round(fee).toLocaleString()}</strong> <strong>不扣超收與儲值金</strong>（無優惠折抵，${modeNote}）。${curStatusText}。`;
    }
}

function renderExpenseSurplusPreview() {
    const el = document.getElementById('expense-surplus-preview');
    if (!el) return;
    const locSel = document.getElementById('expense-location');
    const selectedLoc = locSel ? String(locSel.value || '').trim() : '';

    if (!selectedLoc) {
        const summary = computeAllVenuesSummary();
        const bal = summary.allSurplusBalance;
        if (bal >= 0) {
            el.className = 'text-[10px] font-semibold text-emerald-700';
            el.textContent = `※ 公用雜費由全團總超收支出（不扣儲值金）｜全團總超收餘額：+$${Math.round(bal).toLocaleString()}`;
        } else {
            el.className = 'text-[10px] font-semibold text-amber-800';
            el.textContent = `※ 公用雜費由全團總超收支出（不扣儲值金）｜全團尚待回收：$${Math.round(Math.abs(bal)).toLocaleString()}`;
        }
    } else {
        const vf = computeVenueFifoBatches(selectedLoc);
        const bal = vf.totalSurplusBalance;
        if (bal >= 0) {
            el.className = 'text-[10px] font-semibold text-emerald-700';
            el.textContent = `※ 計入【${selectedLoc}】超收支出（不扣儲值金）｜該館超收餘額：+$${Math.round(bal).toLocaleString()}`;
        } else {
            el.className = 'text-[10px] font-semibold text-amber-800';
            el.textContent = `※ 計入【${selectedLoc}】超收支出（不扣儲值金）｜該館尚待回收：$${Math.round(Math.abs(bal)).toLocaleString()}`;
        }
    }
}

function toggleSummaryExtraCards(forceOpen) {
    const panel = document.getElementById('summary-extra-panel');
    const arrow = document.getElementById('summary-extra-arrow');
    const toggleBtn = document.getElementById('summary-extra-toggle');
    if (!panel) return;
    const shouldOpen = (typeof forceOpen === 'boolean') ? forceOpen : panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !shouldOpen);
    if (arrow) arrow.textContent = shouldOpen ? '收合 ▲' : '展開 ▼';
    if (toggleBtn) toggleBtn.setAttribute('aria-expanded', shouldOpen ? 'true' : 'false');
}

function renderSummaryCards(res) {
    const courtEl = document.getElementById('summary-court-card');
    const extraPanel = document.getElementById('summary-extra-panel');
    if (!courtEl || !extraPanel) return;

    const st = getActiveState();
    const curVenue = discountVenueLabel(res);
    const fifo = res.discountInfo.fifo || computeVenueFifoBatches(curVenue);
    const diffClass = res.roundingDiff < 0 ? 'text-rose-600' : (res.roundingDiff > 0 ? 'text-emerald-600' : 'text-slate-600');
    const diffSign = res.roundingDiff > 0 ? '+' : '';
    const extraSubText = st.extraFee <= 0
        ? '雜費 $0'
        : (st.extraFeeMode === 'none'
            ? `獨立雜費 $${Math.round(st.extraFee).toLocaleString()}（未分攤）`
            : `雜費 $${Math.round(st.extraFee).toLocaleString()}${st.extraFeeFromDeposit ? '・超收支出(無折抵)' : '・無折抵'}`);

    const courtLabel = res.discountInfo.active ? '場地實付成本' : '場地總費用';
    const courtValue = `$${Math.round(res.totalCourtDiscounted).toLocaleString()}`;
    const courtSub = res.discountInfo.active ? `牌價 $${Math.round(res.totalCourtListPrice).toLocaleString()}` : `${st.courtCount} 面場地`;

    courtEl.innerHTML = `
        <span class="w-2 h-6 bg-emerald-500 rounded-full shrink-0"></span>
        <div class="min-w-0">
            <div class="flex items-baseline gap-2 flex-wrap">
                <span class="text-xs font-semibold text-slate-500">${escapeHtml(courtLabel)}</span>
                <span class="text-xl sm:text-2xl font-extrabold text-slate-900">${escapeHtml(courtValue)}</span>
                <span class="text-[11px] font-medium text-slate-400">${escapeHtml(courtSub)}</span>
            </div>
        </div>
    `;

    const extraCards = [
        {
            label: '總成本 (含雜費)',
            value: `$${Math.round(res.totalActualCost).toLocaleString()}`,
            sub: extraSubText,
            color: 'text-slate-900'
        },
        {
            label: '個人實收加總',
            value: `$${Math.round(res.totalCollected).toLocaleString()}`,
            sub: `共 ${res.players.length} 位球友`,
            color: 'text-emerald-700'
        },
        {
            label: '已收金額',
            value: `$${Math.round(res.paidAmount).toLocaleString()}`,
            sub: `${res.players.filter(p => p.paid).length} 人已付`,
            color: 'text-emerald-600'
        },
        {
            label: '待收金額',
            value: `$${Math.round(res.unpaidAmount).toLocaleString()}`,
            sub: `${res.players.filter(p => !p.paid).length} 人未付`,
            color: res.unpaidAmount > 0 ? 'text-sky-600' : 'text-slate-500'
        },
        {
            label: '捨去/進位尾差',
            value: `${diffSign}$${Math.round(res.roundingDiff).toLocaleString()}`,
            sub: res.roundingDiff < 0 ? '團主小額吸收' : (res.roundingDiff > 0 ? '多收零頭' : '完全打平'),
            color: diffClass
        },
        {
            label: '該館剩餘儲值',
            value: `$${Math.round(fifo.totalRemaining).toLocaleString()}`,
            sub: `${curVenue}｜已扣 $${Math.round(fifo.totalUsed).toLocaleString()}`,
            color: fifo.totalRemaining < 0 ? 'text-rose-600' : 'text-emerald-700'
        }
    ];

    extraPanel.innerHTML = extraCards.map(c => `
        <div class="bg-white rounded-2xl border border-slate-200 p-3 sm:p-3.5 shadow-sm min-w-0">
            <p class="text-[11px] font-medium text-slate-500 truncate">${escapeHtml(c.label)}</p>
            <p class="text-base sm:text-xl font-bold mt-1 ${c.color} truncate">${escapeHtml(c.value)}</p>
            <p class="text-[10px] text-slate-400 mt-0.5 truncate" title="${escapeHtml(c.sub)}">${escapeHtml(c.sub)}</p>
        </div>
    `).join('');
}

function renderGanttChart(res) {
    renderTimelineRuler();
    const listEl = document.getElementById('players-list');
    const idleWrap = document.getElementById('timeline-idle-wrap');
    if (!res) return;

    const totalSpan = res.sessionEndMin - res.sessionStartMin;
    if (totalSpan <= 0) {
        if (idleWrap) {
            idleWrap.innerHTML = '';
            idleWrap.classList.add('hidden');
        }
        return;
    }

    if (listEl && typeof listEl.querySelector === 'function') {
        res.players.forEach(p => {
            const row = listEl.querySelector(`[data-player-row="${p.id}"]`);
            if (!row) return;

            const leftPct = ((p.clippedStart - res.sessionStartMin) / totalSpan) * 100;
            const widthPct = ((p.clippedEnd - p.clippedStart) / totalSpan) * 100;
            const isDraggingThis = Boolean(activeTimelineDrag && activeTimelineDrag.playerId === p.id);

            const bar = row.querySelector(`[data-player-bar="${p.id}"]`);
            if (bar) {
                bar.style.left = `min(${leftPct}%, calc(100% - 18px))`;
                bar.style.width = `${Math.max(widthPct, 1.5)}%`;
                bar.className = `timeline-bar absolute top-1 bottom-1 ${p.paid ? 'bg-emerald-600 is-paid' : 'bg-sky-500 is-unpaid'} rounded-md text-white shadow-sm flex items-stretch transition-colors${isDraggingThis ? ' is-dragging ring-2 ring-amber-300 z-10' : ''}`;
                bar.title = `${p.name || '未命名'}: ${p.start}-${p.end} ($${p.finalAmount.toLocaleString()}) ${p.paid ? '[已付]' : '[未付]'}｜雙擊恢復全程`;
            }

            const barLabel = row.querySelector(`[data-player-bar-label="${p.id}"]`);
            if (barLabel) {
                barLabel.textContent = widthPct >= 28
                    ? `${p.start}-${p.end} · $${p.finalAmount.toLocaleString()}`
                    : `$${p.finalAmount.toLocaleString()}`;
            }

            const startInp = row.querySelector(`[data-player-start-input="${p.id}"]`);
            if (startInp && startInp.value !== p.start) {
                startInp.value = p.start;
            }
            const endInp = row.querySelector(`[data-player-end-input="${p.id}"]`);
            if (endInp && endInp.value !== p.end) {
                endInp.value = p.end;
            }
            const durEl = row.querySelector(`[data-player-duration="${p.id}"]`);
            if (durEl) {
                durEl.textContent = formatDurationText(p.durationMin);
            }

            const mobFee = row.querySelector(`[data-player-mobile-fee="${p.id}"]`);
            if (mobFee) {
                mobFee.textContent = `$${p.finalAmount.toLocaleString()}`;
            }
            const customFeeInps = row.querySelectorAll(`[data-player-custom-fee-input="${p.id}"]`);
            if (customFeeInps.length > 0 && p.calculatedFinal !== undefined) {
                customFeeInps.forEach(inp => { inp.placeholder = String(p.calculatedFinal); });
            }

            const tip = row.querySelector(`[data-player-tooltip="${p.id}"]`);
            if (tip) {
                if (isDraggingThis) {
                    const hasDiffBilled = p.durationMin > 0 && p.billedDurationMin !== p.durationMin;
                    tip.textContent = hasDiffBilled
                        ? `${p.start} - ${p.end}（實打 ${formatDurationText(p.durationMin)}｜計費 ${res.feeBillingUnit === 'full' ? '全時段' : formatDurationText(p.billedDurationMin)}）· $${p.finalAmount.toLocaleString()}`
                        : `${p.start} - ${p.end}（${formatDurationText(p.durationMin)}）· $${p.finalAmount.toLocaleString()}`;
                    tip.classList.remove('hidden');
                } else {
                    tip.classList.add('hidden');
                }
            }

            const paidCls = p.paid ? 'bg-emerald-100 text-emerald-700 hover:bg-emerald-200' : 'bg-sky-100 text-sky-700 hover:bg-sky-200';
            const paidLabel = p.paid ? '已收' : '待收';
            row.querySelectorAll(`[data-player-paid-btn="${p.id}"]`).forEach(btn => {
                const isMob = btn.classList.contains('sm:hidden');
                btn.textContent = paidLabel;
                btn.className = isMob
                    ? `sm:hidden px-2 py-0.5 rounded-full text-[11px] font-bold transition shrink-0 ${paidCls}`
                    : `px-2 py-1 rounded-full text-[11px] font-bold transition shrink-0 ${paidCls}`;
            });
        });
    }

    if (idleWrap) {
        if (res.totalIdleListPrice > 0 && res.players.length > 0) {
            const idleBars = res.segments.filter(s => s.count === 0).map(s => {
                const leftPct = ((s.start - res.sessionStartMin) / totalSpan) * 100;
                const widthPct = (s.duration / totalSpan) * 100;
                return `
                    <div style="left:${leftPct}%; width:${widthPct}%"
                        class="absolute top-0.5 bottom-0.5 bg-amber-400 rounded text-amber-950 text-[10px] font-bold flex items-center justify-center overflow-hidden"
                        title="無人時段 ${minutesToTime(s.start)}-${minutesToTime(s.end)}: 牌價 $${Math.round(s.cost)}">
                        空轉
                    </div>
                `;
            }).join('');

            idleWrap.innerHTML = `
                <div class="flex flex-col sm:flex-row sm:items-center gap-1 sm:gap-0">
                    <div class="sm:w-52 shrink-0 sm:pr-2.5 text-[11px] font-semibold text-amber-700">無人時段空轉</div>
                    <div class="w-full sm:w-auto sm:flex-1 h-7 min-h-[1.75rem] shrink-0 bg-amber-50 rounded-lg relative overflow-hidden border border-amber-200/70">
                        ${idleBars}
                    </div>
                    <div class="hidden sm:block sm:w-20 shrink-0 pl-2 text-right text-[11px] font-semibold text-amber-700">$${Math.round(res.totalIdleListPrice).toLocaleString()}</div>
                </div>
            `;
            idleWrap.classList.remove('hidden');
        } else {
            idleWrap.innerHTML = '';
            idleWrap.classList.add('hidden');
        }
    }
}

function renderSummaryTable(res) {
    const tbody = document.getElementById('summary-table-body');
    if (!tbody) return;
    if (res.players.length === 0) {
        tbody.innerHTML = `<tr><td colspan="7" class="text-center py-8 text-slate-400">尚無球友資料</td></tr>`;
        return;
    }

    tbody.innerHTML = res.players.map(p => {
        const hasDiffBilled = p.durationMin > 0 && p.billedDurationMin !== p.durationMin;
        const billedTag = hasDiffBilled
            ? `<div class="text-[10px] text-emerald-600 font-semibold">計費 ${res.feeBillingUnit === 'full' ? '全時段' : formatDurationText(p.billedDurationMin)}</div>`
            : '';
        return `
        <tr class="hover:bg-slate-50 transition">
            <td class="px-3 py-2.5 font-bold text-slate-800">${escapeHtml(p.name || '未命名')}</td>
            <td class="px-3 py-2.5 font-mono text-xs text-slate-600">${p.start} - ${p.end}</td>
            <td class="px-3 py-2.5 text-right text-slate-600 text-xs">${formatDurationText(p.durationMin)}${billedTag}</td>
            <td class="px-3 py-2.5 text-right text-slate-500 text-xs">
                $${p.rawBeforeDiscount.toFixed(0)} → $${p.rawAfterDiscount.toFixed(1)}
            </td>
            <td class="px-3 py-2.5 text-right text-xs font-semibold ${p.discountSaved > 0 ? 'text-emerald-600' : 'text-slate-400'}">
                ${p.discountSaved > 0 ? `-$${p.discountSaved.toFixed(1)}` : '$0'}
            </td>
            <td class="px-3 py-2.5 text-right font-bold text-emerald-700 text-base">
                ${res.feeBillingUnit === 'custom' ? `
                    <div class="inline-flex items-center justify-end gap-1">
                        <span class="text-xs text-slate-400">$</span>
                        <input type="number" min="0" step="1"
                            aria-label="修改 ${escapeHtml(p.name || '未命名')} 收取金額"
                            placeholder="${p.calculatedFinal !== undefined ? p.calculatedFinal : p.finalAmount}"
                            value="${p.customFee !== null && p.customFee !== undefined ? p.customFee : ''}"
                            onfocus="this.select()"
                            onchange="updatePlayerCustomFee('${p.id}', this.value)"
                            class="w-20 rounded-lg border border-indigo-300 bg-white px-2 py-1 text-sm font-mono font-bold text-emerald-700 text-right outline-none focus:ring-2 focus:ring-indigo-500">
                        ${(p.customFee !== null && p.customFee !== undefined) ? `<button type="button" onclick="updatePlayerCustomFee('${p.id}', '')" title="恢復自動計算" class="text-xs text-slate-400 hover:text-rose-600 px-1 rounded hover:bg-rose-50 transition">↺</button>` : ''}
                    </div>
                ` : `$${p.finalAmount.toLocaleString()}`}
            </td>
            <td class="px-3 py-2.5 text-center">
                <button type="button" onclick="togglePaid('${p.id}')"
                    class="px-2.5 py-1 rounded-full text-xs font-bold transition ${p.paid ? 'bg-emerald-100 text-emerald-700 hover:bg-emerald-200' : 'bg-sky-100 text-sky-700 hover:bg-sky-200'}">
                    ${p.paid ? '已收 ✓' : '待收'}
                </button>
            </td>
        </tr>
    `;
    }).join('');
}

function toggleBreakdown() {
    const panel = document.getElementById('breakdown-panel');
    const arrow = document.getElementById('breakdown-arrow');
    if (!panel || !arrow) return;
    const isHidden = panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !isHidden);
    arrow.textContent = isHidden ? '收合明細 ▲' : '展開明細 ▼';
}

function renderBreakdownTable(res) {
    const unitBadge = document.getElementById('breakdown-unit-badge');
    if (unitBadge) {
        unitBadge.textContent = `依 ${res.feeBillingUnitLabel || '30分鐘'} 計算`;
    }
    const tbody = document.getElementById('breakdown-table-body');
    if (!tbody) return;
    tbody.innerHTML = res.segments.map(s => `
        <tr class="${s.count === 0 ? 'bg-amber-50/70' : 'hover:bg-slate-50'}">
            <td class="px-3 py-2 font-mono text-slate-700">${minutesToTime(s.start)} - ${minutesToTime(s.end)}</td>
            <td class="px-3 py-2 text-right text-slate-600">${s.duration}</td>
            <td class="px-3 py-2 text-right text-slate-700">$${s.cost.toFixed(1)}</td>
            <td class="px-3 py-2 text-center font-semibold ${s.count === 0 ? 'text-amber-700' : 'text-slate-700'}">${s.count}</td>
            <td class="px-3 py-2 text-right text-slate-500">${s.count > 0 ? '$' + s.perPerson.toFixed(1) : '-'}</td>
            <td class="px-3 py-2 text-right ${s.count > 0 && s.discountAmount > 0 ? 'text-emerald-600 font-semibold' : 'text-slate-400'}">${s.count > 0 ? (s.discountAmount > 0 ? '-$' + s.discountAmount.toFixed(1) : '$0') : '-'}</td>
            <td class="px-3 py-2 text-right font-bold text-emerald-700">${s.count > 0 ? '$' + s.perPersonAfterDiscount.toFixed(1) : '-'}</td>
            <td class="px-3 py-2 text-slate-600">${s.count > 0 ? escapeHtml(s.playerNames.join('、')) : '<span class="text-amber-700 font-medium">無人時段</span>'}</td>
        </tr>
    `).join('');
}

/* =========================================================
   一鍵複製 LINE 收款訊息
   ========================================================= */
function copyLineMessage() {
    if (!lastCalcResult) return;
    const st = getActiveState();
    const res = lastCalcResult;
    const startStr = minutesToTime(res.sessionStartMin);
    const endStr = minutesToTime(res.sessionEndMin);
    const dateStr = st.sessionDate || getTodayString();
    const locStr = String(st.location || '').trim();

    const lines = [
        '匹克球團費分攤明細',
        `📅 日期：${dateStr}`
    ];
    if (locStr) lines.push(`📍 地點：${locStr}`);
    lines.push(`⏰ 時間：${startStr} - ${endStr} (${st.courtCount}面場)`);
    lines.push('────────────────');

    res.players.forEach(p => {
        const name = p.name || '未命名';
        const durText = formatDurationText(p.durationMin);
        lines.push(`- ${name} (${durText})：$${p.finalAmount.toLocaleString()}`);
    });

    const msg = lines.join('\n');
    if (copyTextToClipboard(msg)) {
        showToast('已複製 LINE 收款訊息到剪貼簿！');
    } else {
        showToast('複製失敗，請重試');
    }
}

/* =========================================================
   分頁 2：紀錄與單獨雜費表單
   ========================================================= */
function renderExpenseLocationSelect() {
    const sel = document.getElementById('expense-location');
    if (!sel) return;
    const prev = sel.value;
    const known = getKnownLocations();
    sel.innerHTML = `<option value="">公用／不限球館（全團超收支出）</option>` +
        known.map(loc => `<option value="${escapeHtml(loc)}">${escapeHtml(loc)}</option>`).join('');
    sel.value = (prev && known.includes(prev)) ? prev : '';
    renderExpenseSurplusPreview();
}

function setExpensesVenueFilter(val) {
    expensesVenueFilter = val || 'all';
    renderExpensesTab();
}

function renderExpensesTab() {
    const summaryContainer = document.getElementById('expenses-summary-cards');
    const filterSel = document.getElementById('expenses-venue-filter');
    const countBadge = document.getElementById('expenses-history-count');
    const tbody = document.getElementById('expenses-table-body');
    const tfoot = document.getElementById('expenses-table-foot');

    const allExpenses = (state.history || []).filter(r => r && r.type === 'expense');
    const surplusDeductedTotal = allExpenses
        .filter(r => !r.noDeposit)
        .reduce((s, r) => s + Math.max(0, Number(r.courtFee) || 0), 0);
    const allRecordedTotal = allExpenses.reduce((s, r) => s + Math.max(0, Number(r.courtFee) || 0), 0);
    const surplusCount = allExpenses.filter(r => !r.noDeposit).length;

    if (countBadge) countBadge.textContent = allExpenses.length;

    const known = getKnownLocations();
    if (filterSel) {
        const prev = expensesVenueFilter;
        filterSel.innerHTML = `<option value="all">全部球館（含公用）</option>` +
            known.map(loc => `<option value="${escapeHtml(loc)}">${escapeHtml(loc)}</option>`).join('') +
            `<option value="__general__">公用雜費（未指定球館）</option>`;
        if (prev === 'all' || prev === '__general__' || known.includes(prev)) {
            filterSel.value = prev;
        } else {
            expensesVenueFilter = 'all';
            filterSel.value = 'all';
        }
    }

    if (summaryContainer) {
        const clubSummary = computeAllVenuesSummary();
        const bal = Math.round(clubSummary.allSurplusBalance);
        const curExtra = Math.round(Math.max(0, Number(state.extraFee) || 0));
        const curExtraMode = state.extraFeeMode === 'none'
            ? '不分攤（僅記帳）'
            : (state.extraFeeMode === 'proportional' ? '依時數比例分攤' : '全員均攤');
        const curExtraTitle = String(state.extraFeeName || '').trim() || (curExtra > 0 ? '團次額外雜費' : '尚未輸入品項');

        const cards = [
            {
                label: '已登錄雜費／球具支出',
                value: `$${Math.round(allRecordedTotal).toLocaleString()}`,
                sub: `共 ${allExpenses.length} 筆｜超收支出 ${surplusCount} 筆 ($${Math.round(surplusDeductedTotal).toLocaleString()})`,
                color: 'text-indigo-700'
            },
            {
                label: '全團目前超收可用餘額',
                value: bal >= 0 ? `+$${bal.toLocaleString()}` : `-$${Math.abs(bal).toLocaleString()}`,
                sub: bal >= 0 ? '可支應公用或各館雜費支出（不扣儲值金）' : `尚待回收本金 $${Math.abs(bal).toLocaleString()}`,
                color: bal >= 0 ? 'text-emerald-700' : 'text-amber-700'
            },
            {
                label: '目前「1. 團費計算」場次雜費',
                value: `$${curExtra.toLocaleString()}`,
                sub: `${curExtraTitle}｜${curExtraMode}`,
                color: curExtra > 0 ? 'text-indigo-700' : 'text-slate-500'
            }
        ];

        summaryContainer.innerHTML = cards.map(c => `
            <div class="bg-white rounded-2xl border border-slate-200 p-4 shadow-sm">
                <p class="text-[11px] font-medium text-slate-500">${escapeHtml(c.label)}</p>
                <p class="text-xl font-bold mt-1 ${c.color}">${escapeHtml(c.value)}</p>
                <p class="text-[10px] text-slate-400 mt-0.5 truncate" title="${escapeHtml(c.sub)}">${escapeHtml(c.sub)}</p>
            </div>
        `).join('');
    }

    if (!tbody) return;

    const filtered = [...allExpenses]
        .sort((a, b) => {
            const cmp = String(b.date || '').localeCompare(String(a.date || ''));
            if (cmp !== 0) return cmp;
            return (Number(b.createdAt) || 0) - (Number(a.createdAt) || 0);
        })
        .filter(rec => {
            const loc = String(rec.location || '').trim();
            if (expensesVenueFilter === '__general__') return !loc;
            if (expensesVenueFilter !== 'all') return loc === expensesVenueFilter;
            return true;
        });

    if (filtered.length === 0) {
        tbody.innerHTML = `<tr><td colspan="7" class="text-center py-8 text-slate-400">${allExpenses.length === 0 ? '目前尚無額外雜費紀錄，請於上方表單新增或隨團次結算寫入' : '此篩選條件下無雜費紀錄'}</td></tr>`;
        if (tfoot) tfoot.innerHTML = '';
        return;
    }

    let visibleTotal = 0;
    tbody.innerHTML = filtered.map(rec => {
        const loc = String(rec.location || '').trim();
        const amt = Math.round(Math.max(0, Number(rec.courtFee) || 0));
        visibleTotal += amt;
        const itemName = rec.itemName || rec.session || '球具雜費';
        const locBadge = loc
            ? `<span class="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-slate-100 text-slate-700">${escapeHtml(loc)}</span>`
            : `<span class="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-indigo-50 text-indigo-700 border border-indigo-200">公用／全團</span>`;
        const accountingBadge = !rec.noDeposit
            ? `<span class="px-2 py-0.5 rounded-full text-[10px] font-bold bg-indigo-100 text-indigo-700">超收金額支出</span>`
            : `<span class="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-slate-100 text-slate-600">僅記帳</span>`;
        return `
            <tr class="hover:bg-slate-50 transition">
                <td class="px-3 py-2.5 font-mono text-slate-700">${escapeHtml(rec.date)}</td>
                <td class="px-3 py-2.5">${locBadge}</td>
                <td class="px-3 py-2.5">
                    <span class="font-semibold text-indigo-800">${escapeHtml(itemName)}</span>
                    ${rec.note ? `<span class="text-[11px] text-slate-400 ml-1.5">(${escapeHtml(rec.note)})</span>` : ''}
                </td>
                <td class="px-3 py-2.5 text-slate-600">${rec.recorder ? escapeHtml(rec.recorder) : '<span class="text-slate-300">-</span>'}</td>
                <td class="px-3 py-2.5">${accountingBadge}</td>
                <td class="px-3 py-2.5 text-right font-bold text-indigo-700">-$${amt.toLocaleString()}</td>
                <td class="px-3 py-2.5 text-center">
                    <button type="button" onclick="deleteHistoryRecord('${rec.id}')" class="px-2 py-0.5 rounded text-[11px] font-semibold text-rose-600 hover:bg-rose-50 transition">刪除</button>
                </td>
            </tr>
        `;
    }).join('');

    if (tfoot) {
        tfoot.innerHTML = `
            <tr>
                <td colspan="5" class="px-3 py-2.5 text-right">篩選合計（${filtered.length} 筆）</td>
                <td class="px-3 py-2.5 text-right text-indigo-700 font-bold">-$${Math.round(visibleTotal).toLocaleString()}</td>
                <td></td>
            </tr>
        `;
    }
}

function setHistoryFilter(mode) {
    historyFilterMode = (mode === 'session' || mode === 'expense') ? mode : 'all';
    renderHistoryTable();
}

function setHistoryVenueFilter(val) {
    historyVenueFilter = val || 'all';
    renderHistoryTable();
}

function fillExpensePreset(label) {
    const nameInput = document.getElementById('expense-name');
    const amtInput = document.getElementById('expense-amount');
    if (nameInput) nameInput.value = label;
    if (amtInput) amtInput.focus();
}

function recordCurrentSession() {
    if (!lastCalcResult) return;
    const dateInput = document.getElementById('quick-record-date');
    const byInput = document.getElementById('quick-record-by');
    const noteInput = document.getElementById('quick-record-note');

    const dateStr = (dateInput && dateInput.value) || state.sessionDate || getTodayString();
    const recorderStr = (byInput && byInput.value.trim()) || getActiveRecorderName();
    let noteStr = (noteInput && noteInput.value.trim()) || '';
    const noDep = Boolean(state.noDepositForSession);
    if (noDep && !noteStr.includes(NO_DEPOSIT_NOTE_TAG)) {
        noteStr = noteStr ? `${noteStr} ${NO_DEPOSIT_NOTE_TAG}` : NO_DEPOSIT_NOTE_TAG;
    }
    const extraFeeVal = Math.round(Math.max(0, Number(state.extraFee) || 0));
    const shouldDeductExtraFromSurplus = extraFeeVal > 0 && Boolean(state.extraFeeFromDeposit);
    if (extraFeeVal > 0 && !shouldDeductExtraFromSurplus) {
        const extraInfoNote = `雜費$${extraFeeVal.toLocaleString()}(未扣超收/無折抵)`;
        noteStr = noteStr ? `${noteStr}｜${extraInfoNote}` : extraInfoNote;
    }
    if (recorderStr) saveRecorderPreference(recorderStr);

    const curVenue = getCurrentCalcVenue();
    if (curVenue && !getKnownLocations().includes(curVenue)) {
        state.customLocations = uniqueNonEmptyStrings([...(state.customLocations || []), curVenue]);
    }

    const batchLabel = (!noDep && lastCalcResult.discountInfo.active && lastCalcResult.discountInfo.batch)
        ? `${curVenue} #${lastCalcResult.discountInfo.batch.order} (${(lastCalcResult.discountInfo.ratio * 100).toFixed(1)}%)`
        : '';

    const listPrice = Math.round(lastCalcResult.totalCourtListPrice);
    const rec = {
        id: generateId('h'),
        type: 'session',
        itemName: '',
        date: dateStr,
        location: curVenue,
        session: `${minutesToTime(lastCalcResult.sessionStartMin)}-${minutesToTime(lastCalcResult.sessionEndMin)}`,
        courtCount: state.courtCount,
        note: noteStr,
        recorder: recorderStr,
        playerCount: lastCalcResult.players.length,
        courtFee: noDep ? 0 : listPrice,
        rawCourtCost: listPrice,
        collected: Math.round(lastCalcResult.totalCollected),
        noDeposit: noDep,
        discountBatchLabel: batchLabel,
        playersSnapshot: lastCalcResult.players.map(p => ({
            name: p.name || '未命名',
            start: p.start,
            end: p.end,
            durationMin: p.durationMin,
            finalAmount: p.finalAmount,
            paid: Boolean(p.paid)
        })),
        createdAt: Date.now()
    };

    recordRevision('紀錄打球前備份', `紀錄 ${dateStr} 團費前自動保留`, state, { dedupe: true });

    if (!Array.isArray(state.history)) state.history = [];
    state.history.push(rec);

    let extraRec = null;
    if (shouldDeductExtraFromSurplus) {
        const extraDateStr = state.extraFeeDate || dateStr;
        const extraNameStr = String(state.extraFeeName || '').trim() || '團次雜費 (球/水)';
        const modeLabel = state.extraFeeMode === 'none'
            ? '未列入球友分攤'
            : (state.extraFeeMode === 'proportional' ? '依時數分攤' : '全員均攤');
        extraRec = {
            id: generateId('e'),
            type: 'expense',
            itemName: extraNameStr,
            date: extraDateStr,
            location: curVenue,
            session: extraNameStr,
            courtCount: 0,
            note: `隨 ${dateStr} 團次紀錄（${modeLabel}・無優惠折抵）`,
            recorder: recorderStr,
            playerCount: 0,
            courtFee: extraFeeVal,
            rawCourtCost: extraFeeVal,
            collected: 0,
            noDeposit: false,
            discountBatchLabel: '超收金額支出（不扣儲值金・無折抵）',
            playersSnapshot: [],
            createdAt: Date.now() + 1
        };
        state.history.push(extraRec);
        state.extraFee = 0;
        state.extraFeeName = '';
        state.extraFeeFromDeposit = false;
    }

    const quickNoteEl = document.getElementById('quick-record-note');
    if (quickNoteEl) quickNoteEl.value = '';

    if (state.noDepositForSession) {
        state.noDepositForSession = false;
        const noDepEl = document.getElementById('no-deposit-session');
        const useDepEl = document.getElementById('use-deposit-discount');
        if (noDepEl) noDepEl.checked = false;
        if (useDepEl) useDepEl.disabled = false;
    }

    saveToStorage();
    syncControlsFromState();
    recalculateAndRender();
    renderHistoryTable();
    renderDepositsTab();
    renderLedgerTab();

    const revDesc = extraRec
        ? `${dateStr} ${rec.location} ${rec.session}｜${noDep ? '場地不使用儲值金' : `場地扣儲值 $${rec.courtFee.toLocaleString()}`} + 雜費超收支出 $${extraFeeVal.toLocaleString()}`
        : `${dateStr} ${rec.location} ${rec.session}｜${noDep ? '不使用儲值金' : `扣抵儲值 $${rec.courtFee.toLocaleString()}`}`;
    recordRevision('紀錄打球費用', revDesc, state, { force: true });

    if (extraRec) {
        showToast(`已紀錄「${curVenue}」團費，並將雜費 $${extraFeeVal.toLocaleString()} 列入超收支出`);
    } else {
        showToast(noDep
            ? `已紀錄 ${dateStr}「${curVenue}」團費（不使用儲值金，扣抵 $0）`
            : `已紀錄 ${dateStr}「${curVenue}」團費（扣抵儲值金 $${rec.courtFee.toLocaleString()}）`);
    }
}

function recordCurrentExtraFee() {
                const amount = Math.round(Math.max(0, Number(state.extraFee) || 0));
    if (amount <= 0) {
        showToast('請先輸入大於 0 的額外雜費金額');
        const feeEl = document.getElementById('extra-fee');
        if (feeEl) feeEl.focus();
        return;
    }

    const dateStr = state.extraFeeDate || getTodayString();
    const curVenue = getCurrentCalcVenue();
    const itemName = String(state.extraFeeName || '').trim() || '額外雜費 (球/水)';
    const fromSurplus = Boolean(state.extraFeeFromDeposit);
    const recorderStr = getActiveRecorderName();
    const modeLabel = state.extraFeeMode === 'none'
        ? '不分攤'
        : (state.extraFeeMode === 'proportional' ? '依時數分攤' : '全員均攤');

    const rec = {
        id: generateId('e'),
        type: 'expense',
        itemName,
        date: dateStr,
        location: curVenue,
        session: itemName,
        courtCount: 0,
        note: fromSurplus ? `${modeLabel}・由超收金額支出（不扣儲值金・無折抵）` : `${modeLabel}・僅記帳（未扣超收／儲值金）`,
        recorder: recorderStr,
        playerCount: 0,
        courtFee: amount,
        rawCourtCost: amount,
        collected: 0,
        noDeposit: !fromSurplus,
        discountBatchLabel: fromSurplus ? '超收金額支出（不扣儲值金・無折抵）' : '僅記帳（未扣超收／儲值金）',
        playersSnapshot: [],
        createdAt: Date.now()
    };

    recordRevision('紀錄雜費前備份', `單獨紀錄 ${dateStr} 雜費「${itemName}」前自動保留`, state, { dedupe: true });
    if (!Array.isArray(state.history)) state.history = [];
    state.history.push(rec);

    state.extraFee = 0;
    state.extraFeeName = '';
    state.extraFeeFromDeposit = false;

    saveToStorage();
    syncControlsFromState();
    recalculateAndRender();
    renderHistoryTable();
    renderDepositsTab();
    renderLedgerTab();
    recordRevision(
        '紀錄雜費/球具',
        `${dateStr} ${curVenue} ${itemName}｜${fromSurplus ? `超收金額支出 $${amount.toLocaleString()}（不扣儲值金）` : `僅記帳 $${amount.toLocaleString()}（未扣超收／儲值金）`}`,
        state,
        { force: true }
    );
    showToast(fromSurplus
        ? `已紀錄「${curVenue}」雜費「${itemName}」（超收支出 $${amount.toLocaleString()}）`
        : `已紀錄雜費「${itemName}」$${amount.toLocaleString()}（僅記帳）`);
}

function recordStandaloneExpense() {
                const dateInput = document.getElementById('expense-date');
    const locSel = document.getElementById('expense-location');
    const byInput = document.getElementById('expense-by');
    const nameInput = document.getElementById('expense-name');
    const amountInput = document.getElementById('expense-amount');
    const noteInput = document.getElementById('expense-note');

    const dateStr = (dateInput && dateInput.value) || getTodayString();
    const locStr = locSel ? String(locSel.value || '').trim() : '';
    const recorderStr = (byInput && byInput.value.trim()) || getActiveRecorderName();
    const itemName = (nameInput && nameInput.value.trim()) || '球具雜費';
    const amount = Math.round(Number(amountInput ? amountInput.value : 0) || 0);
    const noteStr = (noteInput && noteInput.value.trim()) || '';

    if (amount <= 0) {
        showToast('請輸入大於 0 的雜費支出金額');
        if (amountInput) amountInput.focus();
        return;
    }
    if (recorderStr) saveRecorderPreference(recorderStr);

    const rec = {
        id: generateId('e'),
        type: 'expense',
        itemName,
        date: dateStr,
        location: locStr,
        session: itemName,
        courtCount: 0,
        note: noteStr,
        recorder: recorderStr,
        playerCount: 0,
        courtFee: amount,
        rawCourtCost: amount,
        collected: 0,
        noDeposit: false,
        discountBatchLabel: '超收金額支出（不扣儲值金・無折抵）',
        playersSnapshot: [],
        createdAt: Date.now()
    };

    recordRevision('紀錄雜費前備份', `紀錄 ${dateStr} 雜費「${itemName}」前自動保留`, state, { dedupe: true });
    if (!Array.isArray(state.history)) state.history = [];
    state.history.push(rec);

    if (nameInput) nameInput.value = '';
    if (amountInput) amountInput.value = '';
    if (noteInput) noteInput.value = '';

    saveToStorage();
    recalculateAndRender();
    renderHistoryTable();
    renderDepositsTab();
    renderLedgerTab();
    const locTag = locStr || '公用／不限球館';
    recordRevision('紀錄雜費/球具', `${dateStr} [${locTag}] ${itemName}｜由超收金額支出 $${amount.toLocaleString()}`, state, { force: true });
    showToast(`已紀錄「${locTag}」雜費「${itemName}」（支出 $${amount.toLocaleString()}）`);
}

function toggleHistoryExpand(id) {
    if (expandedHistoryIds.has(id)) expandedHistoryIds.delete(id);
    else expandedHistoryIds.add(id);
    renderHistoryTable();
}

function deleteHistoryRecord(id) {
    const target = (state.history || []).find(r => r.id === id);
    const isExp = target && target.type === 'expense';
    const label = target ? (isExp ? `雜費「${target.itemName || target.session}」` : `${target.date} ${target.session}`) : '單筆紀錄';
    recordRevision('刪除紀錄前備份', `刪除 ${label} 前自動保留`, state, { dedupe: true });
    state.history = (state.history || []).filter(r => r.id !== id);
    expandedHistoryIds.delete(id);
    saveToStorage();
    recalculateAndRender();
    renderHistoryTable();
    renderDepositsTab();
    renderLedgerTab();
    recordRevision(isExp ? '刪除雜費紀錄' : '刪除打球紀錄', `已刪除 ${label}`, state, { force: true });
    showToast(isExp ? '已刪除該筆雜費（球具）紀錄' : '已刪除該筆打球紀錄');
}

function requestClearHistory() {
    if (!state.history || state.history.length === 0) return;
    pendingClearHistory = true;
    renderClearHistoryControls();
}

function cancelClearHistory() {
    pendingClearHistory = false;
    renderClearHistoryControls();
}

function confirmClearHistory() {
    recordRevision('清空紀錄前備份', '清空全部打球與雜費紀錄前自動保留', state, { dedupe: true });
    state.history = [];
    expandedHistoryIds.clear();
    pendingClearHistory = false;
    saveToStorage();
    recalculateAndRender();
    renderHistoryTable();
    renderDepositsTab();
    renderLedgerTab();
    recordRevision('清空紀錄', '已清空所有打球與雜費紀錄', state, { force: true });
    showToast('已清空所有紀錄');
}

function renderClearHistoryControls() {
    const wrap = document.getElementById('clear-history-wrap');
    if (!wrap) return;
    if (pendingClearHistory) {
        wrap.innerHTML = `
            <span class="text-[11px] font-semibold text-rose-600 mr-1">確定清空全部？</span>
            <button type="button" onclick="confirmClearHistory()" class="px-2 py-0.5 text-[11px] font-bold text-white bg-rose-600 hover:bg-rose-700 rounded transition">確定</button>
            <button type="button" onclick="cancelClearHistory()" class="px-2 py-0.5 text-[11px] font-semibold text-slate-600 bg-slate-100 hover:bg-slate-200 rounded transition">取消</button>
        `;
    } else {
        wrap.innerHTML = `<button type="button" onclick="requestClearHistory()" class="text-xs font-medium text-slate-400 hover:text-rose-600 transition">清空紀錄</button>`;
    }
}

function renderHistoryTable() {
    const tbody = document.getElementById('history-table-body');
    const countBadge = document.getElementById('history-count');
    const venueFilterEl = document.getElementById('history-venue-filter');
    const list = state.history || [];

    const known = getKnownLocations();
    if (venueFilterEl) {
        const prevFilter = historyVenueFilter;
        venueFilterEl.innerHTML = `<option value="all">全部球館</option>` +
            known.map(loc => `<option value="${escapeHtml(loc)}">${escapeHtml(loc)}</option>`).join('') +
            `<option value="__general__">公用雜費（未指定球館）</option>`;
        if (prevFilter === 'all' || prevFilter === '__general__' || known.includes(prevFilter)) {
            venueFilterEl.value = prevFilter;
        } else {
            historyVenueFilter = 'all';
            venueFilterEl.value = 'all';
        }
    }

    const sessionCount = list.filter(r => r.type !== 'expense').length;
    const expenseCount = list.filter(r => r.type === 'expense').length;
    if (countBadge) countBadge.textContent = list.length;

    const fAll = document.getElementById('hist-filter-all');
    const fSes = document.getElementById('hist-filter-session');
    const fExp = document.getElementById('hist-filter-expense');
    if (fAll) {
        fAll.textContent = `全部 (${list.length})`;
        fAll.className = historyFilterMode === 'all'
            ? 'px-2.5 py-1 text-[11px] font-bold rounded-full bg-slate-800 text-white transition'
            : 'px-2.5 py-1 text-[11px] font-semibold rounded-full bg-slate-100 hover:bg-slate-200 text-slate-600 transition';
    }
    if (fSes) {
        fSes.textContent = `打球費用 (${sessionCount})`;
        fSes.className = historyFilterMode === 'session'
            ? 'px-2.5 py-1 text-[11px] font-bold rounded-full bg-emerald-600 text-white transition'
            : 'px-2.5 py-1 text-[11px] font-semibold rounded-full bg-slate-100 hover:bg-slate-200 text-slate-600 transition';
    }
    if (fExp) {
        fExp.textContent = `雜費／球具 (${expenseCount})`;
        fExp.className = historyFilterMode === 'expense'
            ? 'px-2.5 py-1 text-[11px] font-bold rounded-full bg-indigo-600 text-white transition'
            : 'px-2.5 py-1 text-[11px] font-semibold rounded-full bg-slate-100 hover:bg-slate-200 text-slate-600 transition';
    }

    renderClearHistoryControls();
    renderExpenseSurplusPreview();
    renderExpensesTab();
    if (!tbody) return;

    if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="10" class="text-center py-8 text-slate-400">尚未有紀錄，請至「1. 團費計算」結算寫入或於上方新增紀錄</td></tr>`;
        return;
    }

    // 依各球館獨立追蹤剩餘儲值金與超收結餘
    const summary = computeAllVenuesSummary();
    const venueRunningBalance = {};
    const venuePaidSum = {};
    const venueRunningNetRecovered = {};

    known.forEach(loc => {
        const vf = summary.byVenue[loc];
        venueRunningBalance[loc] = vf ? vf.totalCredit : 0;
        venuePaidSum[loc] = vf ? vf.totalPaidSum : 0;
        venueRunningNetRecovered[loc] = 0;
    });
    let runningClubNetRecovered = 0;

    const chrono = [...list].sort((a, b) => {
        const cmp = String(a.date || '').localeCompare(String(b.date || ''));
        if (cmp !== 0) return cmp;
        return (Number(a.createdAt) || 0) - (Number(b.createdAt) || 0);
    });

    const enriched = chrono.map(rec => {
        const isExpense = rec.type === 'expense';
        const loc = String(rec.location || '').trim();
        const usedFee = (!isExpense && !rec.noDeposit) ? Math.max(0, Number(rec.courtFee) || 0) : 0;
        const surplusUsed = (isExpense && !rec.noDeposit) ? Math.max(0, Number(rec.courtFee) || 0) : 0;
        const collectedForRecovery = (!isExpense && !rec.noDeposit) ? Math.max(0, Number(rec.collected) || 0) : 0;

        if (loc) {
            if (venueRunningBalance[loc] === undefined) venueRunningBalance[loc] = 0;
            if (venueRunningNetRecovered[loc] === undefined) venueRunningNetRecovered[loc] = 0;
            if (venuePaidSum[loc] === undefined) venuePaidSum[loc] = 0;
            venueRunningBalance[loc] -= usedFee;
            venueRunningNetRecovered[loc] += (collectedForRecovery - surplusUsed);
        }
        runningClubNetRecovered += (collectedForRecovery - surplusUsed);

        return {
            ...rec,
            isExpense,
            loc,
            usedFee,
            surplusUsed,
            balanceAfter: loc ? venueRunningBalance[loc] : null,
            surplusAfter: loc
                ? (venueRunningNetRecovered[loc] - venuePaidSum[loc])
                : (runningClubNetRecovered - summary.allPaidSum)
        };
    });

    const visibleList = enriched.reverse().filter(rec => {
        if (historyFilterMode === 'session' && rec.isExpense) return false;
        if (historyFilterMode === 'expense' && !rec.isExpense) return false;
        if (historyVenueFilter === '__general__') return rec.loc === '';
        if (historyVenueFilter !== 'all') return rec.loc === historyVenueFilter;
        return true;
    });

    if (visibleList.length === 0) {
        tbody.innerHTML = `<tr><td colspan="10" class="text-center py-8 text-slate-400">符合篩選條件的紀錄為 0 筆</td></tr>`;
        return;
    }

    tbody.innerHTML = visibleList.map(rec => {
        const isExpanded = expandedHistoryIds.has(rec.id);
        const locBadgeHtml = rec.loc
            ? `<span class="inline-block text-[11px] font-semibold px-2 py-0.5 rounded-full bg-slate-100 text-slate-700">${escapeHtml(rec.loc)}</span>`
            : `<span class="inline-block text-[11px] font-semibold px-2 py-0.5 rounded-full bg-indigo-100 text-indigo-700">公用團務</span>`;

        const surplusCellHtml = rec.surplusAfter >= 0
            ? `<span class="text-emerald-700 font-bold">${rec.loc ? '' : '全團 '}超收 +$${Math.round(rec.surplusAfter).toLocaleString()}</span>`
            : `<span class="text-amber-700 font-semibold">${rec.loc ? '' : '全團 '}待回收 $${Math.round(Math.abs(rec.surplusAfter)).toLocaleString()}</span>`;

        if (rec.isExpense) {
            const itemTitle = rec.itemName || rec.session || '球具雜費';
            const mainRow = `
                <tr class="bg-indigo-50/60 hover:bg-indigo-100/60 transition">
                    <td class="px-3 py-2.5 font-mono text-slate-700">${escapeHtml(rec.date)}</td>
                    <td class="px-3 py-2.5">${locBadgeHtml}</td>
                    <td class="px-3 py-2.5 text-slate-700">
                        <span class="mr-1.5 inline-block text-[10px] font-bold bg-indigo-100 text-indigo-700 border border-indigo-200 px-1.5 py-0.5 rounded-full">雜費／球具</span>
                        <span class="font-semibold text-slate-900">${escapeHtml(itemTitle)}</span>
                        ${rec.noDeposit
                            ? `<span class="ml-1.5 inline-block text-[10px] font-bold bg-amber-100 text-amber-800 px-1.5 py-0.5 rounded-full">僅記帳</span>`
                            : `<span class="ml-1.5 inline-block text-[10px] font-bold bg-indigo-100 text-indigo-800 px-1.5 py-0.5 rounded-full">超收支出</span>`}
                        ${rec.note ? `<span class="text-slate-500 ml-1">・${escapeHtml(rec.note)}</span>` : ''}
                    </td>
                    <td class="px-3 py-2.5 text-slate-500">${escapeHtml(rec.recorder || '-')}</td>
                    <td class="px-3 py-2.5 text-center text-slate-400">-</td>
                    <td class="px-3 py-2.5 text-right font-semibold text-slate-400">$0</td>
                    <td class="px-3 py-2.5 text-right font-semibold ${rec.noDeposit ? 'text-slate-400' : 'text-rose-600'}">
                        ${rec.noDeposit ? `$${Math.round(rec.courtFee || 0).toLocaleString()} (僅記帳)` : `-$${Math.round(rec.surplusUsed).toLocaleString()}`}
                    </td>
                    <td class="px-3 py-2.5 text-right font-bold ${rec.balanceAfter === null ? 'text-slate-400' : (rec.balanceAfter < 0 ? 'text-rose-600' : 'text-emerald-700')}">
                        ${rec.balanceAfter === null ? '—' : `$${Math.round(rec.balanceAfter).toLocaleString()}`}
                    </td>
                    <td class="px-3 py-2.5 text-right">${surplusCellHtml}</td>
                    <td class="px-3 py-2.5 text-center">
                        <div class="inline-flex items-center gap-1">
                            <button type="button" onclick="toggleHistoryExpand('${rec.id}')" class="px-2 py-1 text-[11px] font-semibold rounded-lg bg-white hover:bg-indigo-50 border border-indigo-200 text-indigo-700 transition">
                                ${isExpanded ? '收合 ▲' : '詳情 ▼'}
                            </button>
                            <button type="button" onclick="deleteHistoryRecord('${rec.id}')" title="刪除此筆雜費紀錄" class="text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition p-1 rounded-lg">
                                <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16"></path></svg>
                            </button>
                        </div>
                    </td>
                </tr>
            `;
            if (!isExpanded) return mainRow;
            return mainRow + `
                <tr class="bg-indigo-50/70">
                    <td colspan="10" class="px-4 py-3 whitespace-normal">
                        <div class="flex flex-wrap items-center gap-x-4 gap-y-1.5 text-[11px] text-slate-600">
                            <span class="font-bold text-indigo-800">單獨雜費（球具）明細</span>
                            <span>歸屬：<strong class="text-slate-900">${escapeHtml(rec.loc || '公用團務')}</strong></span>
                            <span>品項：<strong class="text-slate-900">${escapeHtml(itemTitle)}</strong></span>
                            <span>實際金額：<strong class="text-slate-900">$${Math.round(rec.courtFee || 0).toLocaleString()}</strong></span>
                            <span>${rec.noDeposit
                                ? '狀態：<strong class="text-amber-700">僅記帳（未扣超收／儲值金）</strong>'
                                : `支出來源：<strong class="text-indigo-700">超收金額 -$${Math.round(rec.surplusUsed).toLocaleString()}</strong>（不扣儲值金・無優惠折抵）`}</span>
                            <span>記錄人員：${escapeHtml(rec.recorder || '-')}</span>
                            ${rec.note ? `<span>備註：${escapeHtml(rec.note)}</span>` : ''}
                        </div>
                    </td>
                </tr>
            `;
        }

        const snapCount = Array.isArray(rec.playersSnapshot) ? rec.playersSnapshot.length : 0;
        const editLogs = Array.isArray(rec.editLogs) ? rec.editLogs : [];
        const hasEdits = editLogs.length > 0;
        const mainRow = `
            <tr class="hover:bg-slate-50 transition">
                <td class="px-3 py-2.5 font-mono text-slate-700">${escapeHtml(rec.date)}</td>
                <td class="px-3 py-2.5">${locBadgeHtml}</td>
                <td class="px-3 py-2.5 text-slate-600">
                    <span class="font-mono text-slate-700 font-semibold">${escapeHtml(rec.session || '')}</span>
                    ${rec.noDeposit ? `<span class="ml-1.5 inline-block text-[10px] font-bold bg-amber-100 text-amber-800 px-1.5 py-0.5 rounded-full">不使用儲值金</span>` : ''}
                    ${rec.note ? `<span class="text-slate-400 ml-1">・${escapeHtml(rec.note)}</span>` : ''}
                </td>
                <td class="px-3 py-2.5 text-slate-500">
                    <div class="inline-flex items-center gap-1 flex-wrap">
                        <span>${escapeHtml(rec.recorder || '-')}</span>
                        ${hasEdits ? `<span class="inline-flex items-center px-1.5 py-0.5 text-[10px] font-bold rounded bg-amber-100 text-amber-800 border border-amber-300" title="此筆紀錄明細曾修改">修</span>` : ''}
                    </div>
                    ${hasEdits ? `
                        <select onchange="handleHistoryEditLogSelect(this)" aria-label="查看修改內容" class="mt-1 block w-full min-w-[120px] max-w-[170px] rounded-md border border-amber-200 bg-amber-50/70 px-1.5 py-0.5 text-[10px] font-medium text-amber-900 outline-none focus:ring-1 focus:ring-amber-400">
                            <option value="">修改內容 (${editLogs.length})</option>
                            ${editLogs.slice().reverse().map(log => `<option value="${escapeHtml(log.summary)}">${escapeHtml(log.summary)}</option>`).join('')}
                        </select>
                    ` : ''}
                </td>
                <td class="px-3 py-2.5 text-center text-slate-600">${rec.playerCount || 0}</td>
                <td class="px-3 py-2.5 text-right font-semibold ${rec.noDeposit ? 'text-slate-400' : 'text-rose-600'}">
                    ${rec.noDeposit ? '$0' : '-$' + Math.round(rec.usedFee).toLocaleString()}
                </td>
                <td class="px-3 py-2.5 text-right font-semibold text-slate-700">$${Math.round(rec.collected || 0).toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right font-bold ${rec.balanceAfter < 0 ? 'text-rose-600' : 'text-emerald-700'}">$${Math.round(rec.balanceAfter || 0).toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right">${surplusCellHtml}</td>
                <td class="px-3 py-2.5 text-center">
                    <div class="inline-flex items-center gap-1">
                        <button type="button" onclick="toggleHistoryExpand('${rec.id}')" class="px-2 py-1 text-[11px] font-semibold rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 transition">
                            ${isExpanded ? '收合 ▲' : `明細(${snapCount}) ▼`}
                        </button>
                        <button type="button" onclick="deleteHistoryRecord('${rec.id}')" title="刪除此筆紀錄" class="text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition p-1 rounded-lg">
                            <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16"></path></svg>
                        </button>
                    </div>
                </td>
            </tr>
        `;
        if (!isExpanded) return mainRow;

        const detailHtml = snapCount > 0
            ? `<div class="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-2">
                ${rec.playersSnapshot.map((p, idx) => `
                    <div class="bg-white border border-slate-200 rounded-lg px-2.5 py-2 flex flex-col gap-1.5 text-[11px]">
                        <div class="flex items-center justify-between gap-2">
                            <div class="font-bold text-slate-800 truncate">${escapeHtml(p.name)}</div>
                            <div class="flex items-center gap-1.5 shrink-0">
                                <div class="inline-flex items-center gap-0.5">
                                    <span class="text-slate-400 font-mono">$</span>
                                    <input type="number" min="0" step="1"
                                        data-history-snap-amount="${rec.id}-${idx}"
                                        aria-label="修改 ${escapeHtml(p.name || '未命名')} 實收金額"
                                        value="${Math.round(Number(p.finalAmount) || 0)}"
                                        onfocus="this.select()"
                                        onchange="updateHistorySnapshotAmount('${rec.id}', ${idx}, this.value)"
                                        class="w-16 rounded-md border border-slate-300 bg-white px-1.5 py-0.5 text-xs font-mono font-bold text-emerald-700 text-right outline-none focus:ring-2 focus:ring-emerald-500">
                                </div>
                                <button type="button"
                                    data-history-snap-paid="${rec.id}-${idx}"
                                    onclick="toggleHistorySnapshotPaid('${rec.id}', ${idx})"
                                    class="px-2 py-0.5 rounded-full text-[10px] font-bold transition ${p.paid ? 'bg-emerald-100 text-emerald-700 hover:bg-emerald-200' : 'bg-sky-100 text-sky-700 hover:bg-sky-200'}">
                                    ${p.paid ? '已收' : '待收'}
                                </button>
                            </div>
                        </div>
                        <div class="flex items-center justify-between gap-1 text-[10px] text-slate-500">
                            <div class="inline-flex items-center gap-0.5">
                                <input type="text" inputmode="numeric" maxlength="5"
                                    data-history-snap-start="${rec.id}-${idx}"
                                    aria-label="修改 ${escapeHtml(p.name || '未命名')} 進場時間"
                                    value="${escapeHtml(p.start || '')}"
                                    onfocus="this.select()"
                                    onchange="updateHistorySnapshotTime('${rec.id}', ${idx}, 'start', this.value)"
                                    class="w-[46px] rounded border border-slate-300 bg-white px-1 py-0.5 font-mono text-center text-slate-700 outline-none focus:ring-1 focus:ring-emerald-500">
                                <span>-</span>
                                <input type="text" inputmode="numeric" maxlength="5"
                                    data-history-snap-end="${rec.id}-${idx}"
                                    aria-label="修改 ${escapeHtml(p.name || '未命名')} 離場時間"
                                    value="${escapeHtml(p.end || '')}"
                                    onfocus="this.select()"
                                    onchange="updateHistorySnapshotTime('${rec.id}', ${idx}, 'end', this.value)"
                                    class="w-[46px] rounded border border-slate-300 bg-white px-1 py-0.5 font-mono text-center text-slate-700 outline-none focus:ring-1 focus:ring-emerald-500">
                            </div>
                            <span class="font-mono whitespace-nowrap">${formatDurationText(p.durationMin || 0)}</span>
                        </div>
                    </div>
                `).join('')}
            </div>`
            : `<p class="text-[11px] text-slate-400">此筆紀錄無個人明細快照。</p>`;

        return mainRow + `
            <tr class="bg-slate-50/70">
                <td colspan="10" class="px-4 py-3 whitespace-normal space-y-2">
                    <div class="flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
                        <div class="flex flex-wrap items-center gap-2">
                            <span class="font-bold text-slate-700">個人明細快照（可單獨修改金額、時間、收款狀態與備註）</span>
                            <span>球館：${escapeHtml(rec.loc)}</span>
                            <span>場地數：${rec.courtCount || 1} 面</span>
                            ${rec.discountBatchLabel ? `<span>套用儲值：${escapeHtml(rec.discountBatchLabel)}</span>` : ''}
                            ${rec.noDeposit ? `<span class="text-amber-700 font-semibold">本場次未扣抵儲值金（亦不計入儲值回收）</span>` : ''}
                        </div>
                        <div class="flex items-center gap-1.5">
                            <span class="text-slate-500 whitespace-nowrap">備註：</span>
                            <input type="text"
                                data-history-rec-note="${rec.id}"
                                value="${escapeHtml(rec.note || '')}"
                                placeholder="輸入備註..."
                                onchange="updateHistoryRecordNote('${rec.id}', this.value)"
                                class="w-40 sm:w-56 rounded-md border border-slate-300 bg-white px-2 py-0.5 text-[11px] text-slate-700 outline-none focus:ring-2 focus:ring-emerald-500">
                        </div>
                    </div>
                    ${detailHtml}
                </td>
            </tr>
        `;
    }).join('');
}

function handleHistoryEditLogSelect(sel) {
    if (!sel) return;
    const val = String(sel.value || '').trim();
    if (val) {
        showToast(`修改紀錄：${val}`);
    }
}

function updateHistorySnapshotAmount(recId, playerIdx, newVal) {
    const rec = (state.history || []).find(r => r.id === recId);
    if (!rec || !Array.isArray(rec.playersSnapshot)) return;
    const p = rec.playersSnapshot[playerIdx];
    if (!p) return;

    const parsed = Number(newVal);
    if (!Number.isFinite(parsed) || parsed < 0) {
        showToast('請輸入有效的非負金額');
        renderHistoryTable();
        return;
    }
    const nextAmount = Math.round(parsed);
    const prevAmount = Math.round(Number(p.finalAmount) || 0);
    if (nextAmount === prevAmount) return;

    recordRevision('修改紀錄明細前備份', `${rec.date} ${p.name || '未命名'} 修改前自動保留`, state, { dedupe: true });
    p.finalAmount = nextAmount;
    rec.collected = rec.playersSnapshot.reduce((sum, item) => sum + Math.max(0, Number(item.finalAmount) || 0), 0);

    if (!Array.isArray(rec.editLogs)) rec.editLogs = [];
    rec.editLogs.push({
        at: Date.now(),
        summary: `${formatDateTimeLabel(Date.now())} ${p.name || '未命名'} 金額 $${prevAmount}→$${nextAmount}`
    });

    saveToStorage();
    renderHistoryTable();
    recalculateAndRender();
    renderDepositsTab();
    renderLedgerTab();
    showToast(`已更新 ${p.name || '未命名'} 金額為 $${nextAmount.toLocaleString()}`);
}

function toggleHistorySnapshotPaid(recId, playerIdx) {
    const rec = (state.history || []).find(r => r.id === recId);
    if (!rec || !Array.isArray(rec.playersSnapshot)) return;
    const p = rec.playersSnapshot[playerIdx];
    if (!p) return;

    recordRevision('修改紀錄明細前備份', `${rec.date} ${p.name || '未命名'} 狀態變更前自動保留`, state, { dedupe: true });
    const prevPaid = Boolean(p.paid);
    p.paid = !prevPaid;

    if (!Array.isArray(rec.editLogs)) rec.editLogs = [];
    rec.editLogs.push({
        at: Date.now(),
        summary: `${formatDateTimeLabel(Date.now())} ${p.name || '未命名'} 狀態 ${prevPaid ? '已收' : '待收'}→${p.paid ? '已收' : '待收'}`
    });

    saveToStorage();
    renderHistoryTable();
    showToast(`已將 ${p.name || '未命名'} 標記為${p.paid ? '已收' : '待收'}`);
}

function updateHistorySnapshotTime(recId, playerIdx, field, rawVal) {
    const rec = (state.history || []).find(r => r.id === recId);
    if (!rec || !Array.isArray(rec.playersSnapshot)) return;
    const p = rec.playersSnapshot[playerIdx];
    if (!p) return;

    const parsedMin = parseFlexibleTimeInput(rawVal);
    if (parsedMin === null) {
        showToast('時間格式請輸入 HH:MM（例如 18:30 或 1830）');
        renderHistoryTable();
        return;
    }
    const nextStr = minutesToTime(parsedMin);
    const prevStr = String(p[field] || '');
    if (nextStr === prevStr) return;

    recordRevision('修改紀錄明細前備份', `${rec.date} ${p.name || '未命名'} 時間修改前自動保留`, state, { dedupe: true });
    p[field] = nextStr;
    const sMin = timeToMinutes(p.start);
    const eMin = timeToMinutes(p.end);
    if (eMin < sMin) {
        if (field === 'start') p.end = nextStr;
        else p.start = nextStr;
    }
    p.durationMin = Math.max(0, timeToMinutes(p.end) - timeToMinutes(p.start));

    if (!Array.isArray(rec.editLogs)) rec.editLogs = [];
    rec.editLogs.push({
        at: Date.now(),
        summary: `${formatDateTimeLabel(Date.now())} ${p.name || '未命名'} ${field === 'start' ? '進場' : '離場'} ${prevStr}→${p[field]}`
    });

    saveToStorage();
    renderHistoryTable();
    showToast(`已更新 ${p.name || '未命名'} ${field === 'start' ? '進場' : '離場'}時間為 ${p[field]}`);
}

function updateHistoryRecordNote(recId, rawNote) {
    const rec = (state.history || []).find(r => r.id === recId);
    if (!rec) return;
    const nextNote = String(rawNote || '').trim();
    const prevNote = String(rec.note || '').trim();
    if (nextNote === prevNote) return;

    recordRevision('修改紀錄備註前備份', `${rec.date} 備註修改前自動保留`, state, { dedupe: true });
    rec.note = nextNote;

    if (!Array.isArray(rec.editLogs)) rec.editLogs = [];
    rec.editLogs.push({
        at: Date.now(),
        summary: `${formatDateTimeLabel(Date.now())} 備註「${prevNote || '無'}」→「${nextNote || '無'}」`
    });

    saveToStorage();
    renderHistoryTable();
    showToast('已更新紀錄備註');
}

/* =========================================================
   歷次儲值紀錄管理（分球館獨立處理）
   ========================================================= */
function applyDepositPlan(planKey) {
    if (planKey === 'custom') return;
    const [paid, bonus] = planKey.split('_').map(Number);
    document.getElementById('deposit-add-paid').value = paid;
    document.getElementById('deposit-add-bonus').value = bonus;
}

function syncPlanSelect() {
    const p = Number(document.getElementById('deposit-add-paid').value) || 0;
    const b = Number(document.getElementById('deposit-add-bonus').value) || 0;
    const key = `${p}_${b}`;
    const sel = document.getElementById('deposit-add-plan');
    if (sel) sel.value = ['5000_600', '10000_1500', '30000_6000'].includes(key) ? key : 'custom';
}

function addDepositRecord() {
    const venueSel = document.getElementById('deposit-venue-select');
    const venue = (venueSel && venueSel.value.trim()) || ensureSelectedDepositVenueValid();
    const dateStr = document.getElementById('deposit-date').value || getTodayString();
    const paid = Math.max(0, Number(document.getElementById('deposit-add-paid').value) || 0);
    const bonus = Math.max(0, Number(document.getElementById('deposit-add-bonus').value) || 0);
    const noteInput = document.getElementById('deposit-add-note');
    const note = (noteInput.value || '').trim();

    if (paid === 0 && bonus === 0) {
        showToast('請輸入實付金額或贈送金額');
        return;
    }

    selectedDepositVenue = venue;
    recordRevision('新增儲值前備份', `新增 ${venue} ${dateStr} 儲值前自動保留`, state, { dedupe: true });
    if (!Array.isArray(state.deposits)) state.deposits = [];
    state.deposits.push({
        id: generateId('d'),
        date: dateStr,
        location: venue,
        paid,
        bonus,
        note,
        createdAt: Date.now()
    });

    noteInput.value = '';
    saveToStorage();
    recalculateAndRender();
    renderDepositsTab();
    renderHistoryTable();
    renderLedgerTab();
    recordRevision('新增儲值', `[${venue}] ${dateStr} 實付 $${paid.toLocaleString()} + 贈送 $${bonus.toLocaleString()}`, state, { force: true });
    showToast(`已新增【${venue}】${dateStr} 儲值（入帳 $${(paid + bonus).toLocaleString()}）`);
}

function changeDepositVenue(id, newVenue) {
    const target = (state.deposits || []).find(d => d.id === id);
    if (!target || !newVenue || target.location === newVenue) return;
    const oldVenue = target.location || DEFAULT_LOCATIONS[0];
    recordRevision('調整儲值球館前備份', `變更儲值歸屬球館前自動保留`, state, { dedupe: true });
    target.location = newVenue;
    saveToStorage();
    recalculateAndRender();
    renderDepositsTab();
    renderHistoryTable();
    renderLedgerTab();
    recordRevision('調整儲值球館', `將 ${target.date} 儲值由「${oldVenue}」移至「${newVenue}」`, state, { force: true });
    showToast(`已將該筆儲值調整至「${newVenue}」`);
}

function deleteDepositRecord(id) {
    const target = (state.deposits || []).find(d => d.id === id);
    const locTag = target ? (target.location || '') : '';
    recordRevision('刪除儲值前備份', `刪除「${locTag}」儲值紀錄前自動保留`, state, { dedupe: true });
    state.deposits = (state.deposits || []).filter(d => d.id !== id);
    saveToStorage();
    recalculateAndRender();
    renderDepositsTab();
    renderHistoryTable();
    renderLedgerTab();
    recordRevision('刪除儲值', `已刪除「${locTag}」一筆儲值紀錄`, state, { force: true });
    showToast('已刪除該筆儲值紀錄');
}

function requestClearDeposits() {
    const curVenue = ensureSelectedDepositVenueValid();
    const hasTarget = depositTableScope === 'all'
        ? (state.deposits && state.deposits.length > 0)
        : (state.deposits || []).some(d => String(d.location || '').trim() === curVenue);
    if (!hasTarget) return;
    pendingClearDeposits = true;
    renderClearDepositsControls();
}

function cancelClearDeposits() {
    pendingClearDeposits = false;
    renderClearDepositsControls();
}

function confirmClearDeposits() {
    const curVenue = ensureSelectedDepositVenueValid();
    if (depositTableScope === 'all') {
        recordRevision('清空全部儲值前備份', '清空全部球館儲值紀錄前自動保留', state, { dedupe: true });
        state.deposits = [];
        pendingClearDeposits = false;
        saveToStorage();
        recalculateAndRender();
        renderDepositsTab();
        renderHistoryTable();
        renderLedgerTab();
        recordRevision('清空全部儲值', '已清空全部球館歷次儲值紀錄', state, { force: true });
        showToast('已清空全部球館儲值紀錄');
    } else {
        recordRevision('清空本館儲值前備份', `清空「${curVenue}」儲值紀錄前自動保留`, state, { dedupe: true });
        state.deposits = (state.deposits || []).filter(d => String(d.location || '').trim() !== curVenue);
        pendingClearDeposits = false;
        saveToStorage();
        recalculateAndRender();
        renderDepositsTab();
        renderHistoryTable();
        renderLedgerTab();
        recordRevision('清空本館儲值', `已清空「${curVenue}」歷次儲值紀錄`, state, { force: true });
        showToast(`已清空「${curVenue}」儲值紀錄`);
    }
}

function renderClearDepositsControls() {
    const wrap = document.getElementById('clear-deposits-wrap');
    if (!wrap) return;
    const curVenue = ensureSelectedDepositVenueValid();
    const targetLabel = depositTableScope === 'all' ? '全部儲值' : `「${curVenue}」儲值`;
    if (pendingClearDeposits) {
        wrap.innerHTML = `
            <span class="text-[11px] font-semibold text-rose-600 mr-1">確定清空${escapeHtml(targetLabel)}？</span>
            <button type="button" onclick="confirmClearDeposits()" class="px-2 py-0.5 text-[11px] font-bold text-white bg-rose-600 hover:bg-rose-700 rounded transition">確定</button>
            <button type="button" onclick="cancelClearDeposits()" class="px-2 py-0.5 text-[11px] font-semibold text-slate-600 bg-slate-100 hover:bg-slate-200 rounded transition">取消</button>
        `;
    } else {
        wrap.innerHTML = `<button type="button" onclick="requestClearDeposits()" class="text-xs font-medium text-slate-400 hover:text-rose-600 transition">清空${escapeHtml(depositTableScope === 'all' ? '全部' : '本館')}儲值</button>`;
    }
}

function renderDepositHistoryTable() {
    const tbody = document.getElementById('deposit-history-table-body');
    const tfoot = document.getElementById('deposit-history-table-foot');
    const countBadge = document.getElementById('deposit-history-count');
    const curVenue = ensureSelectedDepositVenueValid();
    const summary = computeAllVenuesSummary();
    const known = summary.venues;

    let batchesToShow = [];
    if (depositTableScope === 'all') {
        known.forEach(loc => {
            const vf = summary.byVenue[loc];
            if (vf && vf.batches) batchesToShow.push(...vf.batches);
        });
        batchesToShow.sort((a, b) => {
            const cmp = String(a.date || '').localeCompare(String(b.date || ''));
            if (cmp !== 0) return cmp;
            return (Number(a.createdAt) || 0) - (Number(b.createdAt) || 0);
        });
    } else {
        const vf = summary.byVenue[curVenue];
        batchesToShow = vf ? vf.batches : [];
    }

    if (countBadge) countBadge.textContent = batchesToShow.length;
    renderClearDepositsControls();
    if (!tbody || !tfoot) return;

    if (batchesToShow.length === 0) {
        const msg = depositTableScope === 'all'
            ? '尚未有任何球館的儲值紀錄，請於上方選擇球館後新增儲值批次'
            : `「${curVenue}」尚無儲值紀錄，請於上方表單新增本館儲值批次`;
        tbody.innerHTML = `<tr><td colspan="12" class="text-center py-8 text-slate-400">${escapeHtml(msg)}</td></tr>`;
        tfoot.innerHTML = '';
        return;
    }

    tbody.innerHTML = batchesToShow.map(b => {
        const statusBadge = b.status === 'active'
            ? `<span class="text-[10px] font-bold bg-emerald-100 text-emerald-700 px-2 py-0.5 rounded-full">折抵中</span>`
            : (b.status === 'depleted'
                ? `<span class="text-[10px] font-bold bg-slate-200 text-slate-600 px-2 py-0.5 rounded-full">已用完</span>`
                : `<span class="text-[10px] font-bold bg-amber-100 text-amber-800 px-2 py-0.5 rounded-full">待折抵</span>`);
        const foldText = b.credit > 0 ? `${(b.ratio * 10).toFixed(2)} 折` : '-';
        const venueOptions = known.map(loc =>
            `<option value="${escapeHtml(loc)}" ${loc === b.location ? 'selected' : ''}>${escapeHtml(loc)}</option>`
        ).join('');

        return `
            <tr class="hover:bg-amber-50/40 transition">
                <td class="px-3 py-2">
                    <select onchange="changeDepositVenue('${b.id}', this.value)" class="rounded-lg border border-slate-200 bg-white px-2 py-1 text-[11px] font-semibold outline-none focus:ring-2 focus:ring-amber-500">
                        ${venueOptions}
                    </select>
                </td>
                <td class="px-3 py-2.5 font-mono font-bold text-slate-600">#${b.order}</td>
                <td class="px-3 py-2.5 font-mono text-slate-700">${escapeHtml(b.date)}</td>
                <td class="px-3 py-2.5 text-slate-700">${escapeHtml(b.note || getPlanLabel(b.paid, b.bonus))}</td>
                <td class="px-3 py-2.5 text-right text-slate-600 font-semibold">${foldText}</td>
                <td class="px-3 py-2.5 text-right text-slate-700">$${b.paid.toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right font-semibold text-emerald-700">+$${b.bonus.toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right font-bold text-amber-700">$${b.credit.toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right text-rose-600 font-semibold">$${Math.round(b.used).toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right font-bold ${b.remaining <= 0 ? 'text-slate-400' : 'text-emerald-700'}">$${Math.round(b.remaining).toLocaleString()}</td>
                <td class="px-3 py-2.5 text-center">${statusBadge}</td>
                <td class="px-3 py-2.5 text-center">
                    <button type="button" onclick="deleteDepositRecord('${b.id}')" title="刪除此筆儲值紀錄" class="text-slate-400 hover:text-rose-600 transition p-1">
                        <svg class="w-4 h-4 inline" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16"></path></svg>
                    </button>
                </td>
            </tr>
        `;
    }).join('');

    const sumPaid = batchesToShow.reduce((s, b) => s + b.paid, 0);
    const sumBonus = batchesToShow.reduce((s, b) => s + b.bonus, 0);
    const sumCredit = batchesToShow.reduce((s, b) => s + b.credit, 0);
    const sumUsed = batchesToShow.reduce((s, b) => s + b.used, 0);
    const sumRemaining = batchesToShow.reduce((s, b) => s + b.remaining, 0);
    const footLabel = depositTableScope === 'all'
        ? `全部球館儲值總計（${batchesToShow.length} 筆）`
        : `【${curVenue}】儲值總計（${batchesToShow.length} 筆）`;

    tfoot.innerHTML = `
        <tr>
            <td class="px-3 py-2.5" colspan="5">${escapeHtml(footLabel)}</td>
            <td class="px-3 py-2.5 text-right">$${Math.round(sumPaid).toLocaleString()}</td>
            <td class="px-3 py-2.5 text-right text-emerald-700">+$${Math.round(sumBonus).toLocaleString()}</td>
            <td class="px-3 py-2.5 text-right text-amber-700">$${Math.round(sumCredit).toLocaleString()}</td>
            <td class="px-3 py-2.5 text-right text-rose-600">$${Math.round(sumUsed).toLocaleString()}</td>
            <td class="px-3 py-2.5 text-right ${sumRemaining < 0 ? 'text-rose-600' : 'text-emerald-700'}">$${Math.round(sumRemaining).toLocaleString()}</td>
            <td colspan="2"></td>
        </tr>
    `;
}

/* =========================================================
   分頁 4：收支表引擎（KPI、各館對帳、月份統計、流水明細、CSV）
   ========================================================= */
function buildLedgerEntries() {
    const entries = [];
    (state.deposits || []).forEach(d => {
        const paid = Math.max(0, Number(d.paid) || 0);
        const bonus = Math.max(0, Number(d.bonus) || 0);
        const loc = String(d.location || '').trim() || DEFAULT_LOCATIONS[0];
        entries.push({
            id: d.id,
            date: String(d.date || getTodayString()),
            month: String(d.date || getTodayString()).slice(0, 7),
            createdAt: Number(d.createdAt) || 0,
            category: 'deposit',
            categoryLabel: '儲值本金',
            venue: loc,
            title: getPlanLabel(paid, bonus),
            note: d.note ? String(d.note) : '',
            recorder: '-',
            income: 0,
            expense: paid,
            creditAdded: paid + bonus,
            memoOnly: false
        });
    });

    (state.history || []).forEach(h => {
        const isExp = h.type === 'expense';
        const loc = String(h.location || '').trim();
        const dateStr = String(h.date || getTodayString());
        if (isExp) {
            const amt = Math.max(0, Number(h.courtFee) || 0);
            const isMemo = Boolean(h.noDeposit);
            entries.push({
                id: h.id,
                date: dateStr,
                month: dateStr.slice(0, 7),
                createdAt: Number(h.createdAt) || 0,
                category: 'expense',
                categoryLabel: isMemo ? '雜費(僅記帳)' : '雜費／球具',
                venue: loc,
                title: h.itemName || h.session || '球具雜費',
                note: h.note ? String(h.note) : '',
                recorder: h.recorder ? String(h.recorder) : '-',
                income: 0,
                expense: isMemo ? 0 : amt,
                memoAmount: isMemo ? amt : 0,
                memoOnly: isMemo
            });
        } else {
            const col = Math.max(0, Number(h.collected) || 0);
            const used = h.noDeposit ? 0 : Math.max(0, Number(h.courtFee) || 0);
            entries.push({
                id: h.id,
                date: dateStr,
                month: dateStr.slice(0, 7),
                createdAt: Number(h.createdAt) || 0,
                category: 'income',
                categoryLabel: h.noDeposit ? '團費(非儲值)' : '團費收入',
                venue: loc || DEFAULT_LOCATIONS[0],
                title: `${h.session || ''}（${h.playerCount || 0}人・${h.courtCount || 1}面場）`,
                note: `${used > 0 ? `扣儲值 $${used.toLocaleString()}` : '不扣儲值'}${h.note ? '・' + h.note : ''}`,
                recorder: h.recorder ? String(h.recorder) : '-',
                income: col,
                expense: 0,
                playerCount: Number(h.playerCount) || 0,
                memoOnly: false
            });
        }
    });

    entries.sort((a, b) => {
        const cmp = a.date.localeCompare(b.date);
        if (cmp !== 0) return cmp;
        return a.createdAt - b.createdAt;
    });

    return entries;
}

function setLedgerFilter(kind, value) {
    if (kind === 'venue') ledgerVenueFilter = value || 'all';
    else if (kind === 'month') ledgerMonthFilter = value || 'all';
    else if (kind === 'type') ledgerTypeFilter = value || 'all';
    renderLedgerTab();
}

function getFilteredLedgerEntries(allEntries) {
    return allEntries.filter(e => {
        if (ledgerVenueFilter === '__general__' && e.venue !== '') return false;
        if (ledgerVenueFilter !== 'all' && ledgerVenueFilter !== '__general__' && e.venue !== ledgerVenueFilter) return false;
        if (ledgerMonthFilter !== 'all' && e.month !== ledgerMonthFilter) return false;
        if (ledgerTypeFilter !== 'all' && e.category !== ledgerTypeFilter) return false;
        return true;
    });
}

function renderLedgerTab() {
    const summary = computeAllVenuesSummary();
    const allEntries = buildLedgerEntries();

    // 更新篩選器選項
    const venueSel = document.getElementById('ledger-venue-filter');
    if (venueSel) {
        const prev = ledgerVenueFilter;
        venueSel.innerHTML = `<option value="all">全部球館（含公用）</option>` +
            summary.venues.map(loc => `<option value="${escapeHtml(loc)}">${escapeHtml(loc)}</option>`).join('') +
            `<option value="__general__">公用／未指定球館</option>`;
        if (prev === 'all' || prev === '__general__' || summary.venues.includes(prev)) {
            venueSel.value = prev;
        } else {
            ledgerVenueFilter = 'all';
            venueSel.value = 'all';
        }
    }

    const monthSel = document.getElementById('ledger-month-filter');
    if (monthSel) {
        const prevM = ledgerMonthFilter;
        const months = Array.from(new Set(allEntries.map(e => e.month).filter(Boolean))).sort((a, b) => b.localeCompare(a));
        monthSel.innerHTML = `<option value="all">全部期間</option>` +
            months.map(m => `<option value="${escapeHtml(m)}">${escapeHtml(m)}</option>`).join('');
        if (prevM === 'all' || months.includes(prevM)) {
            monthSel.value = prevM;
        } else {
            ledgerMonthFilter = 'all';
            monthSel.value = 'all';
        }
    }

    const typeSel = document.getElementById('ledger-type-filter');
    if (typeSel) typeSel.value = ledgerTypeFilter;

    // 先依球館與月份計算（不套用 type 過濾）以取得 KPI 與累計結餘
    const scopeEntries = allEntries.filter(e => {
        if (ledgerVenueFilter === '__general__' && e.venue !== '') return false;
        if (ledgerVenueFilter !== 'all' && ledgerVenueFilter !== '__general__' && e.venue !== ledgerVenueFilter) return false;
        if (ledgerMonthFilter !== 'all' && e.month !== ledgerMonthFilter) return false;
        return true;
    });

    let runningBalance = 0;
    const withBalance = scopeEntries.map(e => {
        runningBalance += (e.income - e.expense);
        return { ...e, runningBalance };
    });

    const filteredEntries = ledgerTypeFilter === 'all'
        ? withBalance
        : withBalance.filter(e => e.category === ledgerTypeFilter);

    // 1. 渲染 5 張 KPI 卡片
    const incomeSum = scopeEntries.filter(e => e.category === 'income').reduce((s, e) => s + e.income, 0);
    const sessionCount = scopeEntries.filter(e => e.category === 'income').length;
    const playerAttendance = scopeEntries.filter(e => e.category === 'income').reduce((s, e) => s + (e.playerCount || 0), 0);
    const depositPaidSum = scopeEntries.filter(e => e.category === 'deposit').reduce((s, e) => s + e.expense, 0);
    const depositCount = scopeEntries.filter(e => e.category === 'deposit').length;
    const depositBonusSum = scopeEntries.filter(e => e.category === 'deposit').reduce((s, e) => s + Math.max(0, (e.creditAdded || 0) - e.expense), 0);
    const expenseOutSum = scopeEntries.filter(e => e.category === 'expense').reduce((s, e) => s + e.expense, 0);
    const expenseCount = scopeEntries.filter(e => e.category === 'expense').length;
    const expenseMemoSum = scopeEntries.filter(e => e.category === 'expense').reduce((s, e) => s + (e.memoAmount || 0), 0);
    const netCash = incomeSum - depositPaidSum - expenseOutSum;

    let scopedRemainingCredit = summary.allRemaining;
    if (ledgerVenueFilter === '__general__') scopedRemainingCredit = 0;
    else if (ledgerVenueFilter !== 'all' && summary.byVenue[ledgerVenueFilter]) {
        scopedRemainingCredit = summary.byVenue[ledgerVenueFilter].totalRemaining;
    }

    const kpiEl = document.getElementById('ledger-kpi-cards');
    if (kpiEl) {
        const kpis = [
            {
                label: '團費實收總收入',
                value: `+$${Math.round(incomeSum).toLocaleString()}`,
                sub: `${sessionCount} 場開團・累計 ${playerAttendance} 人次`,
                color: 'text-emerald-700'
            },
            {
                label: '儲值本金總支出',
                value: `-$${Math.round(depositPaidSum).toLocaleString()}`,
                sub: `${depositCount} 筆儲值・贈送 $${Math.round(depositBonusSum).toLocaleString()}`,
                color: 'text-amber-700'
            },
            {
                label: '雜費／球具支出',
                value: `-$${Math.round(expenseOutSum).toLocaleString()}`,
                sub: expenseMemoSum > 0 ? `${expenseCount} 筆（另僅記帳 $${Math.round(expenseMemoSum).toLocaleString()}）` : `共 ${expenseCount} 筆雜費`,
                color: 'text-indigo-700'
            },
            {
                label: '現金收支淨結餘',
                value: `${netCash >= 0 ? '+$' : '-$'}${Math.round(Math.abs(netCash)).toLocaleString()}`,
                sub: netCash >= 0 ? '已完全回本並有盈餘超收' : '尚待後續開團回收本金',
                color: netCash >= 0 ? 'text-emerald-700' : 'text-rose-600'
            },
            {
                label: '帳上剩餘儲值額度',
                value: `$${Math.round(scopedRemainingCredit).toLocaleString()}`,
                sub: ledgerVenueFilter === 'all' ? '全部球館尚可用於扣抵場費' : `【${ledgerVenueFilter === '__general__' ? '公用' : ledgerVenueFilter}】可用額度`,
                color: scopedRemainingCredit < 0 ? 'text-rose-600' : 'text-sky-600'
            }
        ];
        kpiEl.innerHTML = kpis.map(k => `
            <div class="bg-white rounded-2xl border border-slate-200 p-3.5 shadow-sm">
                <p class="text-[11px] font-medium text-slate-500 truncate">${escapeHtml(k.label)}</p>
                <p class="text-lg sm:text-xl font-bold mt-1 ${k.color}">${escapeHtml(k.value)}</p>
                <p class="text-[10px] text-slate-400 mt-0.5 truncate" title="${escapeHtml(k.sub)}">${escapeHtml(k.sub)}</p>
            </div>
        `).join('');
    }

    // 2. 渲染各球館獨立收支對帳總表
    const vBody = document.getElementById('ledger-venue-table-body');
    const vFoot = document.getElementById('ledger-venue-table-foot');
    if (vBody && vFoot) {
        let rowsHtml = summary.venues.map(loc => {
            const vf = summary.byVenue[loc];
            const net = vf.totalCashNetBalance;
            return `
                <tr class="hover:bg-slate-50 transition">
                    <td class="px-3 py-2.5 font-bold text-slate-900">${escapeHtml(loc)}</td>
                    <td class="px-3 py-2.5 text-center text-slate-600">${vf.sessionCount}</td>
                    <td class="px-3 py-2.5 text-right font-semibold text-amber-700">$${Math.round(vf.totalPaidSum).toLocaleString()}</td>
                    <td class="px-3 py-2.5 text-right text-slate-600">$${Math.round(vf.totalCredit).toLocaleString()}</td>
                    <td class="px-3 py-2.5 text-right text-rose-600">$${Math.round(vf.totalUsed).toLocaleString()}</td>
                    <td class="px-3 py-2.5 text-right font-bold ${vf.totalRemaining < 0 ? 'text-rose-600' : 'text-emerald-700'}">$${Math.round(vf.totalRemaining).toLocaleString()}</td>
                    <td class="px-3 py-2.5 text-right font-semibold text-emerald-700">+$${Math.round(vf.totalAllCollected).toLocaleString()}</td>
                    <td class="px-3 py-2.5 text-right font-semibold text-indigo-700">$${Math.round(vf.totalExpenseFromSurplus).toLocaleString()}</td>
                    <td class="px-3 py-2.5 text-right font-bold ${net >= 0 ? 'text-emerald-700' : 'text-rose-600'}">${net >= 0 ? '+$' : '-$'}${Math.round(Math.abs(net)).toLocaleString()}</td>
                    <td class="px-3 py-2.5 text-center">
                        <button type="button" onclick="jumpToDepositsForVenue('${escapeHtml(loc).replace(/'/g, "\\'")}')" class="px-2 py-1 text-[11px] font-semibold rounded-lg bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-200 transition">
                            儲值明細 →
                        </button>
                    </td>
                </tr>
            `;
        }).join('');

        if (summary.generalExpenseFromSurplus > 0 || summary.generalExpenseMemoOnly > 0) {
            const gNet = -summary.generalExpenseFromSurplus;
            rowsHtml += `
                <tr class="bg-indigo-50/60">
                    <td class="px-3 py-2.5 font-bold text-indigo-800">公用／未指定球館</td>
                    <td class="px-3 py-2.5 text-center text-slate-400">-</td>
                    <td class="px-3 py-2.5 text-right text-slate-400">$0</td>
                    <td class="px-3 py-2.5 text-right text-slate-400">$0</td>
                    <td class="px-3 py-2.5 text-right text-slate-400">$0</td>
                    <td class="px-3 py-2.5 text-right text-slate-400">$0</td>
                    <td class="px-3 py-2.5 text-right text-slate-400">$0</td>
                    <td class="px-3 py-2.5 text-right font-semibold text-indigo-700">$${Math.round(summary.generalExpenseFromSurplus).toLocaleString()}</td>
                    <td class="px-3 py-2.5 text-right font-bold text-rose-600">-$${Math.round(Math.abs(gNet)).toLocaleString()}</td>
                    <td class="px-3 py-2.5 text-center text-slate-400 text-[11px]">全團共用</td>
                </tr>
            `;
        }

        vBody.innerHTML = rowsHtml || `<tr><td colspan="10" class="text-center py-6 text-slate-400">尚無球館資料</td></tr>`;
        const totNet = summary.allCashNetBalance;
        vFoot.innerHTML = `
            <tr>
                <td class="px-3 py-2.5">全團合計（${summary.venues.length} 個球館）</td>
                <td class="px-3 py-2.5 text-center">${summary.allSessionCount}</td>
                <td class="px-3 py-2.5 text-right text-amber-700">$${Math.round(summary.allPaidSum).toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right">$${Math.round(summary.allCredit).toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right text-rose-600">$${Math.round(summary.allUsed).toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right ${summary.allRemaining < 0 ? 'text-rose-600' : 'text-emerald-700'}">$${Math.round(summary.allRemaining).toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right text-emerald-700">+$${Math.round(summary.allSessionCollected).toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right text-indigo-700">$${Math.round(summary.allExpenseFromSurplus).toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right ${totNet >= 0 ? 'text-emerald-700' : 'text-rose-600'}">${totNet >= 0 ? '+$' : '-$'}${Math.round(Math.abs(totNet)).toLocaleString()}</td>
                <td></td>
            </tr>
        `;
    }

    // 3. 渲染月份收支統計表（依球館篩選彙整全部月份）
    const mBody = document.getElementById('ledger-monthly-table-body');
    if (mBody) {
        const venueScoped = allEntries.filter(e => {
            if (ledgerVenueFilter === '__general__' && e.venue !== '') return false;
            if (ledgerVenueFilter !== 'all' && ledgerVenueFilter !== '__general__' && e.venue !== ledgerVenueFilter) return false;
            return true;
        });
        const monthMap = {};
        venueScoped.forEach(e => {
            if (!monthMap[e.month]) {
                monthMap[e.month] = { month: e.month, sessions: 0, deposits: 0, income: 0, depositOut: 0, expenseOut: 0 };
            }
            const m = monthMap[e.month];
            if (e.category === 'income') { m.sessions++; m.income += e.income; }
            else if (e.category === 'deposit') { m.deposits++; m.depositOut += e.expense; }
            else if (e.category === 'expense') { m.expenseOut += e.expense; }
        });
        const monthList = Object.values(monthMap).sort((a, b) => b.month.localeCompare(a.month));
        if (monthList.length === 0) {
            mBody.innerHTML = `<tr><td colspan="8" class="text-center py-6 text-slate-400">尚無月份收支數據</td></tr>`;
        } else {
            mBody.innerHTML = monthList.map(m => {
                const out = m.depositOut + m.expenseOut;
                const net = m.income - out;
                const totFlow = m.income + out;
                const inPct = totFlow > 0 ? Math.round((m.income / totFlow) * 100) : 0;
                const outPct = 100 - inPct;
                return `
                    <tr class="hover:bg-slate-50 transition">
                        <td class="px-3 py-2.5 font-mono font-bold text-slate-800">${escapeHtml(m.month)}</td>
                        <td class="px-3 py-2.5 text-center text-slate-600">${m.sessions}</td>
                        <td class="px-3 py-2.5 text-center text-slate-600">${m.deposits}</td>
                        <td class="px-3 py-2.5 text-right font-semibold text-emerald-700">+$${Math.round(m.income).toLocaleString()}</td>
                        <td class="px-3 py-2.5 text-right font-semibold text-amber-700">-$${Math.round(m.depositOut).toLocaleString()}</td>
                        <td class="px-3 py-2.5 text-right font-semibold text-indigo-700">-$${Math.round(m.expenseOut).toLocaleString()}</td>
                        <td class="px-3 py-2.5 text-right font-bold ${net >= 0 ? 'text-emerald-700' : 'text-rose-600'}">${net >= 0 ? '+$' : '-$'}${Math.round(Math.abs(net)).toLocaleString()}</td>
                        <td class="px-3 py-2.5">
                            <div class="w-full h-2 bg-slate-100 rounded-full overflow-hidden flex" title="收入 ${inPct}% / 支出 ${outPct}%">
                                <div class="bg-emerald-500 h-full" style="width:${inPct}%"></div>
                                <div class="bg-rose-400 h-full" style="width:${outPct}%"></div>
                            </div>
                        </td>
                    </tr>
                `;
            }).join('');
        }
    }

    // 4. 渲染收支明細流水帳（倒序呈現）
    const tBody = document.getElementById('ledger-transactions-body');
    const tCount = document.getElementById('ledger-transactions-count');
    const displayList = [...filteredEntries].reverse();
    if (tCount) tCount.textContent = displayList.length;
    if (tBody) {
        if (displayList.length === 0) {
            tBody.innerHTML = `<tr><td colspan="8" class="text-center py-8 text-slate-400">目前篩選條件下尚無收支明細</td></tr>`;
        } else {
            tBody.innerHTML = displayList.map(e => {
                const badgeCls = e.category === 'income'
                    ? 'bg-emerald-100 text-emerald-700'
                    : (e.category === 'deposit'
                        ? 'bg-amber-100 text-amber-800'
                        : 'bg-indigo-100 text-indigo-700');
                const venueLabel = e.venue || '公用團務';
                const inText = e.income > 0 ? `+$${Math.round(e.income).toLocaleString()}` : '-';
                const outText = e.memoOnly
                    ? `$${Math.round(e.memoAmount || 0).toLocaleString()} (僅記帳)`
                    : (e.expense > 0 ? `-$${Math.round(e.expense).toLocaleString()}` : '-');
                return `
                    <tr class="hover:bg-slate-50 transition">
                        <td class="px-3 py-2.5 font-mono text-slate-700">${escapeHtml(e.date)}</td>
                        <td class="px-3 py-2.5"><span class="text-[10px] font-bold px-2 py-0.5 rounded-full ${badgeCls}">${escapeHtml(e.categoryLabel)}</span></td>
                        <td class="px-3 py-2.5 font-semibold text-slate-700">${escapeHtml(venueLabel)}</td>
                        <td class="px-3 py-2.5 text-slate-700">
                            <span class="font-semibold">${escapeHtml(e.title)}</span>
                            ${e.note ? `<span class="text-slate-400 ml-1">・${escapeHtml(e.note)}</span>` : ''}
                        </td>
                        <td class="px-3 py-2.5 text-slate-500">${escapeHtml(e.recorder || '-')}</td>
                        <td class="px-3 py-2.5 text-right font-semibold ${e.income > 0 ? 'text-emerald-700' : 'text-slate-400'}">${inText}</td>
                        <td class="px-3 py-2.5 text-right font-semibold ${e.expense > 0 ? 'text-rose-600' : 'text-slate-400'}">${outText}</td>
                        <td class="px-3 py-2.5 text-right font-bold ${e.runningBalance >= 0 ? 'text-emerald-700' : 'text-rose-600'}">${e.runningBalance >= 0 ? '+$' : '-$'}${Math.round(Math.abs(e.runningBalance)).toLocaleString()}</td>
                    </tr>
                `;
            }).join('');
        }
    }

    // 5. 渲染球友參與率與打球明細
    renderLedgerPlayerStats();
}

function toggleLedgerPlayerStatsPanel(forceOpen) {
    const panel = document.getElementById('ledger-player-stats-panel');
    const arrow = document.getElementById('ledger-player-stats-arrow');
    const btn = document.getElementById('ledger-player-stats-toggle');
    if (!panel) return;
    const shouldOpen = (typeof forceOpen === 'boolean') ? forceOpen : panel.classList.contains('hidden');
    panel.classList.toggle('hidden', !shouldOpen);
    if (arrow) arrow.textContent = shouldOpen ? '收合 ▲' : '展開 ▼';
    if (btn) btn.setAttribute('aria-expanded', shouldOpen ? 'true' : 'false');
    if (shouldOpen) renderLedgerPlayerStats();
}

function setLedgerPlayerSort(sortKey) {
    ledgerPlayerSort = ['rate', 'total', 'unpaid', 'duration'].includes(sortKey) ? sortKey : 'rate';
    renderLedgerPlayerStats();
}

function toggleLedgerPlayerRow(playerKey) {
    if (!playerKey) return;
    if (expandedLedgerPlayerKeys.has(playerKey)) {
        expandedLedgerPlayerKeys.delete(playerKey);
    } else {
        expandedLedgerPlayerKeys.add(playerKey);
    }
    renderLedgerPlayerStats();
}

function computeLedgerPlayerStats() {
    const sessions = (state.history || []).filter(rec => {
        if (!rec || rec.type === 'expense') return false;
        const loc = String(rec.location || '').trim();
        const month = String(rec.date || '').slice(0, 7);
        if (ledgerVenueFilter === '__general__' && loc !== '') return false;
        if (ledgerVenueFilter !== 'all' && ledgerVenueFilter !== '__general__' && loc !== ledgerVenueFilter) return false;
        if (ledgerMonthFilter !== 'all' && month !== ledgerMonthFilter) return false;
        return true;
    });

    const validSessions = sessions.filter(rec => Array.isArray(rec.playersSnapshot) && rec.playersSnapshot.length > 0);
    const totalSessions = validSessions.length;
    const skippedNoSnapCount = sessions.length - validSessions.length;

    const map = {};
    validSessions.forEach(rec => {
        const recDate = String(rec.date || '');
        const recVenue = String(rec.location || '').trim() || '未指定球館';
        const seenInSession = new Set();

        rec.playersSnapshot.forEach(p => {
            const rawName = String((p && p.name) || '未命名').trim() || '未命名';
            const key = rawName.toLowerCase();
            if (!map[key]) {
                map[key] = {
                    key,
                    name: rawName,
                    attended: 0,
                    totalDurationMin: 0,
                    totalAmount: 0,
                    paidAmount: 0,
                    unpaidAmount: 0,
                    details: []
                };
            }
            const entry = map[key];
            if (!seenInSession.has(key)) {
                entry.attended += 1;
                seenInSession.add(key);
            }
            const dur = Math.max(0, Number(p && p.durationMin) || 0);
            const amt = Math.max(0, Math.round(Number(p && p.finalAmount) || 0));
            const isPaid = Boolean(p && p.paid);
            entry.totalDurationMin += dur;
            entry.totalAmount += amt;
            if (isPaid) entry.paidAmount += amt;
            else entry.unpaidAmount += amt;

            entry.details.push({
                date: recDate,
                venue: recVenue,
                start: String((p && p.start) || ''),
                end: String((p && p.end) || ''),
                durationMin: dur,
                amount: amt,
                paid: isPaid,
                createdAt: Number(rec.createdAt) || 0
            });
        });
    });

    const players = Object.values(map).map(item => {
        item.rate = totalSessions > 0 ? (item.attended / totalSessions) * 100 : 0;
        item.details.sort((a, b) => {
            const cmp = b.date.localeCompare(a.date);
            return cmp !== 0 ? cmp : (b.createdAt - a.createdAt);
        });
        return item;
    });

    players.sort((a, b) => {
        if (ledgerPlayerSort === 'total') return (b.totalAmount - a.totalAmount) || (b.attended - a.attended);
        if (ledgerPlayerSort === 'unpaid') return (b.unpaidAmount - a.unpaidAmount) || (b.totalAmount - a.totalAmount);
        if (ledgerPlayerSort === 'duration') return (b.totalDurationMin - a.totalDurationMin) || (b.attended - a.attended);
        return (b.attended - a.attended) || (b.totalDurationMin - a.totalDurationMin) || (b.totalAmount - a.totalAmount);
    });

    const sumTotalAmount = players.reduce((s, p) => s + p.totalAmount, 0);
    const sumPaidAmount = players.reduce((s, p) => s + p.paidAmount, 0);
    const sumUnpaidAmount = players.reduce((s, p) => s + p.unpaidAmount, 0);
    const sumDurationMin = players.reduce((s, p) => s + p.totalDurationMin, 0);

    return {
        totalSessions,
        skippedNoSnapCount,
        players,
        sumTotalAmount,
        sumPaidAmount,
        sumUnpaidAmount,
        sumDurationMin
    };
}

function renderLedgerPlayerStats() {
    const badge = document.getElementById('ledger-player-stats-badge');
    const noteEl = document.getElementById('ledger-player-stats-note');
    const sortSel = document.getElementById('ledger-player-sort');
    const body = document.getElementById('ledger-player-stats-body');
    const foot = document.getElementById('ledger-player-stats-foot');
    if (sortSel) sortSel.value = ledgerPlayerSort;

    const stats = computeLedgerPlayerStats();
    if (badge) {
        badge.textContent = `${stats.players.length} 人・${stats.totalSessions} 場`;
    }
    if (noteEl) {
        const scopeParts = [];
        scopeParts.push(ledgerVenueFilter === 'all' ? '全部球館' : (ledgerVenueFilter === '__general__' ? '公用團務' : ledgerVenueFilter));
        scopeParts.push(ledgerMonthFilter === 'all' ? '全部期間' : ledgerMonthFilter);
        const skipNote = stats.skippedNoSnapCount > 0 ? `｜已略過 ${stats.skippedNoSnapCount} 場無個人明細快照之紀錄` : '';
        noteEl.textContent = `統計範圍：${scopeParts.join(' / ')}（共 ${stats.totalSessions} 場有效明細${skipNote}）`;
    }
    if (!body || !foot) return;

    if (stats.players.length === 0) {
        body.innerHTML = `<tr><td colspan="7" class="text-center py-8 text-slate-400">目前篩選範圍尚無球友打球明細快照</td></tr>`;
        foot.innerHTML = '';
        return;
    }

    body.innerHTML = stats.players.map(p => {
        const isExpanded = expandedLedgerPlayerKeys.has(p.key);
        const rateText = `${p.rate.toFixed(1)}%`;
        const encodedKey = encodeURIComponent(p.key);

        const mainRow = `
            <tr onclick="toggleLedgerPlayerRow(decodeURIComponent('${encodedKey}'))" class="hover:bg-slate-50 cursor-pointer transition ${isExpanded ? 'bg-emerald-50/40' : ''}">
                <td class="px-3 py-2.5 font-bold text-slate-800">
                    <span class="inline-block w-3.5 text-emerald-700 font-mono">${isExpanded ? '▾' : '▸'}</span>
                    ${escapeHtml(p.name)}
                </td>
                <td class="px-3 py-2.5 text-center font-mono text-slate-700">${p.attended} / ${stats.totalSessions}</td>
                <td class="px-3 py-2.5">
                    <div class="flex items-center gap-2 min-w-[110px]">
                        <div class="flex-1 h-2 bg-slate-200 rounded-full overflow-hidden">
                            <div class="h-full bg-emerald-500 rounded-full" style="width:${Math.min(100, Math.round(p.rate))}%"></div>
                        </div>
                        <span class="font-mono font-bold text-emerald-700 w-12 text-right">${rateText}</span>
                    </div>
                </td>
                <td class="px-3 py-2.5 text-right font-mono text-slate-600">${formatDurationText(p.totalDurationMin)}</td>
                <td class="px-3 py-2.5 text-right font-mono font-semibold text-slate-800">$${p.totalAmount.toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right font-mono font-semibold text-emerald-700">$${p.paidAmount.toLocaleString()}</td>
                <td class="px-3 py-2.5 text-right font-mono font-bold ${p.unpaidAmount > 0 ? 'text-sky-600' : 'text-slate-400'}">$${p.unpaidAmount.toLocaleString()}</td>
            </tr>
        `;
        if (!isExpanded) return mainRow;

        const detailsHtml = p.details.map(d => `
            <div class="bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 flex items-center justify-between gap-2 text-[11px]">
                <div class="min-w-0">
                    <span class="font-mono font-semibold text-slate-700">${escapeHtml(d.date)}</span>
                    <span class="text-slate-500 ml-1.5">${escapeHtml(d.venue)}</span>
                    <span class="font-mono text-slate-400 ml-1.5">${escapeHtml(d.start)}-${escapeHtml(d.end)}（${formatDurationText(d.durationMin)}）</span>
                </div>
                <div class="flex items-center gap-1.5 shrink-0">
                    <span class="font-mono font-bold text-emerald-700">$${d.amount.toLocaleString()}</span>
                    <span class="px-1.5 py-0.5 rounded-full text-[10px] font-bold ${d.paid ? 'bg-emerald-100 text-emerald-700' : 'bg-sky-100 text-sky-700'}">${d.paid ? '已收' : '待收'}</span>
                </div>
            </div>
        `).join('');

        return mainRow + `
            <tr class="bg-slate-50/70">
                <td colspan="7" class="px-4 py-2.5 whitespace-normal">
                    <div class="text-[11px] font-bold text-slate-700 mb-1.5">${escapeHtml(p.name)} 逐場打球明細（共 ${p.details.length} 場）</div>
                    <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-1.5">
                        ${detailsHtml}
                    </div>
                </td>
            </tr>
        `;
    }).join('');

    foot.innerHTML = `
        <tr>
            <td class="px-3 py-2.5">合計（${stats.players.length} 人）</td>
            <td class="px-3 py-2.5 text-center font-mono">${stats.totalSessions} 場</td>
            <td class="px-3 py-2.5 text-slate-400 text-[11px]">-</td>
            <td class="px-3 py-2.5 text-right font-mono">${formatDurationText(stats.sumDurationMin)}</td>
            <td class="px-3 py-2.5 text-right font-mono">$${stats.sumTotalAmount.toLocaleString()}</td>
            <td class="px-3 py-2.5 text-right font-mono text-emerald-700">$${stats.sumPaidAmount.toLocaleString()}</td>
            <td class="px-3 py-2.5 text-right font-mono ${stats.sumUnpaidAmount > 0 ? 'text-sky-600' : 'text-slate-400'}">$${stats.sumUnpaidAmount.toLocaleString()}</td>
        </tr>
    `;
}

function exportPlayerStatsCsv() {
    const stats = computeLedgerPlayerStats();
    if (stats.players.length === 0) {
        showToast('目前篩選範圍無可匯出的球友參與率資料');
        return;
    }
    const header = ['球友姓名', '出席場次', '總場次', '參與率(%)', '累計時數(小時)', '累計應付', '已收金額', '待收金額'];
    const lines = [header.map(csvEscape).join(',')];
    stats.players.forEach(p => {
        lines.push([
            p.name,
            p.attended,
            stats.totalSessions,
            p.rate.toFixed(1),
            (p.totalDurationMin / 60).toFixed(2),
            p.totalAmount,
            p.paidAmount,
            p.unpaidAmount
        ].map(csvEscape).join(','));
    });
    const scopeTag = ledgerMonthFilter === 'all' ? getTodayString() : ledgerMonthFilter;
    downloadCsvFile(`匹克球球友參與率總表_${scopeTag}.csv`, lines);
    showToast(`已匯出球友參與率總表（${stats.players.length} 人）`);
}

function exportPlayerDetailsCsv() {
    const stats = computeLedgerPlayerStats();
    if (stats.players.length === 0) {
        showToast('目前篩選範圍無可匯出的逐場明細');
        return;
    }
    const header = ['球友姓名', '日期', '球館', '進場時間', '離場時間', '時數(分鐘)', '應付金額', '收款狀態'];
    const lines = [header.map(csvEscape).join(',')];
    let rowCount = 0;
    stats.players.forEach(p => {
        p.details.forEach(d => {
            lines.push([
                p.name,
                d.date,
                d.venue,
                d.start,
                d.end,
                d.durationMin,
                d.amount,
                d.paid ? '已收' : '待收'
            ].map(csvEscape).join(','));
            rowCount++;
        });
    });
    const scopeTag = ledgerMonthFilter === 'all' ? getTodayString() : ledgerMonthFilter;
    downloadCsvFile(`匹克球球友逐場明細_${scopeTag}.csv`, lines);
    showToast(`已匯出球友逐場明細（${rowCount} 筆）`);
}

function copyLedgerSummary() {
    const summary = computeAllVenuesSummary();
    let text = `匹克球團費收支總表 (${getTodayString()})\n`;
    text += `────────────────\n`;
    text += `💵 團費實收總收入：+$${Math.round(summary.allSessionCollected).toLocaleString()}（${summary.allSessionCount} 場）\n`;
    text += `🏦 儲值本金總支出：-$${Math.round(summary.allPaidSum).toLocaleString()}（入帳額度 $${Math.round(summary.allCredit).toLocaleString()}）\n`;
    text += `🛒 雜費／球具支出：-$${Math.round(summary.allExpenseFromSurplus).toLocaleString()}\n`;
    text += `📊 現金收支淨結餘：${summary.allCashNetBalance >= 0 ? '+$' : '-$'}${Math.round(Math.abs(summary.allCashNetBalance)).toLocaleString()}\n`;
    text += `💳 帳上剩餘儲值總額：$${Math.round(summary.allRemaining).toLocaleString()}\n`;
    text += `────────────────\n`;
    text += `【各球館明細】\n`;
    summary.venues.forEach(loc => {
        const vf = summary.byVenue[loc];
        text += `• ${loc}：儲值實付 $${Math.round(vf.totalPaidSum).toLocaleString()}｜剩餘額度 $${Math.round(vf.totalRemaining).toLocaleString()}｜團費實收 $${Math.round(vf.totalAllCollected).toLocaleString()}｜雜費 $${Math.round(vf.totalExpenseFromSurplus).toLocaleString()}｜淨結餘 ${vf.totalCashNetBalance >= 0 ? '+$' : '-$'}${Math.round(Math.abs(vf.totalCashNetBalance)).toLocaleString()}\n`;
    });
    if (summary.generalExpenseFromSurplus > 0) {
        text += `• 公用雜費支出：-$${Math.round(summary.generalExpenseFromSurplus).toLocaleString()}\n`;
    }

    if (copyTextToClipboard(text)) {
        showToast('已複製收支報表摘要到剪貼簿！');
    } else {
        showToast('複製失敗，請重試');
    }
}

function csvEscape(val) {
    const str = String(val === null || val === undefined ? '' : val);
    if (/[",\n\r]/.test(str)) return '"' + str.replace(/"/g, '""') + '"';
    return str;
}

function downloadCsvFile(filename, lines) {
    const bom = '\uFEFF';
    const blob = new Blob([bom + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
}

function exportVenueSummaryCsv() {
    const summary = computeAllVenuesSummary();
    const header = ['球館名稱', '開團場次', '儲值實付(支出)', '儲值總額(含贈)', '已扣場地費', '剩餘儲值額度', '團費實收(收入)', '雜費／球具(支出)', '淨收支結餘'];
    const lines = [header.map(csvEscape).join(',')];

    summary.venues.forEach(loc => {
        const vf = summary.byVenue[loc];
        lines.push([
            loc,
            vf.sessionCount,
            Math.round(vf.totalPaidSum),
            Math.round(vf.totalCredit),
            Math.round(vf.totalUsed),
            Math.round(vf.totalRemaining),
            Math.round(vf.totalAllCollected),
            Math.round(vf.totalExpenseFromSurplus),
            Math.round(vf.totalCashNetBalance)
        ].map(csvEscape).join(','));
    });

    if (summary.generalExpenseFromSurplus > 0 || summary.generalExpenseMemoOnly > 0) {
        lines.push([
            '公用／未指定球館',
            0,
            0,
            0,
            0,
            0,
            0,
            Math.round(summary.generalExpenseFromSurplus),
            Math.round(-summary.generalExpenseFromSurplus)
        ].map(csvEscape).join(','));
    }

    lines.push([
        `全團合計（${summary.venues.length} 個球館）`,
        summary.allSessionCount,
        Math.round(summary.allPaidSum),
        Math.round(summary.allCredit),
        Math.round(summary.allUsed),
        Math.round(summary.allRemaining),
        Math.round(summary.allSessionCollected),
        Math.round(summary.allExpenseFromSurplus),
        Math.round(summary.allCashNetBalance)
    ].map(csvEscape).join(','));

    downloadCsvFile(`pickleball_venue_summary_${getTodayString()}.csv`, lines);
    showToast(`已匯出各球館對帳總表 CSV（${summary.venues.length} 個球館）`);
}

function exportMonthlySummaryCsv() {
    const allEntries = buildLedgerEntries();
    const venueScoped = allEntries.filter(e => {
        if (ledgerVenueFilter === '__general__' && e.venue !== '') return false;
        if (ledgerVenueFilter !== 'all' && ledgerVenueFilter !== '__general__' && e.venue !== ledgerVenueFilter) return false;
        return true;
    });
    const monthMap = {};
    venueScoped.forEach(e => {
        if (!monthMap[e.month]) {
            monthMap[e.month] = { month: e.month, sessions: 0, deposits: 0, income: 0, depositOut: 0, expenseOut: 0 };
        }
        const m = monthMap[e.month];
        if (e.category === 'income') { m.sessions++; m.income += e.income; }
        else if (e.category === 'deposit') { m.deposits++; m.depositOut += e.expense; }
        else if (e.category === 'expense') { m.expenseOut += e.expense; }
    });
    const monthList = Object.values(monthMap).sort((a, b) => b.month.localeCompare(a.month));

    const header = ['月份', '開團場次', '儲值筆數', '團費收入 (+)', '儲值本金 (-)', '雜費支出 (-)', '當月淨收支'];
    const lines = [header.map(csvEscape).join(',')];
    monthList.forEach(m => {
        const net = m.income - (m.depositOut + m.expenseOut);
        lines.push([
            m.month,
            m.sessions,
            m.deposits,
            Math.round(m.income),
            Math.round(m.depositOut),
            Math.round(m.expenseOut),
            Math.round(net)
        ].map(csvEscape).join(','));
    });

    downloadCsvFile(`pickleball_monthly_summary_${getTodayString()}.csv`, lines);
    showToast(`已匯出月份收支統計 CSV（${monthList.length} 個月份）`);
}

function exportLedgerCsv() {
    const allEntries = buildLedgerEntries();
    const scopeEntries = allEntries.filter(e => {
        if (ledgerVenueFilter === '__general__' && e.venue !== '') return false;
        if (ledgerVenueFilter !== 'all' && ledgerVenueFilter !== '__general__' && e.venue !== ledgerVenueFilter) return false;
        if (ledgerMonthFilter !== 'all' && e.month !== ledgerMonthFilter) return false;
        return true;
    });
    let running = 0;
    const rows = scopeEntries.map(e => {
        running += (e.income - e.expense);
        return { ...e, running };
    }).filter(e => ledgerTypeFilter === 'all' || e.category === ledgerTypeFilter);

    const header = ['日期', '類別', '球館', '項目摘要', '備註', '記錄人員', '收入', '支出', '累計現金結餘'];
    const lines = [header.map(csvEscape).join(',')];
    rows.forEach(r => {
        lines.push([
            r.date,
            r.categoryLabel,
            r.venue || '公用團務',
            r.title,
            r.note || '',
            r.recorder || '',
            r.income,
            r.expense,
            r.running
        ].map(csvEscape).join(','));
    });

    downloadCsvFile(`pickleball_ledger_${getTodayString()}.csv`, lines);
    showToast(`已匯出收支明細 CSV（${rows.length} 筆）`);
}

/* =========================================================
   JSON 備份匯出 / 匯入與 Google 試算表雲端同步
   ========================================================= */
function exportBackupJson() {
    const payload = {
        app: 'pickleball_split',
        version: APP_VERSION,
        exportedAt: new Date().toISOString(),
        data: state
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `pickleball_backup_${getTodayString()}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    recordRevision('匯出備份檔', `已匯出 JSON 備份（${state.history.length} 筆紀錄）`, state, { dedupe: true });
    showToast(`已匯出 pickleball_backup_${getTodayString()}.json`);
}

function triggerImportJson() {
    const input = document.getElementById('import-json-input');
    if (input) {
        input.value = '';
        input.click();
    }
}

function handleImportJsonFile(event) {
    const file = event && event.target && event.target.files ? event.target.files[0] : null;
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
        try {
            const parsed = JSON.parse(String(reader.result || ''));
            const rawData = (parsed && parsed.data && typeof parsed.data === 'object') ? parsed.data : parsed;
            if (!rawData || typeof rawData !== 'object') throw new Error('JSON 內容格式不正確');

            recordRevision('匯入備份前備份', `匯入「${file.name}」前自動保留`, state, { dedupe: true });
            applyImportedState(rawData);
            recordRevision('匯入 JSON 備份', `已從「${file.name}」還原`, state, { force: true });
            showToast(`已成功匯入備份檔「${file.name}」！`);
        } catch (err) {
            console.error('匯入 JSON 失敗:', err);
            showToast('匯入失敗：檔案格式不正確');
        }
    };
    reader.onerror = () => showToast('讀取備份檔失敗');
    reader.readAsText(file, 'utf-8');
}

function unwrapCloudPayload(rawData) {
    let obj = rawData;
    if (typeof obj === 'string') {
        try { obj = JSON.parse(obj); } catch (err) { return rawData; }
    }
    if (obj && typeof obj === 'object' && obj.data && typeof obj.data === 'object' && !Array.isArray(obj.data) && !Array.isArray(obj.history)) {
        return obj.data;
    }
    return obj;
}

function applyImportedState(rawData) {
    const cleanData = unwrapCloudPayload(rawData);
    state = normalizeState(cleanData);
    ensureSelectedDepositVenueValid();
    expandedHistoryIds.clear();
    pendingClearHistory = false;
    pendingClearDeposits = false;
    isApplyingCloudState = true;
    try {
        saveToStorage();
    } finally {
        isApplyingCloudState = false;
    }
    hasUserEditedSinceLoad = false;
    syncControlsFromState();
    renderHourlyRates();
    renderPlayersList();
    recalculateAndRender();
    renderHistoryTable();
    renderDepositsTab();
    renderExpensesTab();
    renderLedgerTab();
}

function promoteCustomEntitiesToBuiltIn() {
    let addedLoc = false;
    let addedPlayers = 0;

    const curLoc = String(state.location || '').trim();
    if (curLoc && !getKnownLocations().includes(curLoc)) {
        state.customLocations = uniqueNonEmptyStrings([...(state.customLocations || []), curLoc]);
        addedLoc = true;
    }

    (state.players || []).forEach(p => {
        const name = String(p.name || '').trim();
        if (!name) return;
        if (!getKnownPlayers().includes(name)) {
            state.customPlayers = uniqueNonEmptyStrings([...(state.customPlayers || []), name]);
            addedPlayers++;
        }
        p.isCustom = false;
    });

    if (addedLoc || addedPlayers > 0) {
        saveToStorage();
        renderLocationSelect();
        renderPlayersList();
        renderDepositsTab();
        renderLedgerTab();
    }
    return { addedLoc, addedPlayers };
}

function initCloudSyncControls() {
    try {
        const savedUrl = (localStorage.getItem(CLOUD_URL_STORAGE_KEY) || '').trim();
        cloudApiUrl = savedUrl || DEFAULT_CLOUD_API_URL;
    } catch (err) {
        cloudApiUrl = DEFAULT_CLOUD_API_URL;
    }
    const urlInput = document.getElementById('cloud-api-url');
    const presetSel = document.getElementById('cloud-url-preset');
    if (urlInput) urlInput.value = cloudApiUrl;
    if (presetSel) presetSel.value = (cloudApiUrl === DEFAULT_CLOUD_API_URL) ? 'default' : 'custom';

    try {
        const last = localStorage.getItem(CLOUD_LAST_SYNC_KEY);
        const lastEl = document.getElementById('cloud-last-sync');
        if (last && lastEl) lastEl.textContent = `上次同步：${last}`;
    } catch (err) {}
}

function handleCloudPresetChange(val) {
    const urlInput = document.getElementById('cloud-api-url');
    if (val === 'default') {
        cloudApiUrl = DEFAULT_CLOUD_API_URL;
        if (urlInput) urlInput.value = DEFAULT_CLOUD_API_URL;
        saveCloudApiUrl(true);
    } else if (urlInput) {
        urlInput.focus();
    }
}

function handleCloudUrlInput(val) {
    const presetSel = document.getElementById('cloud-url-preset');
    const trimmed = String(val || '').trim();
    if (presetSel) {
        presetSel.value = (trimmed === DEFAULT_CLOUD_API_URL) ? 'default' : 'custom';
    }
}

function saveCloudApiUrl(silent) {
    const urlInput = document.getElementById('cloud-api-url');
    const val = urlInput ? urlInput.value.trim() : '';
    cloudApiUrl = val || DEFAULT_CLOUD_API_URL;
    if (urlInput && !val) urlInput.value = DEFAULT_CLOUD_API_URL;
    const presetSel = document.getElementById('cloud-url-preset');
    if (presetSel) presetSel.value = (cloudApiUrl === DEFAULT_CLOUD_API_URL) ? 'default' : 'custom';
    try {
        localStorage.setItem(CLOUD_URL_STORAGE_KEY, cloudApiUrl);
    } catch (err) {}
    if (!silent) showToast('已儲存雲端同步網址');
}

function setCloudStatus(mode, label) {
    const badge = document.getElementById('cloud-status-badge');
    if (!badge) return;
    if (mode === 'syncing') {
        badge.className = 'inline-flex items-center gap-1.5 text-[11px] font-bold px-2.5 py-1 rounded-full bg-amber-100 text-amber-800';
        badge.innerHTML = `<span class="w-2 h-2 rounded-full bg-amber-500 animate-pulse"></span>${escapeHtml(label)}`;
    } else if (mode === 'ok') {
        badge.className = 'inline-flex items-center gap-1.5 text-[11px] font-bold px-2.5 py-1 rounded-full bg-emerald-100 text-emerald-700';
        badge.innerHTML = `<span class="w-2 h-2 rounded-full bg-emerald-500"></span>${escapeHtml(label)}`;
    } else if (mode === 'error') {
        badge.className = 'inline-flex items-center gap-1.5 text-[11px] font-bold px-2.5 py-1 rounded-full bg-rose-100 text-rose-700';
        badge.innerHTML = `<span class="w-2 h-2 rounded-full bg-rose-500"></span>${escapeHtml(label)}`;
    } else {
        badge.className = 'inline-flex items-center gap-1.5 text-[11px] font-bold px-2.5 py-1 rounded-full bg-slate-100 text-slate-600';
        badge.innerHTML = `<span class="w-2 h-2 rounded-full bg-slate-400"></span>${escapeHtml(label)}`;
    }
}

function updateCloudLastSyncTime(prefix) {
    const nowLabel = formatDateTimeLabel(Date.now());
    const fullText = `${prefix ? prefix + ' ' : ''}${nowLabel}`;
    const lastEl = document.getElementById('cloud-last-sync');
    if (lastEl) lastEl.textContent = `上次同步：${fullText}`;
    try {
        localStorage.setItem(CLOUD_LAST_SYNC_KEY, fullText);
    } catch (err) {}
}

function setCloudButtonsDisabled(disabled) {
    const up = document.getElementById('btn-cloud-upload');
    const dn = document.getElementById('btn-cloud-load');
    if (up) up.disabled = disabled;
    if (dn) dn.disabled = disabled;
}

function formatCloudSyncError(err, url) {
    const msg = String((err && err.message) || err || '');
    if (/\/dev(\?|$)/.test(url)) {
        return '網址為測試版 (/dev)，請改用正式部署的 /exec 網址';
    }
    if (msg.includes('HTTP 403') || msg.includes('HTTP 401')) {
        return '權限不足 (HTTP 403)：請確認 Apps Script 部署權限設為「所有人」';
    }
    if (msg.includes('HTTP 404')) {
        return '找不到網址 (HTTP 404)：請檢查 Apps Script 部署網址是否正確';
    }
    if (msg.includes('NON_JSON')) {
        return '雲端回傳非 JSON（可能需登入或權限未設為「所有人」）';
    }
    if (/failed to fetch|networkerror|load failed/i.test(msg)) {
        return `網路或跨網域 (CORS/CSP) 被阻擋 (${msg})：請改用一般瀏覽器直接開啟 HTML 檔案，勿在受限預覽框內執行`;
    }
    return `發生錯誤 (${msg || '未知錯誤'})`;
}

async function parseCloudJsonResponse(resp) {
    if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
    const text = await resp.text();
    try {
        return JSON.parse(text);
    } catch (e) {
        throw new Error('NON_JSON');
    }
}

async function uploadToCloud() {
    const urlInput = document.getElementById('cloud-api-url');
    const url = urlInput ? urlInput.value.trim() : '';
    if (!url) {
        showToast('請先輸入 Google Apps Script 網址');
        return;
    }
    saveCloudApiUrl(true);

    const prevStateBackup = deepClone(state);
    const promotedPreview = deepClone(state);
    const curLoc = String(promotedPreview.location || '').trim();
    if (curLoc && !uniqueNonEmptyStrings([...DEFAULT_LOCATIONS, ...(promotedPreview.customLocations || [])]).includes(curLoc)) {
        promotedPreview.customLocations = uniqueNonEmptyStrings([...(promotedPreview.customLocations || []), curLoc]);
    }
    const baseBuiltin = Array.isArray(promotedPreview.builtinPlayers) ? promotedPreview.builtinPlayers : DEFAULT_PLAYERS;
    (promotedPreview.players || []).forEach(p => {
        const name = String(p.name || '').trim();
        if (name && !uniqueNonEmptyStrings([...baseBuiltin, ...(promotedPreview.customPlayers || [])]).includes(name)) {
            promotedPreview.customPlayers = uniqueNonEmptyStrings([...(promotedPreview.customPlayers || []), name]);
        }
        p.isCustom = false;
    });
    const uploadIso = new Date().toISOString();
    promotedPreview.lastCloudUploadAt = uploadIso;

    setCloudStatus('syncing', '上傳同步中…');
    setCloudButtonsDisabled(true);
    try {
        const resp = await fetch(url, {
            method: 'POST',
            redirect: 'follow',
            credentials: 'omit',
            headers: { 'Content-Type': 'text/plain;charset=utf-8' },
            body: JSON.stringify({ data: promotedPreview })
        });
        const resJson = await parseCloudJsonResponse(resp);
        if (resJson && resJson.ok === false) throw new Error(resJson.error || '試算表寫入錯誤');

        recordRevision('上傳雲端前備份', '上傳同步至 Google 試算表前保留', prevStateBackup, { dedupe: true });
        state.lastCloudUploadAt = (resJson && resJson.updatedAt) ? String(resJson.updatedAt) : uploadIso;
        const promoted = promoteCustomEntitiesToBuiltIn();
        saveToStorage();
        updateCloudLastSyncTime(`已上傳（${state.history.length} 筆紀錄・${state.deposits.length} 筆儲值）`);
        setCloudStatus('ok', '已同步至雲端');
        recordRevision('上傳至雲端', `成功覆寫 Google 試算表（${state.history.length} 筆紀錄・${state.deposits.length} 筆儲值）`, state, { force: true });

        const extraMsgs = [];
        if (promoted.addedLoc) extraMsgs.push('已將自訂地點加入內建');
        if (promoted.addedPlayers > 0) extraMsgs.push(`已新增 ${promoted.addedPlayers} 位球友至內建`);
        const noHistHint = state.history.length === 0 ? '｜提醒：目前 0 筆「2. 紀錄」（若要保存本場明細請先點「＋ 紀錄本次費用」）' : '';
        showToast(`已上傳至試算表（${state.history.length} 筆紀錄・${state.deposits.length} 筆儲值）${extraMsgs.length ? '（' + extraMsgs.join('、') + '）' : ''}${noHistHint}`);
    } catch (err) {
        console.error('上傳雲端失敗:', err);
        const errHint = formatCloudSyncError(err, url);
        setCloudStatus('error', errHint.includes('403') ? '同步失敗 (403 權限不足)' : '同步失敗');
        showToast(`上傳失敗：${errHint}`);
    } finally {
        setCloudButtonsDisabled(false);
    }
}

async function loadFromCloud(options = {}) {
    const isAuto = Boolean(options && options.isAuto);
    const urlInput = document.getElementById('cloud-api-url');
    const url = urlInput ? urlInput.value.trim() : '';
    if (!url) {
        if (!isAuto) showToast('請先輸入 Google Apps Script 網址');
        return;
    }
    saveCloudApiUrl(true);

    setCloudStatus('syncing', isAuto ? '自動載入雲端資料中…' : '正在從雲端載入…');
    setCloudButtonsDisabled(true);
    try {
        const sep = url.includes('?') ? '&' : '?';
        const resp = await fetch(`${url}${sep}t=${Date.now()}`, {
            method: 'GET',
            redirect: 'follow',
            credentials: 'omit'
        });
        const resJson = await parseCloudJsonResponse(resp);
        if (!resJson || resJson.ok === false) throw new Error(resJson && resJson.error ? resJson.error : '雲端讀取錯誤');
        if (!resJson.data) {
            setCloudStatus('ok', '雲端尚無資料');
            if (!isAuto) showToast('雲端試算表目前是空的，請先按「上傳至雲端」');
            return;
        }
        if (isAuto && hasUserEditedSinceLoad) {
            setCloudStatus('error', '雲端有資料（本機已編輯）');
            showToast('偵測到雲端資料，因您已開始編輯，請手動點「☁ ↓ 載入」以免覆蓋');
            return;
        }

        recordRevision('雲端載入前備份', '從雲端載入覆寫本機前自動保留', state, { dedupe: true });
        applyImportedState(resJson.data);
        const cloudIso = (resJson && resJson.updatedAt) || state.lastCloudUploadAt || '';
        const cloudTs = cloudIso ? Date.parse(cloudIso) : NaN;
        const cloudTimeStr = Number.isFinite(cloudTs) ? `（雲端上傳：${formatDateTimeLabel(cloudTs)}）` : '';
        updateCloudLastSyncTime(`已載入${cloudTimeStr}｜${state.history.length} 筆紀錄・${state.deposits.length} 筆儲值`);
        setCloudStatus('ok', '已從雲端載入');
        recordRevision('從雲端載入', `已同步 Google 試算表資料（${state.history.length} 筆紀錄・${state.deposits.length} 筆儲值）`, state, { force: true });
        showToast(`已載入雲端資料（${state.history.length} 筆紀錄・${state.deposits.length} 筆儲值）！`);
    } catch (err) {
        console.error('從雲端載入失敗:', err);
        const errHint = formatCloudSyncError(err, url);
        setCloudStatus('error', errHint.includes('403') ? '同步失敗 (403 權限不足)' : '同步失敗');
        showToast(isAuto ? '自動載入雲端失敗，目前顯示本機資料' : `載入失敗：${errHint}`);
    } finally {
        setCloudButtonsDisabled(false);
    }
}

function openGasModal() {
    const pre = document.getElementById('gas-code-block');
    if (pre) pre.textContent = GAS_SCRIPT_CODE;
    const modal = document.getElementById('gas-modal');
    if (modal) modal.classList.remove('hidden');
}

function closeGasModal() {
    const modal = document.getElementById('gas-modal');
    if (modal) modal.classList.add('hidden');
}

function copyGasCode() {
    if (copyTextToClipboard(GAS_SCRIPT_CODE)) {
        showToast('已複製 Apps Script 程式碼！');
    } else {
        showToast('複製失敗，請手動選取');
    }
}

/* =========================================================
   歷次更新資訊與資料快照回朔功能
   ========================================================= */
function loadRevisions() {
    try {
        const raw = localStorage.getItem(REVISIONS_STORAGE_KEY);
        const parsed = raw ? JSON.parse(raw) : [];
        revisions = Array.isArray(parsed) ? parsed : [];
    } catch (err) {
        revisions = [];
    }
    updateUndoButtonState();
}

function saveRevisions() {
    try {
        localStorage.setItem(REVISIONS_STORAGE_KEY, JSON.stringify(revisions));
    } catch (err) {
        while (revisions.length > 5) {
            revisions.pop();
            try {
                localStorage.setItem(REVISIONS_STORAGE_KEY, JSON.stringify(revisions));
                break;
            } catch (e2) {}
        }
    }
    updateUndoButtonState();
}

function recordRevision(action, note, snapshotSource, options) {
    const opts = options || {};
    const dataSnap = deepClone(snapshotSource || state);
    const serialized = JSON.stringify(dataSnap);

    if (opts.dedupe && !opts.force && revisions.length > 0) {
        if (JSON.stringify(revisions[0].data) === serialized) return;
    }

    revisions.unshift({
        id: generateId('rev'),
        ts: Date.now(),
        action: String(action || '資料快照'),
        note: String(note || ''),
        data: dataSnap
    });

    if (revisions.length > MAX_REVISIONS) {
        revisions = revisions.slice(0, MAX_REVISIONS);
    }
    saveRevisions();
}

function updateUndoButtonState() {
    const btn = document.getElementById('undo-revision-btn');
    if (!btn) return;
    btn.disabled = revisions.length === 0;
}

function undoLastRevision() {
    if (revisions.length === 0) {
        showToast('目前沒有可復原的快照');
        return;
    }
    const curStr = JSON.stringify(state);
    const target = revisions.find(r => JSON.stringify(r.data) !== curStr) || revisions[0];
    if (!target) return;
    recordRevision('復原前備份', '執行「上一步」復原前自動保留', state, { dedupe: true });
    applyImportedState(target.data);
    showToast(`已復原至「${target.action}」（${formatDateTimeLabel(target.ts)}）`);
}

function openRevisionModal(tab) {
    pendingRollbackId = null;
    switchRevisionTab(tab === 'changelog' ? 'changelog' : 'snapshots');
    renderRevisionsList();
    renderChangelogList();
    const modal = document.getElementById('revision-modal');
    if (modal) modal.classList.remove('hidden');
}

function closeRevisionModal() {
    pendingRollbackId = null;
    const modal = document.getElementById('revision-modal');
    if (modal) modal.classList.add('hidden');
}

function switchRevisionTab(tab) {
    const tSnap = document.getElementById('rev-tab-snapshots');
    const tLog = document.getElementById('rev-tab-changelog');
    const pSnap = document.getElementById('rev-panel-snapshots');
    const pLog = document.getElementById('rev-panel-changelog');

    if (tab === 'changelog') {
        if (tSnap) tSnap.className = 'px-3 py-1.5 text-xs font-semibold rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 transition';
        if (tLog) tLog.className = 'px-3 py-1.5 text-xs font-bold rounded-lg bg-blue-600 text-white transition';
        if (pSnap) pSnap.classList.add('hidden');
        if (pLog) pLog.classList.remove('hidden');
    } else {
        if (tSnap) tSnap.className = 'px-3 py-1.5 text-xs font-bold rounded-lg bg-blue-600 text-white transition';
        if (tLog) tLog.className = 'px-3 py-1.5 text-xs font-semibold rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 transition';
        if (pSnap) pSnap.classList.remove('hidden');
        if (pLog) pLog.classList.add('hidden');
    }
}

function createManualSnapshot() {
    const input = document.getElementById('manual-snapshot-note');
    const note = (input && input.value.trim()) || '手動建立快照';
    recordRevision('手動快照', note, state, { force: true });
    if (input) input.value = '';
    renderRevisionsList();
    showToast('已建立手動快照！');
}

function getRevisionActionBadgeClass(action) {
    const act = String(action || '');
    if (act.includes('刪除') || act.includes('清空') || act.includes('移除')) return 'bg-rose-100 text-rose-700';
    if (act.includes('回朔') || act.includes('復原')) return 'bg-amber-100 text-amber-800';
    if (act.includes('上傳') || act.includes('雲端') || act.includes('匯入')) return 'bg-sky-100 text-sky-700';
    if (act.includes('雜費') || act.includes('球具')) return 'bg-indigo-100 text-indigo-700';
    if (act.includes('手動') || act.includes('儲值') || act.includes('球館')) return 'bg-amber-100 text-amber-800';
    if (act.includes('紀錄打球')) return 'bg-emerald-100 text-emerald-700';
    return 'bg-blue-100 text-blue-700';
}

function computeRollbackDiffText(targetData) {
    const cur = state;
    const changes = [];
    const dPlayers = (Array.isArray(targetData.players) ? targetData.players.length : 0) - (Array.isArray(cur.players) ? cur.players.length : 0);
    const dHistory = (Array.isArray(targetData.history) ? targetData.history.length : 0) - (Array.isArray(cur.history) ? cur.history.length : 0);
    const dDeposits = (Array.isArray(targetData.deposits) ? targetData.deposits.length : 0) - (Array.isArray(cur.deposits) ? cur.deposits.length : 0);

    if (dHistory !== 0) changes.push(`費用/雜費紀錄 ${dHistory > 0 ? '+' : ''}${dHistory}`);
    if (dDeposits !== 0) changes.push(`儲值紀錄 ${dDeposits > 0 ? '+' : ''}${dDeposits}`);
    if (dPlayers !== 0) changes.push(`當團球友 ${dPlayers > 0 ? '+' : ''}${dPlayers}`);
    if (changes.length === 0) {
        return JSON.stringify(targetData) === JSON.stringify(cur) ? '與目前資料完全相同' : '欄位內容有細部差異';
    }
    return `回朔後變化：${changes.join('、')}`;
}

function requestRollbackRevision(id) {
    pendingRollbackId = id;
    renderRevisionsList();
}

function cancelRollbackRevision() {
    pendingRollbackId = null;
    renderRevisionsList();
}

function confirmRollbackRevision(id) {
    const target = revisions.find(r => r.id === id);
    if (!target) return;
    recordRevision('回朔前自動備份', `回朔至「${target.action}」前保留當下狀態`, state, { dedupe: true });
    applyImportedState(target.data);
    pendingRollbackId = null;
    renderRevisionsList();
    showToast(`已回朔至 ${formatDateTimeLabel(target.ts)} 的狀態！`);
}

function exportRevisionJson(id) {
    const target = revisions.find(r => r.id === id);
    if (!target) return;
    const payload = {
        app: 'pickleball_split',
        version: APP_VERSION,
        snapshotAction: target.action,
        snapshotTime: new Date(target.ts).toISOString(),
        data: target.data
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `pickleball_snapshot_${getTodayString()}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showToast('已匯出單筆快照 JSON');
}

function deleteRevision(id) {
    revisions = revisions.filter(r => r.id !== id);
    if (pendingRollbackId === id) pendingRollbackId = null;
    saveRevisions();
    renderRevisionsList();
    showToast('已刪除該筆快照');
}

function renderRevisionsList() {
    const container = document.getElementById('revisions-list');
    if (!container) return;
    if (revisions.length === 0) {
        container.innerHTML = `<div class="text-center py-8 text-xs text-slate-400 bg-slate-50 rounded-xl border border-dashed border-slate-200">尚無快照紀錄，異動資料或點擊上方「＋ 建立手動快照」即可建立。</div>`;
        return;
    }

    container.innerHTML = revisions.map(r => {
        const badgeCls = getRevisionActionBadgeClass(r.action);
        const diffText = computeRollbackDiffText(r.data || {});
        const isConfirming = pendingRollbackId === r.id;
        return `
            <div class="bg-slate-50 rounded-xl border border-slate-200 p-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
                <div class="min-w-0 space-y-1">
                    <div class="flex flex-wrap items-center gap-2">
                        <span class="text-[10px] font-bold px-2 py-0.5 rounded-full ${badgeCls}">${escapeHtml(r.action)}</span>
                        <span class="text-[11px] font-mono text-slate-500">${formatDateTimeLabel(r.ts)}</span>
                    </div>
                    ${r.note ? `<div class="text-xs font-semibold text-slate-800">${escapeHtml(r.note)}</div>` : ''}
                    <div class="text-[11px] text-slate-500">${escapeHtml(diffText)}</div>
                </div>
                <div class="flex items-center gap-1.5 shrink-0 flex-wrap">
                    ${isConfirming ? `
                        <span class="text-[11px] font-bold text-amber-700">確定回朔？</span>
                        <button type="button" onclick="confirmRollbackRevision('${r.id}')" class="px-2.5 py-1 text-[11px] font-bold text-white bg-amber-600 hover:bg-amber-700 rounded-lg transition">確定</button>
                        <button type="button" onclick="cancelRollbackRevision()" class="px-2.5 py-1 text-[11px] font-semibold text-slate-600 bg-slate-200 hover:bg-slate-300 rounded-lg transition">取消</button>
                    ` : `
                        <button type="button" onclick="requestRollbackRevision('${r.id}')" class="px-2.5 py-1 text-[11px] font-bold text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded-lg transition">回朔至此</button>
                        <button type="button" onclick="exportRevisionJson('${r.id}')" class="px-2 py-1 text-[11px] font-semibold text-slate-600 bg-white hover:bg-slate-100 border border-slate-200 rounded-lg transition">匯出</button>
                        <button type="button" onclick="deleteRevision('${r.id}')" class="px-2 py-1 text-[11px] font-semibold text-rose-600 hover:bg-rose-50 rounded-lg transition">刪除</button>
                    `}
                </div>
            </div>
        `;
    }).join('');
}

function renderChangelogList() {
    const container = document.getElementById('rev-panel-changelog');
    if (!container) return;
    container.innerHTML = APP_CHANGELOG.map(entry => `
        <div class="bg-slate-50 rounded-xl border border-slate-200 p-3.5 space-y-1.5">
            <div class="flex flex-wrap items-center gap-2">
                <span class="text-xs font-extrabold text-slate-900 font-mono">${escapeHtml(entry.version)}</span>
                <span class="text-[10px] font-bold px-2 py-0.5 rounded-full ${entry.tag === '目前版本' ? 'bg-emerald-100 text-emerald-700' : 'bg-blue-100 text-blue-700'}">${escapeHtml(entry.tag)}</span>
                <span class="text-[11px] font-mono text-slate-400">${escapeHtml(entry.date)}</span>
            </div>
            <h4 class="text-xs sm:text-sm font-bold text-slate-800">${escapeHtml(entry.title)}</h4>
            <ul class="list-disc list-inside space-y-0.5 text-xs text-slate-600">
                ${entry.items.map(it => `<li>${escapeHtml(it)}</li>`).join('')}
            </ul>
        </div>
    `).join('');
}

/* =========================================================
   應用程式啟動入口
   ========================================================= */
window.addEventListener('DOMContentLoaded', () => {
    initTheme();
    initFontSize();
    initTimeSelects();
    initTimelineDragListeners();
    loadFromStorage();
    loadRevisions();
    initCloudSyncControls();
    initGoogleAccount();

    const today = getTodayString();
    const quickRecDateInput = document.getElementById('quick-record-date');
    if (quickRecDateInput) quickRecDateInput.value = state.sessionDate || today;
    const depositDateInput = document.getElementById('deposit-date');
    if (depositDateInput) depositDateInput.value = today;
    const expenseDateInput = document.getElementById('expense-date');
    if (expenseDateInput) expenseDateInput.value = today;

    syncControlsFromState();
    renderHourlyRates();
    renderPlayersList();
    recalculateAndRender();
    renderExpenseLocationSelect();
    renderHistoryTable();
    renderDepositsTab();
    renderExpensesTab();
    renderLedgerTab();
    switchMainPageTab('calc');

    if (revisions.length === 0) {
        recordRevision('初始狀態', '首次啟動自動建立基準快照', state, { force: true });
    }

    loadFromCloud({ isAuto: true });
});
