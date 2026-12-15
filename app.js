// Optional: paste your deployed Google Apps Script Web App URL here before pushing to GitHub Pages
// so every staff member connects automatically without typing the URL.
const DEFAULT_GAS_URL = 'https://script.google.com/macros/s/AKfycbzp4RrE2dFh1O-QsMaHo_A8N1a2SXX22aFS699M7kTgmM8kkee8giZx_1xSEetysqYl/exec';

const STORAGE_KEYS = {
  gasUrl: 'office_inv_gas_url',
  gasPin: 'office_inv_gas_pin',
  theme: 'office_inv_theme',
  localData: 'office_inv_local_data_v1',
  localTools: 'office_inv_local_tools_v1',
  localUsers: 'office_inv_local_users_v1',
  localSettings: 'office_inv_local_settings_v1',
  sessionUser: 'office_inv_session_user_v1',
  lastActor: 'office_inv_last_actor',
  lastDept: 'office_inv_last_dept'
};

const VIEW_TITLES = {
  dashboard: 'ภาพรวมคลัง',
  counter: 'เบิก-รับสินค้า',
  items: 'คลังสินค้า',
  tools: 'คลังอุปกรณ์และเครื่องมือ',
  history: 'ประวัติรายการ',
  alerts: 'ใกล้หมดสต็อก',
  reports: 'สรุปตามช่วงวันที่',
  users: 'จัดการผู้ใช้งาน',
  'admin-settings': 'ตั้งค่าหมวดหมู่และแผนก'
};

const DEFAULT_CATEGORIES = [
  'กระดาษและสมุด',
  'เครื่องเขียน',
  'หมึกพิมพ์และโทนเนอร์',
  'แฟ้มและอุปกรณ์จัดเก็บ',
  'อุปกรณ์ไอทีและสายไฟ',
  'ยา',
  'ของใช้สำนักงานทั่วไป'
];

const DEFAULT_DEPARTMENTS = [
  'ฝ่ายบุคคลและธุรการ',
  'ฝ่ายบัญชีและการเงิน',
  'ฝ่ายขายและการตลาด',
  'ฝ่ายไอที',
  'ฝ่ายปฏิบัติการ',
  'ผู้บริหาร'
];

const DEFAULT_TOOL_CATEGORIES = [
  'เครื่องมือช่าง',
  'อุปกรณ์ไอทีและโสตทัศนูปกรณ์',
  'อุปกรณ์สำนักงานส่วนกลาง',
  'อุปกรณ์ถ่ายภาพและเสียง',
  'อื่นๆ'
];

const PAGE_SIZE = 10;
const SESSION_TTL_MS = 15 * 24 * 60 * 60 * 1000; // 15 days

const state = {
  currentUser: null,
  authToken: '',
  items: [],
  transactions: [],
  users: [],
  tools: [],
  toolLogs: [],
  reportTx: [],
  reportRange: { startDate: '', endDate: '' },
  categories: [...DEFAULT_CATEGORIES],
  departments: [...DEFAULT_DEPARTMENTS],
  toolCategories: [...DEFAULT_TOOL_CATEGORIES],
  activeView: 'dashboard',
  toolsSubtab: 'list',
  txMode: 'OUT', // OUT | IN | ADJUST
  slip: [],
  itemsPage: 1,
  historyPage: 1,
  toolsPage: 1,
  toolLogsPage: 1,
  gasUrl: localStorage.getItem(STORAGE_KEYS.gasUrl) || DEFAULT_GAS_URL,
  gasPin: localStorage.getItem(STORAGE_KEYS.gasPin) || '',
  loading: false,
  lastSync: null
};

let html5QrInstance = null;
let scannerTarget = 'counter'; // 'counter' | 'itemForm'
const loadedScripts = {};

// Signature Pad state
let sigCanvas = null;
let sigCtx = null;
let sigDrawing = false;
let sigHasInk = false;

// Borrow Signature Pad state
let borrowSigCanvas = null;
let borrowSigCtx = null;
let borrowSigDrawing = false;
let borrowSigHasInk = false;

// ---------- DOM & Format Helpers ----------
const $ = (id) => document.getElementById(id);

function isAdminUser() {
  return Boolean(state.currentUser && state.currentUser.role === 'ADMIN');
}

function getDaysUntil(dateStr) {
  if (!dateStr) return null;
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(dateStr).trim());
  let target;
  if (m) {
    target = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  } else {
    target = new Date(dateStr);
    if (isNaN(target.getTime())) return null;
    target.setHours(0, 0, 0, 0);
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  return Math.round((target.getTime() - today.getTime()) / (24 * 60 * 60 * 1000));
}

function isToolOverdue(tool) {
  if (!tool || tool.status !== 'BORROWED' || !tool.dueDate) return false;
  const days = getDaysUntil(tool.dueDate);
  return days !== null && days < 0;
}

function getExpiryStatus(item) {
  if (!item || !item.expiryDate) return '';
  const days = getDaysUntil(item.expiryDate);
  if (days === null) return '';
  if (days < 0) return 'expired';
  if (days <= 30) return 'expiring';
  return '';
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatDateTime(iso) {
  if (!iso) return '-';
  const d = new Date(iso);
  if (isNaN(d.getTime())) return iso;
  return d.toLocaleString('th-TH', {
    year: '2-digit',
    month: 'short',
    day: 'numeric',
    hour: '2-digit',
    minute: '2-digit'
  });
}

function toInputDate(dateObj) {
  const y = dateObj.getFullYear();
  const m = String(dateObj.getMonth() + 1).padStart(2, '0');
  const d = String(dateObj.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function isSameLocalDay(iso) {
  if (!iso) return false;
  const d = new Date(iso);
  const now = new Date();
  return d.getFullYear() === now.getFullYear() &&
    d.getMonth() === now.getMonth() &&
    d.getDate() === now.getDate();
}

function showToast(message, isError = false) {
  const region = $('toastRegion');
  const el = document.createElement('div');
  el.className = 'toast' + (isError ? ' is-error' : '');
  el.textContent = message;
  region.appendChild(el);
  setTimeout(() => el.remove(), 3600);
}

function setGlobalError(msg) {
  const banner = $('globalError');
  if (!msg) {
    banner.hidden = true;
    return;
  }
  $('globalErrorText').textContent = msg;
  banner.hidden = false;
}

function setLoading(isLoading) {
  state.loading = isLoading;
  $('loadingBanner').hidden = !isLoading;
  $('syncBtn').disabled = isLoading;
}

function loadScriptOnce(src) {
  if (loadedScripts[src]) return loadedScripts[src];
  loadedScripts[src] = new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = src;
    s.async = true;
    s.onload = resolve;
    s.onerror = () => reject(new Error('ไม่สามารถโหลดไลบรารีจาก ' + src));
    document.body.appendChild(s);
  });
  return loadedScripts[src];
}

// ---------- Local Storage Store (Demo Mode) ----------
function readLocalStore() {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.localData);
    if (raw) {
      const parsed = JSON.parse(raw);
      return {
        items: Array.isArray(parsed.items) ? parsed.items : [],
        transactions: Array.isArray(parsed.transactions) ? parsed.transactions : []
      };
    }
  } catch (_) {}
  return { items: [], transactions: [] };
}

function writeLocalStore(items, transactions) {
  localStorage.setItem(STORAGE_KEYS.localData, JSON.stringify({ items, transactions }));
}

function readLocalUsers() {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.localUsers);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) return parsed;
    }
  } catch (_) {}
  const initial = [
    {
      username: 'admin',
      password: 'admin1234',
      fullName: 'ผู้ดูแลคลัง (Admin)',
      department: 'ฝ่ายบุคคลและธุรการ',
      role: 'ADMIN',
      createdAt: new Date().toISOString()
    }
  ];
  localStorage.setItem(STORAGE_KEYS.localUsers, JSON.stringify(initial));
  return initial;
}

function writeLocalUsers(users) {
  localStorage.setItem(STORAGE_KEYS.localUsers, JSON.stringify(users));
}

function readLocalSettings() {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.localSettings);
    if (raw) {
      const parsed = JSON.parse(raw);
      return {
        categories: Array.isArray(parsed.categories) && parsed.categories.length ? parsed.categories : [...DEFAULT_CATEGORIES],
        departments: Array.isArray(parsed.departments) && parsed.departments.length ? parsed.departments : [...DEFAULT_DEPARTMENTS],
        toolCategories: Array.isArray(parsed.toolCategories) && parsed.toolCategories.length ? parsed.toolCategories : [...DEFAULT_TOOL_CATEGORIES]
      };
    }
  } catch (_) {}
  return {
    categories: [...DEFAULT_CATEGORIES],
    departments: [...DEFAULT_DEPARTMENTS],
    toolCategories: [...DEFAULT_TOOL_CATEGORIES]
  };
}

function writeLocalSettings({ categories, departments, toolCategories }) {
  localStorage.setItem(STORAGE_KEYS.localSettings, JSON.stringify({
    categories,
    departments,
    toolCategories
  }));
}

function seedSampleLocalData() {
  const now = new Date().toISOString();
  const sampleItems = [
    {
      sku: '8851234000011',
      name: 'กระดาษถ่ายเอกสาร A4 80 แกรม',
      category: 'กระดาษและสมุด',
      unit: 'รีม',
      qty: 24,
      minStock: 10,
      location: 'ตู้ A ชั้น 1',
      note: 'ตัวอย่างสินค้าสำหรับทดสอบ',
      updatedAt: now
    },
    {
      sku: '8851234000028',
      name: 'ปากกาลูกลื่นสีน้ำเงิน 0.5 มม.',
      category: 'เครื่องเขียน',
      unit: 'กล่อง',
      qty: 3,
      minStock: 5,
      location: 'ตู้ B ชั้น 2',
      note: 'ตัวอย่างสินค้าใกล้หมด',
      updatedAt: now
    },
    {
      sku: '8851234000035',
      name: 'หมึกพิมพ์เลเซอร์ สีดำ',
      category: 'หมึกพิมพ์และโทนเนอร์',
      unit: 'ตลับ',
      qty: 6,
      minStock: 2,
      location: 'ตู้ C ชั้น 1',
      note: 'ตัวอย่างสินค้าสำหรับทดสอบ',
      updatedAt: now
    }
  ];
  const sampleTx = [
    {
      txId: 'TX-' + Date.now(),
      timestamp: now,
      type: 'IN',
      sku: '8851234000011',
      itemName: 'กระดาษถ่ายเอกสาร A4 80 แกรม',
      qtyChange: 24,
      qtyAfter: 24,
      actor: state.currentUser ? state.currentUser.fullName : 'ผู้ดูแลคลัง',
      department: 'ฝ่ายบุคคลและธุรการ',
      refNo: 'SAMPLE',
      note: 'เติมข้อมูลตัวอย่างสำหรับทดสอบ',
      signature: ''
    }
  ];
  writeLocalStore(sampleItems, sampleTx);
  state.items = sampleItems;
  state.transactions = sampleTx;
  renderAll();
  showToast('เติมข้อมูลตัวอย่าง 3 รายการแล้ว');
}

function generateLocalSku() {
  let maxNum = 0;
  for (const item of state.items) {
    const m = /^OFF-(\d+)$/i.exec(item.sku);
    if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
  }
  return 'OFF-' + String(maxNum + 1).padStart(3, '0');
}

// ---------- Data API Layer ----------
function isSheetsConnected() {
  return Boolean(state.gasUrl && state.gasUrl.trim());
}

function handleAuthExpired() {
  state.currentUser = null;
  state.authToken = '';
  state.slip = [];
  localStorage.removeItem(STORAGE_KEYS.sessionUser);
  sessionStorage.removeItem(STORAGE_KEYS.sessionUser);
  clearSignaturePad();
  clearBorrowSignaturePad();
  closeMobileDrawer(false);
  renderAuthState();
  showToast('เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่', true);
  if ($('loginUsername')) $('loginUsername').focus();
}

async function postToGas(payload) {
  const res = await fetch(state.gasUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({ ...payload, pin: state.gasPin || '', token: state.authToken || '' })
  });
  if (!res.ok) throw new Error('HTTP ' + res.status);
  const data = await res.json();
  if (data.authExpired === true) {
    handleAuthExpired();
    throw new Error('เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
  }
  if (!data.ok) throw new Error(data.error || 'ดำเนินการไม่สำเร็จ');
  return data;
}

async function apiLogin(username, password) {
  if (isSheetsConnected()) {
    const data = await postToGas({ action: 'login', username, password });
    return { user: data.user, token: data.token || '' };
  }

  const users = readLocalUsers();
  const uname = String(username || '').trim().toLowerCase();
  const found = users.find(u => u.username.toLowerCase() === uname);
  if (!found) throw new Error('ไม่พบชื่อผู้ใช้นี้ในระบบ');
  if (found.password !== password) throw new Error('รหัสผ่านไม่ถูกต้อง');
  const user = {
    username: found.username,
    fullName: found.fullName,
    department: found.department,
    role: found.role
  };
  return { user, token: 'local-' + found.username };
}

async function apiChangePassword({ username, currentPassword, newPassword }) {
  if (isSheetsConnected()) {
    setLoading(true);
    try {
      await postToGas({ action: 'changePassword', username, currentPassword, newPassword });
    } finally {
      setLoading(false);
    }
    return;
  }

  const users = readLocalUsers();
  const idx = users.findIndex(u => u.username.toLowerCase() === String(username).toLowerCase());
  if (idx === -1) throw new Error('ไม่พบผู้ใช้งาน');
  if (users[idx].password !== currentPassword) {
    throw new Error('รหัสผ่านปัจจุบันไม่ถูกต้อง');
  }
  users[idx].password = newPassword;
  writeLocalUsers(users);
}

async function fetchBootstrap() {
  setGlobalError('');
  if (!isSheetsConnected()) {
    const local = readLocalStore();
    const localTools = readLocalToolsStore();
    const localSettings = readLocalSettings();
    state.items = local.items;
    state.transactions = local.transactions;
    state.tools = localTools.tools;
    state.toolLogs = localTools.toolLogs;
    state.users = readLocalUsers().map(({ password, ...rest }) => rest);
    state.categories = [...localSettings.categories];
    state.departments = [...localSettings.departments];
    state.toolCategories = [...localSettings.toolCategories];
    state.lastSync = new Date().toISOString();
    renderAll();
    if (state.activeView === 'reports') loadReportForRange();
    return;
  }

  setLoading(true);
  try {
    const url = new URL(state.gasUrl);
    url.searchParams.set('action', 'getBootstrap');
    if (state.gasPin) url.searchParams.set('pin', state.gasPin);
    if (state.authToken) url.searchParams.set('token', state.authToken);

    const res = await fetch(url.toString(), { method: 'GET' });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    const data = await res.json();
    if (data.authExpired === true) {
      handleAuthExpired();
      return;
    }
    if (!data.ok) throw new Error(data.error || 'ไม่สามารถดึงข้อมูลจาก Google Sheets ได้');

    state.items = data.items || [];
    state.transactions = data.transactions || [];
    state.users = data.users || [];
    state.tools = data.tools || [];
    state.toolLogs = data.toolLogs || [];
    if (Array.isArray(data.categories) && data.categories.length) {
      state.categories = data.categories;
    }
    if (Array.isArray(data.departments) && data.departments.length) {
      state.departments = data.departments;
    }
    if (Array.isArray(data.toolCategories) && data.toolCategories.length) {
      state.toolCategories = Array.from(new Set([...data.toolCategories]));
    } else {
      state.toolCategories = [...DEFAULT_TOOL_CATEGORIES];
    }
    state.lastSync = data.serverTime || new Date().toISOString();
    renderAll();
    if (state.activeView === 'reports') loadReportForRange();
  } catch (err) {
    setGlobalError('เชื่อมต่อ Google Sheets ไม่สำเร็จ: ' + err.message);
  } finally {
    setLoading(false);
  }
}

async function apiSaveSettings({ categories, departments, toolCategories }) {
  if (isSheetsConnected()) {
    setLoading(true);
    try {
      const data = await postToGas({
        action: 'saveSettings',
        categories,
        departments,
        toolCategories
      });
      state.categories = Array.isArray(data.categories) && data.categories.length ? data.categories : categories;
      state.departments = Array.isArray(data.departments) && data.departments.length ? data.departments : departments;
      state.toolCategories = Array.isArray(data.toolCategories) && data.toolCategories.length ? data.toolCategories : toolCategories;
      renderSelectOptions();
      renderAdminSettingsView();
    } finally {
      setLoading(false);
    }
    return;
  }

  state.categories = [...categories];
  state.departments = [...departments];
  state.toolCategories = [...toolCategories];
  writeLocalSettings({
    categories: state.categories,
    departments: state.departments,
    toolCategories: state.toolCategories
  });
  renderSelectOptions();
  renderAdminSettingsView();
}

function readLocalToolsStore() {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.localTools);
    if (raw) {
      const parsed = JSON.parse(raw);
      return {
        tools: Array.isArray(parsed.tools) ? parsed.tools : [],
        toolLogs: Array.isArray(parsed.toolLogs) ? parsed.toolLogs : []
      };
    }
  } catch (_) {}
  return { tools: [], toolLogs: [] };
}

function writeLocalToolsStore(tools, toolLogs) {
  localStorage.setItem(STORAGE_KEYS.localTools, JSON.stringify({ tools, toolLogs }));
}

function generateLocalToolId() {
  let maxNum = 0;
  for (const t of state.tools) {
    const m = /^EQP-(\d+)$/i.exec(t.toolId);
    if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
  }
  return 'EQP-' + String(maxNum + 1).padStart(3, '0');
}

function compressImageToDataUrl(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error('ไม่สามารถอ่านไฟล์รูปภาพได้'));
    reader.onload = () => {
      const img = new Image();
      img.onerror = () => reject(new Error('ไฟล์นี้ไม่ใช่รูปภาพที่รองรับ'));
      img.onload = () => {
        // Test WebP support (gives 35-50% smaller files at much higher sharpness than JPEG)
        const testCanvas = document.createElement('canvas');
        testCanvas.width = 2;
        testCanvas.height = 2;
        const supportsWebp = testCanvas.toDataURL('image/webp').startsWith('data:image/webp');
        const mime = supportsWebp ? 'image/webp' : 'image/jpeg';

        // Adaptive quality/resolution steps: keep image as sharp as possible under 46,500 chars
        const steps = [
          [900, 0.85],
          [900, 0.72],
          [760, 0.78],
          [760, 0.65],
          [640, 0.74],
          [640, 0.60],
          [520, 0.68],
          [420, 0.62]
        ];

        const MAX_CHARS = 46500;
        let bestDataUrl = '';

        for (const [maxDim, quality] of steps) {
          let w = img.width;
          let h = img.height;
          if (w > maxDim || h > maxDim) {
            if (w >= h) {
              h = Math.round((h * maxDim) / w);
              w = maxDim;
            } else {
              w = Math.round((w * maxDim) / h);
              h = maxDim;
            }
          }
          const canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext('2d');
          ctx.imageSmoothingEnabled = true;
          ctx.imageSmoothingQuality = 'high';
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, w, h);
          ctx.drawImage(img, 0, 0, w, h);

          bestDataUrl = canvas.toDataURL(mime, quality);
          if (bestDataUrl.length <= MAX_CHARS) {
            resolve(bestDataUrl);
            return;
          }
        }

        if (bestDataUrl && bestDataUrl.length <= 47800) {
          resolve(bestDataUrl);
        } else {
          reject(new Error('ไฟล์รูปภาพมีรายละเอียดสูงเกินไป กรุณาเลือกรูปอื่น'));
        }
      };
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  });
}

async function apiUpsertTool(payload) {
  if (isSheetsConnected()) {
    setLoading(true);
    try {
      const data = await postToGas({ action: 'upsertTool', ...payload });
      state.tools = data.tools || [];
      state.toolLogs = data.toolLogs || [];
      renderAll();
    } finally {
      setLoading(false);
    }
    return;
  }

  const now = new Date().toISOString();
  const isEdit = Boolean(payload.isEdit);
  let toolId = (payload.toolId || '').trim().toUpperCase();
  if (!isEdit && !toolId) toolId = generateLocalToolId();

  if (isEdit) {
    const idx = state.tools.findIndex(t => t.toolId === payload.originalToolId);
    if (idx === -1) throw new Error('ไม่พบอุปกรณ์ที่ต้องการแก้ไข');
    state.tools[idx] = {
      ...state.tools[idx],
      toolId,
      name: payload.name,
      category: payload.category,
      serialNo: payload.serialNo,
      location: payload.location,
      note: payload.note,
      photo: payload.photo,
      updatedAt: now
    };
  } else {
    if (state.tools.some(t => t.toolId.toUpperCase() === toolId)) {
      throw new Error('รหัสอุปกรณ์ ' + toolId + ' มีอยู่ในระบบแล้ว');
    }
    state.tools.push({
      toolId,
      name: payload.name,
      category: payload.category,
      serialNo: payload.serialNo,
      location: payload.location,
      status: 'AVAILABLE',
      borrower: '',
      borrowerDept: '',
      borrowedAt: '',
      dueDate: '',
      note: payload.note,
      photo: payload.photo,
      updatedAt: now
    });
  }
  writeLocalToolsStore(state.tools, state.toolLogs);
  renderAll();
}

async function apiDeleteTool(toolId) {
  if (isSheetsConnected()) {
    setLoading(true);
    try {
      const data = await postToGas({ action: 'deleteTool', toolId });
      state.tools = data.tools || [];
      state.toolLogs = data.toolLogs || [];
      renderAll();
    } finally {
      setLoading(false);
    }
    return;
  }

  const target = state.tools.find(t => t.toolId === toolId);
  if (!target) throw new Error('ไม่พบอุปกรณ์');
  if (target.status === 'BORROWED') {
    throw new Error('ไม่สามารถลบอุปกรณ์ที่กำลังถูกยืมอยู่ได้ กรุณารับคืนก่อน');
  }
  state.tools = state.tools.filter(t => t.toolId !== toolId);
  writeLocalToolsStore(state.tools, state.toolLogs);
  renderAll();
}

async function apiBorrowTool(payload) {
  if (isSheetsConnected()) {
    setLoading(true);
    try {
      const data = await postToGas({ action: 'borrowTool', ...payload });
      state.tools = data.tools || [];
      state.toolLogs = data.toolLogs || [];
      renderAll();
    } finally {
      setLoading(false);
    }
    return;
  }

  const tool = state.tools.find(t => t.toolId === payload.toolId);
  if (!tool) throw new Error('ไม่พบอุปกรณ์');
  if (tool.status === 'BORROWED') {
    throw new Error(`อุปกรณ์นี้ถูกยืมอยู่โดย ${tool.borrower} ไม่สามารถยืมซ้ำได้จนกว่าจะคืน`);
  }
  const now = new Date().toISOString();
  tool.status = 'BORROWED';
  tool.borrower = payload.borrower;
  tool.borrowerDept = payload.department;
  tool.borrowedAt = now;
  tool.dueDate = payload.dueDate || '';
  tool.updatedAt = now;

  state.toolLogs.unshift({
    logId: 'TL-' + Date.now(),
    timestamp: now,
    action: 'BORROW',
    toolId: tool.toolId,
    toolName: tool.name,
    actor: payload.borrower,
    department: payload.department,
    dueDate: payload.dueDate || '',
    note: payload.note || '',
    signature: payload.signature || ''
  });
  writeLocalToolsStore(state.tools, state.toolLogs);
  renderAll();
}

async function apiReturnTool(payload) {
  if (isSheetsConnected()) {
    setLoading(true);
    try {
      const data = await postToGas({ action: 'returnTool', ...payload });
      state.tools = data.tools || [];
      state.toolLogs = data.toolLogs || [];
      renderAll();
    } finally {
      setLoading(false);
    }
    return;
  }

  const tool = state.tools.find(t => t.toolId === payload.toolId);
  if (!tool) throw new Error('ไม่พบอุปกรณ์');
  if (tool.status !== 'BORROWED') throw new Error('อุปกรณ์นี้ไม่ได้อยู่ในสถานะถูกยืม');
  const now = new Date().toISOString();
  const prevBorrower = tool.borrower;
  const prevDept = tool.borrowerDept;
  tool.status = 'AVAILABLE';
  tool.borrower = '';
  tool.borrowerDept = '';
  tool.borrowedAt = '';
  tool.dueDate = '';
  tool.updatedAt = now;

  state.toolLogs.unshift({
    logId: 'TL-' + Date.now(),
    timestamp: now,
    action: 'RETURN',
    toolId: tool.toolId,
    toolName: tool.name,
    actor: payload.actor || prevBorrower,
    department: prevDept,
    dueDate: '',
    note: payload.note || ''
  });
  writeLocalToolsStore(state.tools, state.toolLogs);
  renderAll();
}

async function apiUpsertUser(payload) {
  if (isSheetsConnected()) {
    setLoading(true);
    try {
      const data = await postToGas({ action: 'upsertUser', ...payload });
      state.users = data.users || [];
      if (payload.isEdit && state.currentUser && state.currentUser.username.toLowerCase() === String(payload.originalUsername || '').toLowerCase()) {
        const updatedSelf = state.users.find(u => u.username.toLowerCase() === state.currentUser.username.toLowerCase());
        if (updatedSelf) {
          state.currentUser = { ...state.currentUser, fullName: updatedSelf.fullName, department: updatedSelf.department, role: updatedSelf.role };
          const raw = localStorage.getItem(STORAGE_KEYS.sessionUser);
          if (raw) {
            try {
              const parsed = JSON.parse(raw);
              parsed.user = state.currentUser;
              localStorage.setItem(STORAGE_KEYS.sessionUser, JSON.stringify(parsed));
            } catch (_) {}
          }
          renderAuthState();
        }
      }
      renderUsersView();
      renderSummary();
    } finally {
      setLoading(false);
    }
    return;
  }

  const users = readLocalUsers();
  if (payload.isEdit) {
    const orig = String(payload.originalUsername || '').trim().toLowerCase();
    const idx = users.findIndex(u => u.username.toLowerCase() === orig);
    if (idx === -1) throw new Error('ไม่พบผู้ใช้งานที่ต้องการแก้ไข');
    const nextRole = payload.role === 'ADMIN' ? 'ADMIN' : 'STAFF';
    const adminCount = users.filter(u => u.role === 'ADMIN').length;
    if (users[idx].role === 'ADMIN' && nextRole !== 'ADMIN' && adminCount <= 1) {
      throw new Error('ไม่สามารถลดสิทธิ์ผู้ดูแลระบบคนสุดท้ายได้');
    }
    if (payload.password && payload.password.length < 4) {
      throw new Error('รหัสผ่านใหม่ต้องมีอย่างน้อย 4 ตัวอักษร');
    }
    users[idx] = {
      ...users[idx],
      fullName: payload.fullName.trim(),
      department: payload.department,
      role: nextRole,
      password: payload.password ? payload.password : users[idx].password
    };
    writeLocalUsers(users);
    state.users = users.map(({ password, ...rest }) => rest);
    if (state.currentUser && state.currentUser.username.toLowerCase() === orig) {
      state.currentUser = { ...state.currentUser, fullName: users[idx].fullName, department: users[idx].department, role: users[idx].role };
      renderAuthState();
    }
    renderUsersView();
    renderSummary();
    return;
  }

  const uname = payload.username.trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,32}$/.test(uname)) {
    throw new Error('ชื่อผู้ใช้ต้องเป็นภาษาอังกฤษ ตัวเลข หรือ . _ - (3-32 ตัวอักษร)');
  }
  if (users.some(u => u.username.toLowerCase() === uname)) {
    throw new Error('ชื่อผู้ใช้ ' + uname + ' มีอยู่ในระบบแล้ว');
  }
  if ((payload.password || '').length < 4) {
    throw new Error('รหัสผ่านต้องมีอย่างน้อย 4 ตัวอักษร');
  }
  users.push({
    username: uname,
    password: payload.password,
    fullName: payload.fullName.trim(),
    department: payload.department,
    role: payload.role === 'ADMIN' ? 'ADMIN' : 'STAFF',
    createdAt: new Date().toISOString()
  });
  writeLocalUsers(users);
  state.users = users.map(({ password, ...rest }) => rest);
  renderUsersView();
  renderSummary();
}

async function apiDeleteUser(username) {
  if (state.currentUser && state.currentUser.username.toLowerCase() === username.toLowerCase()) {
    throw new Error('ไม่สามารถลบบัญชีที่กำลังใช้งานอยู่ได้');
  }
  if (isSheetsConnected()) {
    setLoading(true);
    try {
      const data = await postToGas({ action: 'deleteUser', username });
      state.users = data.users || [];
      renderUsersView();
      renderSummary();
    } finally {
      setLoading(false);
    }
    return;
  }

  const users = readLocalUsers();
  const target = users.find(u => u.username.toLowerCase() === username.toLowerCase());
  if (!target) throw new Error('ไม่พบผู้ใช้งาน');
  const adminCount = users.filter(u => u.role === 'ADMIN').length;
  if (target.role === 'ADMIN' && adminCount <= 1) {
    throw new Error('ไม่สามารถลบผู้ดูแลระบบคนสุดท้ายได้');
  }
  const next = users.filter(u => u.username.toLowerCase() !== username.toLowerCase());
  writeLocalUsers(next);
  state.users = next.map(({ password, ...rest }) => rest);
  renderUsersView();
  renderSummary();
}

async function apiUpsertItem(payload) {
  if (isSheetsConnected()) {
    setLoading(true);
    try {
      const data = await postToGas({ action: 'upsertItem', ...payload });
      state.items = data.items || [];
      state.transactions = data.transactions || [];
      state.lastSync = data.serverTime || new Date().toISOString();
      renderAll();
    } finally {
      setLoading(false);
    }
    return;
  }

  const now = new Date().toISOString();
  const isEdit = Boolean(payload.isEdit);
  let sku = (payload.sku || '').trim().toUpperCase();
  if (!isEdit && !sku) sku = generateLocalSku();

  if (isEdit) {
    const idx = state.items.findIndex(i => i.sku === payload.originalSku);
    if (idx === -1) throw new Error('ไม่พบสินค้าที่ต้องการแก้ไข');
    state.items[idx] = {
      ...state.items[idx],
      sku,
      name: payload.name,
      category: payload.category,
      unit: payload.unit,
      minStock: Number(payload.minStock || 0),
      location: payload.location,
      expiryDate: payload.expiryDate || '',
      note: payload.note,
      updatedAt: now
    };
  } else {
    if (state.items.some(i => i.sku.toUpperCase() === sku)) {
      throw new Error('รหัสบาร์โค้ด ' + sku + ' มีอยู่ในระบบแล้ว');
    }
    const initQty = Math.max(0, Number(payload.qty || 0));
    state.items.push({
      sku,
      name: payload.name,
      category: payload.category,
      unit: payload.unit,
      qty: initQty,
      minStock: Number(payload.minStock || 0),
      location: payload.location,
      expiryDate: payload.expiryDate || '',
      note: payload.note,
      updatedAt: now
    });
    if (initQty > 0) {
      state.transactions.unshift({
        txId: 'TX-' + Date.now(),
        timestamp: now,
        type: 'IN',
        sku,
        itemName: payload.name,
        qtyChange: initQty,
        qtyAfter: initQty,
        actor: payload.actor || 'ผู้ดูแลคลัง',
        department: 'คลังกลาง',
        refNo: 'INIT',
        note: 'เปิดยอดสินค้าใหม่',
        signature: ''
      });
    }
  }
  writeLocalStore(state.items, state.transactions);
  renderAll();
}

async function apiDeleteItem(sku) {
  if (isSheetsConnected()) {
    setLoading(true);
    try {
      const data = await postToGas({ action: 'deleteItem', sku });
      state.items = data.items || [];
      state.transactions = data.transactions || [];
      state.lastSync = data.serverTime || new Date().toISOString();
      renderAll();
    } finally {
      setLoading(false);
    }
    return;
  }

  state.items = state.items.filter(i => i.sku !== sku);
  state.slip = state.slip.filter(s => s.sku !== sku);
  writeLocalStore(state.items, state.transactions);
  renderAll();
}

async function apiRecordTransaction(payload) {
  if (isSheetsConnected()) {
    setLoading(true);
    try {
      const data = await postToGas({ action: 'recordTransaction', ...payload });
      state.items = data.items || [];
      state.transactions = data.transactions || [];
      state.lastSync = data.serverTime || new Date().toISOString();
      renderAll();
    } finally {
      setLoading(false);
    }
    return;
  }

  const updates = [];
  for (const line of payload.lines) {
    const item = state.items.find(i => i.sku === line.sku);
    if (!item) throw new Error('ไม่พบสินค้า: ' + line.sku);
    const val = Number(line.qty);
    if (isNaN(val) || (payload.type !== 'ADJUST' && val <= 0) || (payload.type === 'ADJUST' && val < 0)) {
      throw new Error('จำนวนไม่ถูกต้องสำหรับ ' + item.name);
    }
    let change = 0;
    let after = item.qty;
    if (payload.type === 'IN') {
      change = val;
      after = item.qty + val;
    } else if (payload.type === 'OUT') {
      if (val > item.qty) {
        throw new Error(`สต็อกไม่พอสำหรับ ${item.name} (คงเหลือ ${item.qty}, ต้องการเบิก ${val})`);
      }
      change = -val;
      after = item.qty - val;
    } else {
      change = val - item.qty;
      after = val;
    }
    updates.push({ item, change, after });
  }

  const now = new Date().toISOString();
  const base = Date.now();
  updates.forEach((u, idx) => {
    u.item.qty = u.after;
    u.item.updatedAt = now;
    state.transactions.unshift({
      txId: 'TX-' + (base + idx),
      timestamp: now,
      type: payload.type,
      sku: u.item.sku,
      itemName: u.item.name,
      qtyChange: u.change,
      qtyAfter: u.after,
      actor: payload.actor,
      department: payload.department,
      refNo: payload.refNo,
      note: payload.note,
      signature: payload.type === 'OUT' ? (payload.signature || '') : ''
    });
  });

  writeLocalStore(state.items, state.transactions);
  renderAll();
}

// ---------- Signature Pad ----------
function initSignaturePad() {
  sigCanvas = $('signatureCanvas');
  if (!sigCanvas) return;
  sigCtx = sigCanvas.getContext('2d');
  sigCtx.lineWidth = 2.4;
  sigCtx.lineCap = 'round';
  sigCtx.lineJoin = 'round';
  sigCtx.strokeStyle = '#181A18';

  const getPoint = (e) => {
    const rect = sigCanvas.getBoundingClientRect();
    const scaleX = sigCanvas.width / rect.width;
    const scaleY = sigCanvas.height / rect.height;
    return {
      x: (e.clientX - rect.left) * scaleX,
      y: (e.clientY - rect.top) * scaleY
    };
  };

  sigCanvas.addEventListener('pointerdown', (e) => {
    e.preventDefault();
    sigCanvas.setPointerCapture(e.pointerId);
    sigDrawing = true;
    const pt = getPoint(e);
    sigCtx.beginPath();
    sigCtx.moveTo(pt.x, pt.y);
    sigCtx.lineTo(pt.x + 0.1, pt.y + 0.1);
    sigCtx.stroke();
    sigHasInk = true;
    $('signatureStatus').textContent = 'เซ็นลายเซ็นเรียบร้อยแล้ว (กดล้างลายเซ็นหากต้องการเซ็นใหม่)';
  });

  sigCanvas.addEventListener('pointermove', (e) => {
    if (!sigDrawing) return;
    e.preventDefault();
    const pt = getPoint(e);
    sigCtx.lineTo(pt.x, pt.y);
    sigCtx.stroke();
  });

  const endDraw = () => {
    if (!sigDrawing) return;
    sigDrawing = false;
    sigCtx.closePath();
  };

  sigCanvas.addEventListener('pointerup', endDraw);
  sigCanvas.addEventListener('pointercancel', endDraw);
  sigCanvas.addEventListener('pointerleave', endDraw);
}

function clearSignaturePad() {
  if (!sigCtx || !sigCanvas) return;
  sigCtx.clearRect(0, 0, sigCanvas.width, sigCanvas.height);
  sigHasInk = false;
  $('signatureStatus').textContent = 'ใช้นิ้วหรือเมาส์เซ็นชื่อลงในกรอบด้านบนก่อนกดยืนยันเบิกออก';
}

function exportSignatureDataUrl() {
  if (!sigHasInk || !sigCanvas) return '';
  const tmp = document.createElement('canvas');
  tmp.width = 360;
  tmp.height = 104;
  const tctx = tmp.getContext('2d');
  tctx.fillStyle = '#FFFFFF';
  tctx.fillRect(0, 0, tmp.width, tmp.height);
  tctx.drawImage(sigCanvas, 0, 0, tmp.width, tmp.height);
  return tmp.toDataURL('image/png');
}

function initBorrowSignaturePad() {
  borrowSigCanvas = $('borrowSignatureCanvas');
  if (!borrowSigCanvas) return;
  borrowSigCtx = borrowSigCanvas.getContext('2d');
  borrowSigCtx.lineWidth = 2.4;
  borrowSigCtx.lineCap = 'round';
  borrowSigCtx.lineJoin = 'round';
  borrowSigCtx.strokeStyle = '#181A18';

  const getPoint = (e) => {
    const rect = borrowSigCanvas.getBoundingClientRect();
    const scaleX = borrowSigCanvas.width / rect.width;
    const scaleY = borrowSigCanvas.height / rect.height;
    return {
      x: (e.clientX - rect.left) * scaleX,
      y: (e.clientY - rect.top) * scaleY
    };
  };

  borrowSigCanvas.addEventListener('pointerdown', (e) => {
    e.preventDefault();
    borrowSigCanvas.setPointerCapture(e.pointerId);
    borrowSigDrawing = true;
    const pt = getPoint(e);
    borrowSigCtx.beginPath();
    borrowSigCtx.moveTo(pt.x, pt.y);
    borrowSigCtx.lineTo(pt.x + 0.1, pt.y + 0.1);
    borrowSigCtx.stroke();
    borrowSigHasInk = true;
    if ($('borrowSigStatus')) {
      $('borrowSigStatus').textContent = 'เซ็นลายเซ็นเรียบร้อยแล้ว (กดล้างลายเซ็นหากต้องการเซ็นใหม่)';
    }
  });

  borrowSigCanvas.addEventListener('pointermove', (e) => {
    if (!borrowSigDrawing) return;
    e.preventDefault();
    const pt = getPoint(e);
    borrowSigCtx.lineTo(pt.x, pt.y);
    borrowSigCtx.stroke();
  });

  const endDraw = () => {
    if (!borrowSigDrawing) return;
    borrowSigDrawing = false;
    borrowSigCtx.closePath();
  };

  borrowSigCanvas.addEventListener('pointerup', endDraw);
  borrowSigCanvas.addEventListener('pointercancel', endDraw);
  borrowSigCanvas.addEventListener('pointerleave', endDraw);
}

function clearBorrowSignaturePad() {
  if (!borrowSigCtx || !borrowSigCanvas) return;
  borrowSigCtx.clearRect(0, 0, borrowSigCanvas.width, borrowSigCanvas.height);
  borrowSigHasInk = false;
  if ($('borrowSigStatus')) {
    $('borrowSigStatus').textContent = 'ใช้นิ้วหรือเมาส์เซ็นชื่อลงในกรอบด้านบนก่อนยืนยันการยืม';
  }
}

function exportBorrowSignatureDataUrl() {
  if (!borrowSigHasInk || !borrowSigCanvas) return '';
  const tmp = document.createElement('canvas');
  tmp.width = 360;
  tmp.height = 104;
  const tctx = tmp.getContext('2d');
  tctx.fillStyle = '#FFFFFF';
  tctx.fillRect(0, 0, tmp.width, tmp.height);
  tctx.drawImage(borrowSigCanvas, 0, 0, tmp.width, tmp.height);
  return tmp.toDataURL('image/png');
}

// ---------- Date-Range Summary Reports ----------
function setReportPreset(preset) {
  const now = new Date();
  let start = '';
  let end = toInputDate(now);

  if (preset === 'today') {
    start = end;
  } else if (preset === '7d') {
    const d = new Date(now);
    d.setDate(d.getDate() - 6);
    start = toInputDate(d);
  } else if (preset === 'month') {
    start = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-01`;
  } else if (preset === 'all') {
    start = '';
    end = '';
  }

  $('reportStartDate').value = start;
  $('reportEndDate').value = end;
  loadReportForRange();
}

async function loadReportForRange() {
  const startDate = $('reportStartDate').value;
  const endDate = $('reportEndDate').value;
  state.reportRange = { startDate, endDate };

  if (isSheetsConnected()) {
    setLoading(true);
    try {
      const url = new URL(state.gasUrl);
      url.searchParams.set('action', 'getReport');
      if (startDate) url.searchParams.set('startDate', startDate);
      if (endDate) url.searchParams.set('endDate', endDate);
      if (state.gasPin) url.searchParams.set('pin', state.gasPin);
      if (state.authToken) url.searchParams.set('token', state.authToken);
      const res = await fetch(url.toString());
      const data = await res.json();
      if (data.authExpired === true) {
        handleAuthExpired();
        return;
      }
      if (!data.ok) throw new Error(data.error || 'ดึงข้อมูลสรุปไม่สำเร็จ');
      state.reportTx = data.transactions || [];
    } catch (err) {
      showToast('ดึงข้อมูลสรุปไม่สำเร็จ: ' + err.message, true);
      state.reportTx = [];
    } finally {
      setLoading(false);
    }
  } else {
    const startMs = startDate ? new Date(startDate + 'T00:00:00').getTime() : 0;
    const endMs = endDate ? new Date(endDate + 'T23:59:59.999').getTime() : Number.MAX_SAFE_INTEGER;
    state.reportTx = state.transactions.filter(tx => {
      const t = new Date(tx.timestamp).getTime();
      return !isNaN(t) && t >= startMs && t <= endMs;
    });
  }

  renderReportView();
}

function renderReportView() {
  const list = state.reportTx;
  const { startDate, endDate } = state.reportRange;

  $('repRangeLabel').textContent = (startDate || endDate)
    ? `ช่วงวันที่: ${startDate || 'เริ่มต้น'} ถึง ${endDate || 'ปัจจุบัน'}`
    : 'ช่วงวันที่: ข้อมูลทั้งหมดในระบบ';

  let totalIn = 0;
  let totalOut = 0;
  const deptMap = {};
  const itemMap = {};

  for (const tx of list) {
    if (tx.type === 'IN') {
      totalIn += Math.abs(Number(tx.qtyChange || 0));
    } else if (tx.type === 'OUT') {
      const qty = Math.abs(Number(tx.qtyChange || 0));
      totalOut += qty;
      const dept = tx.department || 'ไม่ระบุแผนก';
      deptMap[dept] = (deptMap[dept] || 0) + qty;
      const key = tx.sku + '||' + tx.itemName;
      itemMap[key] = (itemMap[key] || 0) + qty;
    }
  }

  const deptEntries = Object.entries(deptMap).sort((a, b) => b[1] - a[1]);
  const itemEntries = Object.entries(itemMap).sort((a, b) => b[1] - a[1]);

  $('repTotalTx').textContent = list.length.toLocaleString('th-TH');
  $('repTotalIn').textContent = totalIn.toLocaleString('th-TH');
  $('repTotalOut').textContent = totalOut.toLocaleString('th-TH');
  $('repDeptCount').textContent = deptEntries.length.toLocaleString('th-TH');

  const deptBox = $('repDeptBreakdown');
  if (deptEntries.length === 0) {
    deptBox.innerHTML = `<div class="state-box"><h3>ไม่มีข้อมูลการเบิกออกในช่วงวันที่เลือก</h3><p>ลองขยายช่วงวันที่หรือทำรายการเบิกออกก่อนครับ</p></div>`;
  } else {
    const maxDept = deptEntries[0][1] || 1;
    deptBox.innerHTML = `<ul class="bar-list">${deptEntries.map(([dept, qty]) => {
      const pct = Math.max(4, Math.round((qty / maxDept) * 100));
      return `
        <li class="bar-row">
          <div class="bar-row-head">
            <strong>${escapeHtml(dept)}</strong>
            <span class="mono">${qty.toLocaleString('th-TH')} หน่วย</span>
          </div>
          <div class="bar-track" aria-hidden="true">
            <div class="bar-fill is-out" style="width:${pct}%"></div>
          </div>
        </li>
      `;
    }).join('')}</ul>`;
  }

  const topBox = $('repTopItems');
  if (itemEntries.length === 0) {
    topBox.innerHTML = `<div class="state-box"><h3>ยังไม่มีสถิติสินค้าถูกเบิก</h3><p>เมื่อมีการเบิกสินค้าในช่วงเวลานี้ อันดับจะแสดงที่นี่</p></div>`;
  } else {
    const maxItem = itemEntries[0][1] || 1;
    topBox.innerHTML = `<ul class="bar-list">${itemEntries.slice(0, 8).map(([key, qty]) => {
      const [sku, name] = key.split('||');
      const pct = Math.max(4, Math.round((qty / maxItem) * 100));
      return `
        <li class="bar-row">
          <div class="bar-row-head">
            <span><span class="mono lookup-meta">${escapeHtml(sku)}</span> <strong>${escapeHtml(name)}</strong></span>
            <span class="mono">${qty.toLocaleString('th-TH')} หน่วย</span>
          </div>
          <div class="bar-track" aria-hidden="true">
            <div class="bar-fill" style="width:${pct}%"></div>
          </div>
        </li>
      `;
    }).join('')}</ul>`;
  }
}

// ---------- Rendering ----------
function renderAuthState() {
  const loggedIn = Boolean(state.currentUser);
  $('loginScreen').hidden = loggedIn;
  $('appShell').hidden = !loggedIn;
  $('mobileBottomNav').hidden = !loggedIn;

  if (!loggedIn) return;

  const u = state.currentUser;
  const isAdmin = isAdminUser();
  $('adminNavGroup').hidden = !isAdmin;
  $('changePwdBtn').hidden = !isAdmin;
  const connBtn = $('connStatusBtn');
  connBtn.disabled = !isAdmin;
  connBtn.title = isAdmin ? 'ตั้งค่าการเชื่อมต่อ Google Sheets (Admin)' : 'สถานะการเชื่อมต่อระบบ';
  $('sidebarUserName').textContent = u.fullName || u.username;
  $('sidebarUserRole').textContent = (isAdmin ? 'ผู้ดูแลระบบ' : 'พนักงาน') + (u.department ? ' | ' + u.department : '');
  $('sidebarUserInitials').textContent = (u.username || 'US').slice(0, 2).toUpperCase();

  ['adjustModeBtn'].forEach(id => {
    const el = $(id);
    if (el) el.hidden = !isAdmin;
  });

  if (!isAdmin && state.txMode === 'ADJUST') {
    setTxMode('OUT');
  }

  if (!$('txActor').value) {
    $('txActor').value = u.fullName || u.username;
  }
}

function renderConnectionStatus() {
  const pill = $('connStatusBtn');
  const txt = $('connStatusText');
  const footerSync = $('lastSyncLabel');

  if (isSheetsConnected()) {
    pill.dataset.mode = 'sheets';
    txt.textContent = 'เชื่อมต่อ Google Sheets';
    footerSync.textContent = 'ซิงค์ล่าสุด: ' + (state.lastSync ? formatDateTime(state.lastSync) : '-');
  } else {
    pill.dataset.mode = 'local';
    txt.textContent = 'โหมดทดลอง (Local)';
    const isAdmin = state.currentUser && state.currentUser.role === 'ADMIN';
    footerSync.textContent = isAdmin
      ? 'โหมดทดลองในเบราว์เซอร์ (แอดมินคลิกปุ่มด้านบนเพื่อเชื่อม Google Sheets)'
      : 'โหมดทดลองในเบราว์เซอร์';
  }
}

function renderSummary() {
  const totalSkus = state.items.length;
  const totalUnits = state.items.reduce((acc, i) => acc + Number(i.qty || 0), 0);
  const lowItems = state.items.filter(i => Number(i.qty) <= Number(i.minStock));
  const todayTx = state.transactions.filter(t => isSameLocalDay(t.timestamp)).length;
  const borrowedTools = state.tools.filter(t => t.status === 'BORROWED');
  const overdueTools = borrowedTools.filter(isToolOverdue);
  const expiringItems = state.items.filter(i => getExpiryStatus(i) !== '');

  $('statTotalSkus').textContent = totalSkus.toLocaleString('th-TH');
  $('statTotalUnits').textContent = totalUnits.toLocaleString('th-TH');
  $('statLowCount').textContent = lowItems.length.toLocaleString('th-TH');
  $('statTodayTx').textContent = todayTx.toLocaleString('th-TH');

  if ($('statBorrowedTools')) {
    $('statBorrowedTools').textContent = overdueTools.length > 0
      ? `${borrowedTools.length.toLocaleString('th-TH')} / ${overdueTools.length.toLocaleString('th-TH')}`
      : borrowedTools.length.toLocaleString('th-TH');
  }
  if ($('statBorrowedCard')) {
    $('statBorrowedCard').classList.toggle('is-alert', overdueTools.length > 0);
  }
  if ($('statExpiringCount')) {
    $('statExpiringCount').textContent = expiringItems.length.toLocaleString('th-TH');
  }
  if ($('statExpiringCard')) {
    $('statExpiringCard').classList.toggle('is-alert', expiringItems.length > 0);
  }

  $('statLowCard').classList.toggle('is-alert', lowItems.length > 0);
  $('navItemsCount').textContent = totalSkus;
  $('navToolsCount').textContent = state.tools.length;
  $('navUsersCount').textContent = state.users.length;
  const totalAlerts = lowItems.length + expiringItems.length;
  const navLow = $('navLowCount');
  navLow.textContent = totalAlerts;
  navLow.classList.toggle('has-alert', totalAlerts > 0);

  const mobLow = $('mobileLowCount');
  mobLow.textContent = totalAlerts;
  mobLow.hidden = totalAlerts === 0;
}

function renderSelectOptions() {
  const deptOpts = state.departments
    .map(d => `<option value="${escapeHtml(d)}">${escapeHtml(d)}</option>`)
    .join('');

  const deptSelect = $('txDepartment');
  const savedDept = (state.currentUser && state.currentUser.department) || localStorage.getItem(STORAGE_KEYS.lastDept) || '';
  const currentDept = deptSelect.value || savedDept;
  deptSelect.innerHTML = deptOpts;
  if (currentDept && state.departments.includes(currentDept)) {
    deptSelect.value = currentDept;
  }

  $('newUserDepartment').innerHTML = deptOpts;
  $('borrowerDeptInput').innerHTML = deptOpts;

  const catFilter = $('itemCategoryFilter');
  const currentFilter = catFilter.value;
  catFilter.innerHTML = '<option value="">ทุกหมวดหมู่</option>' +
    state.categories.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('');
  catFilter.value = currentFilter;

  const itemCat = $('itemCategory');
  const currentItemCat = itemCat.value;
  itemCat.innerHTML = state.categories
    .map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`)
    .join('');
  if (currentItemCat && state.categories.includes(currentItemCat)) {
    itemCat.value = currentItemCat;
  }

  const toolCat = $('toolCategoryInput');
  if (toolCat) {
    const currentToolCat = toolCat.value;
    toolCat.innerHTML = state.toolCategories
      .map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`)
      .join('');
    if (currentToolCat && state.toolCategories.includes(currentToolCat)) {
      toolCat.value = currentToolCat;
    }
  }
}

function renderDashboardPanels() {
  const isAdmin = isAdminUser();
  const lowItems = state.items.filter(i => Number(i.qty) <= Number(i.minStock));
  const lowList = $('dashLowList');
  if (state.items.length === 0) {
    lowList.innerHTML = `
      <li class="state-box">
        <h3>คลังสินค้ายังว่างอยู่</h3>
        <p>${isAdmin ? 'เริ่มเพิ่มสินค้าพร้อมสแกนบาร์โค้ด หรือเติมข้อมูลตัวอย่างเพื่อทดลองใช้งาน' : 'ยังไม่มีสินค้าในคลัง กรุณาติดต่อผู้ดูแลระบบ'}</p>
        <div style="display:flex; gap:8px; justify-content:center; flex-wrap:wrap;">
          ${isAdmin ? '<button type="button" class="btn btn-primary" data-action="open-add-item">เพิ่มสินค้าใหม่</button>' : ''}
          ${!isSheetsConnected() && isAdmin ? '<button type="button" class="btn" data-action="seed-sample">เติมตัวอย่าง 3 รายการ</button>' : ''}
        </div>
      </li>
    `;
  } else if (lowItems.length === 0) {
    lowList.innerHTML = `<li class="field-hint">สต็อกทุกรายการอยู่ในระดับปกติ</li>`;
  } else {
    lowList.innerHTML = lowItems.slice(0, 6).map(item => `
      <li class="alert-row">
        <div>
          <strong>${escapeHtml(item.name)}</strong>
          <div class="lookup-meta mono">${escapeHtml(item.sku)} | เหลือ ${item.qty}/${item.minStock} ${escapeHtml(item.unit)}</div>
        </div>
        <button type="button" class="btn btn-sm btn-primary" data-quick-in="${escapeHtml(item.sku)}">รับเข้า</button>
      </li>
    `).join('');
  }

  const borrowedList = $('dashBorrowedList');
  if (borrowedList) {
    const borrowedTools = state.tools
      .filter(t => t.status === 'BORROWED')
      .sort((a, b) => {
        const aOver = isToolOverdue(a) ? 0 : 1;
        const bOver = isToolOverdue(b) ? 0 : 1;
        if (aOver !== bOver) return aOver - bOver;
        return String(a.dueDate || '9999-99-99').localeCompare(String(b.dueDate || '9999-99-99'));
      });

    if (borrowedTools.length === 0) {
      borrowedList.innerHTML = `<li class="field-hint">ไม่มีอุปกรณ์ที่กำลังถูกยืมอยู่ในขณะนี้</li>`;
    } else {
      borrowedList.innerHTML = borrowedTools.map(t => {
        const overdue = isToolOverdue(t);
        return `
          <li class="alert-row">
            <div>
              <div>
                <strong>${escapeHtml(t.name)}</strong>
                ${overdue ? ' <span class="chip chip-overdue">เกินกำหนดคืน</span>' : ''}
              </div>
              <div class="lookup-meta">
                <span class="mono">${escapeHtml(t.toolId)}</span> | ผู้ยืม: ${escapeHtml(t.borrower || '-')} (${escapeHtml(t.borrowerDept || '-')})${t.dueDate ? ` | กำหนดคืน: <span class="mono">${escapeHtml(t.dueDate)}</span>` : ''}
              </div>
            </div>
            <button type="button" class="btn btn-sm btn-out" data-return-tool="${escapeHtml(t.toolId)}">รับคืน</button>
          </li>
        `;
      }).join('');
    }
  }

  const recentList = $('dashRecentList');
  if (state.transactions.length === 0) {
    recentList.innerHTML = `<li class="field-hint">ยังไม่มีประวัติการทำรายการ</li>`;
  } else {
    recentList.innerHTML = state.transactions.slice(0, 6).map(tx => {
      const chipClass = tx.type === 'IN' ? 'chip-in' : tx.type === 'OUT' ? 'chip-out' : 'chip-adjust';
      const typeText = tx.type === 'IN' ? 'รับเข้า' : tx.type === 'OUT' ? 'เบิกออก' : 'ปรับยอด';
      const sign = tx.qtyChange > 0 ? '+' : '';
      return `
        <li class="mini-log-row">
          <div>
            <div><span class="chip ${chipClass}">${typeText}</span> <strong>${escapeHtml(tx.itemName)}</strong></div>
            <div class="lookup-meta">${escapeHtml(tx.actor)} (${escapeHtml(tx.department || '-')}) | ${formatDateTime(tx.timestamp)}</div>
          </div>
          <span class="mono" style="font-weight:700;">${sign}${tx.qtyChange}</span>
        </li>
      `;
    }).join('');
  }
}

function renderSlip() {
  const container = $('slipList');
  if (state.slip.length === 0) {
    container.innerHTML = `
      <div class="state-box">
        <h3>ยังไม่มีรายการในใบ${state.txMode === 'IN' ? 'รับเข้า' : state.txMode === 'OUT' ? 'เบิกออก' : 'ปรับยอด'}</h3>
        <p>${state.items.length === 0
          ? 'คลังสินค้ายังว่างอยู่ กดเพิ่มสินค้าใหม่แล้วสแกนบาร์โค้ดจากตัวสินค้าจริงได้เลย'
          : 'สแกนบาร์โค้ดจากตัวสินค้า หรือพิมพ์ค้นหาสินค้าด้านบนเพื่อเพิ่มรายการ'}</p>
        ${state.items.length === 0 ? `
          <div style="display:flex; gap:8px; justify-content:center; flex-wrap:wrap;">
            <button type="button" class="btn btn-primary" data-action="open-add-item">เพิ่มสินค้าใหม่</button>
            ${!isSheetsConnected() ? '<button type="button" class="btn" data-action="seed-sample">เติมตัวอย่าง 3 รายการ</button>' : ''}
          </div>
        ` : ''}
      </div>
    `;
    return;
  }

  container.innerHTML = state.slip.map((line) => {
    const item = state.items.find(i => i.sku === line.sku);
    if (!item) return '';
    const maxAttr = state.txMode === 'OUT' ? `max="${item.qty}"` : '';
    const qtyLabel = state.txMode === 'ADJUST' ? 'ยอดจริงใหม่' : 'จำนวน';
    return `
      <div class="slip-row" data-sku="${escapeHtml(item.sku)}">
        <div>
          <span class="slip-item-name">${escapeHtml(item.name)}</span>
          <span class="slip-item-sub mono">${escapeHtml(item.sku)}</span>
          <span class="slip-item-sub"> | คงเหลือปัจจุบัน: <strong>${item.qty}</strong> ${escapeHtml(item.unit)}</span>
        </div>
        <div class="qty-stepper" aria-label="${qtyLabel}สำหรับ ${escapeHtml(item.name)}">
          <button type="button" data-slip-dec="${escapeHtml(item.sku)}" aria-label="ลดจำนวน">-</button>
          <input
            type="number"
            min="${state.txMode === 'ADJUST' ? 0 : 1}"
            ${maxAttr}
            value="${line.qty}"
            data-slip-qty="${escapeHtml(item.sku)}"
            aria-label="${qtyLabel}"
          >
          <button type="button" data-slip-inc="${escapeHtml(item.sku)}" aria-label="เพิ่มจำนวน">+</button>
        </div>
        <button type="button" class="btn btn-sm btn-danger" data-slip-remove="${escapeHtml(item.sku)}" aria-label="ลบ ${escapeHtml(item.name)} ออกจากรายการ">ลบ</button>
      </div>
    `;
  }).join('');
}

function renderPagination(containerId, totalItems, currentPage, target) {
  const nav = $(containerId);
  if (!nav) return;
  const totalPages = Math.max(1, Math.ceil(totalItems / PAGE_SIZE));
  if (totalItems <= PAGE_SIZE) {
    nav.hidden = true;
    nav.innerHTML = '';
    return;
  }

  const startIdx = (currentPage - 1) * PAGE_SIZE + 1;
  const endIdx = Math.min(totalItems, currentPage * PAGE_SIZE);

  // Build compact page button list (first, last, current +/- 1)
  const pages = [];
  for (let p = 1; p <= totalPages; p++) {
    if (p === 1 || p === totalPages || Math.abs(p - currentPage) <= 1) {
      pages.push(p);
    } else if (pages[pages.length - 1] !== '...') {
      pages.push('...');
    }
  }

  nav.hidden = false;
  nav.innerHTML = `
    <span class="pagination-info">แสดง ${startIdx}-${endIdx} จาก ${totalItems.toLocaleString('th-TH')} รายการ (หน้า ${currentPage}/${totalPages})</span>
    <div class="pagination-controls">
      <button type="button" class="page-btn" data-page-target="${target}" data-page="${currentPage - 1}" ${currentPage <= 1 ? 'disabled' : ''}>ก่อนหน้า</button>
      ${pages.map(p => p === '...'
        ? `<span class="pagination-info" style="padding:0 4px;">...</span>`
        : `<button type="button" class="page-btn mono" data-page-target="${target}" data-page="${p}" ${p === currentPage ? 'aria-current="page"' : ''}>${p}</button>`
      ).join('')}
      <button type="button" class="page-btn" data-page-target="${target}" data-page="${currentPage + 1}" ${currentPage >= totalPages ? 'disabled' : ''}>ถัดไป</button>
    </div>
  `;
}

function renderItemsView() {
  const query = ($('itemSearchInput').value || '').trim().toLowerCase();
  const cat = $('itemCategoryFilter').value;

  const filtered = state.items.filter(item => {
    if (cat && item.category !== cat) return false;
    if (!query) return true;
    return item.sku.toLowerCase().includes(query) ||
      item.name.toLowerCase().includes(query) ||
      (item.location || '').toLowerCase().includes(query);
  });

  const isEmpty = filtered.length === 0;
  $('itemsEmptyState').hidden = !isEmpty;
  $('itemsTableWrap').hidden = isEmpty;
  $('itemsMobileCards').hidden = isEmpty;

  if (isEmpty) {
    $('itemsPagination').hidden = true;
    return;
  }

  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  if (state.itemsPage > totalPages) state.itemsPage = totalPages;
  if (state.itemsPage < 1) state.itemsPage = 1;
  const pageSlice = filtered.slice((state.itemsPage - 1) * PAGE_SIZE, state.itemsPage * PAGE_SIZE);

  const isAdmin = isAdminUser();

  $('itemsTableBody').innerHTML = pageSlice.map(item => {
    const isLow = Number(item.qty) <= Number(item.minStock);
    const expStatus = getExpiryStatus(item);
    const expChip = expStatus === 'expired'
      ? ' <span class="chip chip-overdue">หมดอายุแล้ว</span>'
      : expStatus === 'expiring'
        ? ' <span class="chip chip-expiring">ใกล้หมดอายุ</span>'
        : '';
    const expLine = item.expiryDate
      ? `<div class="lookup-meta">หมดอายุ: <span class="mono">${escapeHtml(item.expiryDate)}</span>${expChip}</div>`
      : '';
    return `
      <tr>
        <td class="mono" style="font-weight:700;">${escapeHtml(item.sku)}</td>
        <td>
          <strong>${escapeHtml(item.name)}</strong>
          ${expLine}
          ${item.note ? `<div class="lookup-meta">${escapeHtml(item.note)}</div>` : ''}
        </td>
        <td>${escapeHtml(item.category || '-')}</td>
        <td>${escapeHtml(item.location || '-')}</td>
        <td class="num-col"><strong>${item.qty}</strong> ${escapeHtml(item.unit)}</td>
        <td class="num-col">${item.minStock}</td>
        <td><span class="chip ${isLow ? 'chip-low' : 'chip-ok'}">${isLow ? 'ใกล้หมด' : 'ปกติ'}</span></td>
        <td>
          <div class="row-actions">
            <button type="button" class="btn btn-sm btn-out" data-quick-out="${escapeHtml(item.sku)}">เบิก</button>
            <button type="button" class="btn btn-sm btn-primary" data-quick-in="${escapeHtml(item.sku)}">รับ</button>
            ${isAdmin ? `<button type="button" class="btn btn-sm" data-edit-item="${escapeHtml(item.sku)}">แก้ไข</button>` : ''}
            ${isAdmin ? `<button type="button" class="btn btn-sm btn-danger" data-delete-item="${escapeHtml(item.sku)}">ลบ</button>` : ''}
          </div>
        </td>
      </tr>
    `;
  }).join('');

  $('itemsMobileCards').innerHTML = pageSlice.map(item => {
    const isLow = Number(item.qty) <= Number(item.minStock);
    const expStatus = getExpiryStatus(item);
    const expChip = expStatus === 'expired'
      ? ' <span class="chip chip-overdue">หมดอายุแล้ว</span>'
      : expStatus === 'expiring'
        ? ' <span class="chip chip-expiring">ใกล้หมดอายุ</span>'
        : '';
    const expLine = item.expiryDate
      ? `<div class="lookup-meta" style="margin-top:4px;">หมดอายุ: <span class="mono">${escapeHtml(item.expiryDate)}</span>${expChip}</div>`
      : '';
    return `
      <article class="item-card">
        <div class="item-card-top">
          <div>
            <span class="mono lookup-meta">${escapeHtml(item.sku)}</span>
            <h3 style="margin:2px 0 0; font-size:1rem;">${escapeHtml(item.name)}</h3>
            ${expLine}
          </div>
          <span class="chip ${isLow ? 'chip-low' : 'chip-ok'}">${isLow ? 'ใกล้หมด' : 'ปกติ'}</span>
        </div>
        <div class="item-card-meta">
          <span>คงเหลือ: <strong class="mono">${item.qty}</strong> ${escapeHtml(item.unit)}</span>
          <span>ขั้นต่ำ: <strong class="mono">${item.minStock}</strong></span>
          <span>หมวด: ${escapeHtml(item.category || '-')}</span>
          <span>เก็บ: ${escapeHtml(item.location || '-')}</span>
        </div>
        <div class="item-card-actions">
          <button type="button" class="btn btn-sm btn-out" data-quick-out="${escapeHtml(item.sku)}">เบิกออก</button>
          <button type="button" class="btn btn-sm btn-primary" data-quick-in="${escapeHtml(item.sku)}">รับเข้า</button>
          ${isAdmin ? `<button type="button" class="btn btn-sm" data-edit-item="${escapeHtml(item.sku)}">แก้ไข</button>` : ''}
          ${isAdmin ? `<button type="button" class="btn btn-sm btn-danger" data-delete-item="${escapeHtml(item.sku)}">ลบ</button>` : ''}
        </div>
      </article>
    `;
  }).join('');

  renderPagination('itemsPagination', filtered.length, state.itemsPage, 'items');
}

function renderHistoryView() {
  const query = ($('historySearchInput').value || '').trim().toLowerCase();
  const typeFilter = $('historyTypeFilter').value;

  const filtered = state.transactions.filter(tx => {
    if (typeFilter && tx.type !== typeFilter) return false;
    if (!query) return true;
    return tx.sku.toLowerCase().includes(query) ||
      tx.itemName.toLowerCase().includes(query) ||
      (tx.actor || '').toLowerCase().includes(query) ||
      (tx.department || '').toLowerCase().includes(query) ||
      (tx.refNo || '').toLowerCase().includes(query);
  });

  const isEmpty = filtered.length === 0;
  $('historyEmptyState').hidden = !isEmpty;
  $('historyTableWrap').hidden = isEmpty;
  $('historyMobileCards').hidden = isEmpty;

  if (isEmpty) {
    $('historyPagination').hidden = true;
    return;
  }

  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  if (state.historyPage > totalPages) state.historyPage = totalPages;
  if (state.historyPage < 1) state.historyPage = 1;
  const pageSlice = filtered.slice((state.historyPage - 1) * PAGE_SIZE, state.historyPage * PAGE_SIZE);

  const mapType = (t) => t === 'IN' ? ['chip-in', 'รับเข้า'] : t === 'OUT' ? ['chip-out', 'เบิกออก'] : ['chip-adjust', 'ปรับยอด'];

  $('historyTableBody').innerHTML = pageSlice.map(tx => {
    const [cls, label] = mapType(tx.type);
    const sign = tx.qtyChange > 0 ? '+' : '';
    const sigBtn = tx.signature
      ? `<button type="button" class="btn btn-sm" data-view-sig="${escapeHtml(tx.txId)}">ดูลายเซ็น</button>`
      : '';
    return `
      <tr>
        <td style="white-space:nowrap;">${formatDateTime(tx.timestamp)}</td>
        <td><span class="chip ${cls}">${label}</span></td>
        <td>
          <strong>${escapeHtml(tx.itemName)}</strong>
          <div class="lookup-meta mono">${escapeHtml(tx.sku)}</div>
        </td>
        <td class="num-col"><strong>${sign}${tx.qtyChange}</strong></td>
        <td class="num-col">${tx.qtyAfter}</td>
        <td>
          <div>${escapeHtml(tx.actor || '-')}</div>
          <div class="lookup-meta">${escapeHtml(tx.department || '-')}</div>
        </td>
        <td>
          <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
            ${sigBtn}
            <span>${tx.refNo ? `<span class="mono">${escapeHtml(tx.refNo)}</span> ` : ''}${escapeHtml(tx.note || '')}</span>
          </div>
        </td>
      </tr>
    `;
  }).join('');

  $('historyMobileCards').innerHTML = pageSlice.map(tx => {
    const [cls, label] = mapType(tx.type);
    const sign = tx.qtyChange > 0 ? '+' : '';
    const sigBtn = tx.signature
      ? `<button type="button" class="btn btn-sm" data-view-sig="${escapeHtml(tx.txId)}">ดูลายเซ็น</button>`
      : '';
    return `
      <article class="item-card">
        <div class="item-card-top">
          <div>
            <span class="chip ${cls}">${label}</span>
            <h3 style="margin:6px 0 0; font-size:0.98rem;">${escapeHtml(tx.itemName)}</h3>
          </div>
          <strong class="mono" style="font-size:1.1rem;">${sign}${tx.qtyChange}</strong>
        </div>
        <div class="item-card-meta">
          <span>${formatDateTime(tx.timestamp)}</span>
          <span>คงเหลือหลังทำ: <strong class="mono">${tx.qtyAfter}</strong></span>
          <span>ผู้ทำ: ${escapeHtml(tx.actor || '-')} (${escapeHtml(tx.department || '-')})</span>
          ${tx.note ? `<span>หมายเหตุ: ${escapeHtml(tx.note)}</span>` : ''}
        </div>
        ${sigBtn ? `<div>${sigBtn}</div>` : ''}
      </article>
    `;
  }).join('');

  renderPagination('historyPagination', filtered.length, state.historyPage, 'history');
}

function renderAlertsView() {
  const lowItems = state.items.filter(i => Number(i.qty) <= Number(i.minStock));
  const box = $('alertsContainer');
  if (lowItems.length === 0) {
    box.innerHTML = `
      <div class="state-box">
        <h3>ไม่มีสินค้าใกล้หมดสต็อก</h3>
        <p>สินค้าทุกรายการในคลังมียอดคงเหลือสูงกว่าจุดสั่งซื้อขั้นต่ำ</p>
      </div>
    `;
  } else {
    box.innerHTML = `
      <ul class="alert-list">
        ${lowItems.map(item => {
          const deficit = Math.max(0, Number(item.minStock) - Number(item.qty));
          return `
            <li class="alert-row">
              <div>
                <strong>${escapeHtml(item.name)}</strong>
                <div class="lookup-meta">
                  <span class="mono">${escapeHtml(item.sku)}</span> | คงเหลือ <strong>${item.qty}</strong> ${escapeHtml(item.unit)} (ขั้นต่ำ ${item.minStock}, ควรเติมอย่างน้อย ${Math.max(1, deficit)} ${escapeHtml(item.unit)})
                </div>
              </div>
              <button type="button" class="btn btn-sm btn-primary" data-quick-in="${escapeHtml(item.sku)}">รับเข้าทันที</button>
            </li>
          `;
        }).join('')}
      </ul>
    `;
  }

  const expBox = $('expiringContainer');
  if (!expBox) return;

  const expiringItems = state.items
    .filter(i => getExpiryStatus(i) !== '')
    .sort((a, b) => (getDaysUntil(a.expiryDate) ?? 9999) - (getDaysUntil(b.expiryDate) ?? 9999));

  if (expiringItems.length === 0) {
    expBox.innerHTML = `
      <div class="state-box">
        <h3>ไม่มีสินค้าใกล้หมดอายุภายใน 30 วัน</h3>
        <p>สินค้าที่ระบุวันหมดอายุทั้งหมดยังอยู่ในระยะเวลาที่ใช้งานได้</p>
      </div>
    `;
  } else {
    expBox.innerHTML = `
      <ul class="alert-list">
        ${expiringItems.map(item => {
          const days = getDaysUntil(item.expiryDate);
          const isExpired = days !== null && days < 0;
          const dayLabel = isExpired
            ? `หมดอายุแล้ว ${Math.abs(days)} วัน`
            : days === 0
              ? 'หมดอายุวันนี้'
              : `เหลืออีก ${days} วัน`;
          return `
            <li class="alert-row">
              <div>
                <div>
                  <strong>${escapeHtml(item.name)}</strong>
                  <span class="chip ${isExpired ? 'chip-overdue' : 'chip-expiring'}">${isExpired ? 'หมดอายุแล้ว' : 'ใกล้หมดอายุ'}</span>
                </div>
                <div class="lookup-meta">
                  <span class="mono">${escapeHtml(item.sku)}</span> | วันหมดอายุ: <span class="mono">${escapeHtml(item.expiryDate)}</span> (${dayLabel}) | คงเหลือ <strong>${item.qty}</strong> ${escapeHtml(item.unit)}
                </div>
              </div>
              ${isAdminUser() ? `<button type="button" class="btn btn-sm" data-edit-item="${escapeHtml(item.sku)}">แก้ไข</button>` : ''}
            </li>
          `;
        }).join('')}
      </ul>
    `;
  }
}

function renderTagList(containerId, list, tagType) {
  const el = $(containerId);
  if (!el) return;
  if (!list || list.length === 0) {
    el.innerHTML = '<span class="field-hint">ยังไม่มีรายการ</span>';
    return;
  }
  el.innerHTML = list.map(val => `
    <span class="tag-chip">
      <span>${escapeHtml(val)}</span>
      <button type="button" class="tag-remove-btn" data-remove-tag="${tagType}" data-tag-value="${escapeHtml(val)}" aria-label="ลบ ${escapeHtml(val)}">&times;</button>
    </span>
  `).join('');
}

function renderAdminSettingsView() {
  renderTagList('catTagsList', state.categories, 'cat');
  renderTagList('toolCatTagsList', state.toolCategories, 'toolCat');
  renderTagList('deptTagsList', state.departments, 'dept');
}

function renderUsersView() {
  const q = ($('userSearchInput').value || '').trim().toLowerCase();
  const filtered = state.users.filter(u => {
    if (!q) return true;
    return u.username.toLowerCase().includes(q) ||
      (u.fullName || '').toLowerCase().includes(q) ||
      (u.department || '').toLowerCase().includes(q);
  });

  const isEmpty = filtered.length === 0;
  $('usersEmptyState').hidden = !isEmpty;
  $('usersTableWrap').hidden = isEmpty;
  $('usersMobileCards').hidden = isEmpty;

  if (isEmpty) return;

  const curUser = state.currentUser ? state.currentUser.username.toLowerCase() : '';

  $('usersTableBody').innerHTML = filtered.map(u => {
    const isSelf = u.username.toLowerCase() === curUser;
    const isAdmin = u.role === 'ADMIN';
    return `
      <tr>
        <td class="mono" style="font-weight:700;">${escapeHtml(u.username)}</td>
        <td><strong>${escapeHtml(u.fullName)}</strong></td>
        <td>${escapeHtml(u.department || '-')}</td>
        <td><span class="chip ${isAdmin ? 'chip-admin' : 'chip-staff'}">${isAdmin ? 'ผู้ดูแลระบบ (Admin)' : 'พนักงาน (Staff)'}</span></td>
        <td class="num-col">
          <div class="row-actions">
            <button type="button" class="btn btn-sm" data-edit-user="${escapeHtml(u.username)}">แก้ไข</button>
            <button
              type="button"
              class="btn btn-sm btn-danger"
              data-delete-user="${escapeHtml(u.username)}"
              ${isSelf ? 'disabled title="ไม่สามารถลบบัญชีที่กำลังใช้งานอยู่ได้"' : ''}
            >${isSelf ? 'บัญชีปัจจุบัน' : 'ลบผู้ใช้'}</button>
          </div>
        </td>
      </tr>
    `;
  }).join('');

  $('usersMobileCards').innerHTML = filtered.map(u => {
    const isSelf = u.username.toLowerCase() === curUser;
    const isAdmin = u.role === 'ADMIN';
    return `
      <article class="item-card">
        <div class="item-card-top">
          <div>
            <span class="mono lookup-meta">${escapeHtml(u.username)}</span>
            <h3 style="margin:2px 0 0; font-size:1rem;">${escapeHtml(u.fullName)}</h3>
          </div>
          <span class="chip ${isAdmin ? 'chip-admin' : 'chip-staff'}">${isAdmin ? 'Admin' : 'Staff'}</span>
        </div>
        <div class="item-card-meta">
          <span>แผนก: ${escapeHtml(u.department || '-')}</span>
        </div>
        <div class="item-card-actions">
          <button type="button" class="btn btn-sm" data-edit-user="${escapeHtml(u.username)}">แก้ไข</button>
          <button
            type="button"
            class="btn btn-sm btn-danger"
            data-delete-user="${escapeHtml(u.username)}"
            ${isSelf ? 'disabled' : ''}
          >${isSelf ? 'บัญชีปัจจุบัน' : 'ลบผู้ใช้'}</button>
        </div>
      </article>
    `;
  }).join('');
}

function openUserDialog(usernameToEdit = null) {
  $('userForm').reset();
  renderSelectOptions();

  if (usernameToEdit) {
    const u = state.users.find(x => x.username.toLowerCase() === String(usernameToEdit).toLowerCase());
    if (!u) return;
    $('userDialogTitle').textContent = 'แก้ไขข้อมูลผู้ใช้งาน';
    $('userIsEdit').value = 'true';
    $('userOriginalUsername').value = u.username;
    $('newUsername').value = u.username;
    $('newUsername').disabled = true;
    $('newUserPasswordLabel').textContent = 'รหัสผ่านใหม่ (เว้นว่างหากไม่เปลี่ยน)';
    $('newUserPassword').required = false;
    $('newUserPassword').placeholder = 'เว้นว่างไว้หากไม่ต้องการเปลี่ยนรหัสผ่าน';
    $('newUserFullName').value = u.fullName || '';
    if (u.department && state.departments.includes(u.department)) {
      $('newUserDepartment').value = u.department;
    }
    $('newUserRole').value = u.role === 'ADMIN' ? 'ADMIN' : 'STAFF';
    $('userDialog').showModal();
    $('newUserFullName').focus();
  } else {
    $('userDialogTitle').textContent = 'เพิ่มผู้ใช้งานใหม่';
    $('userIsEdit').value = 'false';
    $('userOriginalUsername').value = '';
    $('newUsername').disabled = false;
    $('newUserPasswordLabel').textContent = 'รหัสผ่าน *';
    $('newUserPassword').required = true;
    $('newUserPassword').placeholder = 'อย่างน้อย 4 ตัวอักษร';
    $('userDialog').showModal();
    $('newUsername').focus();
  }
}

function renderToolsView() {
  const q = ($('toolSearchInput').value || '').trim().toLowerCase();
  const statusFilter = $('toolStatusFilter').value;

  const filtered = state.tools.filter(t => {
    if (statusFilter && t.status !== statusFilter) return false;
    if (!q) return true;
    return t.toolId.toLowerCase().includes(q) ||
      t.name.toLowerCase().includes(q) ||
      (t.serialNo || '').toLowerCase().includes(q) ||
      (t.borrower || '').toLowerCase().includes(q) ||
      (t.location || '').toLowerCase().includes(q);
  });

  const isEmpty = filtered.length === 0;
  $('toolsEmptyState').hidden = !isEmpty;
  $('toolsGrid').hidden = isEmpty;

  if (isEmpty) {
    $('toolsPagination').hidden = true;
  } else {
    const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
    if (state.toolsPage > totalPages) state.toolsPage = totalPages;
    if (state.toolsPage < 1) state.toolsPage = 1;
    const pageSlice = filtered.slice((state.toolsPage - 1) * PAGE_SIZE, state.toolsPage * PAGE_SIZE);

    const isAdmin = isAdminUser();
    $('toolsGrid').innerHTML = pageSlice.map(t => {
      const isBorrowed = t.status === 'BORROWED';
      const isOverdue = isToolOverdue(t);
      const photoHtml = t.photo
        ? `<button type="button" class="tool-photo-btn" data-view-tool-photo="${escapeHtml(t.toolId)}" aria-label="กดดูรูปภาพขนาดใหญ่ของ ${escapeHtml(t.name)}">
             <img src="${escapeHtml(t.photo)}" width="320" height="200" alt="รูปอุปกรณ์ ${escapeHtml(t.name)}">
             <span class="tool-photo-hint" aria-hidden="true">กดดูรูป</span>
           </button>`
        : `<div class="tool-photo-empty" aria-hidden="true">
             <svg width="28" height="28" viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="square">
               <path d="M13.5 3.5a3.5 3.5 0 0 0-4.4 4.4L3 14v3h3l6.1-6.1a3.5 3.5 0 0 0 4.4-4.4l-2 2-2-2 2-2Z"></path>
             </svg>
             <span>ไม่มีรูปภาพ</span>
           </div>`;

      const borrowInfoHtml = isBorrowed
        ? `<div class="tool-borrow-box">
             <div><strong>กำลังถูกยืมโดย:</strong> ${escapeHtml(t.borrower)} (${escapeHtml(t.borrowerDept || '-')})</div>
             <div>ยืมเมื่อ: ${formatDateTime(t.borrowedAt)}${t.dueDate ? ` | กำหนดคืน: <span class="mono">${escapeHtml(t.dueDate)}</span>` : ''}</div>
           </div>`
        : '';

      return `
        <article class="tool-card ${isBorrowed ? 'is-borrowed' : ''} ${isOverdue ? 'is-overdue' : ''}">
          <div class="tool-photo-wrap">${photoHtml}</div>
          <div class="tool-card-body">
            <div class="tool-card-head">
              <div>
                <span class="mono lookup-meta">${escapeHtml(t.toolId)}</span>
                <h3>${escapeHtml(t.name)}</h3>
              </div>
              <div style="display:flex; gap:4px; flex-wrap:wrap; justify-content:flex-end;">
                <span class="chip ${isBorrowed ? 'chip-out' : 'chip-ok'}">${isBorrowed ? 'ถูกยืมแล้ว' : 'ว่าง (พร้อมยืม)'}</span>
                ${isOverdue ? '<span class="chip chip-overdue">เกินกำหนดคืน</span>' : ''}
              </div>
            </div>
            <div class="item-card-meta">
              <span>หมวด: ${escapeHtml(t.category || '-')}</span>
              ${t.serialNo ? `<span class="mono">S/N: ${escapeHtml(t.serialNo)}</span>` : ''}
              <span>เก็บ: ${escapeHtml(t.location || '-')}</span>
            </div>
            ${t.note ? `<div class="lookup-meta">${escapeHtml(t.note)}</div>` : ''}
            ${borrowInfoHtml}
          </div>
          <div class="tool-card-foot">
            ${isBorrowed
              ? `<button type="button" class="btn btn-sm btn-out tool-primary-action" data-return-tool="${escapeHtml(t.toolId)}">รับคืนอุปกรณ์</button>`
              : `<button type="button" class="btn btn-sm btn-primary tool-primary-action" data-borrow-tool="${escapeHtml(t.toolId)}">ยืมอุปกรณ์</button>`
            }
            ${isAdmin ? `<button type="button" class="btn btn-sm" data-edit-tool="${escapeHtml(t.toolId)}">แก้ไข</button>` : ''}
            ${isAdmin ? `<button type="button" class="btn btn-sm btn-danger" data-delete-tool="${escapeHtml(t.toolId)}" ${isBorrowed ? 'disabled title="ต้องรับคืนก่อนจึงจะลบได้"' : ''}>ลบ</button>` : ''}
          </div>
        </article>
      `;
    }).join('');

    renderPagination('toolsPagination', filtered.length, state.toolsPage, 'tools');
  }

  // Render Tool Borrow/Return Logs (10 per page)
  const logs = state.toolLogs || [];
  const logsEmpty = logs.length === 0;
  $('toolLogsEmptyState').hidden = !logsEmpty;
  $('toolLogsTableWrap').hidden = logsEmpty;
  $('toolLogsMobileCards').hidden = logsEmpty;

  if (logsEmpty) {
    $('toolLogsPagination').hidden = true;
    return;
  }

  const totalLogPages = Math.max(1, Math.ceil(logs.length / PAGE_SIZE));
  if (state.toolLogsPage > totalLogPages) state.toolLogsPage = totalLogPages;
  if (state.toolLogsPage < 1) state.toolLogsPage = 1;
  const logSlice = logs.slice((state.toolLogsPage - 1) * PAGE_SIZE, state.toolLogsPage * PAGE_SIZE);

  $('toolLogsTableBody').innerHTML = logSlice.map(l => {
    const isBorrow = l.action === 'BORROW';
    const sigBtn = l.signature
      ? `<button type="button" class="btn btn-sm" data-view-tool-sig="${escapeHtml(l.logId)}">ดูลายเซ็น</button>`
      : '';
    return `
      <tr>
        <td style="white-space:nowrap;">${formatDateTime(l.timestamp)}</td>
        <td><span class="chip ${isBorrow ? 'chip-out' : 'chip-in'}">${isBorrow ? 'ยืมออก' : 'รับคืน'}</span></td>
        <td>
          <strong>${escapeHtml(l.toolName)}</strong>
          <div class="lookup-meta mono">${escapeHtml(l.toolId)}</div>
        </td>
        <td>
          <div>${escapeHtml(l.actor || '-')}</div>
          <div class="lookup-meta">${escapeHtml(l.department || '-')}</div>
        </td>
        <td class="mono">${escapeHtml(l.dueDate || '-')}</td>
        <td>
          <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
            ${sigBtn}
            <span>${escapeHtml(l.note || (sigBtn ? '' : '-'))}</span>
          </div>
        </td>
      </tr>
    `;
  }).join('');

  $('toolLogsMobileCards').innerHTML = logSlice.map(l => {
    const isBorrow = l.action === 'BORROW';
    const sigBtn = l.signature
      ? `<button type="button" class="btn btn-sm" data-view-tool-sig="${escapeHtml(l.logId)}">ดูลายเซ็น</button>`
      : '';
    return `
      <article class="item-card">
        <div class="item-card-top">
          <div>
            <span class="chip ${isBorrow ? 'chip-out' : 'chip-in'}">${isBorrow ? 'ยืมออก' : 'รับคืน'}</span>
            <h3 style="margin:6px 0 0; font-size:0.98rem;">${escapeHtml(l.toolName)}</h3>
          </div>
          <span class="mono lookup-meta">${escapeHtml(l.toolId)}</span>
        </div>
        <div class="item-card-meta">
          <span>${formatDateTime(l.timestamp)}</span>
          <span>ผู้ทำรายการ: ${escapeHtml(l.actor || '-')} (${escapeHtml(l.department || '-')})</span>
          ${l.dueDate ? `<span>กำหนดคืน: <strong class="mono">${escapeHtml(l.dueDate)}</strong></span>` : ''}
          ${l.note ? `<span>หมายเหตุ: ${escapeHtml(l.note)}</span>` : ''}
        </div>
        ${sigBtn ? `<div>${sigBtn}</div>` : ''}
      </article>
    `;
  }).join('');

  renderPagination('toolLogsPagination', logs.length, state.toolLogsPage, 'toolLogs');
}

function openToolDialog(toolIdToEdit = null) {
  if (toolIdToEdit && !isAdminUser()) return;
  $('toolForm').reset();
  renderSelectOptions();
  $('toolPhotoData').value = '';
  $('toolPhotoPreview').innerHTML = '<span class="field-hint">ยังไม่ได้เลือกรูปภาพ</span>';
  $('removeToolPhotoBtn').hidden = true;

  if (toolIdToEdit) {
    const t = state.tools.find(x => x.toolId === toolIdToEdit);
    if (!t) return;
    $('toolDialogTitle').textContent = 'แก้ไขข้อมูลอุปกรณ์';
    $('toolIsEdit').value = 'true';
    $('toolOriginalId').value = t.toolId;
    $('toolIdInput').value = t.toolId;
    $('toolNameInput').value = t.name;
    $('toolCategoryInput').value = t.category || state.toolCategories[0] || 'เครื่องมือช่าง';
    $('toolSerialInput').value = t.serialNo || '';
    $('toolLocationInput').value = t.location || '';
    $('toolNoteInput').value = t.note || '';
    if (t.photo) {
      $('toolPhotoData').value = t.photo;
      $('toolPhotoPreview').innerHTML = `<img src="${escapeHtml(t.photo)}" width="320" height="180" alt="ตัวอย่างรูปอุปกรณ์">`;
      $('removeToolPhotoBtn').hidden = false;
    }
  } else {
    $('toolDialogTitle').textContent = 'เพิ่มอุปกรณ์และเครื่องมือใหม่';
    $('toolIsEdit').value = 'false';
    $('toolOriginalId').value = '';
  }

  $('toolDialog').showModal();
  $('toolNameInput').focus();
}

function openBorrowDialog(toolId) {
  const t = state.tools.find(x => x.toolId === toolId);
  if (!t) return;
  if (t.status === 'BORROWED') {
    showToast(`อุปกรณ์นี้ถูกยืมอยู่โดย ${t.borrower} ไม่สามารถยืมซ้ำได้จนกว่าจะคืน`, true);
    return;
  }
  $('borrowForm').reset();
  renderSelectOptions();
  clearBorrowSignaturePad();
  $('borrowToolId').value = t.toolId;
  $('borrowToolSummary').textContent = `อุปกรณ์: ${t.name} (${t.toolId})`;
  $('borrowerNameInput').value = (state.currentUser && state.currentUser.fullName) || '';
  if (state.currentUser && state.currentUser.department && state.departments.includes(state.currentUser.department)) {
    $('borrowerDeptInput').value = state.currentUser.department;
  }
  $('borrowDialog').showModal();
  $('borrowerNameInput').focus();
}

function openToolPhotoViewer(toolId) {
  const t = state.tools.find(x => x.toolId === toolId);
  if (!t || !t.photo) return;
  $('photoDialogTitle').textContent = t.name;
  $('photoDialogMeta').innerHTML = `
    รหัส: <strong class="mono">${escapeHtml(t.toolId)}</strong>
    ${t.serialNo ? ` | S/N: <span class="mono">${escapeHtml(t.serialNo)}</span>` : ''}
    | สถานะ: <strong>${t.status === 'BORROWED' ? 'ถูกยืมแล้ว (' + escapeHtml(t.borrower) + ')' : 'ว่าง (พร้อมยืม)'}</strong>
  `;
  const img = $('photoDialogImg');
  img.src = t.photo;
  img.alt = 'รูปภาพอุปกรณ์ ' + t.name;
  $('photoDialog').showModal();
}

function openReturnDialog(toolId) {
  const t = state.tools.find(x => x.toolId === toolId);
  if (!t || t.status !== 'BORROWED') return;
  $('returnForm').reset();
  $('returnToolId').value = t.toolId;
  $('returnToolSummary').innerHTML = `
    <strong>${escapeHtml(t.name)}</strong> (<span class="mono">${escapeHtml(t.toolId)}</span>)<br>
    ผู้ยืม: <strong>${escapeHtml(t.borrower)}</strong> (${escapeHtml(t.borrowerDept || '-')}) | ยืมเมื่อ ${formatDateTime(t.borrowedAt)}
  `;
  $('returnDialog').showModal();
  $('returnNoteInput').focus();
}

function renderAll() {
  renderConnectionStatus();
  renderSummary();
  renderSelectOptions();
  renderDashboardPanels();
  renderSlip();
  renderItemsView();
  renderToolsView();
  renderHistoryView();
  renderAlertsView();
  renderUsersView();
  renderAdminSettingsView();
}

// ---------- Navigation & Sidebar Drawer ----------
function closeMobileDrawer(returnFocus = false) {
  const sidebar = $('appSidebar');
  const backdrop = $('sidebarBackdrop');
  const trigger = $('mobileMenuBtn');
  if (sidebar.classList.contains('is-open')) {
    sidebar.classList.remove('is-open');
    backdrop.classList.remove('is-open');
    trigger.setAttribute('aria-expanded', 'false');
    if (returnFocus) trigger.focus();
  }
}

function switchView(viewName) {
  if ((viewName === 'reports' || viewName === 'users' || viewName === 'admin-settings') && !isAdminUser()) {
    showToast('เมนูนี้สำหรับผู้ดูแลระบบเท่านั้น', true);
    return;
  }

  state.activeView = viewName;
  $('activePageHeading').textContent = VIEW_TITLES[viewName] || 'คลังอุปกรณ์สำนักงาน';

  document.querySelectorAll('.view-panel').forEach(panel => {
    panel.hidden = panel.id !== 'view-' + viewName;
  });
  document.querySelectorAll('[data-view]').forEach(btn => {
    btn.setAttribute('aria-selected', String(btn.dataset.view === viewName));
  });

  closeMobileDrawer(false);

  if (viewName === 'reports') {
    if (!$('reportStartDate').value && !$('reportEndDate').value) {
      setReportPreset('month');
    } else {
      loadReportForRange();
    }
  } else if (viewName === 'admin-settings') {
    renderAdminSettingsView();
  }
}

function setTxMode(mode) {
  if (mode === 'ADJUST' && !isAdminUser()) {
    mode = 'OUT';
  }
  state.txMode = mode;
  document.querySelectorAll('.mode-btn').forEach(btn => {
    btn.setAttribute('aria-pressed', String(btn.dataset.mode === mode));
  });
  const submitBtn = $('submitTxBtn');
  submitBtn.classList.remove('btn-out', 'btn-primary');
  if (mode === 'OUT') {
    submitBtn.textContent = 'ยืนยันเบิกออก';
    submitBtn.classList.add('btn-out');
    $('signatureSection').hidden = false;
  } else if (mode === 'IN') {
    submitBtn.textContent = 'ยืนยันรับเข้า';
    submitBtn.classList.add('btn-primary');
    $('signatureSection').hidden = true;
  } else {
    submitBtn.textContent = 'ยืนยันปรับยอด';
    submitBtn.classList.add('btn-primary');
    $('signatureSection').hidden = true;
  }
  renderSlip();
}

function addItemToSlip(sku, increment = 1) {
  const normalized = String(sku || '').trim().toUpperCase();
  const item = state.items.find(i => i.sku.toUpperCase() === normalized);
  if (!item) {
    showToast('ไม่พบรหัสบาร์โค้ด ' + normalized + ' ในคลัง (เพิ่มสินค้าใหม่ก่อนใช้งาน)', true);
    return false;
  }

  const existing = state.slip.find(s => s.sku === item.sku);
  if (existing) {
    if (state.txMode === 'ADJUST') {
      showToast('มี ' + item.name + ' อยู่ในรายการแล้ว');
    } else {
      existing.qty += increment;
      showToast(`เพิ่ม ${item.name} เป็น ${existing.qty} ${item.unit}`);
    }
  } else {
    const defaultQty = state.txMode === 'ADJUST' ? item.qty : Math.max(1, increment);
    state.slip.push({ sku: item.sku, qty: defaultQty });
    showToast(`เพิ่ม ${item.name} ลงรายการแล้ว`);
  }

  renderSlip();
  return true;
}

// ---------- Barcode Scanner (1D Product Barcodes + QR) ----------
async function openScannerDialog(target = 'counter') {
  scannerTarget = target;
  const dialog = $('scannerDialog');
  $('scannerDialogTitle').textContent = target === 'itemForm'
    ? 'สแกนบาร์โค้ดเพื่อเพิ่มสินค้าใหม่'
    : 'สแกนบาร์โค้ดสินค้า';
  $('scannerStatus').textContent = 'กำลังโหลดตัวสแกนและขอสิทธิ์เปิดกล้อง...';
  $('qrReader').innerHTML = '<span>กำลังเตรียมกล้อง...</span>';
  dialog.showModal();

  try {
    await loadScriptOnce('https://unpkg.com/html5-qrcode@2.3.8/html5-qrcode.min.js');
    if (!window.Html5Qrcode) throw new Error('โหลดตัวสแกนไม่สำเร็จ');

    const F = window.Html5QrcodeSupportedFormats;
    const formatsToSupport = F ? [
      F.EAN_13,
      F.EAN_8,
      F.UPC_A,
      F.UPC_E,
      F.CODE_128,
      F.CODE_39,
      F.ITF,
      F.QR_CODE
    ] : undefined;

    html5QrInstance = new window.Html5Qrcode('qrReader', formatsToSupport ? { formatsToSupport } : undefined);
    await html5QrInstance.start(
      { facingMode: 'environment' },
      { fps: 12, qrbox: { width: 280, height: 120 } },
      (decodedText) => handleScannedCode(decodedText),
      () => {}
    );
    $('scannerStatus').textContent = 'กล้องพร้อมใช้งาน นำบาร์โค้ดบนตัวสินค้ามาจ่อในกรอบแนวนอน';
  } catch (err) {
    $('qrReader').innerHTML = '<span style="padding:16px; text-align:center;">ไม่สามารถเปิดกล้องได้ในอุปกรณ์นี้ ใช้ช่องกรอกเลขบาร์โค้ดด้านล่างแทนได้ครับ</span>';
    $('scannerStatus').textContent = 'รายละเอียด: ' + err.message;
  }
}

async function stopScanner() {
  if (html5QrInstance) {
    try {
      await html5QrInstance.stop();
      await html5QrInstance.clear();
    } catch (_) {}
    html5QrInstance = null;
  }
}

function handleScannedCode(rawText) {
  const code = String(rawText || '').trim();
  if (!code) return;

  if (scannerTarget === 'itemForm') {
    $('itemSku').value = code;
    const exists = state.items.find(i => i.sku.toUpperCase() === code.toUpperCase());
    stopScanner();
    $('scannerDialog').close();
    if (exists && $('itemIsEdit').value !== 'true') {
      showToast(`บาร์โค้ด ${code} มีอยู่แล้ว (${exists.name})`, true);
    } else {
      showToast('อ่านบาร์โค้ด ' + code + ' เรียบร้อยแล้ว');
      $('itemName').focus();
    }
    return;
  }

  if (addItemToSlip(code, 1)) {
    stopScanner();
    $('scannerDialog').close();
  }
}

function openSignaturePreview(txId) {
  const tx = state.transactions.find(t => t.txId === txId) || state.reportTx.find(t => t.txId === txId);
  if (!tx || !tx.signature) return;

  $('sigMetaInfo').innerHTML = `
    <strong>${escapeHtml(tx.itemName)}</strong> (<span class="mono">${escapeHtml(tx.sku)}</span>)<br>
    จำนวนเบิก: <strong class="mono">${Math.abs(tx.qtyChange)}</strong> | ผู้เบิก: <strong>${escapeHtml(tx.actor)}</strong> (${escapeHtml(tx.department || '-')})<br>
    เวลา: ${formatDateTime(tx.timestamp)}
  `;
  $('sigPreviewImg').src = tx.signature;
  $('signatureDialog').showModal();
}

function openToolSignaturePreview(logId) {
  const log = (state.toolLogs || []).find(l => l.logId === logId);
  if (!log || !log.signature) return;

  $('sigMetaInfo').innerHTML = `
    <strong>${escapeHtml(log.toolName)}</strong> (<span class="mono">${escapeHtml(log.toolId)}</span>)<br>
    ผู้ยืม: <strong>${escapeHtml(log.actor || '-')}</strong> (${escapeHtml(log.department || '-')})${log.dueDate ? ` | กำหนดคืน: <span class="mono">${escapeHtml(log.dueDate)}</span>` : ''}<br>
    เวลา: ${formatDateTime(log.timestamp)}
  `;
  $('sigPreviewImg').src = log.signature;
  $('signatureDialog').showModal();
}

function openItemDialog(skuToEdit = null) {
  if (skuToEdit && !isAdminUser()) return;
  const form = $('itemForm');
  form.reset();
  renderSelectOptions();

  if (skuToEdit) {
    const item = state.items.find(i => i.sku === skuToEdit);
    if (!item) return;
    $('itemDialogTitle').textContent = 'แก้ไขข้อมูลสินค้า';
    $('itemIsEdit').value = 'true';
    $('itemOriginalSku').value = item.sku;
    $('itemSku').value = item.sku;
    $('itemName').value = item.name;
    $('itemCategory').value = item.category || state.categories[0];
    $('itemUnit').value = item.unit || 'ชิ้น';
    $('itemMinStock').value = item.minStock;
    $('itemLocation').value = item.location || '';
    if ($('itemExpiryDate')) $('itemExpiryDate').value = item.expiryDate || '';
    $('itemNote').value = item.note || '';
    $('itemQtyWrap').hidden = true;
  } else {
    $('itemDialogTitle').textContent = 'เพิ่มสินค้าใหม่';
    $('itemIsEdit').value = 'false';
    $('itemOriginalSku').value = '';
    $('itemQtyWrap').hidden = false;
    $('itemQty').value = 0;
    $('itemMinStock').value = 5;
    if ($('itemExpiryDate')) $('itemExpiryDate').value = '';
  }

  $('itemDialog').showModal();
  $('itemSku').focus();
}

function exportCsvList(list, filenamePrefix) {
  if (!list || list.length === 0) {
    showToast('ยังไม่มีรายการสำหรับส่งออก', true);
    return;
  }
  const headers = ['รหัสรายการ', 'วัน-เวลา', 'ประเภท', 'รหัสบาร์โค้ด/SKU', 'ชื่อสินค้า', 'จำนวนเปลี่ยนแปลง', 'คงเหลือหลังทำ', 'ผู้ทำรายการ', 'แผนก', 'เลขที่เอกสาร', 'หมายเหตุ', 'มีลายเซ็น'];
  const esc = (v) => '"' + String(v ?? '').replace(/"/g, '""') + '"';
  const rows = list.map(t => [
    t.txId, formatDateTime(t.timestamp), t.type, t.sku, t.itemName,
    t.qtyChange, t.qtyAfter, t.actor, t.department, t.refNo, t.note, t.signature ? 'เซ็นแล้ว' : '-'
  ].map(esc).join(','));

  const csv = '\uFEFF' + [headers.map(esc).join(','), ...rows].join('\r\n');
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${filenamePrefix}-${new Date().toISOString().slice(0, 10)}.csv`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
  showToast('ดาวน์โหลดไฟล์ CSV (Excel) เรียบร้อยแล้ว');
}

// ---------- Theme ----------
function applyTheme(theme) {
  document.documentElement.setAttribute('data-theme', theme);
  localStorage.setItem(STORAGE_KEYS.theme, theme);
  const icon = $('themeIcon');
  if (!icon) return;
  if (theme === 'dark') {
    icon.innerHTML = '<circle cx="10" cy="10" r="4"></circle><path d="M10 2v2M10 16v2M2 10h2M16 10h2M4.3 4.3l1.4 1.4M14.3 14.3l1.4 1.4M15.7 4.3l-1.4 1.4M5.7 14.3l-1.4 1.4"></path>';
  } else {
    icon.innerHTML = '<path d="M16.5 12.2A7 7 0 0 1 7.8 3.5a7 7 0 1 0 8.7 8.7Z"></path>';
  }
}

function initTheme() {
  const saved = localStorage.getItem(STORAGE_KEYS.theme);
  if (saved === 'dark' || saved === 'light') {
    applyTheme(saved);
  } else {
    applyTheme('light');
  }
}

// ---------- Event Bindings ----------
function bindEvents() {
  // Login & Logout
  $('loginForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const errBox = $('loginError');
    errBox.hidden = true;
    const username = $('loginUsername').value.trim();
    const password = $('loginPassword').value;
    if (!username || !password) {
      errBox.textContent = 'กรุณากรอกชื่อผู้ใช้และรหัสผ่าน';
      errBox.hidden = false;
      return;
    }

    const btn = $('loginSubmitBtn');
    btn.disabled = true;
    btn.textContent = 'กำลังตรวจสอบ...';
    try {
      const { user, token } = await apiLogin(username, password);
      state.currentUser = user;
      state.authToken = token || '';
      localStorage.setItem(STORAGE_KEYS.sessionUser, JSON.stringify({
        user,
        token: state.authToken,
        expiresAt: Date.now() + SESSION_TTL_MS
      }));
      $('loginPassword').value = '';
      renderAuthState();
      switchView('dashboard');
      await fetchBootstrap();
      showToast('ยินดีต้อนรับคุณ ' + user.fullName);
    } catch (err) {
      errBox.textContent = err.message;
      errBox.hidden = false;
    } finally {
      btn.disabled = false;
      btn.textContent = 'เข้าสู่ระบบ';
    }
  });

  $('logoutBtn').addEventListener('click', () => {
    state.currentUser = null;
    state.authToken = '';
    state.slip = [];
    localStorage.removeItem(STORAGE_KEYS.sessionUser);
    sessionStorage.removeItem(STORAGE_KEYS.sessionUser);
    clearSignaturePad();
    clearBorrowSignaturePad();
    closeMobileDrawer(false);
    renderAuthState();
    $('loginUsername').focus();
    showToast('ออกจากระบบเรียบร้อยแล้ว');
  });

  $('changePwdBtn').addEventListener('click', () => {
    if (!state.currentUser || state.currentUser.role !== 'ADMIN') return;
    $('passwordForm').reset();
    closeMobileDrawer(false);
    $('passwordDialog').showModal();
    $('curPwdInput').focus();
  });

  $('passwordForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!state.currentUser || state.currentUser.role !== 'ADMIN') return;
    const currentPassword = $('curPwdInput').value;
    const newPassword = $('newPwdInput').value;
    const confirmPassword = $('confirmPwdInput').value;

    if (newPassword.length < 4) {
      showToast('รหัสผ่านใหม่ต้องมีอย่างน้อย 4 ตัวอักษร', true);
      return;
    }
    if (newPassword !== confirmPassword) {
      showToast('รหัสผ่านใหม่และยืนยันรหัสผ่านไม่ตรงกัน', true);
      return;
    }

    try {
      await apiChangePassword({
        username: state.currentUser.username,
        currentPassword,
        newPassword
      });
      $('passwordDialog').close();
      showToast('เปลี่ยนรหัสผ่านเรียบร้อยแล้ว');
    } catch (err) {
      showToast(err.message, true);
    }
  });

  // Login screen theme toggle
  $('loginThemeBtn').addEventListener('click', () => {
    const next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
    applyTheme(next);
  });

  // Dashboard quick-action shortcuts
  $('dashGoOutBtn').addEventListener('click', () => {
    switchView('counter');
    setTxMode('OUT');
    $('quickScanInput').focus();
  });

  $('dashGoInBtn').addEventListener('click', () => {
    switchView('counter');
    setTxMode('IN');
    $('quickScanInput').focus();
  });

  $('dashAddItemBtn').addEventListener('click', () => openItemDialog(null));

  // Sidebar collapse & mobile drawer
  $('sidebarCollapseBtn').addEventListener('click', () => {
    const shell = $('appShell');
    const collapsed = shell.classList.toggle('is-collapsed');
    $('sidebarCollapseBtn').setAttribute('aria-expanded', String(!collapsed));
  });

  $('mobileMenuBtn').addEventListener('click', () => {
    const sidebar = $('appSidebar');
    const backdrop = $('sidebarBackdrop');
    const isOpen = sidebar.classList.toggle('is-open');
    backdrop.classList.toggle('is-open', isOpen);
    $('mobileMenuBtn').setAttribute('aria-expanded', String(isOpen));
  });

  $('sidebarBackdrop').addEventListener('click', () => closeMobileDrawer(true));

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeMobileDrawer(true);
  });

  // Navigation tabs (sidebar + mobile bottom nav + dashboard jump buttons)
  document.querySelectorAll('[data-view]').forEach(btn => {
    btn.addEventListener('click', () => switchView(btn.dataset.view));
  });

  // Theme & Sync
  $('themeToggleBtn').addEventListener('click', () => {
    const next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
    applyTheme(next);
  });

  $('syncBtn').addEventListener('click', fetchBootstrap);
  $('retrySyncBtn').addEventListener('click', fetchBootstrap);

  // Settings dialog (Admin only)
  $('connStatusBtn').addEventListener('click', () => {
    if (!state.currentUser || state.currentUser.role !== 'ADMIN') return;
    $('gasUrlInput').value = state.gasUrl || '';
    $('gasPinInput').value = state.gasPin || '';
    $('connTestResult').textContent = '';
    $('settingsDialog').showModal();
  });

  $('testConnBtn').addEventListener('click', async () => {
    const urlStr = $('gasUrlInput').value.trim();
    const pinStr = $('gasPinInput').value.trim();
    const out = $('connTestResult');
    if (!urlStr) {
      out.textContent = 'ยังไม่ได้กรอก URL (จะทำงานในโหมดทดลอง Local)';
      return;
    }
    out.textContent = 'กำลังทดสอบการเชื่อมต่อ...';
    try {
      const u = new URL(urlStr);
      u.searchParams.set('action', 'ping');
      if (pinStr) u.searchParams.set('pin', pinStr);
      const res = await fetch(u.toString());
      const data = await res.json();
      if (data.ok) {
        out.textContent = 'เชื่อมต่อสำเร็จ! ชื่อไฟล์ Google Sheets: ' + data.spreadsheet;
      } else {
        out.textContent = 'ไม่สำเร็จ: ' + (data.error || 'ไม่ทราบสาเหตุ');
      }
    } catch (err) {
      out.textContent = 'เชื่อมต่อไม่สำเร็จ: ' + err.message;
    }
  });

  $('settingsForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!state.currentUser || state.currentUser.role !== 'ADMIN') return;
    state.gasUrl = $('gasUrlInput').value.trim();
    state.gasPin = $('gasPinInput').value.trim();
    localStorage.setItem(STORAGE_KEYS.gasUrl, state.gasUrl);
    localStorage.setItem(STORAGE_KEYS.gasPin, state.gasPin);
    $('settingsDialog').close();
    if (state.currentUser) await fetchBootstrap();
    showToast(isSheetsConnected() ? 'เชื่อมต่อ Google Sheets แล้ว' : 'สลับกลับเป็นโหมดทดลอง (Local)');
  });

  // Close dialogs
  document.querySelectorAll('[data-close-dialog]').forEach(btn => {
    btn.addEventListener('click', () => {
      const id = btn.dataset.closeDialog;
      if (id === 'scannerDialog') stopScanner();
      $(id).close();
    });
  });

  $('scannerDialog').addEventListener('close', stopScanner);

  $('photoDialog').addEventListener('click', (e) => {
    if (e.target === $('photoDialog')) $('photoDialog').close();
  });

  // Mode buttons & Signature clear
  document.querySelectorAll('.mode-btn').forEach(btn => {
    btn.addEventListener('click', () => setTxMode(btn.dataset.mode));
  });

  $('clearSignatureBtn').addEventListener('click', clearSignaturePad);
  if ($('clearBorrowSigBtn')) {
    $('clearBorrowSigBtn').addEventListener('click', clearBorrowSignaturePad);
  }

  // Quick scan & autocomplete lookup
  const scanInput = $('quickScanInput');
  const lookupBox = $('lookupResults');

  scanInput.addEventListener('input', () => {
    const q = scanInput.value.trim().toLowerCase();
    if (!q) {
      lookupBox.hidden = true;
      return;
    }
    const matches = state.items.filter(i =>
      i.sku.toLowerCase().includes(q) || i.name.toLowerCase().includes(q)
    ).slice(0, 6);

    if (matches.length === 0) {
      lookupBox.innerHTML = `<div class="lookup-item"><span>ไม่พบสินค้าที่ตรงกับ "${escapeHtml(q)}"</span></div>`;
    } else {
      lookupBox.innerHTML = matches.map(i => `
        <button type="button" class="lookup-item" data-pick-sku="${escapeHtml(i.sku)}">
          <div>
            <strong>${escapeHtml(i.name)}</strong>
            <div class="lookup-meta mono">${escapeHtml(i.sku)} | ${escapeHtml(i.location || '-')}</div>
          </div>
          <span class="mono"><strong>${i.qty}</strong> ${escapeHtml(i.unit)}</span>
        </button>
      `).join('');
    }
    lookupBox.hidden = false;
  });

  scanInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      const q = scanInput.value.trim();
      if (!q) return;
      const exact = state.items.find(i => i.sku.toUpperCase() === q.toUpperCase());
      const first = exact || state.items.find(i =>
        i.sku.toLowerCase().includes(q.toLowerCase()) || i.name.toLowerCase().includes(q.toLowerCase())
      );
      if (first) {
        addItemToSlip(first.sku, 1);
        scanInput.value = '';
        lookupBox.hidden = true;
      } else {
        showToast('ไม่พบสินค้า: ' + q, true);
      }
    } else if (e.key === 'Escape') {
      lookupBox.hidden = true;
    }
  });

  lookupBox.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-pick-sku]');
    if (!btn) return;
    addItemToSlip(btn.dataset.pickSku, 1);
    scanInput.value = '';
    lookupBox.hidden = true;
    scanInput.focus();
  });

  document.addEventListener('click', (e) => {
    if (!e.target.closest('.scan-input-wrap')) {
      lookupBox.hidden = true;
    }
  });

  // Barcode scanner triggers (Counter + Add Item modal)
  $('openScannerBtn').addEventListener('click', () => openScannerDialog('counter'));
  $('scanItemBarcodeBtn').addEventListener('click', () => openScannerDialog('itemForm'));
  $('manualQrApplyBtn').addEventListener('click', () => {
    const val = $('manualQrInput').value.trim();
    if (!val) return;
    handleScannedCode(val);
    $('manualQrInput').value = '';
  });

  // Slip actions
  $('slipList').addEventListener('click', (e) => {
    const dec = e.target.closest('[data-slip-dec]');
    if (dec) {
      const line = state.slip.find(s => s.sku === dec.dataset.slipDec);
      if (line) {
        line.qty = Math.max(state.txMode === 'ADJUST' ? 0 : 1, line.qty - 1);
        renderSlip();
      }
      return;
    }
    const inc = e.target.closest('[data-slip-inc]');
    if (inc) {
      const line = state.slip.find(s => s.sku === inc.dataset.slipInc);
      const item = state.items.find(i => i.sku === inc.dataset.slipInc);
      if (line && item) {
        if (state.txMode === 'OUT' && line.qty >= item.qty) {
          showToast('เบิกได้สูงสุดตามยอดคงเหลือ (' + item.qty + ')', true);
        } else {
          line.qty += 1;
          renderSlip();
        }
      }
      return;
    }
    const rem = e.target.closest('[data-slip-remove]');
    if (rem) {
      state.slip = state.slip.filter(s => s.sku !== rem.dataset.slipRemove);
      renderSlip();
    }
  });

  $('slipList').addEventListener('change', (e) => {
    const input = e.target.closest('[data-slip-qty]');
    if (!input) return;
    const line = state.slip.find(s => s.sku === input.dataset.slipQty);
    if (line) {
      line.qty = Math.max(state.txMode === 'ADJUST' ? 0 : 1, Number(input.value || 0));
    }
  });

  $('clearSlipBtn').addEventListener('click', () => {
    state.slip = [];
    clearSignaturePad();
    renderSlip();
  });

  // Transaction Submit
  $('txForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    if (state.slip.length === 0) {
      showToast('กรุณาเพิ่มสินค้าอย่างน้อย 1 รายการก่อนบันทึก', true);
      return;
    }
    const actor = $('txActor').value.trim();
    if (!actor) {
      showToast('กรุณาระบุชื่อผู้เบิกหรือผู้รับเข้า', true);
      $('txActor').focus();
      return;
    }
    if (state.txMode === 'OUT' && !sigHasInk) {
      showToast('กรุณาให้พนักงานเซ็นลายเซ็นในช่องด้านล่างก่อนยืนยันเบิกออก', true);
      $('signatureCanvas').scrollIntoView({ behavior: 'smooth', block: 'center' });
      return;
    }

    const department = $('txDepartment').value;
    const refNo = $('txRefNo').value.trim();
    const note = $('txNote').value.trim();
    const signature = state.txMode === 'OUT' ? exportSignatureDataUrl() : '';

    localStorage.setItem(STORAGE_KEYS.lastActor, actor);
    localStorage.setItem(STORAGE_KEYS.lastDept, department);

    try {
      await apiRecordTransaction({
        type: state.txMode,
        lines: state.slip,
        actor,
        department,
        refNo,
        note,
        signature
      });
      state.slip = [];
      $('txRefNo').value = '';
      $('txNote').value = '';
      clearSignaturePad();
      renderSlip();
      const label = state.txMode === 'OUT' ? 'เบิกออก' : state.txMode === 'IN' ? 'รับเข้า' : 'ปรับยอด';
      showToast('บันทึกการ' + label + 'เรียบร้อยแล้ว');
    } catch (err) {
      showToast(err.message, true);
    }
  });

  // Items CRUD
  $('addItemBtn').addEventListener('click', () => openItemDialog(null));
  $('emptyAddItemBtn').addEventListener('click', () => openItemDialog(null));

  $('itemForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const isEdit = $('itemIsEdit').value === 'true';
    if (isEdit && !isAdminUser()) return;
    const payload = {
      isEdit,
      originalSku: $('itemOriginalSku').value,
      sku: $('itemSku').value.trim(),
      name: $('itemName').value.trim(),
      category: $('itemCategory').value,
      unit: $('itemUnit').value.trim() || 'ชิ้น',
      qty: Number($('itemQty').value || 0),
      minStock: Number($('itemMinStock').value || 0),
      location: $('itemLocation').value.trim(),
      expiryDate: $('itemExpiryDate') ? $('itemExpiryDate').value : '',
      note: $('itemNote').value.trim(),
      actor: (state.currentUser && state.currentUser.fullName) || $('txActor').value.trim() || 'ผู้ดูแลคลัง'
    };
    if (!payload.name) {
      showToast('กรุณาระบุชื่อสินค้า', true);
      return;
    }
    try {
      await apiUpsertItem(payload);
      $('itemDialog').close();
      showToast(payload.isEdit ? 'อัปเดตข้อมูลสินค้าแล้ว' : 'เพิ่มสินค้าใหม่เข้าคลังแล้ว');
    } catch (err) {
      showToast(err.message, true);
    }
  });

  // Admin: Reports Date Range
  $('reportFilterForm').addEventListener('submit', (e) => {
    e.preventDefault();
    loadReportForRange();
  });

  document.querySelectorAll('[data-range-preset]').forEach(btn => {
    btn.addEventListener('click', () => setReportPreset(btn.dataset.rangePreset));
  });

  $('exportReportCsvBtn').addEventListener('click', () => {
    exportCsvList(state.reportTx, 'office-inventory-report');
  });

  // Admin: Users CRUD
  $('addUserBtn').addEventListener('click', () => openUserDialog(null));

  $('userForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const isEdit = $('userIsEdit').value === 'true';
    try {
      await apiUpsertUser({
        isEdit,
        originalUsername: $('userOriginalUsername').value,
        username: $('newUsername').value.trim(),
        password: $('newUserPassword').value,
        fullName: $('newUserFullName').value.trim(),
        department: $('newUserDepartment').value,
        role: $('newUserRole').value
      });
      $('userDialog').close();
      showToast(isEdit ? 'อัปเดตข้อมูลผู้ใช้งานเรียบร้อยแล้ว' : 'เพิ่มผู้ใช้งานใหม่เรียบร้อยแล้ว');
    } catch (err) {
      showToast(err.message, true);
    }
  });

  // Equipment & Tools (Borrow / Return / Photo Upload)
  document.querySelectorAll('[data-tools-subtab]').forEach(btn => {
    btn.addEventListener('click', () => {
      const sub = btn.dataset.toolsSubtab;
      state.toolsSubtab = sub;
      document.querySelectorAll('[data-tools-subtab]').forEach(b => {
        b.setAttribute('aria-selected', String(b.dataset.toolsSubtab === sub));
      });
      $('toolsListPanel').hidden = sub !== 'list';
      $('toolsLogsPanel').hidden = sub !== 'logs';
    });
  });

  $('addToolBtn').addEventListener('click', () => openToolDialog(null));
  $('emptyAddToolBtn').addEventListener('click', () => openToolDialog(null));

  $('toolSearchInput').addEventListener('input', () => {
    state.toolsPage = 1;
    renderToolsView();
  });
  $('toolStatusFilter').addEventListener('change', () => {
    state.toolsPage = 1;
    renderToolsView();
  });

  $('toolPhotoInput').addEventListener('change', async (e) => {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    try {
      const dataUrl = await compressImageToDataUrl(file);
      $('toolPhotoData').value = dataUrl;
      $('toolPhotoPreview').innerHTML = `<img src="${escapeHtml(dataUrl)}" width="320" height="180" alt="ตัวอย่างรูปอุปกรณ์">`;
      $('removeToolPhotoBtn').hidden = false;
    } catch (err) {
      showToast(err.message, true);
      e.target.value = '';
    }
  });

  $('removeToolPhotoBtn').addEventListener('click', () => {
    $('toolPhotoData').value = '';
    $('toolPhotoInput').value = '';
    $('toolPhotoPreview').innerHTML = '<span class="field-hint">ยังไม่ได้เลือกรูปภาพ</span>';
    $('removeToolPhotoBtn').hidden = true;
  });

  $('toolForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const isEdit = $('toolIsEdit').value === 'true';
    if (isEdit && !isAdminUser()) return;
    const payload = {
      isEdit,
      originalToolId: $('toolOriginalId').value,
      toolId: $('toolIdInput').value.trim(),
      name: $('toolNameInput').value.trim(),
      category: $('toolCategoryInput').value,
      serialNo: $('toolSerialInput').value.trim(),
      location: $('toolLocationInput').value.trim(),
      note: $('toolNoteInput').value.trim(),
      photo: $('toolPhotoData').value
    };
    if (!payload.name) {
      showToast('กรุณาระบุชื่ออุปกรณ์หรือเครื่องมือ', true);
      return;
    }
    try {
      await apiUpsertTool(payload);
      $('toolDialog').close();
      showToast(payload.isEdit ? 'อัปเดตข้อมูลอุปกรณ์แล้ว' : 'เพิ่มอุปกรณ์ใหม่เรียบร้อยแล้ว');
    } catch (err) {
      showToast(err.message, true);
    }
  });

  $('borrowForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const borrower = $('borrowerNameInput').value.trim();
    if (!borrower) {
      showToast('กรุณาระบุชื่อผู้ยืม', true);
      return;
    }
    if (!borrowSigHasInk) {
      showToast('กรุณาเซ็นลายเซ็นผู้ยืมก่อนยืนยัน', true);
      if ($('borrowSignatureCanvas')) {
        $('borrowSignatureCanvas').scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
      return;
    }
    try {
      await apiBorrowTool({
        toolId: $('borrowToolId').value,
        borrower,
        department: $('borrowerDeptInput').value,
        dueDate: $('borrowDueDateInput').value,
        note: $('borrowNoteInput').value.trim(),
        signature: exportBorrowSignatureDataUrl()
      });
      clearBorrowSignaturePad();
      $('borrowDialog').close();
      showToast('บันทึกการยืมอุปกรณ์เรียบร้อยแล้ว');
    } catch (err) {
      showToast(err.message, true);
    }
  });

  $('returnForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    try {
      await apiReturnTool({
        toolId: $('returnToolId').value,
        actor: (state.currentUser && state.currentUser.fullName) || '',
        note: $('returnNoteInput').value.trim()
      });
      $('returnDialog').close();
      showToast('บันทึกการรับคืนอุปกรณ์เรียบร้อยแล้ว');
    } catch (err) {
      showToast(err.message, true);
    }
  });

  // Filters & Export
  $('itemSearchInput').addEventListener('input', () => {
    state.itemsPage = 1;
    renderItemsView();
  });
  $('itemCategoryFilter').addEventListener('change', () => {
    state.itemsPage = 1;
    renderItemsView();
  });
  $('historySearchInput').addEventListener('input', () => {
    state.historyPage = 1;
    renderHistoryView();
  });
  $('historyTypeFilter').addEventListener('change', () => {
    state.historyPage = 1;
    renderHistoryView();
  });
  $('userSearchInput').addEventListener('input', renderUsersView);
  $('exportCsvBtn').addEventListener('click', () => exportCsvList(state.transactions, 'office-inventory-history'));

  // Admin Settings: Categories, Tool Categories, Departments
  const wireTagAdder = (btnId, preferredInputId, listKey, label) => {
    const btn = $(btnId);
    if (!btn) return;
    const getInput = () => $(preferredInputId) || (btn.parentElement ? btn.parentElement.querySelector('input') : null);
    const addValue = () => {
      if (!isAdminUser()) return;
      const input = getInput();
      if (!input) return;
      const val = input.value.trim();
      if (!val) {
        showToast('กรุณากรอก' + label, true);
        input.focus();
        return;
      }
      if (state[listKey].includes(val)) {
        showToast(label + ' "' + val + '" มีอยู่แล้ว', true);
        input.focus();
        return;
      }
      state[listKey].push(val);
      input.value = '';
      renderAdminSettingsView();
      renderSelectOptions();
      input.focus();
    };
    btn.addEventListener('click', addValue);
    const inputEl = getInput();
    if (inputEl) {
      inputEl.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          addValue();
        }
      });
    }
  };

  wireTagAdder('addCatBtn', 'newCatInput', 'categories', 'หมวดหมู่สินค้า');
  wireTagAdder('addToolCatBtn', 'newToolCatInput', 'toolCategories', 'หมวดหมู่อุปกรณ์');
  wireTagAdder('addDeptBtn', 'newDeptInput', 'departments', 'ชื่อแผนก/ฝ่าย');

  if ($('saveAdminSettingsBtn')) {
    $('saveAdminSettingsBtn').addEventListener('click', async () => {
      if (!isAdminUser()) return;
      if (state.categories.length === 0 || state.toolCategories.length === 0 || state.departments.length === 0) {
        showToast('ต้องมีรายการอย่างน้อย 1 รายการในแต่ละหมวดหมู่และแผนก', true);
        return;
      }
      try {
        await apiSaveSettings({
          categories: state.categories,
          departments: state.departments,
          toolCategories: state.toolCategories
        });
        showToast('บันทึกการตั้งค่าหมวดหมู่และแผนกเรียบร้อยแล้ว');
      } catch (err) {
        showToast(err.message, true);
      }
    });
  }

  // Delegated actions across Dashboard, Counter, Items, Alerts, History, Users
  document.body.addEventListener('click', async (e) => {
    const pageBtn = e.target.closest('[data-page-target]');
    if (pageBtn && !pageBtn.disabled) {
      const target = pageBtn.dataset.pageTarget;
      const nextPage = Number(pageBtn.dataset.page);
      if (target === 'items') {
        state.itemsPage = nextPage;
        renderItemsView();
        $('view-items').scrollIntoView({ behavior: 'smooth', block: 'start' });
      } else if (target === 'history') {
        state.historyPage = nextPage;
        renderHistoryView();
        $('view-history').scrollIntoView({ behavior: 'smooth', block: 'start' });
      } else if (target === 'tools') {
        state.toolsPage = nextPage;
        renderToolsView();
        $('view-tools').scrollIntoView({ behavior: 'smooth', block: 'start' });
      } else if (target === 'toolLogs') {
        state.toolLogsPage = nextPage;
        renderToolsView();
        $('view-tools').scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
      return;
    }
    const viewPhotoBtn = e.target.closest('[data-view-tool-photo]');
    if (viewPhotoBtn) {
      openToolPhotoViewer(viewPhotoBtn.dataset.viewToolPhoto);
      return;
    }
    const borrowBtn = e.target.closest('[data-borrow-tool]');
    if (borrowBtn) {
      openBorrowDialog(borrowBtn.dataset.borrowTool);
      return;
    }
    const returnBtn = e.target.closest('[data-return-tool]');
    if (returnBtn) {
      openReturnDialog(returnBtn.dataset.returnTool);
      return;
    }
    const removeTagBtn = e.target.closest('[data-remove-tag]');
    if (removeTagBtn) {
      if (!isAdminUser()) return;
      const tagType = removeTagBtn.dataset.removeTag;
      const tagVal = removeTagBtn.dataset.tagValue;
      const keyMap = { cat: 'categories', toolCat: 'toolCategories', dept: 'departments' };
      const listKey = keyMap[tagType];
      if (listKey && Array.isArray(state[listKey])) {
        if (state[listKey].length <= 1) {
          showToast('ต้องเหลือรายการอย่างน้อย 1 รายการ', true);
          return;
        }
        state[listKey] = state[listKey].filter(v => v !== tagVal);
        renderAdminSettingsView();
        renderSelectOptions();
      }
      return;
    }
    const toolSigBtn = e.target.closest('[data-view-tool-sig]');
    if (toolSigBtn) {
      openToolSignaturePreview(toolSigBtn.dataset.viewToolSig);
      return;
    }
    const editToolBtn = e.target.closest('[data-edit-tool]');
    if (editToolBtn) {
      if (!isAdminUser()) return;
      openToolDialog(editToolBtn.dataset.editTool);
      return;
    }
    const delToolBtn = e.target.closest('[data-delete-tool]');
    if (delToolBtn && !delToolBtn.disabled) {
      if (!isAdminUser()) return;
      const tid = delToolBtn.dataset.deleteTool;
      const tool = state.tools.find(t => t.toolId === tid);
      if (tool && window.confirm(`ยืนยันลบอุปกรณ์ "${tool.name}" (${tid}) ออกจากคลัง?`)) {
        try {
          await apiDeleteTool(tid);
          showToast('ลบอุปกรณ์ ' + tid + ' แล้ว');
        } catch (err) {
          showToast(err.message, true);
        }
      }
      return;
    }
    if (e.target.closest('[data-action="open-add-item"]')) {
      openItemDialog(null);
      return;
    }
    if (e.target.closest('[data-action="seed-sample"]')) {
      seedSampleLocalData();
      return;
    }
    const qOut = e.target.closest('[data-quick-out]');
    if (qOut) {
      switchView('counter');
      setTxMode('OUT');
      addItemToSlip(qOut.dataset.quickOut, 1);
      return;
    }
    const qIn = e.target.closest('[data-quick-in]');
    if (qIn) {
      switchView('counter');
      setTxMode('IN');
      addItemToSlip(qIn.dataset.quickIn, 1);
      return;
    }
    const sigBtn = e.target.closest('[data-view-sig]');
    if (sigBtn) {
      openSignaturePreview(sigBtn.dataset.viewSig);
      return;
    }
    const editBtn = e.target.closest('[data-edit-item]');
    if (editBtn) {
      if (!isAdminUser()) return;
      openItemDialog(editBtn.dataset.editItem);
      return;
    }
    const delBtn = e.target.closest('[data-delete-item]');
    if (delBtn) {
      if (!isAdminUser()) return;
      const sku = delBtn.dataset.deleteItem;
      const item = state.items.find(i => i.sku === sku);
      if (item && window.confirm(`ยืนยันลบสินค้า "${item.name}" (${sku}) ออกจากคลัง?`)) {
        try {
          await apiDeleteItem(sku);
          showToast('ลบสินค้า ' + sku + ' แล้ว');
        } catch (err) {
          showToast(err.message, true);
        }
      }
      return;
    }
    const editUserBtn = e.target.closest('[data-edit-user]');
    if (editUserBtn) {
      openUserDialog(editUserBtn.dataset.editUser);
      return;
    }
    const delUser = e.target.closest('[data-delete-user]');
    if (delUser) {
      const uname = delUser.dataset.deleteUser;
      if (window.confirm(`ยืนยันลบผู้ใช้งาน "${uname}" ออกจากระบบ?`)) {
        try {
          await apiDeleteUser(uname);
          showToast('ลบผู้ใช้งาน ' + uname + ' แล้ว');
        } catch (err) {
          showToast(err.message, true);
        }
      }
    }
  });
}

// ---------- PWA Service Worker ----------
function registerServiceWorker() {
  if ('serviceWorker' in navigator) {
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('./sw.js').catch(() => {});
    });
  }
}

// ---------- Init ----------
async function init() {
  registerServiceWorker();
  initTheme();
  initSignaturePad();
  initBorrowSignaturePad();
  bindEvents();

  try {
    const raw = localStorage.getItem(STORAGE_KEYS.sessionUser);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && parsed.user && parsed.expiresAt && Date.now() < parsed.expiresAt) {
        state.currentUser = parsed.user;
        state.authToken = parsed.token || '';
      } else {
        localStorage.removeItem(STORAGE_KEYS.sessionUser);
      }
    }
  } catch (_) {
    localStorage.removeItem(STORAGE_KEYS.sessionUser);
  }

  renderAuthState();

  if (state.currentUser) {
    switchView('dashboard');
    await fetchBootstrap();
  }
}

init();
