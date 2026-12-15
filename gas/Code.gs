/**
 * Office Inventory Stock — Google Apps Script Web App API
 * Backend storage: Google Sheets (Items, Transactions, Users, Settings)
 *
 * Deploy as Web App:
 *   Execute as: Me
 *   Who has access: Anyone
 *
 * CORS Note:
 *   Frontend sends POST with Content-Type: text/plain;charset=utf-8
 *   so browsers skip OPTIONS preflight and GAS receives JSON in e.postData.contents.
 */

const SHEET_ITEMS = 'Items';
const SHEET_TX = 'Transactions';
const SHEET_USERS = 'Users';
const SHEET_SETTINGS = 'Settings';
const SHEET_TOOLS = 'Tools';
const SHEET_TOOL_LOGS = 'ToolLogs';

// Optional shared passphrase. Leave empty '' if no PIN is required.
const API_PIN = '';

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

const SESSIONS_PROP_KEY = 'SESSIONS_JSON';
const SESSION_TTL_MS = 15 * 24 * 60 * 60 * 1000;
const MAX_SESSIONS = 100;

function formatDateOnly_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return '';
    return Utilities.formatDate(val, 'Asia/Bangkok', 'yyyy-MM-dd');
  }
  const str = String(val).trim();
  if (!str) return '';
  const m = /^(\d{4}-\d{2}-\d{2})/.exec(str);
  if (m) return m[1];
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, 'Asia/Bangkok', 'yyyy-MM-dd');
  }
  return str;
}

function loadSessions_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(SESSIONS_PROP_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return (parsed && typeof parsed === 'object') ? parsed : {};
  } catch (_) {
    return {};
  }
}

function saveSession_(token, sessionData) {
  const now = Date.now();
  const sessions = loadSessions_();
  sessions[token] = sessionData;

  const entries = Object.keys(sessions)
    .map(function (k) { return { token: k, data: sessions[k] }; })
    .filter(function (entry) {
      return entry.data && Number(entry.data.expiresAt || 0) > now;
    })
    .sort(function (a, b) {
      return Number(b.data.expiresAt || 0) - Number(a.data.expiresAt || 0);
    })
    .slice(0, MAX_SESSIONS);

  const nextMap = {};
  for (let i = 0; i < entries.length; i++) {
    nextMap[entries[i].token] = entries[i].data;
  }

  let serialized = JSON.stringify(nextMap);
  while (serialized.length > 8500 && entries.length > 1) {
    const removed = entries.pop();
    delete nextMap[removed.token];
    serialized = JSON.stringify(nextMap);
  }

  PropertiesService.getScriptProperties().setProperty(SESSIONS_PROP_KEY, serialized);
}

function requireAuth_(token, requireAdmin) {
  const cleanToken = String(token || '').trim();
  if (!cleanToken) {
    return { ok: false, error: 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่', authExpired: true };
  }
  const sessions = loadSessions_();
  const session = sessions[cleanToken];
  if (!session || !session.expiresAt || Date.now() > Number(session.expiresAt)) {
    return { ok: false, error: 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่', authExpired: true };
  }
  if (requireAdmin && String(session.role || '').toUpperCase() !== 'ADMIN') {
    return { ok: false, error: 'ไม่มีสิทธิ์ดำเนินการ (เฉพาะผู้ดูแลระบบ)' };
  }
  return { ok: true, session: session };
}

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function sha256Hex_(input) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(input || ''),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function (b) {
    const v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

/**
 * Run this once from Apps Script editor (or automatically on first request)
 * to create the required sheets, headers, and default admin account.
 */
function setupSheets() {
  const ss = getSpreadsheet_();

  let itemsSheet = ss.getSheetByName(SHEET_ITEMS);
  if (!itemsSheet) {
    itemsSheet = ss.insertSheet(SHEET_ITEMS);
    itemsSheet.appendRow([
      'sku', 'name', 'category', 'unit', 'qty',
      'min_stock', 'location', 'note', 'updated_at', 'active', 'expiry_date'
    ]);
    itemsSheet.setFrozenRows(1);
    itemsSheet.getRange('A1:K1').setFontWeight('bold').setBackground('#ECE8DF');
  } else {
    if (itemsSheet.getLastColumn() < 11) {
      itemsSheet.getRange(1, 11).setValue('expiry_date').setFontWeight('bold').setBackground('#ECE8DF');
    }
  }

  let txSheet = ss.getSheetByName(SHEET_TX);
  if (!txSheet) {
    txSheet = ss.insertSheet(SHEET_TX);
    txSheet.appendRow([
      'tx_id', 'timestamp', 'type', 'sku', 'item_name',
      'qty_change', 'qty_after', 'actor', 'department', 'ref_no', 'note', 'signature'
    ]);
    txSheet.setFrozenRows(1);
    txSheet.getRange('A1:L1').setFontWeight('bold').setBackground('#ECE8DF');
  } else {
    // Ensure signature column exists if upgrading from v1
    const lastCol = txSheet.getLastColumn();
    if (lastCol < 12) {
      txSheet.getRange(1, 12).setValue('signature').setFontWeight('bold').setBackground('#ECE8DF');
    }
  }

  let usersSheet = ss.getSheetByName(SHEET_USERS);
  if (!usersSheet) {
    usersSheet = ss.insertSheet(SHEET_USERS);
    usersSheet.appendRow([
      'username', 'password_hash', 'full_name', 'department', 'role', 'active', 'created_at'
    ]);
    usersSheet.setFrozenRows(1);
    usersSheet.getRange('A1:G1').setFontWeight('bold').setBackground('#ECE8DF');
    // Default initial Admin account: admin / admin1234
    usersSheet.appendRow([
      'admin',
      sha256Hex_('admin1234'),
      'ผู้ดูแลคลัง (Admin)',
      'ฝ่ายบุคคลและธุรการ',
      'ADMIN',
      true,
      new Date().toISOString()
    ]);
  }

  let settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_SETTINGS);
    settingsSheet.appendRow(['key', 'value']);
    settingsSheet.appendRow(['categories', DEFAULT_CATEGORIES.join(',')]);
    settingsSheet.appendRow(['departments', DEFAULT_DEPARTMENTS.join(',')]);
    settingsSheet.appendRow(['tool_categories', DEFAULT_TOOL_CATEGORIES.join(',')]);
    settingsSheet.setFrozenRows(1);
    settingsSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#ECE8DF');
  } else {
    const setRows = settingsSheet.getDataRange().getValues();
    let hasToolCategories = false;
    for (let i = 1; i < setRows.length; i++) {
      if (String(setRows[i][0] || '').trim() === 'tool_categories') {
        hasToolCategories = true;
        break;
      }
    }
    if (!hasToolCategories) {
      settingsSheet.appendRow(['tool_categories', DEFAULT_TOOL_CATEGORIES.join(',')]);
    }
  }

  let toolsSheet = ss.getSheetByName(SHEET_TOOLS);
  if (!toolsSheet) {
    toolsSheet = ss.insertSheet(SHEET_TOOLS);
    toolsSheet.appendRow([
      'tool_id', 'name', 'category', 'serial_no', 'location',
      'status', 'borrower', 'borrower_dept', 'borrowed_at', 'due_date',
      'note', 'photo', 'updated_at', 'active'
    ]);
    toolsSheet.setFrozenRows(1);
    toolsSheet.getRange('A1:N1').setFontWeight('bold').setBackground('#ECE8DF');
  }

  let toolLogsSheet = ss.getSheetByName(SHEET_TOOL_LOGS);
  if (!toolLogsSheet) {
    toolLogsSheet = ss.insertSheet(SHEET_TOOL_LOGS);
    toolLogsSheet.appendRow([
      'log_id', 'timestamp', 'action', 'tool_id', 'tool_name',
      'actor', 'department', 'due_date', 'note', 'signature'
    ]);
    toolLogsSheet.setFrozenRows(1);
    toolLogsSheet.getRange('A1:J1').setFontWeight('bold').setBackground('#ECE8DF');
  } else {
    if (toolLogsSheet.getLastColumn() < 10) {
      toolLogsSheet.getRange(1, 10).setValue('signature').setFontWeight('bold').setBackground('#ECE8DF');
    }
  }

  return { itemsSheet, txSheet, usersSheet, settingsSheet, toolsSheet, toolLogsSheet };
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function verifyPin_(pin) {
  if (!API_PIN) return true;
  return String(pin || '') === String(API_PIN);
}

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = params.action || 'getBootstrap';

    if (!verifyPin_(params.pin)) {
      return jsonResponse_({ ok: false, error: 'รหัส PIN ไม่ถูกต้อง' });
    }

    if (action === 'ping') {
      const ss = getSpreadsheet_();
      return jsonResponse_({
        ok: true,
        spreadsheet: ss.getName(),
        serverTime: new Date().toISOString()
      });
    }

    if (action === 'getBootstrap') {
      const auth = requireAuth_(params.token, false);
      if (!auth.ok) return jsonResponse_(auth);
      return jsonResponse_(getBootstrapData_(auth.session));
    }

    if (action === 'getReport') {
      const auth = requireAuth_(params.token, true);
      if (!auth.ok) return jsonResponse_(auth);
      return jsonResponse_(getReportData_(params.startDate || '', params.endDate || ''));
    }

    return jsonResponse_({ ok: false, error: 'ไม่รู้จัก action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);

    if (!verifyPin_(body.pin)) {
      return jsonResponse_({ ok: false, error: 'รหัส PIN ไม่ถูกต้อง' });
    }

    lock.waitLock(15000);

    const action = body.action;
    if (action === 'login') {
      return jsonResponse_(loginUser_(body));
    }

    const adminOnlyActions = [
      'upsertUser', 'deleteUser', 'changePassword',
      'deleteItem', 'deleteTool', 'saveSettings'
    ];
    const isAdjustTx = action === 'recordTransaction' && String(body.type || '').toUpperCase() === 'ADJUST';
    const isEditItem = action === 'upsertItem' && Boolean(body.isEdit);
    const isEditTool = action === 'upsertTool' && Boolean(body.isEdit);
    const requiresAdmin = adminOnlyActions.indexOf(action) !== -1 || isAdjustTx || isEditItem || isEditTool;
    const auth = requireAuth_(body.token, requiresAdmin);
    if (!auth.ok) {
      return jsonResponse_(auth);
    }

    if (action === 'changePassword') {
      return jsonResponse_(changePassword_(body));
    }
    if (action === 'upsertUser') {
      return jsonResponse_(upsertUser_(body));
    }
    if (action === 'deleteUser') {
      return jsonResponse_(deleteUser_(body));
    }
    if (action === 'upsertItem') {
      return jsonResponse_(upsertItem_(body, auth.session));
    }
    if (action === 'deleteItem') {
      return jsonResponse_(deleteItem_(body, auth.session));
    }
    if (action === 'recordTransaction') {
      return jsonResponse_(recordTransaction_(body, auth.session));
    }
    if (action === 'upsertTool') {
      return jsonResponse_(upsertTool_(body));
    }
    if (action === 'deleteTool') {
      return jsonResponse_(deleteTool_(body));
    }
    if (action === 'borrowTool') {
      return jsonResponse_(borrowTool_(body));
    }
    if (action === 'returnTool') {
      return jsonResponse_(returnTool_(body));
    }
    if (action === 'saveSettings') {
      return jsonResponse_(saveSettings_(body));
    }

    return jsonResponse_({ ok: false, error: 'ไม่รู้จัก action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err.message || err) });
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}

function readUsersList_(usersSheet) {
  const rows = usersSheet.getDataRange().getValues();
  const users = [];
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    if (!row[0]) continue;
    const active = row[5] === '' ? true : String(row[5]).toUpperCase() !== 'FALSE';
    if (!active) continue;
    users.push({
      username: String(row[0]).trim(),
      fullName: String(row[2] || '').trim(),
      department: String(row[3] || '').trim(),
      role: String(row[4] || 'STAFF').trim().toUpperCase(),
      createdAt: row[6] ? String(row[6]) : ''
    });
  }
  return users;
}

function loginUser_(body) {
  const { usersSheet } = setupSheets();
  const username = String(body.username || '').trim().toLowerCase();
  const password = String(body.password || '');
  if (!username || !password) {
    return { ok: false, error: 'กรุณากรอกชื่อผู้ใช้และรหัสผ่าน' };
  }

  const hash = sha256Hex_(password);
  const rows = usersSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const rowUser = String(row[0] || '').trim().toLowerCase();
    const active = row[5] === '' ? true : String(row[5]).toUpperCase() !== 'FALSE';
    if (!active) continue;
    if (rowUser === username) {
      const storedHash = String(row[1] || '').trim();
      if (storedHash === hash || storedHash === password) {
        const user = {
          username: String(row[0]).trim(),
          fullName: String(row[2] || '').trim(),
          department: String(row[3] || '').trim(),
          role: String(row[4] || 'STAFF').trim().toUpperCase()
        };
        const token = Utilities.getUuid();
        saveSession_(token, {
          username: user.username,
          fullName: user.fullName,
          department: user.department,
          role: user.role,
          expiresAt: Date.now() + SESSION_TTL_MS
        });
        return {
          ok: true,
          user: user,
          token: token
        };
      }
      return { ok: false, error: 'รหัสผ่านไม่ถูกต้อง' };
    }
  }
  return { ok: false, error: 'ไม่พบชื่อผู้ใช้นี้ในระบบ' };
}

function changePassword_(body) {
  const { usersSheet } = setupSheets();
  const username = String(body.username || '').trim().toLowerCase();
  const currentPassword = String(body.currentPassword || '');
  const newPassword = String(body.newPassword || '');

  if (!username || !currentPassword || !newPassword) {
    return { ok: false, error: 'กรุณากรอกรหัสผ่านให้ครบทุกช่อง' };
  }
  if (newPassword.length < 4) {
    return { ok: false, error: 'รหัสผ่านใหม่ต้องมีอย่างน้อย 4 ตัวอักษร' };
  }

  const curHash = sha256Hex_(currentPassword);
  const rows = usersSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const rowUser = String(row[0] || '').trim().toLowerCase();
    const active = row[5] === '' ? true : String(row[5]).toUpperCase() !== 'FALSE';
    if (!active) continue;
    if (rowUser === username) {
      const storedHash = String(row[1] || '').trim();
      if (storedHash !== curHash && storedHash !== currentPassword) {
        return { ok: false, error: 'รหัสผ่านปัจจุบันไม่ถูกต้อง' };
      }
      usersSheet.getRange(i + 1, 2).setValue(sha256Hex_(newPassword));
      return { ok: true };
    }
  }
  return { ok: false, error: 'ไม่พบผู้ใช้งาน ' + username };
}

function upsertUser_(body) {
  const { usersSheet } = setupSheets();
  const isEdit = Boolean(body.isEdit);
  const originalUsername = String(body.originalUsername || body.username || '').trim().toLowerCase();
  const username = String(body.username || originalUsername || '').trim().toLowerCase();
  const password = String(body.password || '');
  const fullName = String(body.fullName || '').trim();
  const department = String(body.department || '').trim();
  const role = String(body.role || 'STAFF').trim().toUpperCase() === 'ADMIN' ? 'ADMIN' : 'STAFF';

  if (!username || !fullName) {
    return { ok: false, error: 'กรุณากรอกชื่อผู้ใช้และชื่อ-นามสกุล' };
  }
  if (!/^[a-z0-9._-]{3,32}$/.test(username)) {
    return { ok: false, error: 'ชื่อผู้ใช้ต้องเป็นตัวอักษรภาษาอังกฤษ ตัวเลข หรือ . _ - (3-32 ตัวอักษร)' };
  }

  const rows = usersSheet.getDataRange().getValues();
  if (isEdit) {
    let targetRow = -1;
    let prevRole = '';
    let adminCount = 0;
    for (let i = 1; i < rows.length; i++) {
      const active = rows[i][5] === '' ? true : String(rows[i][5]).toUpperCase() !== 'FALSE';
      if (!active) continue;
      const r = String(rows[i][4] || 'STAFF').trim().toUpperCase();
      if (r === 'ADMIN') adminCount++;
      const rowUser = String(rows[i][0] || '').trim().toLowerCase();
      if (rowUser === originalUsername) {
        targetRow = i + 1;
        prevRole = r;
      }
    }
    if (targetRow === -1) {
      return { ok: false, error: 'ไม่พบผู้ใช้งาน ' + originalUsername };
    }
    if (prevRole === 'ADMIN' && role !== 'ADMIN' && adminCount <= 1) {
      return { ok: false, error: 'ไม่สามารถลดสิทธิ์ผู้ดูแลระบบคนสุดท้ายได้' };
    }
    if (password && password.length < 4) {
      return { ok: false, error: 'รหัสผ่านใหม่ต้องมีอย่างน้อย 4 ตัวอักษร' };
    }
    const nextHash = password ? sha256Hex_(password) : rows[targetRow - 1][1];
    usersSheet.getRange(targetRow, 2, 1, 4).setValues([[
      nextHash,
      fullName,
      department,
      role
    ]]);
    return {
      ok: true,
      users: readUsersList_(usersSheet)
    };
  }

  for (let i = 1; i < rows.length; i++) {
    const rowUser = String(rows[i][0] || '').trim().toLowerCase();
    const active = rows[i][5] === '' ? true : String(rows[i][5]).toUpperCase() !== 'FALSE';
    if (rowUser === username && active) {
      return { ok: false, error: 'ชื่อผู้ใช้ ' + username + ' มีอยู่ในระบบแล้ว' };
    }
  }

  if (password.length < 4) {
    return { ok: false, error: 'รหัสผ่านต้องมีอย่างน้อย 4 ตัวอักษร' };
  }

  usersSheet.appendRow([
    username,
    sha256Hex_(password),
    fullName,
    department,
    role,
    true,
    new Date().toISOString()
  ]);

  return {
    ok: true,
    users: readUsersList_(usersSheet)
  };
}

function deleteUser_(body) {
  const { usersSheet } = setupSheets();
  const username = String(body.username || '').trim().toLowerCase();
  const rows = usersSheet.getDataRange().getValues();

  let adminCount = 0;
  let targetRow = -1;
  let targetRole = '';
  for (let i = 1; i < rows.length; i++) {
    const active = rows[i][5] === '' ? true : String(rows[i][5]).toUpperCase() !== 'FALSE';
    if (!active) continue;
    const r = String(rows[i][4] || 'STAFF').trim().toUpperCase();
    if (r === 'ADMIN') adminCount++;
    if (String(rows[i][0] || '').trim().toLowerCase() === username) {
      targetRow = i + 1;
      targetRole = r;
    }
  }

  if (targetRow === -1) {
    return { ok: false, error: 'ไม่พบผู้ใช้งาน ' + username };
  }
  if (targetRole === 'ADMIN' && adminCount <= 1) {
    return { ok: false, error: 'ไม่สามารถลบผู้ดูแลระบบคนสุดท้ายได้' };
  }

  usersSheet.getRange(targetRow, 6).setValue(false);
  return {
    ok: true,
    users: readUsersList_(usersSheet)
  };
}

function parseTxRow_(row) {
  return {
    txId: String(row[0]),
    timestamp: String(row[1]),
    type: String(row[2]),
    sku: String(row[3]),
    itemName: String(row[4]),
    qtyChange: Number(row[5] || 0),
    qtyAfter: Number(row[6] || 0),
    actor: String(row[7] || ''),
    department: String(row[8] || ''),
    refNo: String(row[9] || ''),
    note: String(row[10] || ''),
    signature: String(row[11] || '')
  };
}

function getBootstrapData_(session) {
  const { itemsSheet, txSheet, usersSheet, settingsSheet, toolsSheet, toolLogsSheet } = setupSheets();

  const itemValues = itemsSheet.getDataRange().getValues();
  const items = [];
  for (let i = 1; i < itemValues.length; i++) {
    const row = itemValues[i];
    if (!row[0]) continue;
    const active = row[9] === '' ? true : String(row[9]).toUpperCase() !== 'FALSE';
    if (!active) continue;
    items.push({
      sku: String(row[0]).trim(),
      name: String(row[1] || '').trim(),
      category: String(row[2] || '').trim(),
      unit: String(row[3] || 'ชิ้น').trim(),
      qty: Number(row[4] || 0),
      minStock: Number(row[5] || 0),
      location: String(row[6] || '').trim(),
      note: String(row[7] || '').trim(),
      updatedAt: row[8] ? String(row[8]) : '',
      expiryDate: row[10] ? formatDateOnly_(row[10]) : ''
    });
  }

  const txValues = txSheet.getDataRange().getValues();
  const transactions = [];
  const startRow = Math.max(1, txValues.length - 400);
  for (let i = txValues.length - 1; i >= startRow; i--) {
    if (!txValues[i][0]) continue;
    transactions.push(parseTxRow_(txValues[i]));
  }

  const isAdmin = session && String(session.role || '').toUpperCase() === 'ADMIN';
  const users = isAdmin ? readUsersList_(usersSheet) : [];

  const settingsMap = {};
  const setValues = settingsSheet.getDataRange().getValues();
  for (let i = 1; i < setValues.length; i++) {
    if (setValues[i][0]) {
      settingsMap[String(setValues[i][0]).trim()] = String(setValues[i][1] || '');
    }
  }

  const categories = settingsMap.categories
    ? settingsMap.categories.split(',').map(s => s.trim()).filter(Boolean)
    : DEFAULT_CATEGORIES;
  const departments = settingsMap.departments
    ? settingsMap.departments.split(',').map(s => s.trim()).filter(Boolean)
    : DEFAULT_DEPARTMENTS;
  const toolCategories = settingsMap.tool_categories
    ? settingsMap.tool_categories.split(',').map(s => s.trim()).filter(Boolean)
    : DEFAULT_TOOL_CATEGORIES;

  const tools = readToolsList_(toolsSheet);
  const toolLogs = readToolLogsList_(toolLogsSheet);

  return {
    ok: true,
    items,
    transactions,
    users,
    tools,
    toolLogs,
    categories,
    departments,
    toolCategories,
    serverTime: new Date().toISOString()
  };
}

function saveSettings_(body) {
  const { settingsSheet } = setupSheets();

  function cleanList(arr, fallback) {
    if (!Array.isArray(arr)) return fallback;
    const seen = {};
    const out = [];
    for (let i = 0; i < arr.length; i++) {
      const val = String(arr[i] || '').replace(/,/g, ' ').trim();
      if (val && !seen[val]) {
        seen[val] = true;
        out.push(val);
      }
    }
    return out;
  }

  const categories = cleanList(body.categories, DEFAULT_CATEGORIES);
  const departments = cleanList(body.departments, DEFAULT_DEPARTMENTS);
  const toolCategories = cleanList(body.toolCategories, DEFAULT_TOOL_CATEGORIES);

  if (categories.length === 0 || departments.length === 0 || toolCategories.length === 0) {
    return { ok: false, error: 'กรุณาระบุอย่างน้อย 1 รายการในแต่ละหมวดหมู่และแผนก' };
  }

  const updates = {
    categories: categories.join(','),
    departments: departments.join(','),
    tool_categories: toolCategories.join(',')
  };

  const rows = settingsSheet.getDataRange().getValues();
  const foundKeys = {};
  for (let i = 1; i < rows.length; i++) {
    const key = String(rows[i][0] || '').trim();
    if (Object.prototype.hasOwnProperty.call(updates, key)) {
      settingsSheet.getRange(i + 1, 2).setValue(updates[key]);
      foundKeys[key] = true;
    }
  }

  const keys = Object.keys(updates);
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i];
    if (!foundKeys[k]) {
      settingsSheet.appendRow([k, updates[k]]);
    }
  }

  return {
    ok: true,
    categories,
    departments,
    toolCategories
  };
}

function readToolsList_(toolsSheet) {
  const rows = toolsSheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    const active = r[13] === '' ? true : String(r[13]).toUpperCase() !== 'FALSE';
    if (!active) continue;
    list.push({
      toolId: String(r[0]).trim(),
      name: String(r[1] || '').trim(),
      category: String(r[2] || '').trim(),
      serialNo: String(r[3] || '').trim(),
      location: String(r[4] || '').trim(),
      status: String(r[5] || 'AVAILABLE').trim().toUpperCase(),
      borrower: String(r[6] || '').trim(),
      borrowerDept: String(r[7] || '').trim(),
      borrowedAt: r[8] ? String(r[8]) : '',
      dueDate: r[9] ? formatDateOnly_(r[9]) : '',
      note: String(r[10] || '').trim(),
      photo: String(r[11] || ''),
      updatedAt: r[12] ? String(r[12]) : ''
    });
  }
  return list;
}

function readToolLogsList_(toolLogsSheet) {
  const rows = toolLogsSheet.getDataRange().getValues();
  const list = [];
  const startRow = Math.max(1, rows.length - 200);
  for (let i = rows.length - 1; i >= startRow; i--) {
    const r = rows[i];
    if (!r[0]) continue;
    list.push({
      logId: String(r[0]),
      timestamp: String(r[1]),
      action: String(r[2]),
      toolId: String(r[3]),
      toolName: String(r[4]),
      actor: String(r[5] || ''),
      department: String(r[6] || ''),
      dueDate: r[7] ? formatDateOnly_(r[7]) : '',
      note: String(r[8] || ''),
      signature: String(r[9] || '')
    });
  }
  return list;
}

function generateNextToolId_(rows) {
  let maxNum = 0;
  for (let i = 1; i < rows.length; i++) {
    const id = String(rows[i][0] || '').trim();
    const m = /^EQP-(\d+)$/i.exec(id);
    if (m) {
      const n = parseInt(m[1], 10);
      if (n > maxNum) maxNum = n;
    }
  }
  return 'EQP-' + String(maxNum + 1).padStart(3, '0');
}

function upsertTool_(body) {
  const { toolsSheet, toolLogsSheet } = setupSheets();
  const rows = toolsSheet.getDataRange().getValues();
  const isEdit = Boolean(body.isEdit);
  const originalToolId = String(body.originalToolId || body.toolId || '').trim().toUpperCase();
  let toolId = String(body.toolId || '').trim().toUpperCase();

  const name = String(body.name || '').trim();
  const category = String(body.category || '').trim();
  const serialNo = String(body.serialNo || '').trim();
  const location = String(body.location || '').trim();
  const note = String(body.note || '').trim();
  const photo = String(body.photo || '');
  const nowIso = new Date().toISOString();

  if (!name) return { ok: false, error: 'กรุณาระบุชื่ออุปกรณ์หรือเครื่องมือ' };
  if (photo.length > 48000) return { ok: false, error: 'ขนาดรูปภาพใหญ่เกินกำหนด กรุณาเลือกรูปใหม่' };
  if (!isEdit && !toolId) toolId = generateNextToolId_(rows);

  let targetRow = -1;
  for (let i = 1; i < rows.length; i++) {
    const rowId = String(rows[i][0] || '').trim().toUpperCase();
    if (isEdit && rowId === originalToolId) {
      targetRow = i + 1;
      break;
    }
    if (!isEdit && rowId === toolId) {
      const active = rows[i][13] === '' ? true : String(rows[i][13]).toUpperCase() !== 'FALSE';
      if (active) return { ok: false, error: 'รหัสอุปกรณ์ ' + toolId + ' มีอยู่ในระบบแล้ว' };
      targetRow = i + 1;
      break;
    }
  }

  if (targetRow > 0 && isEdit) {
    const prev = rows[targetRow - 1];
    toolsSheet.getRange(targetRow, 1, 1, 14).setValues([[
      toolId, name, category, serialNo, location,
      prev[5] || 'AVAILABLE', prev[6] || '', prev[7] || '', prev[8] || '', prev[9] || '',
      note, photo, nowIso, true
    ]]);
  } else if (targetRow > 0) {
    toolsSheet.getRange(targetRow, 1, 1, 14).setValues([[
      toolId, name, category, serialNo, location,
      'AVAILABLE', '', '', '', '',
      note, photo, nowIso, true
    ]]);
  } else {
    toolsSheet.appendRow([
      toolId, name, category, serialNo, location,
      'AVAILABLE', '', '', '', '',
      note, photo, nowIso, true
    ]);
  }

  return {
    ok: true,
    tools: readToolsList_(toolsSheet),
    toolLogs: readToolLogsList_(toolLogsSheet),
    serverTime: nowIso
  };
}

function deleteTool_(body) {
  const { toolsSheet, toolLogsSheet } = setupSheets();
  const toolId = String(body.toolId || '').trim().toUpperCase();
  const rows = toolsSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toUpperCase() === toolId) {
      const status = String(rows[i][5] || 'AVAILABLE').trim().toUpperCase();
      if (status === 'BORROWED') {
        return { ok: false, error: 'ไม่สามารถลบอุปกรณ์ที่กำลังถูกยืมอยู่ได้ กรุณารับคืนก่อน' };
      }
      toolsSheet.getRange(i + 1, 13, 1, 2).setValues([[new Date().toISOString(), false]]);
      return {
        ok: true,
        tools: readToolsList_(toolsSheet),
        toolLogs: readToolLogsList_(toolLogsSheet)
      };
    }
  }
  return { ok: false, error: 'ไม่พบอุปกรณ์ ' + toolId };
}

function borrowTool_(body) {
  const { toolsSheet, toolLogsSheet } = setupSheets();
  const toolId = String(body.toolId || '').trim().toUpperCase();
  const borrower = String(body.borrower || '').trim();
  const department = String(body.department || '').trim();
  const dueDate = formatDateOnly_(body.dueDate || '');
  const note = String(body.note || '').trim();
  const signature = String(body.signature || '');

  if (!borrower) return { ok: false, error: 'กรุณาระบุชื่อผู้ยืม' };
  if (signature.length > 48000) return { ok: false, error: 'ขนาดไฟล์ลายเซ็นใหญ่เกินกำหนด' };

  const rows = toolsSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const active = rows[i][13] === '' ? true : String(rows[i][13]).toUpperCase() !== 'FALSE';
    if (!active) continue;
    if (String(rows[i][0] || '').trim().toUpperCase() === toolId) {
      const status = String(rows[i][5] || 'AVAILABLE').trim().toUpperCase();
      if (status === 'BORROWED') {
        return {
          ok: false,
          error: 'อุปกรณ์นี้ถูกยืมอยู่โดย ' + String(rows[i][6] || '-') + ' ไม่สามารถยืมซ้ำได้จนกว่าจะคืน'
        };
      }
      const nowIso = new Date().toISOString();
      const toolName = String(rows[i][1] || '');
      toolsSheet.getRange(i + 1, 6, 1, 5).setValues([[
        'BORROWED', borrower, department, nowIso, dueDate
      ]]);
      toolsSheet.getRange(i + 1, 13).setValue(nowIso);
      toolLogsSheet.appendRow([
        'TL-' + Date.now(), nowIso, 'BORROW', toolId, toolName,
        borrower, department, dueDate, note, signature
      ]);
      return {
        ok: true,
        tools: readToolsList_(toolsSheet),
        toolLogs: readToolLogsList_(toolLogsSheet),
        serverTime: nowIso
      };
    }
  }
  return { ok: false, error: 'ไม่พบอุปกรณ์ ' + toolId };
}

function returnTool_(body) {
  const { toolsSheet, toolLogsSheet } = setupSheets();
  const toolId = String(body.toolId || '').trim().toUpperCase();
  const actor = String(body.actor || '').trim();
  const note = String(body.note || '').trim();

  const rows = toolsSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const active = rows[i][13] === '' ? true : String(rows[i][13]).toUpperCase() !== 'FALSE';
    if (!active) continue;
    if (String(rows[i][0] || '').trim().toUpperCase() === toolId) {
      const status = String(rows[i][5] || 'AVAILABLE').trim().toUpperCase();
      if (status !== 'BORROWED') {
        return { ok: false, error: 'อุปกรณ์นี้ไม่ได้อยู่ในสถานะถูกยืม' };
      }
      const nowIso = new Date().toISOString();
      const toolName = String(rows[i][1] || '');
      const prevBorrower = String(rows[i][6] || '');
      const prevDept = String(rows[i][7] || '');
      toolsSheet.getRange(i + 1, 6, 1, 5).setValues([['AVAILABLE', '', '', '', '']]);
      toolsSheet.getRange(i + 1, 13).setValue(nowIso);
      toolLogsSheet.appendRow([
        'TL-' + Date.now(), nowIso, 'RETURN', toolId, toolName,
        actor || prevBorrower, prevDept, '', note, ''
      ]);
      return {
        ok: true,
        tools: readToolsList_(toolsSheet),
        toolLogs: readToolLogsList_(toolLogsSheet),
        serverTime: nowIso
      };
    }
  }
  return { ok: false, error: 'ไม่พบอุปกรณ์ ' + toolId };
}

function getReportData_(startDateStr, endDateStr) {
  const { txSheet } = setupSheets();
  const txValues = txSheet.getDataRange().getValues();

  const startMs = startDateStr ? new Date(startDateStr + 'T00:00:00+07:00').getTime() : 0;
  const endMs = endDateStr ? new Date(endDateStr + 'T23:59:59.999+07:00').getTime() : Number.MAX_SAFE_INTEGER;

  const filtered = [];
  for (let i = txValues.length - 1; i >= 1; i--) {
    const row = txValues[i];
    if (!row[0]) continue;
    const tMs = new Date(String(row[1])).getTime();
    if (!isNaN(tMs) && tMs >= startMs && tMs <= endMs) {
      filtered.push(parseTxRow_(row));
    }
  }

  return {
    ok: true,
    transactions: filtered,
    startDate: startDateStr,
    endDate: endDateStr,
    serverTime: new Date().toISOString()
  };
}

function generateNextSku_(rows) {
  let maxNum = 0;
  for (let i = 1; i < rows.length; i++) {
    const sku = String(rows[i][0] || '').trim();
    const match = /^OFF-(\d+)$/i.exec(sku);
    if (match) {
      const n = parseInt(match[1], 10);
      if (n > maxNum) maxNum = n;
    }
  }
  const next = String(maxNum + 1).padStart(3, '0');
  return 'OFF-' + next;
}

function upsertItem_(body, session) {
  const { itemsSheet, txSheet } = setupSheets();
  const rows = itemsSheet.getDataRange().getValues();
  const isEdit = Boolean(body.isEdit);
  const originalSku = String(body.originalSku || body.sku || '').trim().toUpperCase();
  let sku = String(body.sku || '').trim().toUpperCase();

  const name = String(body.name || '').trim();
  const category = String(body.category || '').trim();
  const unit = String(body.unit || 'ชิ้น').trim();
  const qty = Math.max(0, Number(body.qty || 0));
  const minStock = Math.max(0, Number(body.minStock || 0));
  const location = String(body.location || '').trim();
  const note = String(body.note || '').trim();
  const expiryDate = formatDateOnly_(body.expiryDate || '');
  const actor = String(body.actor || 'ผู้ดูแลคลัง').trim();
  const nowIso = new Date().toISOString();

  if (!name) {
    return { ok: false, error: 'กรุณาระบุชื่อสินค้า' };
  }

  if (!isEdit && !sku) {
    sku = generateNextSku_(rows);
  }

  let existingRowIndex = -1;
  for (let i = 1; i < rows.length; i++) {
    const rowSku = String(rows[i][0] || '').trim().toUpperCase();
    if (isEdit && rowSku === originalSku) {
      existingRowIndex = i + 1;
      break;
    }
    if (!isEdit && rowSku === sku) {
      const isActive = rows[i][9] === '' ? true : String(rows[i][9]).toUpperCase() !== 'FALSE';
      if (isActive) {
        return { ok: false, error: 'รหัสสินค้า ' + sku + ' มีอยู่ในระบบแล้ว' };
      }
      existingRowIndex = i + 1;
      break;
    }
  }

  if (existingRowIndex > 0 && isEdit) {
    const currentQty = Number(rows[existingRowIndex - 1][4] || 0);
    itemsSheet.getRange(existingRowIndex, 1, 1, 11).setValues([[
      sku, name, category, unit, currentQty, minStock, location, note, nowIso, true, expiryDate
    ]]);
  } else if (existingRowIndex > 0 && !isEdit) {
    itemsSheet.getRange(existingRowIndex, 1, 1, 11).setValues([[
      sku, name, category, unit, qty, minStock, location, note, nowIso, true, expiryDate
    ]]);
    if (qty > 0) {
      txSheet.appendRow([
        'TX-' + Date.now(), nowIso, 'IN', sku, name, qty, qty, actor, 'คลังกลาง', 'INIT', 'เปิดยอดสินค้าใหม่', ''
      ]);
    }
  } else {
    itemsSheet.appendRow([
      sku, name, category, unit, qty, minStock, location, note, nowIso, true, expiryDate
    ]);
    if (qty > 0) {
      txSheet.appendRow([
        'TX-' + Date.now(), nowIso, 'IN', sku, name, qty, qty, actor, 'คลังกลาง', 'INIT', 'เปิดยอดสินค้าใหม่', ''
      ]);
    }
  }

  return getBootstrapData_(session);
}

function deleteItem_(body, session) {
  const { itemsSheet } = setupSheets();
  const sku = String(body.sku || '').trim().toUpperCase();
  const rows = itemsSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toUpperCase() === sku) {
      itemsSheet.getRange(i + 1, 9, 1, 2).setValues([[new Date().toISOString(), false]]);
      return getBootstrapData_(session);
    }
  }
  return { ok: false, error: 'ไม่พบสินค้า ' + sku };
}

function recordTransaction_(body, session) {
  const { itemsSheet, txSheet } = setupSheets();
  const type = String(body.type || '').toUpperCase(); // IN, OUT, ADJUST
  if (['IN', 'OUT', 'ADJUST'].indexOf(type) === -1) {
    return { ok: false, error: 'ประเภทรายการไม่ถูกต้อง' };
  }

  const lines = Array.isArray(body.lines) ? body.lines : [];
  if (lines.length === 0) {
    return { ok: false, error: 'กรุณาเลือกสินค้าอย่างน้อย 1 รายการ' };
  }

  const actor = String(body.actor || '').trim();
  const department = String(body.department || '').trim();
  const refNo = String(body.refNo || '').trim();
  const note = String(body.note || '').trim();
  const signature = String(body.signature || '');

  if (!actor) {
    return { ok: false, error: 'กรุณาระบุชื่อผู้ทำรายการ' };
  }
  if (signature.length > 48000) {
    return { ok: false, error: 'ขนาดไฟล์ลายเซ็นใหญ่เกินกำหนด' };
  }

  const rows = itemsSheet.getDataRange().getValues();
  const skuToRow = {};
  for (let i = 1; i < rows.length; i++) {
    const active = rows[i][9] === '' ? true : String(rows[i][9]).toUpperCase() !== 'FALSE';
    if (!active) continue;
    skuToRow[String(rows[i][0] || '').trim().toUpperCase()] = {
      rowIndex: i + 1,
      name: String(rows[i][1] || ''),
      qty: Number(rows[i][4] || 0)
    };
  }

  const updates = [];
  for (let i = 0; i < lines.length; i++) {
    const sku = String(lines[i].sku || '').trim().toUpperCase();
    const rawQty = Number(lines[i].qty);
    const entry = skuToRow[sku];
    if (!entry) {
      return { ok: false, error: 'ไม่พบสินค้าในคลัง: ' + sku };
    }
    if (isNaN(rawQty) || (type !== 'ADJUST' && rawQty <= 0) || (type === 'ADJUST' && rawQty < 0)) {
      return { ok: false, error: 'จำนวนสินค้าไม่ถูกต้อง: ' + sku };
    }

    let qtyChange = 0;
    let qtyAfter = entry.qty;
    if (type === 'IN') {
      qtyChange = rawQty;
      qtyAfter = entry.qty + rawQty;
    } else if (type === 'OUT') {
      if (rawQty > entry.qty) {
        return {
          ok: false,
          error: 'สต็อกไม่พอสำหรับ ' + entry.name + ' (คงเหลือ ' + entry.qty + ', ต้องการเบิก ' + rawQty + ')'
        };
      }
      qtyChange = -rawQty;
      qtyAfter = entry.qty - rawQty;
    } else if (type === 'ADJUST') {
      qtyChange = rawQty - entry.qty;
      qtyAfter = rawQty;
    }

    entry.qty = qtyAfter;
    updates.push({
      rowIndex: entry.rowIndex,
      sku,
      name: entry.name,
      qtyChange,
      qtyAfter
    });
  }

  const nowIso = new Date().toISOString();
  const baseId = Date.now();
  const txRows = [];

  for (let i = 0; i < updates.length; i++) {
    const u = updates[i];
    itemsSheet.getRange(u.rowIndex, 5).setValue(u.qtyAfter);
    itemsSheet.getRange(u.rowIndex, 9).setValue(nowIso);
    txRows.push([
      'TX-' + (baseId + i),
      nowIso,
      type,
      u.sku,
      u.name,
      u.qtyChange,
      u.qtyAfter,
      actor,
      department,
      refNo,
      note,
      type === 'OUT' ? signature : ''
    ]);
  }

  if (txRows.length > 0) {
    txSheet.getRange(txSheet.getLastRow() + 1, 1, txRows.length, 12).setValues(txRows);
  }

  return getBootstrapData_(session);
}

/**
 * Daily email alert helper.
 * Attach a Time-driven Trigger (e.g. Daily 08:00-09:00) in Apps Script Triggers
 * to notify the script owner about low-stock items, expiring items, and overdue tools.
 */
function sendDailyStockAlertEmail() {
  const { itemsSheet, toolsSheet } = setupSheets();
  const now = new Date();
  const todayStr = Utilities.formatDate(now, 'Asia/Bangkok', 'yyyy-MM-dd');
  const in30DaysStr = Utilities.formatDate(
    new Date(now.getTime() + 30 * 24 * 60 * 60 * 1000),
    'Asia/Bangkok',
    'yyyy-MM-dd'
  );

  const itemRows = itemsSheet.getDataRange().getValues();
  const lowStock = [];
  const expiringItems = [];

  for (let i = 1; i < itemRows.length; i++) {
    const row = itemRows[i];
    if (!row[0]) continue;
    const active = row[9] === '' ? true : String(row[9]).toUpperCase() !== 'FALSE';
    if (!active) continue;

    const sku = String(row[0]).trim();
    const name = String(row[1] || '').trim();
    const unit = String(row[3] || 'ชิ้น').trim();
    const qty = Number(row[4] || 0);
    const minStock = Number(row[5] || 0);
    const expiryDate = row[10] ? formatDateOnly_(row[10]) : '';

    if (qty <= minStock) {
      lowStock.push({ sku, name, qty, minStock, unit });
    }
    if (expiryDate && expiryDate <= in30DaysStr) {
      expiringItems.push({
        sku,
        name,
        qty,
        unit,
        expiryDate,
        isExpired: expiryDate < todayStr
      });
    }
  }

  const tools = readToolsList_(toolsSheet);
  const overdueTools = [];
  for (let i = 0; i < tools.length; i++) {
    const t = tools[i];
    if (t.status === 'BORROWED' && t.dueDate && t.dueDate < todayStr) {
      overdueTools.push(t);
    }
  }

  if (lowStock.length === 0 && expiringItems.length === 0 && overdueTools.length === 0) {
    return { ok: true, sent: false };
  }

  const recipient = Session.getEffectiveUser().getEmail();
  if (!recipient) {
    return { ok: false, error: 'ไม่พบอีเมลผู้รับ (Effective User)' };
  }

  const lines = [];
  lines.push('สรุปรายการแจ้งเตือนคลังอุปกรณ์สำนักงาน ประจำวันที่ ' + todayStr);
  lines.push('==================================================');
  lines.push('');

  if (lowStock.length > 0) {
    lines.push('1. สินค้าสต็อกต่ำ / หมดคลัง (' + lowStock.length + ' รายการ)');
    for (let i = 0; i < lowStock.length; i++) {
      const it = lowStock[i];
      lines.push(
        '  - [' + it.sku + '] ' + it.name +
        ' : คงเหลือ ' + it.qty + ' ' + it.unit +
        ' (ขั้นต่ำ ' + it.minStock + ' ' + it.unit + ')'
      );
    }
    lines.push('');
  }

  if (expiringItems.length > 0) {
    lines.push('2. สินค้าหมดอายุ / ใกล้หมดอายุภายใน 30 วัน (' + expiringItems.length + ' รายการ)');
    for (let i = 0; i < expiringItems.length; i++) {
      const it = expiringItems[i];
      const tag = it.isExpired ? '[หมดอายุแล้ว]' : '[ใกล้หมดอายุ]';
      lines.push(
        '  - ' + tag + ' [' + it.sku + '] ' + it.name +
        ' : วันหมดอายุ ' + it.expiryDate +
        ' (คงเหลือ ' + it.qty + ' ' + it.unit + ')'
      );
    }
    lines.push('');
  }

  if (overdueTools.length > 0) {
    lines.push('3. อุปกรณ์ยืม-คืนเกินกำหนดส่งคืน (' + overdueTools.length + ' รายการ)');
    for (let i = 0; i < overdueTools.length; i++) {
      const t = overdueTools[i];
      lines.push(
        '  - [' + t.toolId + '] ' + t.name +
        ' : ผู้ยืม ' + (t.borrower || '-') +
        (t.borrowerDept ? ' (' + t.borrowerDept + ')' : '') +
        ' | กำหนดคืน ' + t.dueDate
      );
    }
    lines.push('');
  }

  lines.push('ระบบแจ้งเตือนอัตโนมัติจาก Office Inventory');

  const totalAlerts = lowStock.length + expiringItems.length + overdueTools.length;
  const subject = '[แจ้งเตือนคลังสินค้า] พบ ' + totalAlerts + ' รายการที่ต้องตรวจสอบ (' + todayStr + ')';
  MailApp.sendEmail(recipient, subject, lines.join('\n'));

  return {
    ok: true,
    sent: true,
    lowStockCount: lowStock.length,
    expiringCount: expiringItems.length,
    overdueCount: overdueTools.length
  };
}
