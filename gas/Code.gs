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
      'min_stock', 'location', 'note', 'updated_at', 'active'
    ]);
    itemsSheet.setFrozenRows(1);
    itemsSheet.getRange('A1:J1').setFontWeight('bold').setBackground('#ECE8DF');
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
    settingsSheet.setFrozenRows(1);
    settingsSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#ECE8DF');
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
      'actor', 'department', 'due_date', 'note'
    ]);
    toolLogsSheet.setFrozenRows(1);
    toolLogsSheet.getRange('A1:I1').setFontWeight('bold').setBackground('#ECE8DF');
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
      return jsonResponse_(getBootstrapData_());
    }

    if (action === 'getReport') {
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
      return jsonResponse_(upsertItem_(body));
    }
    if (action === 'deleteItem') {
      return jsonResponse_(deleteItem_(body));
    }
    if (action === 'recordTransaction') {
      return jsonResponse_(recordTransaction_(body));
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
        return {
          ok: true,
          user: {
            username: String(row[0]).trim(),
            fullName: String(row[2] || '').trim(),
            department: String(row[3] || '').trim(),
            role: String(row[4] || 'STAFF').trim().toUpperCase()
          }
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

function getBootstrapData_() {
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
      updatedAt: row[8] ? String(row[8]) : ''
    });
  }

  const txValues = txSheet.getDataRange().getValues();
  const transactions = [];
  const startRow = Math.max(1, txValues.length - 400);
  for (let i = txValues.length - 1; i >= startRow; i--) {
    if (!txValues[i][0]) continue;
    transactions.push(parseTxRow_(txValues[i]));
  }

  const users = readUsersList_(usersSheet);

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
    serverTime: new Date().toISOString()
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
      dueDate: r[9] ? String(r[9]) : '',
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
      dueDate: String(r[7] || ''),
      note: String(r[8] || '')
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
  const dueDate = String(body.dueDate || '').trim();
  const note = String(body.note || '').trim();

  if (!borrower) return { ok: false, error: 'กรุณาระบุชื่อผู้ยืม' };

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
        borrower, department, dueDate, note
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
        actor || prevBorrower, prevDept, '', note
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

function upsertItem_(body) {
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
    itemsSheet.getRange(existingRowIndex, 1, 1, 10).setValues([[
      sku, name, category, unit, currentQty, minStock, location, note, nowIso, true
    ]]);
  } else if (existingRowIndex > 0 && !isEdit) {
    itemsSheet.getRange(existingRowIndex, 1, 1, 10).setValues([[
      sku, name, category, unit, qty, minStock, location, note, nowIso, true
    ]]);
    if (qty > 0) {
      txSheet.appendRow([
        'TX-' + Date.now(), nowIso, 'IN', sku, name, qty, qty, actor, 'คลังกลาง', 'INIT', 'เปิดยอดสินค้าใหม่', ''
      ]);
    }
  } else {
    itemsSheet.appendRow([
      sku, name, category, unit, qty, minStock, location, note, nowIso, true
    ]);
    if (qty > 0) {
      txSheet.appendRow([
        'TX-' + Date.now(), nowIso, 'IN', sku, name, qty, qty, actor, 'คลังกลาง', 'INIT', 'เปิดยอดสินค้าใหม่', ''
      ]);
    }
  }

  return getBootstrapData_();
}

function deleteItem_(body) {
  const { itemsSheet } = setupSheets();
  const sku = String(body.sku || '').trim().toUpperCase();
  const rows = itemsSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toUpperCase() === sku) {
      itemsSheet.getRange(i + 1, 9, 1, 2).setValues([[new Date().toISOString(), false]]);
      return getBootstrapData_();
    }
  }
  return { ok: false, error: 'ไม่พบสินค้า ' + sku };
}

function recordTransaction_(body) {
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

  return getBootstrapData_();
}
