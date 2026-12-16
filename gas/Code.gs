// ==========================================
// 每日救護車檢查系統 - 後端 API (v2 安全強化版)
// ------------------------------------------
// 部署前必做：專案設定 ⚙️ → 指令碼屬性 → 新增
//   ADMIN_PIN = 你的幹部共用 PIN（例如 6 位數）
// 選用：User_List 加一欄「PIN」，該幹部就改用自己的 PIN
//
// Item_List 的 Input_Type：
//   qty              數量（預設滿量，+/- 調整）
//   mandatory_number 關鍵數據。名稱含「氧/壓力/psi/鋼瓶/氣量」→ 必填實際數字
//                    （低於 Warning_Min 自動列入待補充）；其他（如電量）→ 必選達標/低於標準
//   mandatory_input  強制必填數字（名稱不含上述關鍵字時使用）
//   expiry           效期（剩 30 天內自動列入待補充）
//   其他             正常 / 異常
// ==========================================

const SHEET_NAMES = {
  ITEM_LIST: 'Item_List',
  VEHICLE_LIST: 'Vehicle_List',
  USER_LIST: 'User_List',
  CHECK_RECORDS: 'Check_Records',
  CHECK_DETAILS: 'Check_Details',
  ISSUE_TRACKING: 'Issue_Tracking'
};

const CONFIG = {
  TZ: 'Asia/Taipei',
  MIN_FILL_SECONDS: 15,       // 從開啟頁面到送出至少幾秒
  ADMIN_TOKEN_TTL: 21600,     // 幹部登入有效 6 小時（CacheService 上限）
  MAX_PIN_FAILS: 5,           // PIN 連錯幾次鎖定
  PIN_LOCK_SECONDS: 600,      // 鎖定 10 分鐘
  EXPIRY_WARN_DAYS: 30,       // 效期剩幾天內列為待補充
  HISTORY_LIMIT: 150          // 歷史稽核顯示最近幾張單
};

const STATUS = {
  OPEN: '🔴 待處置',
  CLOSED: '🟢 已結案',
  PENDING: '待簽核',
  APPROVED: '已簽核'
};

// 各工作表欄位位置（與原本寫入順序相同，不需改試算表）
const COL = {
  REC: { ID: 0, TIME: 1, VEHICLE: 2, CHECKER: 3, NOTE: 4, REVIEWER: 5, STATUS: 6, REVIEW_TIME: 7 },
  DET: { CHECK_ID: 0, ITEM_ID: 1, ITEM_NAME: 2, VALUE: 3, ABNORMAL: 4, NOTE: 5 },
  ISS: { ID: 0, DATE: 1, VEHICLE: 2, ITEM_NAME: 3, STD: 4, ACTUAL: 5, REASON: 6, STATUS: 7, RESOLVED_BY: 8 }
};

// ================= 路由 =================

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || '';
    if (action === 'getInitData') {
      return respondJson({ success: true, data: getInitData() });
    }
    return respondJson({ success: true, message: 'API Service is Running' });
  } catch (err) {
    return respondError(err);
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    const p = body.payload || {};

    switch (action) {
      // ---- 隊員端（不需登入）----
      case 'submitCheck': {
        const sec = verifySubmissionSecurity(body.sessionToken, body.honeypot);
        if (!sec.valid) return respondJson({ success: false, error: sec.message });
        const result = withLock(() => saveCheckRecord(p));
        return respondJson(Object.assign({ success: true }, result));
      }
      case 'resolveIssue': { // 隊員自行補充結案
        const person = requireText(p.person, '請先選擇清點同仁');
        withLock(() => resolveIssueItem(p.issueId, person, false));
        return respondJson({ success: true });
      }

      // ---- 幹部端（需 PIN 登入）----
      case 'adminLogin':
        return respondJson({ success: true, data: adminLogin(p.reviewer, p.pin) });
      case 'getPendingData':
        requireAdmin(body.adminToken);
        return respondJson({ success: true, data: getPendingData() });
      case 'approveCheck': {
        const s = requireAdmin(body.adminToken);
        withLock(() => approveCheckRecord(p.checkId, s.reviewer));
        return respondJson({ success: true });
      }
      case 'getHistory':
        requireAdmin(body.adminToken);
        return respondJson({ success: true, data: getHistory() });
      case 'getCheckDetail':
        requireAdmin(body.adminToken);
        return respondJson({ success: true, data: getCheckDetail(p.checkId) });
    }
    return respondJson({ success: false, error: 'Invalid Action' });
  } catch (err) {
    return respondError(err);
  }
}

// ================= 隊員端 =================

function getInitData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const vehicles = getSheetObjects(ss.getSheetByName(SHEET_NAMES.VEHICLE_LIST)).filter(r => isTrue(r.Is_Active));
  const items = getSheetObjects(ss.getSheetByName(SHEET_NAMES.ITEM_LIST)).filter(r => isTrue(r.Is_Active));
  // 只回傳姓名與角色，絕不回傳 PIN 等欄位
  const users = getActiveUsers().map(u => ({ User_Name: u.User_Name, Role: u.Role || '' }));
  const issues = readIssues().filter(i => i.Status === STATUS.OPEN);

  const token = 'TKN_' + Utilities.getUuid();
  CacheService.getScriptCache().put(token, String(Date.now()), 3600);

  return {
    vehicles: vehicles,
    users: users,
    items: items,
    issues: issues,
    sessionToken: token,
    expiryWarnDays: CONFIG.EXPIRY_WARN_DAYS
  };
}

function verifySubmissionSecurity(token, honeypot) {
  if (honeypot && String(honeypot).trim() !== '') {
    return { valid: false, message: '🛑 系統偵測到異常自動化行為！' };
  }
  if (!token) return { valid: false, message: '🛑 無效的請求，請重新整理頁面！' };

  const cache = CacheService.getScriptCache();
  const startTimeStr = cache.get(token);
  if (!startTimeStr) return { valid: false, message: '🛑 表單已逾時（超過 1 小時），請重新整理頁面！草稿會自動保留。' };

  const elapsed = Math.floor((Date.now() - parseInt(startTimeStr, 10)) / 1000);
  if (elapsed < CONFIG.MIN_FILL_SECONDS) {
    return { valid: false, message: `🛑 填單速度過快 (${elapsed}秒)！請確實至車輛前清點檢查。` };
  }
  cache.remove(token);
  return { valid: true };
}

function saveCheckRecord(payload) {
  const vehicleName = requireText(payload.vehicleName, '未選擇車輛');
  const checker = requireText(payload.checker, '未選擇清點同仁');
  if (!Array.isArray(payload.items) || payload.items.length === 0) throw new Error('檢查項目是空的');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const now = new Date();
  const dateStr = fmt(now, 'yyyy/MM/dd HH:mm:ss');
  const todayStr = fmt(now, 'yyyy/MM/dd');
  const checkId = 'CHK' + fmt(now, 'yyyyMMddHHmmss') + '-' + Math.floor(Math.random() * 900 + 100);

  // 以試算表的品項設定為準，後端重新判定（不只相信前端）
  const masterMap = {};
  getSheetObjects(ss.getSheetByName(SHEET_NAMES.ITEM_LIST)).forEach(it => {
    masterMap[String(it.Item_ID).trim()] = it;
  });

  const issueSheet = ss.getSheetByName(SHEET_NAMES.ISSUE_TRACKING);
  const openIssueRow = {}; // 「車輛|品名」→ 列號，避免同一缺件重複開單
  const issueValues = issueSheet.getLastRow() > 1
    ? issueSheet.getRange(2, 1, issueSheet.getLastRow() - 1, 9).getValues() : [];
  issueValues.forEach((r, idx) => {
    if (String(r[COL.ISS.STATUS]).trim() === STATUS.OPEN) {
      openIssueRow[String(r[COL.ISS.VEHICLE]).trim() + '|' + String(r[COL.ISS.ITEM_NAME]).trim()] = idx + 2;
    }
  });

  const detailRows = [];
  const newIssueRows = [];
  let abnormalCount = 0;

  payload.items.forEach((item, n) => {
    const itemId = String(item.itemId || '').trim();
    const master = masterMap[itemId];
    const itemName = master ? String(master.Item_Name) : String(item.itemName || '');
    const value = String(item.inputValue == null ? '' : item.inputValue).trim();
    const note = String(item.itemNote || '').trim().slice(0, 300);

    const judge = master ? judgeItem(master, value) : { abnormal: false, reason: '', std: '' };
    // 後端判定異常、或前端（同仁手動）標記異常，任一成立即算異常
    const isAbnormal = judge.abnormal || item.isAbnormal === true;
    if (isAbnormal) abnormalCount++;

    detailRows.push([checkId, itemId, itemName, value, isAbnormal ? 'TRUE' : 'FALSE', note]);

    if (isAbnormal) {
      const reason = note || judge.reason || '數據異常/缺件';
      const key = vehicleName + '|' + itemName;
      const std = judge.std !== '' ? judge.std : (item.standardQty || '');
      if (openIssueRow[key]) {
        // 已有待處置單：更新現有數值與原因，不重複開單
        issueSheet.getRange(openIssueRow[key], COL.ISS.ACTUAL + 1, 1, 2).setValues([[value, reason + `（${todayStr} 再次回報）`]]);
      } else {
        newIssueRows.push([
          'ISS' + fmt(now, 'yyyyMMddHHmmss') + '-' + (n + 1),
          todayStr, vehicleName, itemName, std, value, reason, STATUS.OPEN, ''
        ]);
        openIssueRow[key] = -1;
      }
    }
  });

  appendRows(ss.getSheetByName(SHEET_NAMES.CHECK_DETAILS), detailRows);
  appendRows(issueSheet, newIssueRows);
  appendRows(ss.getSheetByName(SHEET_NAMES.CHECK_RECORDS), [[
    checkId, dateStr, vehicleName, checker, String(payload.generalNote || '').slice(0, 500), '', STATUS.PENDING, ''
  ]]);

  return { checkId: checkId, abnormalCount: abnormalCount, newIssues: newIssueRows.length };
}

/**
 * 依品項設定判定是否異常
 * Input_Type：qty / mandatory_number / expiry / 其他(正常/異常)
 * 門檻：Warning_Min 有填用 Warning_Min，否則用 Standard_Qty
 */
function judgeItem(master, value) {
  const type = String(master.Input_Type || '').trim().toLowerCase();
  const std = toNum(master.Standard_Qty);
  const warn = toNum(master.Warning_Min);
  const threshold = (warn !== null && warn > 0) ? warn : (std !== null && std > 0 ? std : null);

  if (type.includes('expiry')) {
    if (!value) return { abnormal: true, reason: '未填效期', std: '' };
    const d = new Date(value.replace(/-/g, '/'));
    if (isNaN(d.getTime())) return { abnormal: true, reason: '效期格式錯誤', std: '' };
    const today = new Date(fmt(new Date(), 'yyyy/MM/dd'));
    const days = Math.round((d - today) / 86400000);
    if (days < 0) return { abnormal: true, reason: `已過期 ${-days} 天`, std: '' };
    if (days <= CONFIG.EXPIRY_WARN_DAYS) return { abnormal: true, reason: `效期剩 ${days} 天`, std: '' };
    return { abnormal: false, reason: '', std: '' };
  }

  if (type.includes('mandatory')) {
    // 數值（如氣瓶壓力）只和 Warning_Min 比較；電量等選單值看是否選了「低於標準」
    const alertMin = (warn !== null && warn > 0) ? warn : null;
    const stdText = alertMin === null ? '' : String(alertMin);
    if (value === '') return { abnormal: true, reason: '未填關鍵數據', std: stdText };
    if (value === '異常' || value.indexOf('低於') >= 0) return { abnormal: true, reason: '低於標準', std: '' };
    const n = toNum(value);
    if (n !== null && alertMin !== null && n < alertMin) {
      return { abnormal: true, reason: `低於警戒值（${n} < ${alertMin}）`, std: stdText };
    }
    return { abnormal: false, reason: '', std: stdText };
  }

  if (type.includes('qty')) {
    const n = toNum(value);
    if (n === null) return { abnormal: true, reason: '未填數量', std: std === null ? '' : String(std) };
    if (threshold !== null && n < threshold) {
      return { abnormal: true, reason: `數量不足（${n} / 應備 ${std}）`, std: std === null ? '' : String(std) };
    }
    return { abnormal: false, reason: '', std: std === null ? '' : String(std) };
  }

  return { abnormal: value === '異常', reason: value === '異常' ? '狀態異常' : '', std: '' };
}

// ================= 幹部端 =================

function adminLogin(reviewer, pin) {
  const cache = CacheService.getScriptCache();
  const fails = parseInt(cache.get('pin_fails') || '0', 10);
  if (fails >= CONFIG.MAX_PIN_FAILS) {
    throw new Error(`🔒 PIN 錯誤次數過多，請 ${CONFIG.PIN_LOCK_SECONDS / 60} 分鐘後再試`);
  }

  const name = requireText(reviewer, '請選擇簽核幹部');
  const users = getActiveUsers();
  const hasReviewerRole = users.some(u => String(u.Role).trim() === 'reviewer');
  const user = users.find(u => String(u.User_Name).trim() === name &&
    (!hasReviewerRole || String(u.Role).trim() === 'reviewer'));
  if (!user) throw new Error('此人員沒有簽核權限');

  const personalPin = String(user.PIN || '').trim();
  const sharedPin = String(PropertiesService.getScriptProperties().getProperty('ADMIN_PIN') || '').trim();
  const expected = personalPin || sharedPin;
  if (!expected) throw new Error('系統尚未設定 ADMIN_PIN，請管理者到 GAS 專案設定 → 指令碼屬性新增');

  if (String(pin || '').trim() !== expected) {
    cache.put('pin_fails', String(fails + 1), CONFIG.PIN_LOCK_SECONDS);
    const left = CONFIG.MAX_PIN_FAILS - fails - 1;
    throw new Error(left > 0 ? `❌ PIN 錯誤（再錯 ${left} 次將鎖定）` : '🔒 PIN 錯誤次數過多，已鎖定 10 分鐘');
  }

  cache.remove('pin_fails');
  const token = Utilities.getUuid();
  cache.put('adm_' + token, JSON.stringify({ reviewer: name }), CONFIG.ADMIN_TOKEN_TTL);
  return { token: token, reviewer: name, expiresIn: CONFIG.ADMIN_TOKEN_TTL };
}

function requireAdmin(token) {
  const raw = token ? CacheService.getScriptCache().get('adm_' + token) : null;
  if (!raw) {
    const err = new Error('登入已逾時，請重新輸入 PIN');
    err.authExpired = true;
    throw err;
  }
  return JSON.parse(raw);
}

function getPendingData() {
  const records = readRecords();
  const pending = records.filter(r => r.Review_Status === STATUS.PENDING);
  const itemInfo = getItemInfoMap();
  pending.forEach(r => { r.details = readDetails(r.Check_ID, itemInfo); });

  const issues = readIssues().filter(i => i.Status === STATUS.OPEN);

  // 今日檢查狀況
  const today = fmt(new Date(), 'yyyy/MM/dd');
  const vehicles = getSheetObjects(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.VEHICLE_LIST))
    .filter(v => isTrue(v.Is_Active)).map(v => String(v.Vehicle_Name).trim());
  const todayStatus = vehicles.map(v => {
    const recs = records.filter(r => r.Vehicle_Name === v && r.Timestamp.indexOf(today) === 0);
    return { vehicle: v, checked: recs.length > 0, lastTime: recs.length ? recs[recs.length - 1].Timestamp.slice(11, 16) : '' };
  });

  return { records: pending, issues: issues, todayStatus: todayStatus };
}

function approveCheckRecord(checkId, reviewer) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CHECK_RECORDS);
  const row = findRowById(sheet, checkId);
  if (!row) throw new Error('找不到此檢查單');
  const status = String(sheet.getRange(row, COL.REC.STATUS + 1).getValue()).trim();
  if (status === STATUS.APPROVED) {
    throw new Error('此單已由 ' + sheet.getRange(row, COL.REC.REVIEWER + 1).getValue() + ' 簽核過了');
  }
  sheet.getRange(row, COL.REC.REVIEWER + 1, 1, 3).setValues([[reviewer, STATUS.APPROVED, fmt(new Date(), 'yyyy/MM/dd HH:mm:ss')]]);
}

function resolveIssueItem(issueId, person, byAdmin) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.ISSUE_TRACKING);
  const row = findRowById(sheet, issueId);
  if (!row) throw new Error('找不到此缺件項目');
  const status = String(sheet.getRange(row, COL.ISS.STATUS + 1).getValue()).trim();
  if (status === STATUS.CLOSED) throw new Error('此項目已經結案了');
  const by = `${person}${byAdmin ? '（幹部結案）' : '（自行補充）'} ${fmt(new Date(), 'MM/dd HH:mm')}`;
  sheet.getRange(row, COL.ISS.STATUS + 1, 1, 2).setValues([[STATUS.CLOSED, by]]);
}

function getHistory() {
  return readRecords().slice(-CONFIG.HISTORY_LIMIT).reverse();
}

function getCheckDetail(checkId) {
  const rec = readRecords().find(r => r.Check_ID === String(checkId).trim());
  if (!rec) throw new Error('找不到此檢查單');
  rec.details = readDetails(rec.Check_ID, getItemInfoMap());
  return rec;
}

// ================= 讀取工具（統一欄位名稱，前端不用再猜）=================

function readRecords() {
  return readRows(SHEET_NAMES.CHECK_RECORDS, 8).map(r => ({
    Check_ID: str(r[COL.REC.ID]),
    Timestamp: str(r[COL.REC.TIME]),
    Vehicle_Name: str(r[COL.REC.VEHICLE]),
    Checker: str(r[COL.REC.CHECKER]),
    General_Note: str(r[COL.REC.NOTE]),
    Reviewer: str(r[COL.REC.REVIEWER]),
    Review_Status: str(r[COL.REC.STATUS]),
    Review_Time: str(r[COL.REC.REVIEW_TIME])
  })).filter(r => r.Check_ID);
}

function readIssues() {
  return readRows(SHEET_NAMES.ISSUE_TRACKING, 9).map(r => ({
    Issue_ID: str(r[COL.ISS.ID]),
    Date: str(r[COL.ISS.DATE]).slice(0, 10),
    Vehicle_Name: str(r[COL.ISS.VEHICLE]),
    Item_Name: str(r[COL.ISS.ITEM_NAME]),
    Standard_Qty: str(r[COL.ISS.STD]),
    Actual_Qty: str(r[COL.ISS.ACTUAL]),
    Unresolved_Reason: str(r[COL.ISS.REASON]),
    Status: str(r[COL.ISS.STATUS]),
    Resolved_By: str(r[COL.ISS.RESOLVED_BY])
  })).filter(i => i.Issue_ID);
}

/** 用 TextFinder 只讀出該單號的明細列，不必掃整張表 */
function readDetails(checkId, itemInfo) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CHECK_DETAILS);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const found = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1)
    .createTextFinder(String(checkId)).matchEntireCell(true).findAll();
  if (found.length === 0) return [];
  const rows = found.map(f => f.getRow());
  const first = Math.min.apply(null, rows), last = Math.max.apply(null, rows);
  return sheet.getRange(first, 1, last - first + 1, 6).getValues()
    .filter(r => str(r[COL.DET.CHECK_ID]) === String(checkId))
    .map(r => {
      const id = str(r[COL.DET.ITEM_ID]);
      const info = itemInfo[id] || {};
      return {
        itemId: id,
        itemName: str(r[COL.DET.ITEM_NAME]) || info.name || '',
        value: str(r[COL.DET.VALUE]),
        abnormal: isTrue(r[COL.DET.ABNORMAL]),
        note: str(r[COL.DET.NOTE]),
        isKey: String(info.type || '').toLowerCase().indexOf('mandatory') >= 0,
        std: info.std || ''
      };
    });
}

function getItemInfoMap() {
  const map = {};
  getSheetObjects(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.ITEM_LIST)).forEach(it => {
    const isKey = String(it.Input_Type || '').toLowerCase().indexOf('mandatory') >= 0;
    const std = isKey ? (toNum(it.Warning_Min) > 0 ? it.Warning_Min : '') : (toNum(it.Warning_Min) > 0 ? it.Warning_Min : it.Standard_Qty);
    map[String(it.Item_ID).trim()] = { name: it.Item_Name, type: it.Input_Type, std: str(std) };
  });
  return map;
}

function getActiveUsers() {
  return getSheetObjects(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.USER_LIST))
    .filter(r => isTrue(r.Is_Active));
}

function readRows(sheetName, numCols) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();
}

function findRowById(sheet, id) {
  if (!id || sheet.getLastRow() < 2) return 0;
  const cell = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1)
    .createTextFinder(String(id).trim()).matchEntireCell(true).findNext();
  return cell ? cell.getRow() : 0;
}

function getSheetObjects(sheet) {
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0].map(h => String(h).trim());
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { if (h) obj[h] = (row[i] instanceof Date) ? str(row[i]) : row[i]; });
    return obj;
  });
}

// ================= 小工具 =================

function appendRows(sheet, rows) {
  if (!rows.length) return;
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('系統忙碌中，請稍後再試');
  try { return fn(); } finally { lock.releaseLock(); }
}

/**
 * 試算表裡的日期，用「試算表自己的時區」讀回原本寫入的字面時間，
 * 避免試算表時區不是台灣時，顯示時間跑掉（例如快 16 小時）
 */
let SHEET_TZ_CACHE = null;
function sheetTz() {
  if (!SHEET_TZ_CACHE) SHEET_TZ_CACHE = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || CONFIG.TZ;
  return SHEET_TZ_CACHE;
}
function str(v) {
  if (v instanceof Date) {
    const tz = sheetTz();
    const t = Utilities.formatDate(v, tz, 'HH:mm:ss');
    return Utilities.formatDate(v, tz, 'yyyy/MM/dd') + (t === '00:00:00' ? '' : ' ' + t);
  }
  return v == null ? '' : String(v).trim();
}

function fmt(d, pattern) { return Utilities.formatDate(d, CONFIG.TZ, pattern); }

function toNum(v) {
  if (v === null || v === undefined || String(v).trim() === '') return null;
  const n = Number(String(v).replace(/,/g, ''));
  return isFinite(n) ? n : null;
}

function requireText(v, msg) {
  const s = String(v == null ? '' : v).trim();
  if (!s) throw new Error(msg);
  return s;
}

function isTrue(val) {
  return val === true || val === 'TRUE' || val === 'true' || val === 1 || val === '1';
}

function respondJson(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function respondError(err) {
  return respondJson({ success: false, error: String((err && err.message) || err), authExpired: !!(err && err.authExpired) });
}
