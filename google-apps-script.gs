/**
 * CPAP Therapy Tracker — Google Sheets Sync Backend (Apps Script)
 * ---------------------------------------------------------------
 * วิธีติดตั้ง (ใช้เวลา ~2 นาที):
 * 1. สร้าง Google Sheet ใหม่ใน Google Drive ของคุณ (เช่นชื่อ "CPAP Therapy Tracker")
 * 2. ไปที่เมนู ส่วนขยาย (Extensions) -> Apps Script
 * 3. ลบโค้ดเดิมทั้งหมด แล้ววางโค้ดนี้ลงไป กดบันทึก (Ctrl+S)
 * 4. (ไม่บังคับ) ตั้งรหัสผ่านในตัวแปร SECRET_TOKEN ด้านล่างให้ตรงกับในแอป
 * 5. กดปุ่ม "ทำให้ใช้งานได้" (Deploy) -> "การทำให้ใช้งานได้รายการใหม่" (New deployment)
 *    - ประเภท: เว็บแอป (Web app)
 *    - ดำเนินการในฐานะ: ฉัน (Me)
 *    - ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน (Anyone)
 * 6. คัดลอก URL ที่ได้ (ลงท้ายด้วย /exec) ไปวางในหน้า "ตั้งค่า Google Sheet" ของแอป CPAP Tracker
 */

const SECRET_TOKEN = ''; // ไม่บังคับ: ใส่รหัสผ่านสั้นๆ เช่น 'cpap2026' เพื่อความปลอดภัยเพิ่มเติม
const LOGS_SHEET_NAME = 'SleepLogs';
const META_SHEET_NAME = 'ProfileAndNotes';

const LOG_HEADERS = [
  'id', 'date', 'source', 'durationHours', 'ahi', 'osa', 'csa',
  'avgPressure', 'p95Pressure', 'maxPressure', 'avgIpap', 'avgEpap',
  'avgLeak', 'snoreCount', 'avgTv', 'avgBr', 'avgMv',
  'totalUsageCumulative', 'morningFeeling', 'note'
];

const NUMERIC_FIELDS = new Set([
  'durationHours', 'ahi', 'osa', 'csa', 'avgPressure', 'p95Pressure',
  'maxPressure', 'avgIpap', 'avgEpap', 'avgLeak', 'snoreCount',
  'avgTv', 'avgBr', 'avgMv', 'totalUsageCumulative'
]);

function checkToken(token) {
  if (!SECRET_TOKEN) return true;
  return String(token || '') === String(SECRET_TOKEN);
}

function getOrCreateSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logsSheet = ss.getSheetByName(LOGS_SHEET_NAME);
  if (!logsSheet) {
    logsSheet = ss.insertSheet(LOGS_SHEET_NAME);
    logsSheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
    logsSheet.setFrozenRows(1);
    logsSheet.getRange(1, 1, 1, LOG_HEADERS.length).setFontWeight('bold').setBackground('#4e5d6c').setFontColor('#ffffff');
  }
  let metaSheet = ss.getSheetByName(META_SHEET_NAME);
  if (!metaSheet) {
    metaSheet = ss.insertSheet(META_SHEET_NAME);
    metaSheet.getRange(1, 1, 1, 2).setValues([['key', 'value']]);
    metaSheet.setFrozenRows(1);
    metaSheet.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#4e5d6c').setFontColor('#ffffff');
  }
  return { ss, logsSheet, metaSheet };
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatDateCell(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return val === null || val === undefined ? '' : String(val);
}

function readAllData() {
  const { ss, logsSheet, metaSheet } = getOrCreateSheets();
  const lastRow = logsSheet.getLastRow();
  const sleepLogs = [];

  if (lastRow > 1) {
    const values = logsSheet.getRange(2, 1, lastRow - 1, LOG_HEADERS.length).getValues();
    for (let r = 0; r < values.length; r++) {
      const row = values[r];
      if (!row[0] && !row[1]) continue;
      const obj = {};
      for (let c = 0; c < LOG_HEADERS.length; c++) {
        const key = LOG_HEADERS[c];
        const cell = row[c];
        if (key === 'date') {
          obj[key] = formatDateCell(cell);
        } else if (NUMERIC_FIELDS.has(key)) {
          obj[key] = (cell === '' || cell === null || cell === undefined) ? null : Number(cell);
        } else {
          obj[key] = (cell === null || cell === undefined) ? '' : String(cell);
        }
      }
      sleepLogs.push(obj);
    }
  }

  let patientProfile = null;
  let updatedAt = null;
  const metaLastRow = metaSheet.getLastRow();
  if (metaLastRow > 1) {
    const metaVals = metaSheet.getRange(2, 1, metaLastRow - 1, 2).getValues();
    for (let i = 0; i < metaVals.length; i++) {
      if (metaVals[i][0] === 'patientProfile' && metaVals[i][1]) {
        try { patientProfile = JSON.parse(metaVals[i][1]); } catch (e) {}
      }
      if (metaVals[i][0] === 'updatedAt') {
        updatedAt = metaVals[i][1];
      }
    }
  }

  return {
    ok: true,
    sheetName: ss.getName(),
    rowCount: sleepLogs.length,
    patientProfile: patientProfile,
    sleepLogs: sleepLogs,
    updatedAt: updatedAt
  };
}

function writeAllData(payload) {
  const { ss, logsSheet, metaSheet } = getOrCreateSheets();
  const logs = Array.isArray(payload.sleepLogs) ? payload.sleepLogs : [];

  // Rewrite SleepLogs cleanly
  const maxRows = logsSheet.getLastRow();
  if (maxRows > 1) {
    logsSheet.getRange(2, 1, maxRows - 1, LOG_HEADERS.length).clearContent();
  }
  logsSheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);

  if (logs.length > 0) {
    const rows = logs.map(log => LOG_HEADERS.map(key => {
      const v = log[key];
      return (v === null || v === undefined) ? '' : v;
    }));
    logsSheet.getRange(2, 1, rows.length, LOG_HEADERS.length).setValues(rows);
    // Keep date column formatted as plain text YYYY-MM-DD
    logsSheet.getRange(2, 2, rows.length, 1).setNumberFormat('@');
  }

  // Save patientProfile & updatedAt
  const nowIso = new Date().toISOString();
  const metaRows = [
    ['patientProfile', JSON.stringify(payload.patientProfile || {})],
    ['updatedAt', nowIso]
  ];
  metaSheet.getRange(2, 1, 2, 2).setValues(metaRows);

  return {
    ok: true,
    sheetName: ss.getName(),
    rowCount: logs.length,
    updatedAt: nowIso
  };
}

function doGet(e) {
  try {
    const token = e && e.parameter ? e.parameter.token : '';
    if (!checkToken(token)) {
      return jsonResponse({ ok: false, error: 'รหัสผ่าน (Secret Token) ไม่ถูกต้อง' });
    }
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'pull';
    const data = readAllData();
    if (action === 'ping') {
      return jsonResponse({
        ok: true,
        sheetName: data.sheetName,
        rowCount: data.rowCount,
        updatedAt: data.updatedAt
      });
    }
    return jsonResponse(data);
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    if (!checkToken(body.token)) {
      return jsonResponse({ ok: false, error: 'รหัสผ่าน (Secret Token) ไม่ถูกต้อง' });
    }
    if (body.action === 'syncAll') {
      return jsonResponse(writeAllData(body.data || {}));
    }
    return jsonResponse({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}
