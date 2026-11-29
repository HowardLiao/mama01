/**
 * 阿嬤糖尿病三餐中印雙語照護通 — Google Sheets + Google Drive 雲端同步後端
 * 部署步驟（2 分鐘完成，免費無流量費）：
 * 1. 開啟任一 Google 試算表 → 上方選單「擴充功能」→「Apps Script」
 * 2. 刪除原本程式碼，完整貼上本檔案內容並儲存
 * 3. 點右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 4. 授權後複製產出的 Web App 網址（https://script.google.com/macros/s/.../exec）
 * 5. 貼入「阿嬤照護通 → 🚨急救與設定 → 雲端同步網址」，即可跨手機即時同步紀錄與餐點照片！
 */

const SHEET_NAME = 'MealLogs';
const PHOTO_FOLDER_NAME = 'Mama01_MealPhotos';
// 若需要存取密碼保護，可在此填入自訂安全碼（例如 'mama2026'），留空則不檢查
const ACCESS_TOKEN = '';

const HEADERS = [
  'id', 'date', 'mealType', 'mealTime', 'dishes',
  'check211', 'checkOrder', 'checkOil', 'checkRedline', 'checkStaple',
  'preMedTime', 'postMedTime', 'intake', 'bloodSugar', 'hypoSymptoms',
  'notes', 'photoUrls', 'createdAt', 'updatedAt'
];

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreatePhotoFolder_() {
  const folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(PHOTO_FOLDER_NAME);
}

function saveBase64Photo_(dataUrl, filename) {
  if (!dataUrl || typeof dataUrl !== 'string') return '';
  if (dataUrl.indexOf('http://') === 0 || dataUrl.indexOf('https://') === 0) {
    return dataUrl; // 已是雲端圖片網址
  }
  const match = dataUrl.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
  if (!match) return '';
  const mimeType = match[1];
  const bytes = Utilities.base64Decode(match[2]);
  const blob = Utilities.newBlob(bytes, mimeType, filename);
  const folder = getOrCreatePhotoFolder_();
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000';
}

function verifyToken_(token) {
  if (!ACCESS_TOKEN) return true;
  return String(token || '') === String(ACCESS_TOKEN);
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!verifyToken_(params.token)) {
      return jsonOut_({ ok: false, error: 'Invalid access token' });
    }
    const action = params.action || 'list';
    if (action === 'ping') {
      return jsonOut_({ ok: true, service: 'mama01-cloud', time: new Date().toISOString() });
    }
    const sheet = getOrCreateSheet_();
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) {
      return jsonOut_({ ok: true, records: [] });
    }
    const headers = values[0];
    const records = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      if (!row[0]) continue;
      const obj = {};
      headers.forEach(function(h, idx) {
        obj[h] = row[idx];
      });
      // 型別還原
      obj.check211 = obj.check211 === true || obj.check211 === 'TRUE' || obj.check211 === 'true';
      obj.checkOrder = obj.checkOrder === true || obj.checkOrder === 'TRUE' || obj.checkOrder === 'true';
      obj.checkOil = obj.checkOil === true || obj.checkOil === 'TRUE' || obj.checkOil === 'true';
      obj.checkRedline = obj.checkRedline === true || obj.checkRedline === 'TRUE' || obj.checkRedline === 'true';
      obj.checkStaple = obj.checkStaple === true || obj.checkStaple === 'TRUE' || obj.checkStaple === 'true';
      try {
        obj.photos = obj.photoUrls ? JSON.parse(obj.photoUrls) : [];
      } catch (err) {
        obj.photos = obj.photoUrls ? [String(obj.photoUrls)] : [];
      }
      if (obj.date instanceof Date) {
        obj.date = Utilities.formatDate(obj.date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else {
        obj.date = String(obj.date || '');
      }
      obj.synced = true;
      records.push(obj);
    }
    return jsonOut_({ ok: true, records: records });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    if (!verifyToken_(body.token)) {
      return jsonOut_({ ok: false, error: 'Invalid access token' });
    }
    const sheet = getOrCreateSheet_();
    const action = body.action || 'save';

    if (action === 'delete') {
      const targetId = String(body.id || '');
      if (!targetId) return jsonOut_({ ok: false, error: 'Missing id' });
      const values = sheet.getDataRange().getValues();
      for (let i = values.length - 1; i >= 1; i--) {
        if (String(values[i][0]) === targetId) {
          sheet.deleteRow(i + 1);
        }
      }
      return jsonOut_({ ok: true, deleted: targetId });
    }

    const rec = body.record || {};
    if (!rec.id) return jsonOut_({ ok: false, error: 'Missing record.id' });

    const uploadedUrls = [];
    const photos = Array.isArray(rec.photos) ? rec.photos : [];
    for (let p = 0; p < photos.length; p++) {
      const url = saveBase64Photo_(photos[p], (rec.date || 'meal') + '_' + (rec.mealType || 'm') + '_' + rec.id + '_' + (p + 1) + '.jpg');
      if (url) uploadedUrls.push(url);
    }

    const rowData = [
      String(rec.id),
      String(rec.date || ''),
      String(rec.mealType || ''),
      String(rec.mealTime || ''),
      String(rec.dishes || ''),
      Boolean(rec.check211),
      Boolean(rec.checkOrder),
      Boolean(rec.checkOil),
      Boolean(rec.checkRedline),
      Boolean(rec.checkStaple),
      String(rec.preMedTime || ''),
      String(rec.postMedTime || ''),
      String(rec.intake || ''),
      String(rec.bloodSugar || ''),
      String(rec.hypoSymptoms || ''),
      String(rec.notes || ''),
      JSON.stringify(uploadedUrls),
      String(rec.createdAt || new Date().toISOString()),
      new Date().toISOString()
    ];

    const values = sheet.getDataRange().getValues();
    let updatedRow = -1;
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]) === String(rec.id)) {
        updatedRow = i + 1;
        break;
      }
    }
    if (updatedRow > 0) {
      sheet.getRange(updatedRow, 1, 1, rowData.length).setValues([rowData]);
    } else {
      sheet.appendRow(rowData);
    }

    return jsonOut_({ ok: true, id: rec.id, photoUrls: uploadedUrls });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}
