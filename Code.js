const SHEET_CONFIG = '01_設定';
const SHEET_RECORD = '02_代墊紀錄';
const SHEET_SETTLE = '03_結清紀錄';

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).trim() : '';

  if (action === 'getData') {
    try {
      return jsonResponse({ ok: true, data: getData() });
    } catch (err) {
      return jsonResponse({ ok: false, error: err && err.message ? err.message : String(err) });
    }
  }

  if (action === 'ping') {
    return jsonResponse({ ok: true, data: ping() });
  }

  return HtmlService
    .createHtmlOutputFromFile('index')
    .setTitle('代墊帳本')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = String(body.action || '').trim();

    if (action === 'addRecord') {
      const res = addRecord(body.payer, body.amount, body.item, body.formula);
      return jsonResponse({ ok: true, data: res });
    }

    if (action === 'deleteRecord') {
      const res = deleteRecord(body.id);
      return jsonResponse({ ok: true, data: res });
    }

    if (action === 'settle') {
      const res = settle(body.expectedCount);
      return jsonResponse({ ok: true, data: res });
    }

    return jsonResponse({ ok: false, error: '未知的操作：' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

/**
 * 掃描工作表 A 欄找出最大有效正整數並回傳 +1（無資料則為 1）
 */
function getNextId(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 1;

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let maxId = 0;

  for (let i = 0; i < ids.length; i++) {
    const val = Number(ids[i][0]);
    if (Number.isInteger(val) && val > maxId) {
      maxId = val;
    }
  }

  return maxId + 1;
}

/**
 * 防止試算表公式注入：開頭為 = + - @ 時補單引號跳脫
 */
function escapeFormulaInjection(val) {
  const str = String(val);
  if (/^[=+\-@]/.test(str)) {
    return "'" + str;
  }
  return str;
}

/**
 * 讀取設定
 */
function getConfig(ss) {
  const targetSs = ss || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = targetSs.getSheetByName(SHEET_CONFIG);

  const values = sheet.getDataRange().getValues();
  const config = {};

  for (let i = 1; i < values.length; i++) {
    const key = String(values[i][0] || '').trim();
    const value = String(values[i][1] || '').trim();

    if (!key) continue;
    config[key] = value;
  }

  return config;
}

/**
 * 讀取未結清資料
 */
function getRecords(ss) {
  const targetSs = ss || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = targetSs.getSheetByName(SHEET_RECORD);

  const values = sheet.getDataRange().getValues();
  const records = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];

    if (row.every(cell => cell === '')) {
      continue;
    }

    let dateStr = '--/--';
    const rawDate = row[1];
    if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
      dateStr = Utilities.formatDate(rawDate, 'Asia/Taipei', 'MM/dd');
    } else if (rawDate) {
      const parsedDate = new Date(rawDate);
      if (!isNaN(parsedDate.getTime())) {
        dateStr = Utilities.formatDate(parsedDate, 'Asia/Taipei', 'MM/dd');
      }
    }

    const record = {
      id: row[0],
      date: dateStr,
      payer: String(row[2] || '').trim(),
      amount: Number(row[3]) || 0,
      item: String(row[4] || '').trim(),
      settled: String(row[5] || '').trim(),
      deleted: String(row[6] || '').trim(),
      formula: String(row[7] || '').trim()
    };

    if (record.settled === 'Y') continue;
    if (record.deleted === 'Y') continue;

    records.push(record);
  }

  return records;
}

/**
 * 首頁資料
 */
function getData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = getConfig(ss);
  const records = getRecords(ss);

  const userA = String(config.UserA || '').trim();
  const userB = String(config.UserB || '').trim();

  const leftTower = [];
  const rightTower = [];

  let totalA = 0;
  let totalB = 0;

  records.forEach(record => {
    if (record.payer === userA) {
      totalA += record.amount;
      leftTower.push(record);
    } else if (record.payer === userB) {
      totalB += record.amount;
      rightTower.push(record);
    }
  });

  const balance = Math.abs(totalA - totalB);
  let payer = '';

  if (totalA > totalB) {
    payer = userB;
  } else if (totalB > totalA) {
    payer = userA;
  }

  return {
    userA: userA,
    userB: userB,
    totalA: totalA,
    totalB: totalB,
    balance: balance,
    payer: payer,
    leftTower: leftTower,
    rightTower: rightTower
  };
}

/**
 * 新增代墊紀錄（純寫入＋併發鎖）
 */
function addRecord(payer, amount, item, formula) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('系統忙碌中，請稍後再試。');
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const config = getConfig(ss);
    const userA = String(config.UserA || '').trim();
    const userB = String(config.UserB || '').trim();

    const cleanPayer = String(payer || '').trim();
    if (!cleanPayer || (cleanPayer !== userA && cleanPayer !== userB)) {
      throw new Error('付款人不在設定名單中。');
    }

    const numAmount = Number(amount);
    if (!Number.isFinite(numAmount) || numAmount <= 0) {
      throw new Error('金額必須為大於 0 的有效數值。');
    }

    const cleanItem = String(item || '').trim();
    if (!cleanItem) {
      throw new Error('項目不可為空。');
    }

    const sheet = ss.getSheetByName(SHEET_RECORD);
    const nextId = getNextId(sheet);

    const finalFormula = formula ? String(formula).trim() : String(numAmount);
    const safeItem = escapeFormulaInjection(cleanItem);
    const safeFormula = escapeFormulaInjection(finalFormula);

    sheet.appendRow([
      nextId,
      new Date(),
      cleanPayer,
      numAmount,
      safeItem,
      'N',
      'N',
      safeFormula
    ]);

    return {
      success: true,
      id: nextId
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 刪除代墊紀錄（實際不刪資料，只標記已刪除=Y；純寫入＋併發鎖）
 */
function deleteRecord(id) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('系統忙碌中，請稍後再試。');
  }

  try {
    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(SHEET_RECORD);

    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      const recordId = Number(data[i][0]);

      if (recordId === Number(id)) {
        sheet.getRange(i + 1, 7).setValue('Y');

        return {
          success: true,
          id: id
        };
      }
    }

    return {
      success: false,
      message: '找不到資料'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 結清（單次讀表＋批次寫入＋併發鎖）
 */
function settle(expectedCount) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('系統忙碌中，請稍後再試。');
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const config = getConfig(ss);
    const userA = String(config.UserA || '').trim();
    const userB = String(config.UserB || '').trim();

    const sheetRecord = ss.getSheetByName(SHEET_RECORD);
    const sheetSettle = ss.getSheetByName(SHEET_SETTLE);

    const records = sheetRecord.getDataRange().getValues();
    let totalA = 0;
    let totalB = 0;
    let unsettledCount = 0;
    const settledCol = [];

    for (let i = 1; i < records.length; i++) {
      const row = records[i];
      const isBlank = row.every(cell => cell === '');
      const settled = String(row[5] || '').trim();
      const deleted = String(row[6] || '').trim();

      if (isBlank || deleted === 'Y' || settled === 'Y') {
        settledCol.push([row[5]]);
      } else {
        const payer = String(row[2] || '').trim();
        const amount = Number(row[3]) || 0;
        if (payer === userA) {
          totalA += amount;
        } else if (payer === userB) {
          totalB += amount;
        }
        unsettledCount++;
        settledCol.push(['Y']);
      }
    }

    if (unsettledCount === 0) {
      throw new Error('目前沒有未結清的紀錄。');
    }

    if (expectedCount !== undefined && expectedCount !== null && Number(expectedCount) !== unsettledCount) {
      throw new Error('帳目已更新，請重新整理畫面後再結清！');
    }

    const balance = Math.abs(totalA - totalB);
    const nextId = getNextId(sheetSettle);

    if (settledCol.length > 0) {
      sheetRecord.getRange(2, 6, settledCol.length, 1).setValues(settledCol);
    }

    sheetSettle.appendRow([
      nextId,
      new Date(),
      balance
    ]);

    return {
      success: true,
      balance: balance
    };
  } finally {
    lock.releaseLock();
  }
}

function ping() {
  return "PONG";
}