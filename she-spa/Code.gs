/**
 * 直接對應「生活總管資料庫」現有的「她境 SPA」分頁（自動偵測欄位位置）
 * 新增：回傳最近紀錄、刪除紀錄（刪除前會備份到「撤銷紀錄」分頁）
 */
const SHEET_NAME = '她境 SPA';
const TRASH_NAME = '撤銷紀錄';

function doGet(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) return jsonResponse({ ok: false, error: '找不到「她境 SPA」分頁' });

  return jsonResponse(buildData(sheet));
}

// 整理課程和最近紀錄，讀取和寫入後都用這個
function buildData(sheet) {
  const data = sheet.getDataRange().getValues();
  let statusLabel = '備孕期間暫停使用（無使用期限）';
  let unitMinutes = 20;
  const courses = [];
  let headerRow = -1, nameCol = -1, remCol = -1, minsCol = -1;

  for (let r = 0; r < data.length; r++) {
    const row = data[r];
    for (let c = 0; c < row.length; c++) {
      const cell = String(row[c] || '').trim();
      if (cell.indexOf('狀態：') === 0 || cell.indexOf('狀態:') === 0) statusLabel = cell;
      if (cell.indexOf('課程項目') !== -1) {
        headerRow = r;
        nameCol = c;
        for (let k = 0; k < row.length; k++) {
          const h = String(row[k] || '').trim();
          if (h.indexOf('剩餘單位') !== -1) remCol = k;
          if (h.indexOf('單位時長') !== -1) minsCol = k;
        }
        break;
      }
    }
    if (headerRow !== -1) break;
  }

  if (headerRow !== -1) {
    for (let r = headerRow + 1; r < data.length; r++) {
      const name = String(data[r][nameCol] || '').trim();
      if (!name || name === '合計' || name === '使用紀錄') break;
      unitMinutes = minsCol !== -1 ? (Number(data[r][minsCol]) || 20) : 20;
      const remaining = remCol !== -1 ? (Number(data[r][remCol]) || 0) : 0;
      courses.push({ id: name, name: name, remaining: remaining });
    }
  }

  return {
    ok: true,
    statusLabel: statusLabel,
    unitMinutes: unitMinutes,
    courses: courses,
    logs: getLogs(sheet).slice(-10).reverse()
  };
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) return jsonResponse({ ok: false, error: '找不到「她境 SPA」分頁' });

    const payload = JSON.parse(e.postData.contents);
    const head = findLogHeader(sheet.getDataRange().getDisplayValues());
    if (!head) return jsonResponse({ ok: false, error: '找不到「使用紀錄」表格標題列' });

    if (payload.action === 'delete') return deleteLog(sheet, head, payload);

    (payload.items || []).forEach((item) => {
      const qty = Number(item.qty) || 0;
      if (qty <= 0) return;
      // 每一筆都重新找空白列，避免蓋掉舊紀錄
      const data = sheet.getDataRange().getDisplayValues();
      let r = head.row + 1;
      while (r < data.length && (data[r][head.col] || data[r][head.col + 1])) r++;
      sheet.getRange(r + 1, head.col + 1, 1, 5).setValues([[
        payload.date || '', item.name, qty, qty * 20, payload.note || ''
      ]]);
      SpreadsheetApp.flush();
    });
    return jsonResponse(buildData(sheet));
  } finally {
    lock.releaseLock();
  }
}

function findLogHeader(data) {
  for (let r = 0; r < data.length; r++) {
    for (let c = 0; c < data[r].length - 1; c++) {
      if (data[r][c].trim() === '日期' && data[r][c + 1].trim() === '課程項目') return { row: r, col: c };
    }
  }
  return null;
}

function getLogs(sheet) {
  const data = sheet.getDataRange().getDisplayValues();
  const head = findLogHeader(data);
  if (!head) return [];
  const logs = [];
  for (let r = head.row + 1; r < data.length; r++) {
    const v = data[r].slice(head.col, head.col + 5);
    if (v[0] && v[1]) logs.push({ row: r + 1, values: v });
  }
  return logs;
}

function deleteLog(sheet, head, payload) {
  // 列號和內容都要符合才刪，避免刪錯
  const found = getLogs(sheet).filter((log) =>
    log.row === payload.row && JSON.stringify(log.values) === JSON.stringify(payload.values))[0];
  if (!found) return jsonResponse({ ok: false, error: '紀錄已變動，請重新整理' });

  const ss = sheet.getParent();
  const trash = ss.getSheetByName(TRASH_NAME) || ss.insertSheet(TRASH_NAME);
  trash.appendRow([new Date()].concat(found.values));
  sheet.getRange(found.row, head.col + 1, 1, 5).clearContent();
  SpreadsheetApp.flush(); // 讓剩餘堂數公式先算好
  return jsonResponse(buildData(sheet));
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
