/**
 * 風險危害告知系統（多廠版）- 工作表與初始設定
 */

const SHEET_NAMES = {
  CONFIG: '設定',
  SCHEMA: '題目及選項',
  SITES: '廠區設定',
  I18N: '多語翻譯',
  SUBMISSIONS: '回覆紀錄',
  FILES: '回覆檔案'
};

const SHEET_HEADERS = {
  CONFIG: ['設定鍵 (Key)', '設定值 (Value)', '說明 (Description)'],
  SCHEMA: ['欄位 ID (Field ID)', '題目 (Label)', '類型 (Type)', '是否必填 (Required)', '選項 (Options, 以 | 分隔)', '備註 (Notes)'],
  SITES: ['廠區代碼', '廠名', '是否開放', '表單連結（自動）', '回覆資料夾（自動）', '備註', 'QR code（自動）'],
  // 前 5 欄位置固定；題目的答案接在後面，標題是「題目 (欄位 ID)」
  SUBMISSIONS: ['系統時間 (Timestamp)', '紀錄編號', '廠區代碼', '廠名', '已分流年度'],
  FILES: ['廠區代碼', '廠名', '年度', '檔案名稱', '檔案連結', '檔案 ID', '建立時間']
};

// 「廠區設定」的刪除勾選欄：預設放在 K 欄，之後靠標題辨識，可以搬移但不要改標題
const DELETE_TITLE = '刪除（勾選）';
const DELETE_COLUMN = 11;

const OLD_SUBMISSIONS_NAME = '單廠版回覆紀錄';

/**
 * 初始設定：建立缺少的工作表和觸發條件。可以重複執行，不會動到已有的資料；回傳做了哪些事
 */
function setupWorkspace() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const done = [];

  if (ss.getSpreadsheetTimeZone() !== 'Asia/Taipei') {
    ss.setSpreadsheetTimeZone('Asia/Taipei');
    done.push('試算表時區改成台灣時間');
  }

  // 從單廠版複製來的「回覆紀錄」欄位不同，改名保留，另外建立新的
  const copied = ss.getSheetByName(SHEET_NAMES.SUBMISSIONS);
  if (copied && copied.getLastRow() > 0 && String(copied.getRange(1, 3).getValue()).trim() !== SHEET_HEADERS.SUBMISSIONS[2]) {
    if (ss.getSheetByName(OLD_SUBMISSIONS_NAME)) throw new Error(`「${SHEET_NAMES.SUBMISSIONS}」的欄位不對，而且已經有「${OLD_SUBMISSIONS_NAME}」。請先確認這兩張工作表。`);
    copied.setName(OLD_SUBMISSIONS_NAME);
    done.push(`原本的「${SHEET_NAMES.SUBMISSIONS}」改名為「${OLD_SUBMISSIONS_NAME}」`);
  }

  const active = ss.getActiveSheet();
  Object.keys(SHEET_NAMES).forEach(key => {
    const name = SHEET_NAMES[key];
    if (ss.getSheetByName(name)) return;
    const sheet = ss.insertSheet(name, ss.getNumSheets());
    if (key === 'SITES') {
      sheet.getRange(2, 1, 1, 3).setValues([['XD', '新店廠', true]]);
      sheet.getRange(2, 3, sheet.getMaxRows() - 1, 1).insertCheckboxes();
    }
    if (SHEET_HEADERS[key]) _setupSheetHeaders(sheet, SHEET_HEADERS[key]);
    done.push(`建立「${name}」工作表`);
  });
  ss.setActiveSheet(active);
  if (addDeleteColumn_()) done.push(`「${SHEET_NAMES.SITES}」增加「${DELETE_TITLE}」欄`);

  // 觸發條件：每天匯入，以及「設定」工作表的核取方塊
  const handlers = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  if (!handlers.includes('syncSubmissionsFromFirestore')) {
    ScriptApp.newTrigger('syncSubmissionsFromFirestore').timeBased().everyDays(1).atHour(5).inTimezone('Asia/Taipei').create();
    done.push('建立每日自動匯入（每天早上 5～6 點）');
  }
  if (!handlers.includes('installedOnEdit')) {
    ScriptApp.newTrigger('installedOnEdit').forSpreadsheet(ss).onEdit().create();
    done.push('建立「設定」核取方塊的觸發條件');
  }
  return done;
}

/** 寫入並美化標題列 */
function _setupSheetHeaders(sheet, headers) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  _styleHeader(sheet.getRange(1, 1, 1, headers.length));
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
}

function _styleHeader(range) {
  return range.setFontWeight('bold').setBackground('#1d4ed8').setFontColor('white');
}

/** 確定工作表有足夠的列與欄；新工作表只有 1000 列，超過時直接寫入會失敗 */
function _ensureSize(sheet, rows, columns) {
  if (rows > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), rows - sheet.getMaxRows() + 500);
  if (columns > sheet.getMaxColumns()) sheet.insertColumnsAfter(sheet.getMaxColumns(), columns - sheet.getMaxColumns());
}
