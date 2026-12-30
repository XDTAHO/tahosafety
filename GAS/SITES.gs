/**
 * 風險危害告知系統（多廠版）- 廠區設定
 * 「廠區設定」一列一廠，廠數不限。廠名可以改；代碼開始使用後不能改，因為連結、QR code 和回覆檔案都靠代碼辨識。
 */

const SITE_CODE_PATTERN = /^[A-Z0-9]{1,10}$/;

/** 讀取全部廠區：[{ code, name, open, row }]，row 是工作表的列號 */
function readSites() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SITES);
  if (!sheet) throw new Error(`找不到「${SHEET_NAMES.SITES}」工作表，請先執行選單「⚙️ 系統管理 → 初始設定」。`);
  return sheet.getDataRange().getValues()
    .map((row, index) => ({ code: String(row[0]).trim().toUpperCase(), name: String(row[1]).trim(), open: row[2] === true || String(row[2]).toUpperCase() === 'TRUE', row: index + 1 }))
    .slice(1)
    .filter(site => site.code || site.name);
}

/** 發佈前檢查廠區；usedCodes＝已經有回覆或已上線的代碼 */
function checkSites(sites, usedCodes) {
  const errors = [];
  const warnings = [];
  if (sites.length === 0) errors.push(`「${SHEET_NAMES.SITES}」沒有任何廠區。`);

  const codes = new Set();
  const names = new Set();
  sites.forEach(site => {
    const place = `「${SHEET_NAMES.SITES}」第 ${site.row} 列`;
    if (!SITE_CODE_PATTERN.test(site.code)) errors.push(`${place}的代碼「${site.code}」不能使用。請用 1～10 個英文字母或數字。`);
    if (!site.name || site.name.length > 30) errors.push(`${place}的廠名不能空白，最多 30 字。`);
    if (/[\\/:*?"<>|]/.test(site.name)) errors.push(`${place}的廠名不能有 \\ / : * ? " < > |，因為會用在檔名。`);
    if (codes.has(site.code)) errors.push(`廠區代碼「${site.code}」重複。`);
    if (names.has(site.name)) warnings.push(`廠名「${site.name}」重複。`);
    codes.add(site.code);
    names.add(site.name);
  });
  usedCodes.filter(code => !codes.has(code)).forEach(code =>
    errors.push(`代碼「${code}」已經在使用，不能刪除或修改。要停用請保留這一列，把「是否開放」取消勾選。`));

  const closed = sites.filter(site => !site.open).map(site => site.name);
  if (closed.length > 0) warnings.push(`沒有開放填寫的廠區：${closed.join('、')}`);
  return { errors: errors, warnings: warnings };
}

/** 已經有回覆檔案或回覆的代碼 */
function usedSiteCodes_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const codes = new Set();
  [[SHEET_NAMES.FILES, 1], [SHEET_NAMES.SUBMISSIONS, 3]].forEach(([name, column]) => {
    const sheet = ss.getSheetByName(name);
    if (!sheet || sheet.getLastRow() < 2) return;
    sheet.getRange(2, column, sheet.getLastRow() - 1, 1).getValues().forEach(([code]) => { if (code !== '') codes.add(String(code).trim()); });
  });
  return Array.from(codes);
}

function siteFormUrl_(code) {
  return `${SITE_URL}/?site=${code}`;
}

/** 把各廠的表單連結寫回「廠區設定」；連結不同才寫 */
function writeSiteLinks_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SITES);
  readSites().forEach(site => {
    const cell = sheet.getRange(site.row, 4);
    if (cell.getValue() !== siteFormUrl_(site.code)) cell.setValue(siteFormUrl_(site.code));
  });
}

/** 「廠區設定」的 QR code 欄；舊的工作表沒有這一欄時，接在最右邊 */
function qrColumn_(sheet) {
  const title = SHEET_HEADERS.SITES[SHEET_HEADERS.SITES.length - 1];
  const width = Math.max(sheet.getLastColumn(), SHEET_HEADERS.SITES.length - 1);
  const found = sheet.getRange(1, 1, 1, width).getValues()[0].findIndex(text => String(text).trim() === title);
  if (found >= 0) return found + 1;
  _ensureSize(sheet, 1, width + 1);
  _styleHeader(sheet.getRange(1, width + 1).setValue(title));
  return width + 1;
}

/**
 * 準備各廠的資料夾和 QR code：圖片檔存進該廠資料夾，並顯示在「廠區設定」。
 * 已經有的不會重做；onlyMissing＝只處理表格裡還缺少的廠（發佈後使用）。回傳還沒處理完的廠數
 */
function prepareSites_(onlyMissing) {
  const deadline = Date.now() + 3.5 * 60 * 1000;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SITES);
  const column = qrColumn_(sheet);
  let left = 0;
  readSites().forEach(site => {
    const cell = sheet.getRange(site.row, column);
    if (onlyMissing && cell.getValue() !== '' && sheet.getRange(site.row, 5).getValue() !== '') return;
    if (Date.now() > deadline) { left++; return; }

    const folder = getSiteFolder_(site);
    const mark = { kind: 'qr', site: site.code };
    if (!driveFind_(mark)) driveUpload_({ name: `${site.name}${site.code}_QRcode.png`, parents: [folder.id] }, mark, fetchQr_(site.code));
    if (cell.getValue() === '') {
      cell.setValue(SpreadsheetApp.newCellImage().setSourceUrl(qrUrl_(site.code)).setAltTextTitle(`${site.name}表單 QR code`).setAltTextDescription(siteFormUrl_(site.code)).build());
      sheet.setRowHeight(site.row, 120);
      sheet.setColumnWidth(column, 130);
    }
  });
  return left;
}

function qrUrl_(code) {
  return `${SITE_URL}/api/qr?site=${code}`;
}

/** QR code 圖片（PNG） */
function fetchQr_(code) {
  const response = UrlFetchApp.fetch(qrUrl_(code), { muteHttpExceptions: true });
  const blob = response.getBlob();
  if (response.getResponseCode() !== 200 || blob.getContentType() !== 'image/png') throw new Error(`讀不到 QR code（回應 ${response.getResponseCode()}）。`);
  return blob;
}
