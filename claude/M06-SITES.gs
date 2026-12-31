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
    errors.push(`代碼「${code}」已經在使用，不能刪除或修改。要停用請保留這一列，把「是否開放」取消勾選；要刪除整個廠，請保留這一列並勾選「${DELETE_TITLE}」，再執行「系統管理 → 刪除勾選的廠」。`));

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
 * 準備各廠的資料夾、QR code、海報和使用說明，圖片同時顯示在「廠區設定」。
 * 已經有的不會重做，只有海報會在廠名改了之後更新；onlyMissing＝都齊全的廠直接略過（發佈後使用）。
 * 時間不夠時停下來，回傳還沒處理完的廠數
 */
function prepareSites_(onlyMissing) {
  const deadline = Date.now() + 3.5 * 60 * 1000;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SITES);
  const column = qrColumn_(sheet);
  const bySite = kind => new Map(driveList_({ kind: kind }).reverse().map(file => [file.appProperties.site, file]));
  const saved = { qr: bySite('qr'), poster: bySite('poster'), guide: bySite('guide') };
  const english = new Map(buildFormContent().payload.sites.map(site => [site.code, site.names.en || '']));
  let posterTemplate = null;
  let guideTemplate = null;
  let left = 0;

  readSites().forEach(site => {
    const cell = sheet.getRange(site.row, column);
    const name = english.get(site.code) || '';
    const poster = saved.poster.get(site.code);
    const needs = {
      cell: cell.getValue() === '',
      qr: !saved.qr.has(site.code),
      poster: !poster || poster.appProperties.stamp !== posterStamp_(site, name),
      guide: !saved.guide.has(site.code)
    };
    if (onlyMissing && !Object.values(needs).includes(true) && sheet.getRange(site.row, 5).getValue() !== '') return;
    if (Date.now() > deadline) { left++; return; }

    const folder = getSiteFolder_(site);
    if (needs.cell) {
      cell.setValue(SpreadsheetApp.newCellImage().setSourceUrl(qrUrl_(site.code)).setAltTextTitle(`${site.name}表單 QR code`).setAltTextDescription(siteFormUrl_(site.code)).build());
      sheet.setRowHeight(site.row, 120);
      sheet.setColumnWidth(column, 130);
    }
    const qr = needs.qr || needs.poster ? fetchQr_(site.code) : null;
    if (needs.qr) driveUpload_({ name: `${site.name}${site.code}_QRcode.png`, parents: [folder.id] }, { kind: 'qr', site: site.code }, qr);
    if (needs.poster) {
      posterTemplate = posterTemplate || fetchTemplate_('poster.pptx', OFFICE_MIME.PPTX);
      savePoster_(site, name, folder, poster, qr, posterTemplate);
    }
    if (needs.guide) {
      guideTemplate = guideTemplate || readGuideTemplate_();
      saveGuide_(site, folder, guideTemplate);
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

// ---------------------------------------------------------------- 刪除整個廠

const DELETE_PASSWORD_PROPERTY = 'SITE_DELETE_PASSWORD'; // 指令碼屬性，密碼不要寫進程式（repo 是公開的）
const KV_SETTLE_MS = 70 * 1000; // Cloudflare KV 更新到各地最多約 1 分鐘

/** 「刪除（勾選）」欄的位置；還沒有這一欄時回傳 0 */
function deleteColumn_(sheet) {
  return sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0].findIndex(text => String(text).trim() === DELETE_TITLE) + 1;
}

/** 「廠區設定」加上刪除勾選欄（K 欄；K 欄已有內容時放在最右邊）。已經有就不動，有新增時回傳 true */
function addDeleteColumn_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SITES);
  if (!sheet || deleteColumn_(sheet) > 0) return false;
  _ensureSize(sheet, 2, DELETE_COLUMN);
  const isFree = sheet.getRange(1, DELETE_COLUMN, sheet.getMaxRows(), 1).getValues().every(([value]) => value === '');
  const column = isFree ? DELETE_COLUMN : sheet.getLastColumn() + 1;
  _ensureSize(sheet, 2, column);
  _styleHeader(sheet.getRange(1, column).setValue(DELETE_TITLE)).setBackground('#b91c1c');
  sheet.getRange(2, column, sheet.getMaxRows() - 1, 1).insertCheckboxes();
  return true;
}

/** 勾選刪除的廠；代碼有問題時停止，避免刪錯 */
function checkedSites_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SITES);
  const column = deleteColumn_(sheet);
  if (column === 0) return [];
  const marks = sheet.getRange(1, column, sheet.getLastRow(), 1).getValues();
  const all = readSites();
  const chosen = all.filter(site => marks[site.row - 1][0] === true);
  chosen.forEach(site => {
    if (!SITE_CODE_PATTERN.test(site.code)) throw new Error(`第 ${site.row} 列的代碼「${site.code}」不正確，無法判斷要刪除哪一廠。`);
    if (all.filter(other => other.code === site.code).length > 1) throw new Error(`代碼「${site.code}」重複出現，無法判斷要刪除哪一列。請先修正。`);
  });
  return chosen;
}

/** 一廠目前有哪些資料，給確認視窗使用 */
function siteUsage_(site) {
  const rows = submissionRows_(site.code);
  return {
    replies: rows.length,
    waiting: rows.filter(row => row.isWaiting).length,
    files: driveList_({ site: site.code }).filter(file => file.appProperties.kind === 'replies').map(file => file.name)
  };
}

/** 「回覆紀錄」裡某廠的列：[{ number, isWaiting }]，isWaiting＝還沒分流到該廠檔案 */
function submissionRows_(code) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SUBMISSIONS);
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 3, sheet.getLastRow() - 1, 3).getValues()
    .map(([code, , year], index) => ({ code: String(code).trim(), number: index + 2, isWaiting: year === '' }))
    .filter(row => row.code === code);
}

/**
 * 刪除勾選的廠；確認過後才呼叫，expected 是確認時看到的內容。
 * 順序：先停止線上填寫，等各地生效並收完最後的回覆，再刪除資料，最後才清空「廠區設定」那一列。
 * 中途失敗時勾選還在，直接再執行一次就會接著做。
 * 回傳 { done: [{ name, code, replies }], left: 還沒處理的廠數 }
 */
function deleteSites_(expected) {
  const deadline = Date.now() + 4.5 * 60 * 1000;
  const sites = checkedSites_();
  if (siteKey_(sites) !== siteKey_(expected)) throw new Error('確認期間勾選的廠有變動，沒有刪除任何資料。請重新操作一次。');

  const codes = sites.map(site => site.code);
  if (removeLiveSites_(codes)) {
    Utilities.sleep(KV_SETTLE_MS);
    importSubmissions_(Date.now() + 60 * 1000); // 等待期間送出的回覆一起處理，不會留在雲端
  }

  const done = [];
  for (const site of sites) {
    if (Date.now() > deadline) break;
    releaseDriveFiles_(site.code);
    const rows = submissionRows_(site.code);
    if (deleteRows_(rows, deadline) < rows.length) break;
    const list = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.FILES);
    const files = list.getDataRange().getValues().map((row, index) => ({ code: String(row[0]).trim(), number: index + 1 })).filter(row => row.number > 1 && row.code === site.code);
    removeRows_(list, files);
    clearSiteRow_(site.row);
    done.push({ name: site.name, code: site.code, replies: rows.length });
  }
  SpreadsheetApp.flush();
  return { done: done, left: sites.length - done.length };
}

function siteKey_(sites) {
  return JSON.stringify(sites.map(site => [site.row, site.code, site.name]));
}

/** 從線上移除廠區，題目和其他廠不變；線上原本就沒有這些廠時回傳 false */
function removeLiveSites_(codes) {
  const live = fetchLiveForm();
  const sites = live.sites.filter(site => !codes.includes(site.code));
  if (sites.length === live.sites.length) return false;
  publishForm({ version: live.version, config: live.config, schema: live.schema, i18n: live.i18n, sites: sites });
  return true;
}

/**
 * 把一廠的資料夾和檔案移到垃圾桶，並取消註記：代碼可以重新使用，之後從垃圾桶還原也不會被當成新廠的檔案。
 * 資料夾最後處理，中途失敗再執行時仍找得到剩下的檔案
 */
function releaseDriveFiles_(code) {
  const files = driveList_({ site: code });
  const folders = files.filter(file => file.appProperties.kind === 'folder');
  const isInside = file => (file.parents || []).some(id => folders.some(folder => folder.id === id));
  files.filter(file => !folders.includes(file)).concat(folders).forEach(file => {
    const change = { appProperties: { kind: 'deleted', site: null, deletedSite: code } };
    if (!isInside(file)) change.trashed = true; // 資料夾裡的檔案跟著資料夾一起進垃圾桶，還原時也會一起回來
    driveApi_('patch', `/${file.id}?fields=id`, change);
  });
}

/** 清空「廠區設定」的一列，可以直接填入新的廠 */
function clearSiteRow_(row) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SITES);
  sheet.getRange(row, 1, 1, sheet.getLastColumn()).clearContent();
  sheet.getRange(row, 3).setValue(false);
  sheet.getRange(row, deleteColumn_(sheet)).setValue(false);
  sheet.setRowHeight(row, 21);
}
