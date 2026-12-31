/**
 * 風險危害告知系統（多廠版）- 各廠回覆檔案
 * 「回覆紀錄」的每一筆，依廠區和年度（送出時間，台灣時間）寫到各廠自己的檔案，檔案不存在時自動建立：
 *
 *   危害告知回復資料／新店廠XD／新店廠XDSafty回覆_2026
 *
 * 辨識檔案不靠檔名：
 *   1.「回覆檔案」工作表登記檔案 ID。
 *   2. 建立時在 Google 雲端硬碟的檔案屬性註記系統、廠區代碼、年度和主試算表（改名、搬移都不會變）。
 * 權限只用 drive.file：程式只能存取自己建立的檔案，看不到雲端硬碟的其他檔案。
 */

const REPLY_FOLDER_NAME = '危害告知回復資料';
const DRIVE_FILES_URL = 'https://www.googleapis.com/drive/v3/files';
const DRIVE_UPLOAD_URL = 'https://www.googleapis.com/upload/drive/v3/files';
const MIME = { FOLDER: 'application/vnd.google-apps.folder', SHEET: 'application/vnd.google-apps.spreadsheet', DOC: 'application/vnd.google-apps.document', SLIDES: 'application/vnd.google-apps.presentation' };
const TIME_TITLE = '系統時間 (Timestamp)';
const ID_TITLE = '紀錄編號';
const DISTRIBUTE_BATCH = 500;

function taipeiYear_(date) {
  return Utilities.formatDate(date, 'Asia/Taipei', 'yyyy');
}

/**
 * 分流：把「回覆紀錄」還沒分流的回覆寫到各廠檔案，寫好才標記年度。
 * 各廠檔案以紀錄編號排除重複，中途失敗可以直接重跑。
 * 回傳 { count, problems, unfinished }
 */
function distributeReplies_(deadline) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SUBMISSIONS);
  const result = { count: 0, problems: [], unfinished: false };
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return result;

  const data = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();
  const sites = new Map(readSites().map(site => [site.code, site]));
  const groups = new Map(); // 「代碼 年度」-> { site, year, rows }
  const unknown = {};
  const badTime = [];
  data.forEach((row, index) => {
    if (index === 0 || String(row[1]).trim() === '' || String(row[4]).trim() !== '') return;
    const code = String(row[2]).trim();
    const site = sites.get(code);
    if (!site) { unknown[code] = (unknown[code] || 0) + 1; return; }
    if (!_isDate(row[0])) { badTime.push(index + 1); return; }
    const year = taipeiYear_(row[0]);
    const key = `${code} ${year}`;
    if (!groups.has(key)) groups.set(key, { site: site, year: year, rows: [] });
    groups.get(key).rows.push({ number: index + 1, values: row });
  });
  Object.keys(unknown).forEach(code => result.problems.push(`${unknown[code]} 筆回覆的廠區代碼「${code}」不在「${SHEET_NAMES.SITES}」，沒有分流。`));
  if (badTime.length > 0) result.problems.push(`「${SHEET_NAMES.SUBMISSIONS}」第 ${badTime.slice(0, 5).join('、')} 列的時間不是日期，沒有分流。`);

  // 各廠檔案的欄位：全部題目，再加上填寫語言
  const questions = readQuestions_().concat({ id: 'lang', label: '填寫語言 (lang)' });
  const columns = _answerColumns(data[0]); // 欄位 ID -> 在「回覆紀錄」的位置
  for (const group of groups.values()) {
    try {
      const target = _replySheet(getReplyFile_(group.site, group.year));
      for (let i = 0; i < group.rows.length; i += DISTRIBUTE_BATCH) {
        if (Date.now() > deadline) { result.unfinished = true; return result; }
        const batch = group.rows.slice(i, i + DISTRIBUTE_BATCH);
        _appendToReplyFile(target, batch.map(r => r.values), columns, questions, data);
        SpreadsheetApp.flush(); // 確定各廠檔案寫好，才在主試算表標記
        _markRows(sheet, batch.map(r => r.number), group.year);
        result.count += batch.length;
      }
    } catch (error) {
      result.problems.push(`${group.site.name} ${group.year} 年：${error.message}`);
    }
  }
  return result;
}

/** 在「已分流年度」欄標記；連續的列一次寫入 */
function _markRows(sheet, rowNumbers, year) {
  _runs(rowNumbers).forEach(([start, length]) =>
    sheet.getRange(start, 5, length, 1).setValues(Array.from({ length: length }, () => [Number(year)])));
}

/** 把由小到大的列號分成連續的區段：[[起點, 長度], ...] */
function _runs(numbers) {
  const runs = [];
  numbers.forEach(n => {
    const last = runs[runs.length - 1];
    if (last && last[0] + last[1] === n) last[1]++;
    else runs.push([n, 1]);
  });
  return runs;
}

/** 各廠檔案裡放回覆的工作表：標題有「紀錄編號」註解的那一張；全新的檔案用唯一的空白工作表 */
function _replySheet(book) {
  const sheets = book.getSheets();
  const found = sheets.find(sheet => sheet.getLastColumn() > 0 && sheet.getRange(1, 1, 1, sheet.getLastColumn()).getNotes()[0].includes(_columnNote('id')));
  if (found) return found;
  if (sheets.length === 1 && sheets[0].getLastRow() === 0) return sheets[0];
  throw new Error(`回覆檔案的標題註解被刪除了，找不到「${ID_TITLE}」欄。請用版本記錄還原這個檔案。`);
}

/** 各廠檔案已有的紀錄編號 */
function _replyFileIds(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return new Set();
  const column = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getNotes()[0].indexOf(_columnNote('id')) + 1;
  return new Set(lastRow < 2 ? [] : sheet.getRange(2, column, lastRow - 1, 1).getValues().map(([id]) => String(id).trim()));
}

/** 欄位用標題儲存格的註解辨識，標題文字可以改 */
function _columnNote(id) {
  return `欄位 ID：${id}（請勿刪除這個註解）`;
}

/** 寫入一批回覆到各廠檔案：時間、各題答案、紀錄編號；新增的欄位插在紀錄編號前面，並從「回覆紀錄」（allRows）補上以前的內容 */
function _appendToReplyFile(sheet, rows, sourceColumns, questions, allRows) {
  if (sheet.getLastRow() === 0) {
    const ids = ['time', ...questions.map(q => q.id), 'id'];
    const titles = [TIME_TITLE, ...questions.map(q => q.label), ID_TITLE];
    _ensureSize(sheet, 1, ids.length);
    const header = sheet.getRange(1, 1, 1, ids.length);
    header.setValues([titles]).setNotes([ids.map(_columnNote)]);
    _styleHeader(header);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, ids.length);
  }

  questions.forEach(q => {
    const ids = _replyColumns(sheet);
    if (ids.includes(q.id)) return;
    const position = ids.indexOf('id') + 1;
    sheet.insertColumnBefore(position);
    _styleHeader(sheet.getRange(1, position).setValue(q.label).setNote(_columnNote(q.id)));
    if (sheet.getLastRow() < 2 || !sourceColumns.has(q.id)) return;
    const known = new Map(allRows.map(row => [String(row[1]).trim(), row[sourceColumns.get(q.id)]]));
    const savedIds = sheet.getRange(2, position + 1, sheet.getLastRow() - 1, 1).getValues();
    sheet.getRange(2, position, savedIds.length, 1).setValues(savedIds.map(([id]) => [_asText(known.get(String(id).trim()))]));
  });

  const existing = _replyFileIds(sheet);
  const newRows = rows.filter(row => !existing.has(String(row[1]).trim()));
  if (newRows.length === 0) return;

  const columns = _replyColumns(sheet);
  const values = newRows.map(row => columns.map(id => {
    if (id === 'time') return row[0];
    if (id === 'id') return _asText(row[1]);
    return id && sourceColumns.has(id) ? _asText(row[sourceColumns.get(id)]) : '';
  }));
  const start = sheet.getLastRow() + 1;
  _ensureSize(sheet, start + values.length - 1, values[0].length);
  sheet.getRange(start, 1, values.length, values[0].length).setValues(values);
  sheet.getRange(start, 1, values.length, 1).setNumberFormat(TIME_FORMAT);
}

/** 標題註解 -> 欄位 ID；沒有註解的欄是空字串 */
function _replyColumns(sheet) {
  return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getNotes()[0].map(note => (/^欄位 ID：(\w+)/.exec(note) || ['', ''])[1]);
}

// ---------------------------------------------------------------- 檔案與資料夾

/** 找到或建立某廠某年度的回覆檔案 */
function getReplyFile_(site, year) {
  const list = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.FILES);
  const known = list.getDataRange().getValues().slice(1).find(row => String(row[0]).trim() === site.code && String(row[2]).trim() === String(year));
  let fileId = known && String(known[5]).trim();

  if (fileId) {
    const file = driveFile_(fileId);
    if (!file || file.trashed) {
      // 不自動重建：以前的回覆可能只在那個檔案裡
      throw new Error(`回覆檔案「${known[3]}」已被刪除或無法開啟。請先到雲端硬碟的垃圾桶還原；確定不要了，再刪除「${SHEET_NAMES.FILES}」的那一列。`);
    }
    const mark = file.appProperties || {};
    if (mark.site !== site.code || mark.year !== String(year)) throw new Error(`「${SHEET_NAMES.FILES}」登記的檔案 ID 和「${site.name} ${year}」的註記不符，請檢查那一列。`);
    return SpreadsheetApp.openById(fileId);
  }

  // 登記表沒有時，先用檔案註記找一次（例如上次建立後沒有登記成功）
  const mark = { kind: 'replies', site: site.code, year: String(year) };
  let file = driveFind_(mark);
  if (!file) {
    const folder = getSiteFolder_(site);
    file = driveCreate_({
      name: `${site.name}${site.code}Safty回覆_${year}`, mimeType: MIME.SHEET, parents: [folder.id],
      description: `風險危害告知表單的回覆。廠區代碼：${site.code}；年度：${year}。由主試算表自動寫入，請勿刪除，也不要修改標題的註解。`
    }, mark);
  }
  fileId = file.id;
  const book = SpreadsheetApp.openById(fileId);
  if (book.getSpreadsheetTimeZone() !== 'Asia/Taipei') book.setSpreadsheetTimeZone('Asia/Taipei');
  list.appendRow([site.code, site.name, Number(year), file.name, `https://docs.google.com/spreadsheets/d/${fileId}/edit`, fileId, new Date()]);
  return book;
}

/** 找到或建立某廠的資料夾，並把連結寫回「廠區設定」 */
function getSiteFolder_(site) {
  const folder = driveFind_({ kind: 'folder', site: site.code }) ||
    driveCreate_({ name: `${site.name}${site.code}`, mimeType: MIME.FOLDER, parents: [getReplyRoot_().id] }, { kind: 'folder', site: site.code });
  const cell = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SITES).getRange(site.row, 5);
  const url = `https://drive.google.com/drive/folders/${folder.id}`;
  if (cell.getValue() !== url) cell.setValue(url);
  return folder;
}

function getReplyRoot_() {
  return driveFind_({ kind: 'root' }) || driveCreate_({ name: REPLY_FOLDER_NAME, mimeType: MIME.FOLDER }, { kind: 'root' });
}

/** 註記一律加上系統名稱和主試算表 ID，複製出來的另一份主試算表才不會用到同一批檔案 */
function driveMark_(mark) {
  return Object.assign({ app: 'tahosafety', main: SpreadsheetApp.getActiveSpreadsheet().getId() }, mark);
}

function driveFind_(mark) {
  return driveList_(mark)[0] || null;
}

/** 符合註記的檔案，先建立的在前面；不含垃圾桶 */
function driveList_(mark) {
  const all = driveMark_(mark);
  const query = Object.keys(all).map(key => `appProperties has { key='${key}' and value='${all[key]}' }`).concat('trashed = false').join(' and ');
  return driveApi_('get', `?q=${encodeURIComponent(query)}&orderBy=createdTime&pageSize=1000&fields=${encodeURIComponent('files(id,name,parents,appProperties)')}`).files || [];
}

function driveCreate_(file, mark) {
  return driveApi_('post', '?fields=id,name', Object.assign({ appProperties: driveMark_(mark) }, file));
}

/** 上傳一個檔案（內容和名稱、註記一次送出，不會留下空白檔案）；有 id 時更新原本的檔案，連結不變 */
function driveUpload_(file, mark, blob, id) {
  const boundary = 'tahosafety-upload';
  const info = JSON.stringify(Object.assign({ appProperties: driveMark_(mark) }, file));
  const bytes = text => Utilities.newBlob(text).getBytes();
  const payload = bytes(`--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${info}\r\n--${boundary}\r\nContent-Type: ${blob.getContentType()}\r\n\r\n`)
    .concat(blob.getBytes(), bytes(`\r\n--${boundary}--`));
  return driveRead_(UrlFetchApp.fetch(`${DRIVE_UPLOAD_URL}${id ? `/${id}` : ''}?uploadType=multipart&fields=id,name`, {
    method: id ? 'patch' : 'post', muteHttpExceptions: true, contentType: `multipart/related; boundary=${boundary}`, payload: payload,
    headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` }
  }));
}

/** 把 Google 文件或簡報匯出成其他格式 */
function driveExport_(id, type) {
  const response = UrlFetchApp.fetch(`${DRIVE_FILES_URL}/${id}/export?mimeType=${encodeURIComponent(type)}`, { muteHttpExceptions: true, headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` } });
  if (response.getResponseCode() !== 200) driveRead_(response); // 說明原因並停止
  return response.getBlob().setContentType(type);
}

/** 檔案的註記與是否在垃圾桶；找不到時回傳 null */
function driveFile_(id) {
  return driveApi_('get', `/${encodeURIComponent(id)}?fields=id,name,trashed,appProperties`);
}

function driveApi_(method, path, body) {
  const options = { method: method, muteHttpExceptions: true, contentType: 'application/json', headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` } };
  if (body) options.payload = JSON.stringify(body);
  const response = UrlFetchApp.fetch(DRIVE_FILES_URL + path, options);
  if (response.getResponseCode() === 404 && method === 'get') return null;
  return driveRead_(response);
}

/** 讀取雲端硬碟的回應，錯誤時說明怎麼處理 */
function driveRead_(response) {
  const code = response.getResponseCode();
  if (code >= 200 && code < 300) return JSON.parse(response.getContentText() || '{}');
  let message = response.getContentText();
  try { message = JSON.parse(message).error.message; } catch (error) { /* 用原文 */ }
  if (/has not been used in project|is disabled/i.test(message)) throw new Error('Google Cloud 專案還沒有啟用 Google Drive API，請看 GAS/README.md「第一次設定」。');
  if (code === 403 && /scope|insufficient/i.test(message)) throw new Error('缺少雲端硬碟權限：請確認 appsscript.json 的 oauthScopes 有 drive.file，再重新授權。');
  throw new Error(`Google 雲端硬碟回應 ${code}：${String(message).slice(0, 200)}`);
}

// ---------------------------------------------------------------- 清理主試算表的「回覆紀錄」

/** 可以清理的回覆：今年以前，依年度與廠區計算筆數 */
function listCleanable_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SUBMISSIONS);
  const thisYear = Number(taipeiYear_(new Date()));
  const rows = [];
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues().forEach((row, index) => {
      if (!_isDate(row[0]) || String(row[1]).trim() === '') return;
      const year = Number(taipeiYear_(row[0]));
      if (year < thisYear) rows.push({ number: index + 2, id: String(row[1]).trim(), code: String(row[2]).trim(), year: year });
    });
  }
  return rows;
}

/**
 * 清理前核對：逐筆確認各廠檔案裡真的有這個編號。回傳問題清單，空的才可以刪除
 */
function checkCleanable_(rows) {
  const sites = new Map(readSites().map(site => [site.code, site]));
  const list = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.FILES).getDataRange().getValues().slice(1);
  const groups = new Map();
  rows.forEach(row => {
    const key = `${row.code} ${row.year}`;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(row);
  });

  const problems = [];
  groups.forEach(group => {
    const { code, year } = group[0];
    const site = sites.get(code);
    const label = `${site ? site.name : code} ${year} 年`;
    if (!site || !list.some(r => String(r[0]).trim() === code && Number(r[2]) === year)) {
      problems.push(`${label}：還沒有回覆檔案，${group.length} 筆都還沒分流。`);
      return;
    }
    try {
      const saved = _replyFileIds(_replySheet(getReplyFile_(site, year)));
      const lacking = group.filter(row => !saved.has(row.id));
      if (lacking.length > 0) problems.push(`${label}：有 ${lacking.length} 筆不在回覆檔案裡，例如 ${lacking[0].id}。`);
    } catch (error) {
      problems.push(`${label}：${error.message}`);
    }
  });
  return problems;
}

/** 刪除核對過的列，由下往上；時間不夠時停下來，回傳已刪除的筆數 */
function deleteRows_(rows, deadline) {
  return removeRows_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SUBMISSIONS), rows, deadline);
}

function removeRows_(sheet, rows, deadline) {
  let count = 0;
  for (const [start, length] of _runs(rows.map(row => row.number)).reverse()) {
    if (deadline && Date.now() > deadline) break;
    if (sheet.getMaxRows() - length < 2) sheet.insertRowsAfter(sheet.getMaxRows(), 100); // 凍結列以外至少要留一列
    sheet.deleteRows(start, length);
    count += length;
  }
  return count;
}
