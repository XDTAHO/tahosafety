/**
 * 風險危害告知系統（多廠版）- SYNC 同步邏輯
 * 題目：試算表 → Cloudflare（線上表單）；回覆：Firestore → 主試算表「回覆紀錄」→ 各廠回覆檔案
 */

// 發佈金鑰放在「專案設定 → 指令碼屬性」，名稱如下，值和 Cloudflare 的 CF_API_KEY 相同。請勿把金鑰寫進程式（repo 是公開的）。
const PUBLISH_KEY_PROPERTY = 'CF_API_KEY';

// 匯入回覆：每批筆數，以及安全時間（GAS 上限 6 分鐘；沒處理完的留在雲端，下次再匯入）
const SUBMISSION_COLLECTION = 'submissions_multi'; // 和 functions/api/submit.js 相同
const IMPORT_BATCH_SIZE = 200;
const IMPORT_MAX_MS = 2.5 * 60 * 1000;
const RUN_MAX_MS = 4.5 * 60 * 1000;

// 線上表單的網址（換網址時，functions/api/form.js 的 PRODUCTION_HOST 要一起改）
const SITE_URL = 'https://tahosafety.pages.dev';
const WORKER_URL = `${SITE_URL}/api/form`;

// 「設定」工作表只有這幾項會公開到線上表單，其他列不會發佈
const PUBLIC_CONFIG_KEYS = ['FORM_TITLE', 'FORM_SUBTITLE', 'SUCCESS_MSG', 'IS_ACTIVE'];
const QUESTION_TYPES = ['text', 'email', 'date', 'radio', 'checkbox'];
const MAX_QUESTIONS = 35;

// 系統使用的欄位，不能當作題目的欄位 ID
const RESERVED_IDS = ['createdAt', 'site', 'lang', 'form_version', 'time', 'id'];

// 每次發佈的完整內容都留在這個工作表，日後可以查某一筆回覆當時看到的題目與翻譯
const PUBLISH_LOG_SHEET = '發佈紀錄';

/**
 * 讀取試算表，產生要發佈的內容（只讀取，不發佈）
 * 回傳 { payload, missing }；missing：語言名稱 -> 沒有翻譯的文字
 */
function buildFormContent() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. 設定：只取公開的項目
  const config = {};
  const configRows = ss.getSheetByName(SHEET_NAMES.CONFIG).getDataRange().getValues();
  PUBLIC_CONFIG_KEYS.forEach(key => {
    const row = configRows.find(r => String(r[0]).trim() === key);
    if (row) config[key] = typeof row[1] === 'string' ? row[1].trim() : row[1];
  });

  // 2. 題目
  const questions = readQuestions_();

  // 3. 多語翻譯：第 2 列是語言代碼、第 3 列是語言名稱、第 4 列起是 A 欄原文與各語言翻譯
  const i18n = { supported_languages: [] };
  const missing = {};
  const uiTexts = getUiTexts();
  const sites = readSites().map(site => ({ code: site.code, name: site.name, open: site.open, names: {} }));
  const siteNames = new Set(sites.map(site => site.name));
  const usedTexts = new Set([...Object.keys(uiTexts), config.FORM_TITLE, config.FORM_SUBTITLE, config.SUCCESS_MSG, ...siteNames].filter(Boolean).map(String));
  questions.forEach(q => [q.label, ...q.options.split('|').map(o => o.trim())].filter(Boolean).forEach(text => usedTexts.add(text)));

  const i18nSheet = ss.getSheetByName(SHEET_NAMES.I18N);
  const table = i18nSheet && i18nSheet.getLastRow() >= 3 ? i18nSheet.getDataRange().getValues() : [];
  for (let c = 1; table.length > 0 && c < table[1].length; c++) {
    const code = String(table[1][c]).trim();
    if (!code) continue;
    const label = String(table[2][c]).trim() || code;
    const dict = {};
    const translated = new Set();
    for (let r = 3; r < table.length; r++) {
      const original = String(table[r][0]).trim();
      const text = String(table[r][c]).trim();
      if (!original) continue;
      const isDone = text && text !== 'TIMEOUT'; // TIMEOUT 是翻譯中斷的記號，不能發佈出去
      if (isDone) translated.add(original);
      // 廠名的翻譯跟著各廠，訪客的網頁才不會收到其他廠的名稱
      if (siteNames.has(original)) sites.filter(site => isDone && site.name === original).forEach(site => { site.names[code] = text; });
      else dict[original] = isDone ? text : original;
    }
    i18n.supported_languages.push({ code: code, label: label });
    i18n[`dict_${code}`] = JSON.stringify(dict);
    if (code !== 'zh-TW') {
      const lacking = Array.from(usedTexts).filter(text => !translated.has(text) && !(uiTexts[text] && uiTexts[text][code]));
      if (lacking.length > 0) missing[label] = lacking;
    }
  }

  return { payload: { config: config, schema: { questions: questions }, i18n: i18n, sites: sites }, missing: missing };
}

/** 「題目及選項」的全部題目 */
function readQuestions_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SCHEMA).getDataRange().getValues().slice(1)
    .filter(row => String(row[0]).trim())
    .map(row => ({
      id: String(row[0]).trim(),
      label: String(row[1]).trim(),
      type: String(row[2]).trim(),
      required: row[3],
      options: String(row[4] === undefined ? '' : row[4]).trim()
    }));
}

/**
 * 發佈前檢查；live＝目前線上的內容（讀不到時是 null）
 * errors：必須修正才能發佈；warnings：提醒，可以自行決定
 */
function checkFormContent(content, live) {
  const errors = [];
  const warnings = [];
  const { config, schema: { questions } } = content.payload;

  if (!config.FORM_TITLE) errors.push('「設定」沒有 FORM_TITLE（表單標題）。');
  if (questions.length === 0) errors.push('「題目及選項」沒有任何題目。');
  if (questions.length > MAX_QUESTIONS) errors.push(`題目有 ${questions.length} 題，最多 ${MAX_QUESTIONS} 題。`);

  const seen = new Set();
  questions.forEach(q => {
    const name = `題目「${q.label || q.id}」`;
    if (!/^[A-Za-z][A-Za-z0-9_]*$/.test(q.id) || RESERVED_IDS.includes(q.id)) errors.push(`${name}的欄位 ID「${q.id}」不能使用。請用英文字母開頭，只含英文、數字和底線。`);
    if (seen.has(q.id)) errors.push(`欄位 ID「${q.id}」重複，答案會互相覆蓋。`);
    seen.add(q.id);
    if (!q.label) errors.push(`欄位 ID「${q.id}」沒有題目文字。`);
    if (!QUESTION_TYPES.includes(q.type)) errors.push(`${name}的類型「${q.type}」不正確，可用：${QUESTION_TYPES.join('、')}。`);
    if (['radio', 'checkbox'].includes(q.type) && !q.options.split('|').some(o => o.trim())) errors.push(`${name}沒有選項。`);
    if (q.type === 'text' && /電子郵件|電子信箱|e-?mail/i.test(q.label)) warnings.push(`${name}的類型是 text，不會檢查格式。改成 email 就會檢查。`);
  });

  const lacking = Object.keys(content.missing);
  if (lacking.length > 0) {
    const counts = lacking.map(label => `${label} ${content.missing[label].length} 段`).join('、');
    warnings.push(`有文字沒有翻譯，會顯示中文（${counts}），例如「${content.missing[lacking[0]][0].slice(0, 20)}」。請先執行選單 1「更新翻譯」。`);
  }

  const usedCodes = new Set([...usedSiteCodes_(), ...((live && live.sites) || []).map(site => site.code)]);
  const siteCheck = checkSites(readSites(), Array.from(usedCodes));
  errors.push(...siteCheck.errors);
  warnings.push(...siteCheck.warnings);

  if (!live) {
    warnings.push('線上還沒有內容，或目前讀不到，無法比對差異。第一次發佈時是正常的。');
  } else {
    ((live.schema && live.schema.questions) || []).forEach(old => {
      const now = questions.find(q => q.id === String(old.id).trim());
      const oldLabel = String(old.label).trim();
      if (!now) warnings.push(`線上的題目「${oldLabel}」會被移除。`);
      else if (now.label !== oldLabel) warnings.push(`欄位 ID「${now.id}」的題目由「${oldLabel}」改成「${now.label}」。只是修改文字沒關係；如果改問別的事，請換新的欄位 ID，新舊答案才不會混在同一欄。`);
    });
  }
  if (!isFormOpen_(config)) warnings.push('「設定」的 IS_ACTIVE 是關閉，發佈後訪客不能填寫。');

  return { errors: errors, warnings: warnings };
}

function isFormOpen_(config) {
  return !(config.IS_ACTIVE === false || String(config.IS_ACTIVE).toUpperCase() === 'FALSE');
}

/** 目前線上的完整內容（需要發佈金鑰）；讀不到時丟出錯誤 */
function fetchLiveForm() {
  const response = UrlFetchApp.fetch(WORKER_URL, { headers: { 'Authorization': `Bearer ${publishKey_()}` }, muteHttpExceptions: true });
  const code = response.getResponseCode();
  if (code === 401) throw new Error(KEY_MISMATCH);
  if (code === 503) throw new Error('線上還沒有表單內容，請先執行選單 2 發佈。');
  if (code !== 200) throw new Error(`讀不到線上表單（回應 ${code}）。`);
  return JSON.parse(response.getContentText());
}

const KEY_MISMATCH = `金鑰不符：請確認指令碼屬性 ${PUBLISH_KEY_PROPERTY} 和 Cloudflare 的 CF_API_KEY 相同，且 Cloudflare 改完後已重新部署。`;

function publishKey_() {
  const key = (PropertiesService.getScriptProperties().getProperty(PUBLISH_KEY_PROPERTY) || '').trim();
  if (!key) throw new Error(`尚未設定指令碼屬性 ${PUBLISH_KEY_PROPERTY}（專案設定 → 指令碼屬性，值和 Cloudflare 的 CF_API_KEY 相同）。`);
  return key;
}

/** 線上內容是否和試算表相同（不比較版本編號） */
function isSameContent(live, payload) {
  const text = data => JSON.stringify([data.config, data.schema, data.i18n, data.sites]);
  return text(live) === text(payload);
}

/** 給內容一個新的版本編號並發佈；回傳版本編號 */
function publishNewVersion(payload) {
  const version = Utilities.formatDate(new Date(), 'Asia/Taipei', "'V'yyyyMMdd-HHmmss");
  publishForm({ version: version, config: payload.config, schema: payload.schema, i18n: payload.i18n, sites: payload.sites });
  return version;
}

/** 把發佈的內容寫入「發佈紀錄」工作表 */
function logPublish(version, payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(PUBLISH_LOG_SHEET);
  if (!sheet) {
    const active = ss.getActiveSheet();
    sheet = ss.insertSheet(PUBLISH_LOG_SHEET, ss.getNumSheets());
    ss.setActiveSheet(active); // 新增工作表後回到原本的畫面
    _ensureSize(sheet, 2, 5);
    _setupSheetHeaders(sheet, ['表單版本', '標題', '題目', '語言', '完整內容（系統用）']);
  }
  const questions = payload.schema.questions.map((q, i) => `${i + 1}. ${q.label}${q.options ? `【${q.options}】` : ''}`).join('\n');
  const languages = payload.i18n.supported_languages.map(l => l.label).join('、');
  // 一格最多 5 萬字，太長時分成好幾格
  const row = [version, payload.config.FORM_TITLE, questions, languages, ...JSON.stringify(payload).match(/[\s\S]{1,45000}/g)];
  _ensureSize(sheet, sheet.getLastRow() + 1, row.length);
  const range = sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
  range.setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
}

/** 把內容發佈到線上表單，並記下時間 */
function publishForm(payload) {
  const response = UrlFetchApp.fetch(WORKER_URL, {
    method: 'POST',
    headers: { 'Authorization': `Bearer ${publishKey_()}` },
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  if (response.getResponseCode() === 401) throw new Error(KEY_MISMATCH);
  if (response.getResponseCode() !== 200) {
    throw new Error(`發佈至 Cloudflare 失敗: ${response.getContentText()}`);
  }
  PropertiesService.getScriptProperties().setProperty('LAST_PUBLISH_AT', String(Date.now()));
}

/** 剛發佈完時線上內容可能還是舊的，這時不能拿來修改 */
function checkPublishSettled_() {
  const lastPublish = Number(PropertiesService.getScriptProperties().getProperty('LAST_PUBLISH_AT') || 0);
  if (Date.now() - lastPublish < 2 * 60 * 1000) {
    throw new Error('剛剛才發佈過，線上內容可能還在更新。請等 2 分鐘再操作。');
  }
}

/** 雲端還沒匯入的回覆筆數（文字），0 筆時是空字串 */
function waitingInCloud_() {
  const response = callFirestore(`${SUBMISSION_COLLECTION}?pageSize=300&mask.fieldPaths=__name__`, 'GET');
  const count = (response.documents || []).length;
  return count === 0 ? '' : `${count} 筆${response.nextPageToken ? '以上' : ''}`;
}

/**
 * 只切換線上表單的開放狀態：沿用線上目前的題目，不會把試算表還沒發佈的修改一起送出
 */
function setFormOpen(isOpen) {
  checkPublishSettled_();
  const live = fetchLiveForm();
  const config = {};
  PUBLIC_CONFIG_KEYS.forEach(key => { if (key in live.config) config[key] = live.config[key]; });
  config.IS_ACTIVE = isOpen;
  publishForm({ version: live.version, config: config, schema: live.schema, i18n: live.i18n, sites: live.sites });

  // 試算表的設定一起改，下次發佈才不會又變回來
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CONFIG);
  const row = sheet.getDataRange().getValues().findIndex(r => String(r[0]).trim() === 'IS_ACTIVE') + 1;
  if (row > 0) sheet.getRange(row, 2).setValue(isOpen);
}

/**
 * 匯入回覆並分流到各廠檔案。每批先寫入試算表，確認寫入後才刪除雲端。
 * 以 B 欄的紀錄編號判斷是否已匯入，中途失敗後再執行不會重複。
 * 每日觸發條件也是執行這個函式（event 有 triggerUid），請勿改名。
 * 回傳 { imported, distributed, problems, unfinished }
 */
function syncSubmissionsFromFirestore(event) {
  const isAuto = Boolean(event && event.triggerUid);
  const result = withLock_(() => {
    const startTime = Date.now();
    const imported = importSubmissions_(startTime + IMPORT_MAX_MS);
    const props = PropertiesService.getScriptProperties();
    props.setProperty('LAST_IMPORT_AT', String(Date.now()));
    if (isAuto) props.setProperty('LAST_AUTO_IMPORT_AT', String(Date.now()));

    const sent = distributeReplies_(startTime + RUN_MAX_MS);
    return { imported: imported, distributed: sent.count, problems: sent.problems, unfinished: sent.unfinished };
  });
  // 自動執行時沒有畫面，丟出錯誤 Google 才會寄信通知。回覆都已經在「回覆紀錄」，不會遺失
  if (isAuto && result.problems.length > 0) throw new Error(`回覆已匯入，但有些沒有分流到各廠檔案：\n${result.problems.join('\n')}`);
  return result;
}

/** 匯入、分流和清理不能同時進行 */
function withLock_(work) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) throw new Error('另一個匯入或清理正在進行中，請稍候再試。');
  try { return work(); } finally { lock.releaseLock(); }
}

function importSubmissions_(deadline) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SUBMISSIONS);
  if (!sheet || String(sheet.getRange(1, 3).getValue()).trim() !== SHEET_HEADERS.SUBMISSIONS[2]) {
    throw new Error(`「${SHEET_NAMES.SUBMISSIONS}」還沒準備好，請先執行選單「⚙️ 系統管理 → 初始設定」。`);
  }
  const lastRow = sheet.getLastRow();
  const importedIds = new Set(sheet.getRange(1, 2, lastRow, 1).getValues().map(r => String(r[0]).trim()));
  let count = 0;

  while (Date.now() < deadline) {
    const docs = callFirestore(`${SUBMISSION_COLLECTION}?pageSize=${IMPORT_BATCH_SIZE}`, 'GET').documents || [];
    if (docs.length === 0) break;

    const newDocs = docs.filter(doc => !importedIds.has(_submissionId(doc)));
    if (newDocs.length > 0) {
      _appendSubmissions(sheet, newDocs);
      SpreadsheetApp.flush(); // 確定寫入試算表後才往下刪除雲端
      newDocs.forEach(doc => importedIds.add(_submissionId(doc)));
      count += newDocs.length;
    }
    // 一次刪除整批；只刪除剛才讀到的這些
    callFirestore(':commit', 'POST', { writes: docs.map(doc => ({ delete: doc.name })) });
  }
  return count;
}

function _submissionId(doc) {
  return doc.name.split('/').pop();
}

/**
 * 寫入一批回覆：前 5 欄固定，題目的答案依欄位 ID 找欄，沒有就在最右邊新增。
 * 對不到題目的內容（例如題目已刪除）放進「其他內容 (_other)」，不會遺失。
 */
function _appendSubmissions(sheet, docs) {
  const siteNames = new Map(readSites().map(site => [site.code, site.name]));
  const labels = new Map(readQuestions_().map(q => [q.id, q.label]));
  labels.set('lang', '填寫語言').set('form_version', '表單版本');

  const rows = docs.slice().sort((a, b) => new Date(a.createTime) - new Date(b.createTime)).map(doc => { // 依填寫時間排序
    const fields = doc.fields || {};
    const code = _fieldText(fields.site);
    const answers = new Map();
    const others = [];
    Object.keys(fields).filter(id => id !== 'site' && id !== 'createdAt').forEach(id => {
      const value = _fieldText(fields[id]);
      if (value === '') return;
      if (labels.has(id)) answers.set(id, value);
      else others.push(`${id}: ${value}`);
    });
    if (others.length > 0) answers.set('_other', others.join('\n').slice(0, 5000));
    return { fixed: [new Date(doc.createTime), _submissionId(doc), code, siteNames.get(code) || '', ''], answers: answers };
  });

  // 目前的題目依順序建立欄位，再加上這一批出現的其他欄位
  let columns = _answerColumns(sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]);
  const needed = [...labels.keys(), ...(rows.some(row => row.answers.has('_other')) ? ['_other'] : [])];
  needed.filter(id => !columns.has(id)).forEach(id => {
    const column = sheet.getLastColumn() + 1;
    _ensureSize(sheet, 1, column);
    _styleHeader(sheet.getRange(1, column).setValue(`${labels.get(id) || '其他內容'} (${id})`));
    columns.set(id, column - 1);
  });

  const width = sheet.getLastColumn();
  const values = rows.map(row => {
    const line = new Array(width).fill('');
    row.fixed.forEach((value, index) => { line[index] = index === 0 ? value : _asText(value); });
    row.answers.forEach((value, id) => { line[columns.get(id)] = _asText(value); });
    return line;
  });
  const start = sheet.getLastRow() + 1;
  _ensureSize(sheet, start + values.length - 1, width);
  sheet.getRange(start, 1, values.length, width).setValues(values);
  sheet.getRange(start, 1, values.length, 1).setNumberFormat(TIME_FORMAT);
}

const TIME_FORMAT = 'yyyy/mm/dd hh:mm:ss';

/** 標題結尾是「(欄位 ID)」的欄：欄位 ID -> 從 0 開始的位置；前 5 欄固定，不算在內 */
function _answerColumns(headers) {
  const columns = new Map();
  headers.forEach((header, index) => {
    const m = index >= SHEET_HEADERS.SUBMISSIONS.length && /\((\w+)\)\s*$/.exec(String(header));
    if (m && !columns.has(m[1])) columns.set(m[1], index);
  });
  return columns;
}

/** Firestore 的值 -> 文字 */
function _fieldText(value) {
  if (!value || 'nullValue' in value) return '';
  if ('stringValue' in value) return value.stringValue;
  if ('arrayValue' in value) return (value.arrayValue.values || []).map(_fieldText).join(', ');
  return String(Object.values(value)[0]);
}

/** 一律當作文字寫入：避免以 = 開頭的內容變成公式，也避免電話開頭的 0 消失 */
function _asText(value) {
  const text = String(value === null || value === undefined ? '' : value);
  return text === '' ? '' : `'${text}`;
}

function _isDate(value) {
  return Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value);
}
