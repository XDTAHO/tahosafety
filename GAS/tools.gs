/**
 * 試算表選單，以及「設定」工作表的核取方塊
 */

function onOpen() {
  try { addDeleteColumn_(); } catch (error) { console.warn(error); } // 只有檢視權限時無法新增，不影響選單
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🚀 訪客系統管理')
    .addItem('1. 🌐 更新翻譯', 'menuExtractAndTranslate')
    .addItem('2. 🔼 檢查並發佈到線上表單', 'menuPublishToFirebase')
    .addItem('3. 🔽 立即匯入回覆', 'menuSyncFromFirebase')
    .addSeparator()
    .addItem('📊 系統狀態', 'menuSystemStatus')
    .addItem('🏭 建立各廠資料夾、海報與說明', 'menuSiteFolders')
    .addItem('🚦 開放／關閉表單', 'menuToggleForm')
    .addSeparator()
    .addSubMenu(ui.createMenu('⚙️ 系統管理')
      .addItem('初始設定', 'menuSetup')
      .addItem('清理往年的回覆紀錄', 'menuCleanReplies')
      .addItem('🗑️ 刪除勾選的廠', 'menuDeleteSites')
      .addSeparator()
      .addItem('檢查並更新程式', 'menuCheckUpdate')
      .addItem('退回上一版程式', 'menuRestoreBackup'))
    .addToUi();
}

/**
 * 「設定」工作表的核取方塊：依 A 欄的名稱判斷，可以搬到任何一列，但名稱不能改
 * 注意：為取得外部連線權限，由可安裝的觸發條件執行，請勿改名
 */
function installedOnEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_NAMES.CONFIG || e.range.getColumn() !== 2) return;
  if (e.value !== 'TRUE' && e.value !== true) return;

  const actions = { '資料上傳快取': menuPublishToFirebase, '填寫資料快取下載': menuSyncFromFirebase };
  const action = actions[String(sheet.getRange(e.range.getRow(), 1).getValue()).trim()];
  if (!action) return;
  e.range.setValue(false); // 取消勾選，營造按鈕感
  action();
}

/**
 * 檢查題目與翻譯，列出摘要，按「是」才發佈到線上表單
 */
function menuPublishToFirebase() {
  const ui = SpreadsheetApp.getUi();
  try {
    const content = buildFormContent();
    let live = null;
    try { live = fetchLiveForm(); } catch (error) { console.warn(error); }
    const { errors, warnings } = checkFormContent(content, live);

    if (errors.length > 0) {
      ui.alert('還不能發佈，請先修正', `${_bulletList(errors)}\n\n線上表單沒有任何變動。`, ui.ButtonSet.OK);
      return;
    }

    const payload = content.payload;
    const languages = payload.i18n.supported_languages.filter(l => l.code !== 'zh-TW').map(l => l.label);
    const message = [
      `標題：${payload.config.FORM_TITLE}`,
      `題目：${payload.schema.questions.length} 題`,
      `廠區：${payload.sites.length} 廠（${payload.sites.slice(0, 10).map(site => site.name).join('、')}${payload.sites.length > 10 ? '…' : ''}）`,
      `語言：繁體中文${languages.map(l => `、${l}`).join('')}`,
      `狀態：${isFormOpen_(payload.config) ? '開放填寫' : '關閉'}`
    ];
    if (live && live.version && isSameContent(live, payload)) message.push('', '線上已經是相同的內容，不用再發佈。');
    if (warnings.length > 0) message.push('', '⚠️ 請留意：', _bulletList(warnings));
    message.push('', '確定要發佈嗎？訪客會立刻看到新內容。');
    if (ui.alert('發佈前確認', message.join('\n'), ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

    const version = publishNewVersion(payload);
    let logResult = `完整內容已存到「${PUBLISH_LOG_SHEET}」工作表。`;
    try { logPublish(version, payload); } catch (error) { logResult = `⚠️ 「${PUBLISH_LOG_SHEET}」沒有寫入：${error.message}`; }
    writeSiteLinks_();
    let siteResult = `各廠的表單連結和 QR code 在「${SHEET_NAMES.SITES}」；海報、QR code 圖片檔和使用說明在各廠資料夾。`;
    try {
      if (withLock_(() => prepareSites_(true)) > 0) siteResult += '\n⚠️ 廠數較多，還沒全部做完，請執行「建立各廠資料夾、海報與說明」。';
    } catch (error) {
      siteResult = `⚠️ 各廠的 QR code、海報或說明沒有全部完成：${error.message}\n稍後可以執行「建立各廠資料夾、海報與說明」。`;
    }
    ui.alert('發佈成功', `線上表單已更新為版本 ${version}，最慢約 1 分鐘後所有訪客都會看到新內容。\n\n${siteResult}\n${logResult}`, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('發佈失敗', error.message, ui.ButtonSet.OK);
  }
}

function _bulletList(items) {
  const shown = items.slice(0, 12).map(item => `• ${item}`);
  if (items.length > shown.length) shown.push(`• …還有 ${items.length - shown.length} 項`);
  return shown.join('\n');
}

/**
 * 立即匯入回覆（每天也會自動匯入），匯入後清除雲端暫存
 */
function menuSyncFromFirebase() {
  const ui = SpreadsheetApp.getUi();
  try {
    const r = syncSubmissionsFromFirestore();
    const lines = [r.imported > 0 ? `已匯入 ${r.imported} 筆回覆到「${SHEET_NAMES.SUBMISSIONS}」。` : '目前沒有新的回覆。'];
    if (r.distributed > 0) lines.push(`已分流 ${r.distributed} 筆到各廠檔案。`);
    if (r.unfinished) lines.push('', '時間不夠，還有一些沒有分流。請再執行一次。');
    if (r.problems.length > 0) lines.push('', '⚠️ 沒有分流的回覆（都還在「回覆紀錄」，處理後再執行一次即可）：', _bulletList(r.problems));
    ui.alert(r.problems.length > 0 ? '匯入完成，但有問題要處理' : '匯入完成', lines.join('\n'), ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('匯入失敗', error.message, ui.ButtonSet.OK);
  }
}

/**
 * 一次列出目前狀態（只讀取，不改任何東西）
 */
function menuSystemStatus() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  const time = key => {
    const at = Number(props.getProperty(key) || 0);
    return at ? Utilities.formatDate(new Date(at), 'Asia/Taipei', 'yyyy/MM/dd HH:mm') : '還沒有紀錄';
  };
  const lines = [];
  const section = (title, read) => {
    let text;
    try { text = read(); } catch (error) { text = `⚠️ ${error.message}`; }
    lines.push(`${title}：${text}`);
  };

  let live = null;
  section('線上表單', () => { live = fetchLiveForm(); return isFormOpen_(live.config) ? '開放填寫' : '⚠️ 關閉中'; });
  section('線上內容', () => {
    if (!live) return '⚠️ 讀不到，無法比對';
    return isSameContent(live, buildFormContent().payload) ? '和試算表相同' : '⚠️ 試算表有還沒發佈的修改（剛發佈完請等 1 分鐘再看）';
  });
  section('廠區', () => {
    const sites = readSites();
    return `${sites.length} 廠，開放 ${sites.filter(site => site.open).length} 廠`;
  });
  section('翻譯', () => {
    const missing = buildFormContent().missing;
    const labels = Object.keys(missing);
    return labels.length === 0 ? '沒有缺漏' : `⚠️ 有缺漏：${labels.map(l => `${l} ${missing[l].length} 段`).join('、')}`;
  });
  section('上次發佈', () => time('LAST_PUBLISH_AT') + (live && live.version ? `（版本 ${live.version}）` : ''));
  section('送出檢查', () => {
    const response = UrlFetchApp.fetch(WORKER_URL.replace('/form', '/submit'), { muteHttpExceptions: true });
    const state = JSON.parse(response.getContentText());
    if (!state.ready) return '⚠️ 伺服器端還沒設定好（Cloudflare 的 FIREBASE_SERVICE_ACCOUNT）';
    const project = serviceAccount_().project_id;
    if (state.project !== project) return `⚠️ Cloudflare 和試算表用的是不同的 Firebase 專案（${state.project}、${project}），回覆會收不到。請把兩邊的 FIREBASE_SERVICE_ACCOUNT 改成相同。`;
    return state.turnstile ? '伺服器檢查、機器人驗證都已啟用' : '⚠️ 還沒啟用機器人驗證（Cloudflare 的 TURNSTILE_SITE_KEY、TURNSTILE_SECRET_KEY）';
  });
  lines.push('');
  section('雲端待匯入', () => waitingInCloud_() || '0 筆');
  section('還沒分流', () => {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SUBMISSIONS);
    const waiting = sheet.getLastRow() < 2 ? 0 : sheet.getRange(2, 2, sheet.getLastRow() - 1, 4).getValues().filter(row => row[0] !== '' && row[3] === '').length;
    return waiting === 0 ? '0 筆' : `⚠️ ${waiting} 筆，請執行選單 3 看原因`;
  });
  section('上次匯入', () => time('LAST_IMPORT_AT'));
  section('每日自動匯入', () => {
    const at = Number(props.getProperty('LAST_AUTO_IMPORT_AT') || 0);
    if (!at) return '還沒有紀錄（第一次自動執行後才會顯示）';
    const isLate = Date.now() - at > 26 * 60 * 60 * 1000;
    return time('LAST_AUTO_IMPORT_AT') + (isLate ? '\n⚠️ 超過一天沒有自動匯入，請檢查 Apps Script 的「觸發條件」和「執行項目」。' : '');
  });
  const timeZone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  if (timeZone !== 'Asia/Taipei') lines.push(`⚠️ 試算表的時區是 ${timeZone}，回覆時間會顯示成當地時間。請到「檔案 → 設定」改成台北。`);
  lines.push('');
  section('發佈金鑰', () => props.getProperty(PUBLISH_KEY_PROPERTY) ? '已設定' : '⚠️ 沒有設定');
  section('程式版本', () => props.getProperty('SYNC_VERSION') || '沒有紀錄，請執行「檢查並更新程式」');

  ui.alert('系統狀態', lines.join('\n'), ui.ButtonSet.OK);
}

/**
 * 開放或關閉線上表單，不影響題目
 */
function menuToggleForm() {
  const ui = SpreadsheetApp.getUi();
  try {
    const isOpen = isFormOpen_(fetchLiveForm().config);
    const message = isOpen
      ? '線上表單目前「開放填寫」。\n\n要關閉嗎？關閉後訪客會看到「表單目前尚未開放填寫」。'
      : '線上表單目前「關閉」。\n\n要開放填寫嗎？';
    if (ui.alert('開放／關閉表單', `${message}\n題目和翻譯不會變動。`, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

    setFormOpen(!isOpen);
    ui.alert(isOpen ? '表單已關閉' : '表單已開放', '最慢約 1 分鐘後生效。', ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('沒有變更', error.message, ui.ButtonSet.OK);
  }
}

/**
 * 執行文字擷取與 Google 翻譯
 */
function menuExtractAndTranslate() {
  const ui = SpreadsheetApp.getUi();
  try {
    const counts = extractAndTranslate();
    ui.alert('翻譯完成', `已補上或更新 ${counts} 筆翻譯，請到「多語翻譯」工作表檢查。\n\n題目已有的翻譯不會被覆蓋；按鈕與提示訊息使用系統內建的翻譯。`, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('翻譯失敗', error.toString(), ui.ButtonSet.OK);
  }
}

/**
 * 檢查 GitHub 有沒有新版程式；有的話列出更新內容，按「是」才更新（更新前自動備份）
 */
function menuCheckUpdate() {
  const ui = SpreadsheetApp.getUi();
  try {
    const r = checkRepoUpdate();

    if (r.problems.length > 0) {
      ui.alert('目前不能更新', `${r.problems.map(p => `• ${p}`).join('\n')}\n\n沒有改動任何東西。`, ui.ButtonSet.OK);
      return;
    }
    if (r.changes.length === 0) {
      const delay = r.isLatest ? '' : '\n\n（目前讀不到 GitHub 最新的紀錄。如果剛剛才合併，請 5 分鐘後再檢查一次。）';
      ui.alert('程式已是最新版', `目前版本：${r.version}${delay}`, ui.ButtonSet.OK);
      return;
    }

    const message = [
      `目前版本：${r.current || '（沒有紀錄）'}`,
      `新版本：${r.version}`
    ];
    if (r.notes) message.push(`更新內容：${r.notes}`);
    message.push('', '會更新的檔案：', ...r.changes.map(c => `• ${c.name}：${c.summary}`));
    if (r.current === r.version) message.push('', '⚠️ 版本編號相同，但程式內容不同，可能有人直接改過程式。請先確認原因再更新。');
    message.push('', '更新前會自動備份，試算表的資料與設定不受影響。', '現在要更新嗎？');
    if (ui.alert('有新版程式', message.join('\n'), ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

    const done = applyRepoUpdate();
    ui.alert('更新完成', `已更新為 ${done.version}，更新前的程式已備份為版本 ${done.backup}。\n\n請重新整理試算表網頁，選單才會換成新版。`, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('更新沒有完成', error.message, ui.ButtonSet.OK);
  }
}

/**
 * 換回上一次更新前的程式備份
 */
function menuRestoreBackup() {
  const ui = SpreadsheetApp.getUi();
  try {
    const backup = repoSyncLastBackup_();
    const message = [`會把程式換回版本 ${backup.number}（${backup.description}）。`, '試算表的資料與設定不受影響。'];
    if (!backup.files.some(f => /function\s+menuCheckUpdate\b/.test(f.source))) {
      message.push('', '⚠️ 這份備份還沒有更新程式的選單。退回後要更新，必須到 Apps Script 編輯器執行 checkRepoUpdate 和 applyRepoUpdate。');
    }
    message.push('', '確定要退回嗎？');
    if (ui.alert('退回上一版程式', message.join('\n'), ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

    restoreLastBackup();
    ui.alert('已退回上一版', `程式已換回版本 ${backup.number}。\n\n請重新整理試算表網頁。`, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('退回沒有完成', error.message, ui.ButtonSet.OK);
  }
}

/** 初始設定：建立缺少的工作表和觸發條件，可以重複執行 */
function menuSetup() {
  const ui = SpreadsheetApp.getUi();
  try {
    const done = setupWorkspace();
    ui.alert('初始設定完成', done.length > 0 ? _bulletList(done) : '都已經設定好，沒有需要變更的項目。', ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('初始設定沒有完成', error.message, ui.ButtonSet.OK);
  }
}

/** 建立各廠的資料夾、QR code、海報和使用說明，不用等第一筆回覆就可以設定分享對象 */
function menuSiteFolders() {
  const ui = SpreadsheetApp.getUi();
  try {
    const sites = readSites();
    const { errors } = checkSites(sites, usedSiteCodes_());
    if (errors.length > 0) {
      ui.alert('請先修正廠區設定', _bulletList(errors), ui.ButtonSet.OK);
      return;
    }
    const left = withLock_(() => { writeSiteLinks_(); return prepareSites_(false); });
    if (left > 0) {
      ui.alert('還沒全部做完', `還有 ${left} 廠，請再執行一次。`, ui.ButtonSet.OK);
      return;
    }
    ui.alert('各廠資料夾已準備好', `共 ${sites.length} 廠，連結和 QR code 在「${SHEET_NAMES.SITES}」；A4 海報（PDF）、QR code 圖片檔和使用說明在各廠資料夾。\n\n• 各廠資料夾：分享給該廠看紀錄的人，權限選「檢視者」。\n• 上一層「${REPLY_FOLDER_NAME}」：分享給總處，可以看全部廠。`, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('沒有建立完成', error.message, ui.ButtonSet.OK);
  }
}

/** 清理主試算表往年的回覆紀錄；各廠檔案不會動。每一筆都確認各廠檔案裡有，才會刪除 */
function menuCleanReplies() {
  const ui = SpreadsheetApp.getUi();
  try {
    const all = listCleanable_();
    if (all.length === 0) {
      ui.alert('沒有可以清理的回覆', `「${SHEET_NAMES.SUBMISSIONS}」沒有往年的回覆。當年度的回覆不能清理。`, ui.ButtonSet.OK);
      return;
    }
    const names = new Map(readSites().map(site => [site.code, site.name]));
    const counts = {};
    all.forEach(row => {
      const key = `${row.year} ${row.code}`;
      counts[key] = (counts[key] || 0) + 1;
    });
    const list = Object.keys(counts).sort().map(key => `${key}（${names.get(key.split(' ')[1]) || '不在廠區設定'}）：${counts[key]} 筆`);
    const example = Object.keys(counts).sort()[0];
    const asked = ui.prompt('清理往年的回覆紀錄', `可以清理：\n${_bulletList(list)}\n\n只清理主試算表，各廠檔案不會動。\n請輸入「年度 代碼」，例如 ${example}；該年度全部廠請輸入 ${example.split(' ')[0]} 全部`, ui.ButtonSet.OK_CANCEL);
    if (asked.getSelectedButton() !== ui.Button.OK) return;

    const m = /^(\d{4})\s+(\S+)$/.exec(asked.getResponseText().trim());
    const code = m && m[2].toUpperCase();
    const pick = () => listCleanable_().filter(row => m && row.year === Number(m[1]) && (code === '全部' || row.code === code));
    const chosen = pick();
    if (chosen.length === 0) {
      ui.alert('沒有清理', '找不到符合的回覆，請照範例輸入。', ui.ButtonSet.OK);
      return;
    }

    const problems = checkCleanable_(chosen);
    if (problems.length > 0) {
      ui.alert('還不能清理', `有些回覆還沒存到各廠檔案，刪除會遺失，所以沒有刪除任何資料：\n${_bulletList(problems)}\n\n請先執行選單 3，再試一次。`, ui.ButtonSet.OK);
      return;
    }

    const word = code === '全部' ? '全部' : names.get(code);
    const confirmed = ui.prompt('最後確認', `會從「${SHEET_NAMES.SUBMISSIONS}」刪除 ${m[1]} 年${word === '全部' ? '全部廠' : `「${word}」`}的 ${chosen.length} 筆回覆。\n每一筆都已確認存在各廠檔案。\n\n確定的話，請輸入：${word}`, ui.ButtonSet.OK_CANCEL);
    if (confirmed.getSelectedButton() !== ui.Button.OK || confirmed.getResponseText().trim() !== word) {
      ui.alert('沒有清理', '沒有刪除任何資料。', ui.ButtonSet.OK);
      return;
    }

    // 確認期間可能有新的匯入或手動修改，鎖定後重新讀取、重新核對
    const count = withLock_(() => {
      const rows = pick();
      if (checkCleanable_(rows).length > 0) throw new Error('確認期間資料有變動，沒有刪除任何資料。請重新操作一次。');
      return deleteRows_(rows, Date.now() + 3 * 60 * 1000);
    });
    const left = pick().length;
    ui.alert('清理完成', `已刪除 ${count} 筆。${left > 0 ? `\n還有 ${left} 筆沒處理完，請再執行一次。` : ''}`, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('沒有清理完成', error.message, ui.ButtonSet.OK);
  }
}

/** 刪除「廠區設定」勾選的廠：密碼 → 檢查雲端有沒有還沒匯入的回覆 → 兩次確認 → 刪除 */
function menuDeleteSites() {
  const ui = SpreadsheetApp.getUi();
  try {
    addDeleteColumn_();
    const sites = checkedSites_();
    if (sites.length === 0) {
      ui.alert('沒有勾選要刪除的廠', `請先在「${SHEET_NAMES.SITES}」的「${DELETE_TITLE}」欄勾選，再執行一次。`, ui.ButtonSet.OK);
      return;
    }
    const names = sites.map(site => `${site.name}（${site.code}）`);

    const password = PropertiesService.getScriptProperties().getProperty(DELETE_PASSWORD_PROPERTY) || '';
    if (!password.trim()) throw new Error(`還沒設定刪除密碼。請到 Apps Script「專案設定 → 指令碼屬性」新增 ${DELETE_PASSWORD_PROPERTY}，值是您自訂的密碼。`);
    const asked = ui.prompt('刪除廠區：輸入密碼', `要刪除：\n${_bulletList(names)}\n\n請輸入刪除密碼：`, ui.ButtonSet.OK_CANCEL);
    if (asked.getSelectedButton() !== ui.Button.OK) return;
    if (asked.getResponseText().trim() !== password.trim()) {
      ui.alert('密碼不正確', '沒有刪除任何資料。', ui.ButtonSet.OK);
      return;
    }
    checkPublishSettled_();

    const waiting = waitingInCloud_();
    if (waiting) {
      if (ui.alert('還有回覆沒有下載', `雲端還有 ${waiting}回覆沒有匯入主試算表（包含所有廠）。\n\n要先匯入再繼續嗎？按「否」會停止，不刪除任何資料。`, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
      syncSubmissionsFromFirestore();
      if (waitingInCloud_()) throw new Error('還有回覆沒匯入完，請先執行選單 3，再試一次。');
    }

    const details = sites.map((site, index) => {
      const usage = siteUsage_(site);
      return `${names[index]}：回覆紀錄 ${usage.replies} 筆${usage.waiting > 0 ? `（⚠️ 其中 ${usage.waiting} 筆還沒存到該廠檔案）` : ''}、各廠回覆檔案 ${usage.files.length} 個`;
    });
    const first = [
      _bulletList(details), '',
      '刪除後：',
      '• 首頁入口、表單連結和已張貼的 QR code 都不能再填寫',
      `• 「${SHEET_NAMES.SUBMISSIONS}」中該廠的回覆會刪除`,
      '• 該廠資料夾（回覆檔案、海報、說明）會移到雲端硬碟垃圾桶，30 天後由 Google 永久刪除',
      `• 「${SHEET_NAMES.SITES}」那一列清空，代碼可以重新使用`, '',
      '需要保留紀錄時，請先按「否」，把該廠的回覆檔案另外下載保存。', '',
      '要繼續嗎？'
    ];
    if (ui.alert('第 1 次確認', first.join('\n'), ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
    if (ui.alert('第 2 次確認', `最後一次確認，真的要刪除以下 ${sites.length} 廠的資料嗎？\n\n${_bulletList(names)}\n\n按「是」立即開始，約需 2 分鐘，完成前請不要關閉試算表。`, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

    const result = withLock_(() => deleteSites_(sites));
    const lines = result.done.map(site => `• ${site.name}（${site.code}）：已刪除 ${site.replies} 筆回覆，代碼可以重新使用`);
    if (result.left > 0) lines.push('', `⚠️ 時間不夠，還有 ${result.left} 廠沒處理完。勾選還在，請再執行一次。`);
    lines.push('', '刪錯時：資料夾可以在 30 天內從雲端硬碟垃圾桶還原；主試算表的內容可以用「檔案 → 版本記錄」查回。');
    ui.alert(result.left > 0 ? '還沒全部刪除' : '刪除完成', lines.join('\n'), ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('沒有刪除完成', error.message, ui.ButtonSet.OK);
  }
}
