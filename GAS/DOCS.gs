/**
 * 風險危害告知系統（多廠版）- 各廠的海報與使用說明
 *
 *   海報：網站的 templates/poster.pptx 填入廠名和 QR code → 用 Google 簡報轉成 A4 PDF。廠名或英文廠名改了會自動重做。
 *   使用說明：「危害告知回復資料」裡的 Google 文件「各廠使用說明（範本）」填入廠名和連結 → 複製到各廠資料夾。
 *            範本第一次由網站的 templates/site-guide.docx 建立，之後直接改 Google 文件。已經複製出去的不會覆蓋。
 */

const GUIDE_TEMPLATE_NAME = '各廠使用說明（範本）';
const POSTER_VERSION = '1'; // 修改 poster.pptx 後換一個值，各廠海報會重做
const POSTER_LANGUAGES = '繁體中文・English・簡體中文・Français・日本語・한국어・Deutsch・Tiếng Việt';
const OFFICE_MIME = {
  DOCX: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  PPTX: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
};

/** 海報內容的記號：和檔案註記不同時，表示廠名、英文廠名或版面改過，要重做 */
function posterStamp_(site, english) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify([POSTER_VERSION, site.name, english]), Utilities.Charset.UTF_8);
  return bytes.map(b => (b & 255).toString(16).padStart(2, '0')).join('');
}

/** 建立或更新一廠的海報（PDF）；old 是原本的檔案，沿用同一個檔案和連結 */
function savePoster_(site, english, folder, old, qr, template) {
  const filled = fillOfficeFile_(template, OFFICE_MIME.PPTX, {
    '廠名': site.name, '英文廠名': english, '表單連結': siteFormUrl_(site.code), '語言': POSTER_LANGUAGES
  }, (name, text) => text
    .replace(/sz="4401"/g, `sz="${posterFontSize_(site.name, 44, 520)}"`)
    .replace(/sz="1801"/g, `sz="${posterFontSize_(english, 18, 520)}"`), { 'ppt/media/image1.png': qr });

  // 先轉成 Google 簡報再匯出 PDF；暫存的簡報用完就刪除
  const slides = driveUpload_({ name: `（暫存）${site.name}${site.code}_海報`, mimeType: MIME.SLIDES }, { kind: 'temp', site: site.code }, filled);
  let pdf;
  try {
    pdf = driveExport_(slides.id, 'application/pdf');
  } finally {
    try { driveApi_('delete', `/${slides.id}`); } catch (error) { console.warn(error); }
  }
  const file = { name: `${site.name}${site.code}_海報A4.pdf` };
  if (!old) file.parents = [folder.id];
  driveUpload_(file, { kind: 'poster', site: site.code, stamp: posterStamp_(site, english) }, pdf, old && old.id);
}

/** 廠名太長時縮小字級，維持一行；單位是 1/100 pt */
function posterFontSize_(text, largest, width) {
  const length = Array.from(text).reduce((sum, c) => sum + (c > '\u2e80' ? 1 : 0.58), 0);
  return Math.floor(Math.min(largest, width / Math.max(1, length))) * 100;
}

/** 複製一份使用說明給一廠 */
function saveGuide_(site, folder, template) {
  const filled = fillOfficeFile_(template, OFFICE_MIME.DOCX, {
    '廠名': site.name, '代碼': site.code, '表單連結': siteFormUrl_(site.code), '資料夾連結': `https://drive.google.com/drive/folders/${folder.id}`
  });
  driveUpload_({ name: `${site.name}${site.code}_使用說明`, mimeType: MIME.DOC, parents: [folder.id] }, { kind: 'guide', site: site.code }, filled);
}

/** 使用說明的範本（docx）；還沒有 Google 文件範本時先建立 */
function readGuideTemplate_() {
  const file = driveFind_({ kind: 'guideTemplate' }) ||
    driveUpload_({ name: GUIDE_TEMPLATE_NAME, mimeType: MIME.DOC, parents: [getReplyRoot_().id] }, { kind: 'guideTemplate' }, fetchTemplate_('site-guide.docx', OFFICE_MIME.DOCX));
  try {
    return driveExport_(file.id, OFFICE_MIME.DOCX);
  } catch (error) {
    if (/too large/i.test(error.message)) throw new Error(`「${GUIDE_TEMPLATE_NAME}」太大（上限約 10 MB），請縮小或刪除裡面的圖片。`);
    throw error;
  }
}

/** 讀取網站上的範本檔 */
function fetchTemplate_(name, type) {
  const response = UrlFetchApp.fetch(`${SITE_URL}/templates/${name}`, { muteHttpExceptions: true });
  const blob = response.getBlob();
  const start = blob.getBytes().slice(0, 2); // Office 檔案是 zip，開頭一定是 PK；網址不對時網站會回傳網頁
  if (response.getResponseCode() !== 200 || start[0] !== 80 || start[1] !== 75) throw new Error(`讀不到網站上的範本 ${name}（回應 ${response.getResponseCode()}）。`);
  return blob.setContentType(type);
}

/**
 * 把 Office 檔案裡的 {{名稱}} 換成內容，回傳新的檔案。
 * edit(檔名, xml)：額外修改；images：要換掉的圖片
 */
function fillOfficeFile_(template, type, values, edit, images) {
  const parts = [];
  Utilities.unzip(template.copyBlob().setContentType('application/zip')).forEach(part => {
    const name = part.getName();
    // Google 匯出的 docx 會夾帶字型檔（約 8 MB），不需要
    if (/^word\/(fonts\/|_rels\/fontTable\.xml\.rels$)/.test(name)) return;
    if (images && images[name]) { parts.push(images[name].copyBlob().setName(name)); return; }

    let text = null;
    if (name === 'word/fontTable.xml') text = part.getDataAsString('UTF-8').replace(/<w:embed\w+ [^>]*\/>/g, '');
    if (/^(ppt\/slides\/slide|word\/(document|header|footer))\d*\.xml$/.test(name)) {
      text = fillPlaceholders_(part.getDataAsString('UTF-8'), values);
      if (edit) text = edit(name, text);
    }
    parts.push(text === null ? part : Utilities.newBlob(text, 'application/xml', name));
  });
  return Utilities.zip(parts).setContentType(type);
}

/** 換掉 XML 文字裡的 {{名稱}}。編輯過的文件可能把 {{名稱}} 拆成好幾段，這時整段文字併到第一段 */
function fillPlaceholders_(xml, values) {
  const escape = text => String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const fill = text => Object.keys(values).reduce((result, key) => result.split(`{{${key}}}`).join(escape(values[key])), text);
  const run = /(<(?:a|w):t(?: [^>]*)?>)([^<]*)(<\/(?:a|w):t>)/g;
  return xml.replace(/<(a|w):p[ >][\s\S]*?<\/\1:p>/g, paragraph => {
    const filled = paragraph.replace(run, (all, open, text, close) => open + fill(text) + close);
    const whole = Array.from(filled.matchAll(run)).map(m => m[2]).join('');
    if (fill(whole) === whole) return filled;
    let isFirst = true;
    return filled.replace(run, (all, open, text, close) => {
      const now = isFirst ? fill(whole) : '';
      isFirst = false;
      return open + now + close;
    });
  });
}
