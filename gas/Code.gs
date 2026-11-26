/**
 * 康軒試務用品清點表 — 線上回報系統
 * 115學年度桃連區免試入學模擬測驗（第1-4冊）
 *
 * 功能：
 *  1. doGet() 提供回報網頁（大家打開網址即可填寫並上傳回報單）
 *  2. submitReport() 把回報寫入「回報紀錄」工作表，附件存到雲端硬碟資料夾
 *  3. rebuildStats() 重新計算「統計」工作表（每次送出都會自動更新）
 *
 * 第一次使用：在 Apps Script 編輯器執行 setup()，授權後再「部署 > 網頁應用程式」。
 */

// ===== 設定區（要改品項或標題，改這裡就好）=====
const CONFIG = {
  TITLE: '115學年度桃連區免試入學模擬測驗（第1-4冊）',
  SUBTITLE: '試務用品清點表・線上回報',
  EXAM_DATE: '2026年12月17、18日',
  FOLDER_NAME: '康軒試務清點表_上傳附件',
  MAX_FILE_MB: 10,
  SHEET_RECORDS: '回報紀錄',
  SHEET_STATS: '統計',
  ITEMS: [
    { no: 1, group: '各科試卷袋', name: '社會科11袋+備用（20本）1袋', desc: '每班備用題本及備用卡3份' },
    { no: 2, group: '各科試卷袋', name: '數學科11袋+備用（10本）1袋', desc: '每班備用題本及備用卡、數非選作答卷3份' },
    { no: 3, group: '各科試卷袋', name: '國文科11袋+備用（10本）1袋', desc: '每班備用題本及備用卡3份' },
    { no: 4, group: '各科試卷袋', name: '寫作測驗科11袋+備用（10本）1袋', desc: '每班備用題本及備用卡3份' },
    { no: 5, group: '各科試卷袋', name: '自然科11袋+備用（20本）1袋', desc: '每班備用題本及備用卡3份' },
    { no: 6, group: '各科試卷袋', name: '英語閱讀科11袋+備用（10本）1袋', desc: '每班備用題本及備用卡3份' },
    { no: 7, group: '各科試卷袋', name: '英語聽力科11袋+備用（10本）1袋', desc: '每班備用題本、備用卡3份及聽力光碟' },
    { no: 8, group: '教務處資料袋', name: '學生名冊及班級導師成績下載帳號密碼', desc: '各1份' },
    { no: 9, group: '教務處資料袋', name: '五科簡解500本', desc: '每位學生1小條' },
    { no: 10, group: '教務處資料袋', name: '五科詳解21本', desc: '每班1份，教務處10份' },
    { no: 11, group: '教務處資料袋', name: '備用英聽光碟', desc: '2片' },
    { no: 12, group: '教務處資料袋', name: '施測說明函3張', desc: '內容：考試時程表、時間表、教務處成績下載帳號密碼' },
    { no: 13, group: '教務處資料袋', name: '試務用品清點表1張', desc: '清點確認完成，請回傳 exam168@knsh.com.tw 或傳真 02-3322-8781' },
    { no: 14, group: '教務處資料袋', name: '缺考生及備用答案卡使用紀錄表1張', desc: '回寄答案卡時，請一併寄回' },
    { no: 15, group: '教務處資料袋', name: '收卷檢核表1張', desc: '回寄答案卡時，請一併寄回' },
  ],
};

// ===== 網頁 =====
function doGet(e) {
  const api = doGetRouter_(e);
  if (api) return api;
  const t = HtmlService.createTemplateFromFile('Index');
  t.config = CONFIG;
  return t.evaluate()
    .setTitle('試務用品清點回報')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ===== API（給 GitHub Pages 上的表單用；不帶登入資訊，多帳號也不受影響）=====
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** GET ?action=config → 回傳品項設定；其他 GET 顯示內建網頁 */
function doGetRouter_(e) {
  if (e && e.parameter && e.parameter.action === 'config') {
    const { ITEMS, TITLE, SUBTITLE, EXAM_DATE, MAX_FILE_MB } = CONFIG;
    return json_({ ok: true, config: { ITEMS, TITLE, SUBTITLE, EXAM_DATE, MAX_FILE_MB } });
  }
  return null;
}

/** POST（Content-Type: text/plain，內容為 JSON）→ 送出回報 */
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    return json_(submitReport(data));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// ===== 初始化（第一次執行）=====
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  getRecordSheet_(ss);
  getStatsSheet_(ss);
  getFolder_();
  rebuildStats();
  const def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
  Logger.log('完成。試算表：' + ss.getUrl());
}

function recordHeaders_() {
  const h = ['送出時間', '單位／班級', '經辦人', '聯絡電話'];
  CONFIG.ITEMS.forEach(it => {
    h.push(`${it.no}.${it.name}｜數量正確`);
    h.push(`${it.no}.${it.name}｜需增補`);
  });
  h.push('全部正確', '需增補項目', '備註', '附件連結');
  return h;
}

function getRecordSheet_(ss) {
  let sh = ss.getSheetByName(CONFIG.SHEET_RECORDS);
  if (!sh) sh = ss.insertSheet(CONFIG.SHEET_RECORDS, 0);
  if (sh.getLastRow() === 0) {
    const h = recordHeaders_();
    sh.getRange(1, 1, 1, h.length).setValues([h])
      .setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff').setWrap(true);
    sh.setFrozenRows(1);
    sh.setFrozenColumns(2);
  }
  return sh;
}

function getStatsSheet_(ss) {
  let sh = ss.getSheetByName(CONFIG.SHEET_STATS);
  if (!sh) sh = ss.insertSheet(CONFIG.SHEET_STATS);
  return sh;
}

function getFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* 被刪除則重建 */ }
  }
  const folder = DriveApp.createFolder(CONFIG.FOLDER_NAME);
  props.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

// ===== 送出回報 =====
/**
 * @param {Object} data {unit, name, phone, note, items:[{no, ok, add}], files:[{name, type, base64}]}
 */
function submitReport(data) {
  if (!data || !String(data.unit || '').trim()) throw new Error('請填寫單位／班級');
  if (!String(data.name || '').trim()) throw new Error('請填寫經辦人姓名');

  // 先存附件（不佔鎖）
  const links = [];
  const files = data.files || [];
  if (files.length) {
    const folder = getFolder_();
    const stamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd-HHmmss');
    files.forEach((f, i) => {
      const bytes = Utilities.base64Decode(f.base64);
      if (bytes.length > CONFIG.MAX_FILE_MB * 1024 * 1024) {
        throw new Error(`檔案「${f.name}」超過 ${CONFIG.MAX_FILE_MB} MB`);
      }
      const safeUnit = String(data.unit).replace(/[\\/:*?"<>|]/g, '_');
      const fname = `${safeUnit}_${data.name}_${stamp}_${i + 1}_${f.name}`;
      const file = folder.createFile(Utilities.newBlob(bytes, f.type || 'application/octet-stream', fname));
      links.push(file.getUrl());
    });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = getRecordSheet_(ss);
    const byNo = {};
    (data.items || []).forEach(it => { byNo[it.no] = it; });

    const row = [new Date(), String(data.unit).trim(), String(data.name).trim(), "'" + String(data.phone || '').trim()];
    let allOk = true;
    const needs = [];
    CONFIG.ITEMS.forEach(it => {
      const r = byNo[it.no] || {};
      const ok = !!r.ok;
      const add = Math.max(0, parseInt(r.add, 10) || 0);
      if (!ok) allOk = false;
      if (add > 0) needs.push(`${it.no}.${it.name}×${add}`);
      row.push(ok ? 'V' : '', add || '');
    });
    row.push(allOk && !needs.length ? '是' : '否', needs.join('\n'), String(data.note || '').trim(), links.join('\n'));
    sh.appendRow(row);
    rebuildStats_(ss);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, files: links.length };
}

// ===== 統計 =====
function rebuildStats() {
  rebuildStats_(SpreadsheetApp.getActiveSpreadsheet());
}

function rebuildStats_(ss) {
  const rec = getRecordSheet_(ss);
  const st = getStatsSheet_(ss);
  const n = Math.max(0, rec.getLastRow() - 1);
  const values = n ? rec.getRange(2, 1, n, rec.getLastColumn()).getValues() : [];
  const units = new Set(values.map(r => r[1]));
  const allOkIdx = 4 + CONFIG.ITEMS.length * 2;
  const allOkCount = values.filter(r => r[allOkIdx] === '是').length;

  const out = [];
  out.push([CONFIG.TITLE + '｜試務用品清點統計', '', '', '', '', '']);
  out.push(['更新時間', Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss'), '', '', '', '']);
  out.push(['回報筆數', n, '回報單位數', units.size, '全部正確且免增補', allOkCount]);
  out.push(['', '', '', '', '', '']);
  out.push(['項目', '類別', '品項', '勾選數量正確', '未勾選', '需增補合計']);
  CONFIG.ITEMS.forEach((it, i) => {
    const okCol = 4 + i * 2, addCol = okCol + 1;
    let ok = 0, add = 0;
    values.forEach(r => {
      if (r[okCol] === 'V') ok++;
      add += Number(r[addCol]) || 0;
    });
    out.push([it.no, it.group, it.name, ok, n - ok, add]);
  });

  out.push(['', '', '', '', '', '']);
  out.push(['各單位最新回報', '', '', '', '', '']);
  out.push(['單位／班級', '經辦人', '聯絡電話', '最後送出時間', '全部正確', '需增補項目']);
  const latest = {};
  values.forEach(r => { latest[r[1]] = r; }); // 後送出的覆蓋前面
  Object.keys(latest).sort().forEach(u => {
    const r = latest[u];
    out.push([u, r[2], r[3], r[0], r[allOkIdx], r[allOkIdx + 1]]);
  });

  st.clear();
  st.getRange(1, 1, out.length, 6).setValues(out);
  st.getRange('A1').setFontSize(14).setFontWeight('bold');
  st.getRange('A3:F3').setFontWeight('bold');
  st.getRange(5, 1, 1, 6).setFontWeight('bold').setBackground('#1f4e79').setFontColor('#fff');
  const h2 = 5 + CONFIG.ITEMS.length + 3;
  st.getRange(h2 - 1, 1).setFontWeight('bold');
  st.getRange(h2, 1, 1, 6).setFontWeight('bold').setBackground('#1f4e79').setFontColor('#fff');
  st.getRange(6, 6, CONFIG.ITEMS.length, 1).setFontColor('#c00000').setFontWeight('bold');
  if (out.length > h2) st.getRange(h2 + 1, 4, out.length - h2, 1).setNumberFormat('yyyy/MM/dd HH:mm');
  st.setColumnWidth(3, 300);
  st.setColumnWidth(6, 320);
  st.getRange(1, 1, out.length, 6).setWrap(true).setVerticalAlignment('middle');
  st.getRange('A1:A2').setWrap(false);
}

/** 試算表選單 */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('清點回報')
    .addItem('重新計算統計', 'rebuildStats')
    .addItem('初始化（建立工作表與資料夾）', 'setup')
    .addToUi();
}
