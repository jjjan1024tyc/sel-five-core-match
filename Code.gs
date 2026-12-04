/**
 * 認識 SEL 五大核心｜配對挑戰 — 成績上傳（Google Apps Script）
 *
 * 使用方式：
 * 1. 建立一份 Google 試算表，選「擴充功能 → Apps Script」，建立綁定在這份試算表的專案。
 * 2. 把這個檔案的內容貼到 Code.gs；新增 HTML 檔，命名為「index」，貼上 index.html 的內容。
 * 3. 「部署 → 新增部署作業 → 網頁應用程式」
 *    執行身分：我
 *    存取權：「（學校網域）中的所有人」
 * 4. 把部署後的網址給學生。學生用學校帳號開啟，成績會寫進這份試算表的「成績」工作表。
 *
 * 之後修改程式時，請用「部署 → 管理部署作業 → 編輯 → 版本：新版本」更新，網址才不會改變。
 */

const SHEET_NAME = '成績';
const LEVEL_TITLES = ['一句話口訣', '關鍵動作', '白話定義', '日常情境1', '日常情境2'];
const HEADER = ['上傳時間', '帳號', '完成關數', '總分'].concat(LEVEL_TITLES);
const FIRST_SCORE_COL = 5;   // E 欄開始是各關分數

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('認識 SEL 五大核心｜配對挑戰')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADER);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** 找出這個帳號在第幾列（找不到回傳 -1） */
function findRow_(sheet, email) {
  const last = sheet.getLastRow();
  if (last < 2) return -1;
  const emails = sheet.getRange(2, 2, last - 1, 1).getValues();
  for (let i = 0; i < emails.length; i++) {
    if (emails[i][0] === email) return i + 2;
  }
  return -1;
}

function readScores_(sheet, rowNum) {
  if (rowNum === -1) return LEVEL_TITLES.map(function () { return ''; });
  return sheet.getRange(rowNum, FIRST_SCORE_COL, 1, LEVEL_TITLES.length).getValues()[0]
    .map(function (v) { return v === '' ? '' : Number(v) || 0; });
}

/**
 * 網頁打開時呼叫一次：回傳帳號和之前的成績。
 * 把「取得帳號」和「讀回成績」合併成一次呼叫，減少同時上課時的伺服器負擔。
 * 回傳 { email, scores: [5 關分數，沒玩過是 ''] }
 */
function getInit() {
  const email = Session.getActiveUser().getEmail();
  if (!email) return { email: '', scores: [] };
  const sheet = getSheet_();
  return { email: email, scores: readScores_(sheet, findRow_(sheet, email)) };
}

/**
 * 儲存成績。每位學生一列，以帳號辨識。
 * 每一關都只保留最高分：新分數比原本低時不會覆蓋。
 * data = { scores: [5 關分數，沒過關是 ''] }
 * 回傳合併後的 { scores, total, solved }
 */
function saveScores(data) {
  const email = Session.getActiveUser().getEmail();   // 帳號以伺服器取得的為準
  if (!email) throw new Error('未取得學校帳號');

  const incoming = (data && Array.isArray(data.scores)) ? data.scores : [];
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);   // 多人同時上傳時排隊，最多等 30 秒
  try {
    const sheet = getSheet_();
    const rowNum = findRow_(sheet, email);
    const old = readScores_(sheet, rowNum);

    const merged = LEVEL_TITLES.map(function (_, i) {
      const a = old[i], b = incoming[i];
      const nb = (b === '' || b === null || b === undefined) ? '' : Math.max(0, Math.min(100, Number(b) || 0));
      if (a === '') return nb;
      if (nb === '') return a;
      return Math.max(a, nb);
    });
    const solved = merged.filter(function (v) { return v !== ''; }).length;
    const total = merged.reduce(function (s, v) { return s + (v === '' ? 0 : v); }, 0);
    const row = [new Date(), email, solved, total].concat(merged);

    if (rowNum === -1) sheet.appendRow(row);
    else sheet.getRange(rowNum, 1, 1, row.length).setValues([row]);
    return { scores: merged, total: total, solved: solved };
  } finally {
    lock.releaseLock();
  }
}
