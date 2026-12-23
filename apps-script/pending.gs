/* ============================================================
   reel2map 網頁顯示/補充「待確認」清單用的 action=pending
   安裝方式同 setmeta.gs：
   1. Apps Script 編輯器左邊「檔案 +」→ 指令碼，命名 pending，貼上這整個檔案
   2. 在原本 Code.gs 的 doGet(e) 開頭（跟 setmeta 那行放一起即可）加上：
        if (e.parameter.action === 'pending') return pending_(e);
   3. 管理部署作業 → 既有部署的鉛筆 → 版本選「新版本」→ 部署
      （不要按「新增部署作業」，會換網址）

   PENDING_KEY 會寫在公開的 index.html 裡，所以只能讀「待確認」狀態的列、
   寫入「補充資料」欄，不能動狀態、不能新增/刪除地點、不能存取其他 action。
   這個檔案不依賴 Code.gs 或 setmeta.gs 的任何常數/函式，名稱都加了 PENDING_ 前綴避免撞名。
   ============================================================ */

const PENDING_KEY = 'r2m-pending-4hT8mZqL';
// 每個人的「待處理」分頁所在試算表；who 由網頁帶，沒帶就是 lolo
const PENDING_SHEETS = {
  lolo: { id: '1XDfQCMDZFpRuRJbL-RVOxIa7hZpnfy9cs6QrqW7idyg', sheet: '待處理' },
  jun:  { id: '156cfCE8yQ5xQJSX5i6g8bJRxCmARRWFFc4WO0tELvH4', sheet: '待處理' },
};

function pendingSheet_(who) {
  const cfg = PENDING_SHEETS.hasOwnProperty(who) ? PENDING_SHEETS[who] : PENDING_SHEETS.lolo;
  return SpreadsheetApp.openById(cfg.id).getSheetByName(cfg.sheet);
}

function pending_(e) {
  const p = e.parameter;
  if (p.key !== PENDING_KEY) return pendingText_('forbidden');
  if (p.op === 'save') return savePendingNote_(p);
  return readPending_(p.who);
}

// 讀目前狀態=「待確認」的列：row, ts, url, supplement（補充資料欄，欄位不存在就回空字串）
function readPending_(who) {
  const sheet = pendingSheet_(who);
  if (!sheet) return ContentService.createTextOutput('[]').setMimeType(ContentService.MimeType.JSON);
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return ContentService.createTextOutput('[]').setMimeType(ContentService.MimeType.JSON);
  const header = data[0].map(h => String(h).trim());
  const iStatus = header.indexOf('狀態'), iUrl = header.indexOf('影片連結'), iTs = header.indexOf('時間戳記');
  const iSup = header.indexOf('補充資料');   // 欄位還沒建立過就是 -1，當作還沒有人補充
  const out = [];
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][iStatus] || '').trim() !== '待確認') continue;
    out.push({
      row: r + 1,
      ts: data[r][iTs],
      url: data[r][iUrl],
      supplement: iSup >= 0 ? String(data[r][iSup] || '') : ''
    });
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// 寫入「補充資料」欄（欄位不存在就自動在最右邊補上標題）；
// 只能寫這一欄，且只能寫目前仍是「待確認」狀態的列，避免動到已處理好的資料
function savePendingNote_(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = pendingSheet_(p.who);
    const rowNum = parseInt(p.row, 10);
    if (!sheet || !rowNum || rowNum <= 1 || rowNum > sheet.getLastRow()) return pendingText_('bad row');

    const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const iStatus = header.indexOf('狀態');
    if (String(sheet.getRange(rowNum, iStatus + 1).getValue() || '').trim() !== '待確認') {
      return pendingText_('not pending');
    }

    let col = header.indexOf('補充資料');
    if (col < 0) { col = header.length; sheet.getRange(1, col + 1).setValue('補充資料'); }
    const cell = sheet.getRange(rowNum, col + 1);
    cell.setNumberFormat('@');   // 純文字，避免地址裡的數字被轉格式
    cell.setValue(pendingSanitize_(p.note || ''));
    return pendingText_('ok');
  } finally {
    lock.releaseLock();
  }
}

function pendingText_(s) { return ContentService.createTextOutput(s); }
// 開頭是 = + - @ 的字串前面加單引號，避免被當成公式
function pendingSanitize_(v) {
  v = String(v || '');
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
