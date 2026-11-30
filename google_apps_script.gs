/**
 * 國立空中大學 115上《AI時代的中文敘事與思辨》第 11 組
 * 免費雲端即時投票＋留言板後端（Google Apps Script）
 *
 * 【1 分鐘啟用步驟】
 * 1. 到 https://sheets.new 建立一個新的 Google 試算表（可命名為：CH101第11組討論與投票）。
 * 2. 點選上方選單「擴充功能」→「Apps Script」。
 * 3. 把原本裡面的程式碼全刪掉，貼上這整份程式碼，按 Ctrl+S 存檔。
 * 4. 點選右上角「部署」→「新增部署作業」：
 *    - 選取類型：網頁應用程式
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 5. 點「部署」並授權，複製產生的「網頁應用程式網址」（https://script.google.com/macros/s/.../exec）。
 * 6. 將網址貼到 repo 裡的 config.js -> API_URL，推送後全班即可免登入即時同步投票與討論！
 */

function getOrCreateSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let voteSheet = ss.getSheetByName('Votes');
  if (!voteSheet) {
    voteSheet = ss.insertSheet('Votes');
    voteSheet.appendRow(['timestamp', 'choice', 'voter']);
  }
  let msgSheet = ss.getSheetByName('Messages');
  if (!msgSheet) {
    msgSheet = ss.insertSheet('Messages');
    msgSheet.appendRow(['timestamp', 'author', 'category', 'content']);
  }
  return { voteSheet, msgSheet };
}

function buildState() {
  const { voteSheet, msgSheet } = getOrCreateSheets();
  const vRows = voteSheet.getDataRange().getValues().slice(1);
  let countA = 0;
  let countB = 0;
  vRows.forEach(function (r) {
    if (r[1] === 'A') countA++;
    if (r[1] === 'B') countB++;
  });

  const mRows = msgSheet.getDataRange().getValues().slice(1);
  const messages = mRows
    .filter(function (r) { return r[3]; })
    .map(function (r) {
      return {
        timestamp: r[0],
        author: String(r[1] || '匿名同學'),
        category: String(r[2] || '組員討論'),
        content: String(r[3] || '')
      };
    })
    .reverse()
    .slice(0, 120);

  return { ok: true, votes: { A: countA, B: countB }, messages: messages };
}

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify(buildState()))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const payload = JSON.parse(e.postData.contents || '{}');
    const { voteSheet, msgSheet } = getOrCreateSheets();
    const now = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm');

    if (payload.type === 'vote' && (payload.choice === 'A' || payload.choice === 'B')) {
      const voter = String(payload.voter || '匿名同學').slice(0, 30);
      voteSheet.appendRow([now, payload.choice, voter]);
    } else if (payload.type === 'message') {
      const author = String(payload.author || '').trim().slice(0, 30);
      const category = String(payload.category || '組員討論').slice(0, 20);
      const content = String(payload.content || '').trim().slice(0, 500);
      if (author && content) {
        msgSheet.appendRow([now, author, category, content]);
      }
    }

    return ContentService
      .createTextOutput(JSON.stringify(buildState()))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
