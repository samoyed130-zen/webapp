const SHEET_ID = '1t4Be0IFM0UzgkG_A9zgqUDP9lsfbHj_x5f6bAMn2EpM';
const SHEET_NAME = '学習メモ';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('学習メモ掲示板');
}

function getSheet_() {
  const book = SpreadsheetApp.openById(SHEET_ID);
  let sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = book.insertSheet(SHEET_NAME);
    sheet.appendRow(['日時', '名前', '学習メモ']);
  }
  return sheet;
}

function getNotes() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_();
    const last = sheet.getLastRow();
    if (last < 2) return [];
    const start = Math.max(2, last - 49);
    return sheet.getRange(start, 1, last - start + 1, 3).getValues().reverse().map(function (row) {
      return {
        date: row[0] instanceof Date ? Utilities.formatDate(row[0], 'Asia/Tokyo', 'yyyy/MM/dd HH:mm') : String(row[0]),
        name: String(row[1]), text: String(row[2])
      };
    });
  } finally {
    lock.releaseLock();
  }
}

function addNote(name, text) {
  name = String(name || '').trim();
  text = String(text || '').trim();
  if (!name || name.length > 20 || !text || text.length > 200) {
    throw new Error('名前は1〜20文字、メモは1〜200文字で入力してください。');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_();
    // 数式として解釈される入力は文字列として保存する。
    const safe = function (value) { return /^[=+@-]/.test(value) ? "'" + value : value; };
    sheet.appendRow([new Date(), safe(name), safe(text)]);
  } finally {
    lock.releaseLock();
  }
  return getNotes();
}
