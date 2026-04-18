// ===== 立替くん - Google Apps Script =====
// このコードをGoogle Apps Scriptに貼り付けてデプロイしてください

const SHEET_NAME = '立替記録';

function doGet(e) {
  const action = e.parameter.action;

  if (action === 'add') {
    return addRecord(e.parameter);
  } else if (action === 'list') {
    return getRecords();
  }

  return ContentService.createTextOutput('立替くん API').setMimeType(ContentService.MimeType.TEXT);
}

function addRecord(params) {
  const sheet = getSheet();
  sheet.appendRow([
    params.date || '',
    params.name || '',
    Number(params.amount) || 0,
    params.method || '',
    params.memo || '',
    new Date()
  ]);

  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getRecords() {
  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();

  // ヘッダー行をスキップ、新しい順に並べ替え
  const records = rows.slice(1).reverse().map(row => ({
    date: row[0],
    name: row[1],
    amount: row[2],
    method: row[3],
    memo: row[4],
    createdAt: row[5]
  }));

  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', records }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    // ヘッダー行を追加
    sheet.appendRow(['日付', '名目', '金額', '支払い方法', 'メモ', '記録日時']);
    sheet.setFrozenRows(1);

    // ヘッダーのスタイル
    const headerRange = sheet.getRange(1, 1, 1, 6);
    headerRange.setBackground('#4f46e5');
    headerRange.setFontColor('#ffffff');
    headerRange.setFontWeight('bold');

    // 列幅の調整
    sheet.setColumnWidth(1, 100);
    sheet.setColumnWidth(2, 180);
    sheet.setColumnWidth(3, 100);
    sheet.setColumnWidth(4, 140);
    sheet.setColumnWidth(5, 200);
    sheet.setColumnWidth(6, 160);
  }

  return sheet;
}
