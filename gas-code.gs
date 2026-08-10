// ===== 立替くん - Google Apps Script =====
// このコードをGoogle Apps Scriptに貼り付けてデプロイしてください

const SHEET_NAME = '立替記録';
// 合言葉で保護したい場合はここに文字列を設定してください（空文字なら認証なし）
const PASSPHRASE = '';

function doGet(e) {
  const action = e.parameter.action;

  if (!action) {
    return ContentService.createTextOutput('立替くん API').setMimeType(ContentService.MimeType.TEXT);
  }

  if (PASSPHRASE && e.parameter.pass !== PASSPHRASE) {
    return jsonOutput({ status: 'error', message: '合言葉が正しくありません' });
  }

  switch (action) {
    case 'add':
      return addRecord(e.parameter);
    case 'list':
      return getRecords();
    case 'update':
      return updateRecord(e.parameter);
    case 'settle':
      return setSettled(e.parameter);
    case 'delete':
      return deleteRecord(e.parameter);
  }

  return jsonOutput({ status: 'error', message: '不明な操作です' });
}

function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function addRecord(params) {
  const sheet = getSheet();
  sheet.appendRow([
    params.date || '',
    params.name || '',
    Number(params.amount) || 0,
    params.method || '',
    params.memo || '',
    new Date(),
    false
  ]);

  return jsonOutput({ status: 'ok' });
}

function updateRecord(params) {
  const sheet = getSheet();
  const row = Number(params.id);
  if (!row || row < 2 || row > sheet.getLastRow()) {
    return jsonOutput({ status: 'error', message: '対象の記録が見つかりません' });
  }

  sheet.getRange(row, 1, 1, 5).setValues([[
    params.date || '',
    params.name || '',
    Number(params.amount) || 0,
    params.method || '',
    params.memo || ''
  ]]);

  return jsonOutput({ status: 'ok' });
}

function setSettled(params) {
  const sheet = getSheet();
  const row = Number(params.id);
  if (!row || row < 2 || row > sheet.getLastRow()) {
    return jsonOutput({ status: 'error', message: '対象の記録が見つかりません' });
  }

  sheet.getRange(row, 7).setValue(params.settled === 'true');
  return jsonOutput({ status: 'ok' });
}

function deleteRecord(params) {
  const sheet = getSheet();
  const row = Number(params.id);
  if (!row || row < 2 || row > sheet.getLastRow()) {
    return jsonOutput({ status: 'error', message: '対象の記録が見つかりません' });
  }

  sheet.deleteRow(row);
  return jsonOutput({ status: 'ok' });
}

function getRecords() {
  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();

  // ヘッダー行をスキップ。シート上の行番号をそのままidとして使う（2行目が最初のデータ行）
  const records = rows.slice(1).map((row, i) => ({
    id: i + 2,
    date: row[0],
    name: row[1],
    amount: row[2],
    method: row[3],
    memo: row[4],
    createdAt: row[5],
    settled: row[6] === true
  })).reverse();

  return jsonOutput({ status: 'ok', records });
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    // ヘッダー行を追加
    sheet.appendRow(['日付', '名目', '金額', '支払い方法', 'メモ', '記録日時', '精算済み']);
    sheet.setFrozenRows(1);

    // ヘッダーのスタイル
    const headerRange = sheet.getRange(1, 1, 1, 7);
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
    sheet.setColumnWidth(7, 90);
  } else if (sheet.getLastColumn() < 7) {
    // 既存シート向けの後方互換: 精算済み列がなければ追加
    const cell = sheet.getRange(1, 7);
    cell.setValue('精算済み');
    cell.setBackground('#4f46e5');
    cell.setFontColor('#ffffff');
    cell.setFontWeight('bold');
    sheet.setColumnWidth(7, 90);
  }

  return sheet;
}
