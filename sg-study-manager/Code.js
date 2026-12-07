/**
 * 情報セキュリティマネジメント試験 学習・用語管理ダッシュボード (GAS Backend)
 */

const SHEET_NAME = '演習履歴';
const HEADERS = ['No.', '正誤', '分野名', '大分類', '中分類', '出典', '学習日', '復習済', '復習メモ'];

const TERM_SHEET_NAME = '用語管理';
const TERM_HEADERS = ['用語ID', '用語名', '意味・ポイント', '分野名', '大分類', '中分類', '関連問題No', '関連出典', '理解度', '最終確認日'];

const WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbw1535GBTeYOjaEMsA0BU3Ar5s8zFAHaay94bTymC8/exec';

function doGet(e) {
  initSheetIfNeeded();
  initTermSheetIfNeeded();
  const template = HtmlService.createTemplateFromFile('index');
  return template.evaluate()
    .setTitle('情報セキュリティマネジメント試験 学習・用語管理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function initSheetIfNeeded() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setBackground('#1e293b')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function initTermSheetIfNeeded() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(TERM_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(TERM_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, TERM_HEADERS.length).setValues([TERM_HEADERS]);
    sheet.getRange(1, 1, 1, TERM_HEADERS.length)
      .setBackground('#312e81')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * スプレッドシートから全学習データ＆用語データを一括取得してフロントエンドへ返す
 */
function getDashboardData() {
  try {
    const sheet = initSheetIfNeeded();
    const termSheet = initTermSheetIfNeeded();
    const sheetUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();

    // 1. 演習履歴の取得
    const records = [];
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const numRows = lastRow - 1;
      const values = sheet.getRange(2, 1, numRows, HEADERS.length).getDisplayValues();
      const formulas = sheet.getRange(2, 6, numRows, 1).getFormulas(); // F列(出典)

      for (let i = 0; i < numRows; i++) {
        const row = values[i];
        if (!row[0] && !row[5]) continue;

        const rowIndex = i + 2;
        const formula = formulas[i][0];
        const parsedSource = extractLinkAndTitle(formula, row[5]);

        records.push({
          rowIndex: rowIndex,
          no: String(row[0]),
          result: String(row[1]),
          field: String(row[2]),
          major: String(row[3]),
          minor: String(row[4]),
          title: parsedSource.title,
          url: parsedSource.url,
          date: String(row[6]),
          reviewed: row[7] === 'TRUE' || row[7] === 'true' || row[7] === '済' || row[7] === '○',
          memo: String(row[8] || '')
        });
      }
    }

    // 2. 用語管理データの取得
    const terms = getTermsInternal(termSheet);

    return {
      records: records,
      terms: terms,
      sheetUrl: sheetUrl
    };
  } catch (err) {
    console.error('getDashboardData Error:', err);
    throw new Error('データ取得中にエラーが発生しました: ' + err.message);
  }
}

function getTermsInternal(termSheet) {
  const sheet = termSheet || initTermSheetIfNeeded();
  const lastRow = sheet.getLastRow();
  const terms = [];
  if (lastRow <= 1) return terms;

  const numRows = lastRow - 1;
  const values = sheet.getRange(2, 1, numRows, TERM_HEADERS.length).getDisplayValues();

  for (let i = 0; i < numRows; i++) {
    const row = values[i];
    if (!row[0] && !row[1]) continue;

    terms.push({
      rowIndex: i + 2,
      id: String(row[0]),
      name: String(row[1]),
      meaning: String(row[2]),
      field: String(row[3]),
      major: String(row[4]),
      minor: String(row[5]),
      questionNos: String(row[6]),
      sources: String(row[7]),
      level: String(row[8] || '要復習'),
      lastReviewed: String(row[9] || '')
    });
  }
  return terms;
}

/**
 * =HYPERLINK("url","title") からURLとタイトルを抽出
 */
function extractLinkAndTitle(formula, displayVal) {
  const target = formula || String(displayVal || '');
  const match = target.match(/=HYPERLINK\(\s*"([^"]+)"\s*,\s*"([^"]+)"\s*\)/i);
  if (match) {
    return { url: match[1], title: match[2] };
  }
  return { url: '', title: String(displayVal || '') };
}

function updateReviewStatus(rowIndex, isReviewed) {
  const sheet = initSheetIfNeeded();
  sheet.getRange(rowIndex, 8).setValue(isReviewed ? true : false);
  return { success: true, rowIndex: rowIndex, reviewed: isReviewed };
}

function updateMemo(rowIndex, memoText) {
  const sheet = initSheetIfNeeded();
  sheet.getRange(rowIndex, 9).setValue(memoText);
  return { success: true, rowIndex: rowIndex, memo: memoText };
}

/**
 * 用語の新規登録（同名用語が既にある場合は関連問題No・出典を自動マージ）
 */
function saveTerm(termObj) {
  const sheet = initTermSheetIfNeeded();
  const existingTerms = getTermsInternal(sheet);
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');

  const inputName = String(termObj.name || '').trim();
  if (!inputName) throw new Error('用語名を入力してください。');

  // 既存用語との重複チェック（大文字小文字を無視して一致判定）
  const normalizedInput = inputName.toLowerCase();
  const duplicate = existingTerms.find(t => t.name.trim().toLowerCase() === normalizedInput);

  if (duplicate) {
    const rIdx = duplicate.rowIndex;
    // 意味が新しく入力されていれば追記または更新
    let updatedMeaning = duplicate.meaning;
    if (termObj.meaning && termObj.meaning.trim() !== '' && termObj.meaning.trim() !== duplicate.meaning) {
      updatedMeaning = duplicate.meaning
        ? `${duplicate.meaning}\n【補足】${termObj.meaning.trim()}`
        : termObj.meaning.trim();
    }

    // 関連問題Noのマージ
    const qNoSet = new Set(duplicate.questionNos.split(',').map(s => s.trim()).filter(Boolean));
    if (termObj.questionNo) qNoSet.add(String(termObj.questionNo).trim());
    const mergedQNos = Array.from(qNoSet).join(', ');

    // 関連出典のマージ
    const srcSet = new Set(duplicate.sources.split(',').map(s => s.trim()).filter(Boolean));
    if (termObj.source) srcSet.add(String(termObj.source).trim());
    const mergedSources = Array.from(srcSet).join(', ');

    const newLevel = termObj.level || duplicate.level || '要復習';

    sheet.getRange(rIdx, 3).setValue(updatedMeaning);
    sheet.getRange(rIdx, 7, 1, 4).setValues([[mergedQNos, mergedSources, newLevel, today]]);

    return {
      merged: true,
      terms: getTermsInternal(sheet)
    };
  }

  // 新規採番（T-001形式）
  let maxNum = 0;
  existingTerms.forEach(t => {
    const m = t.id.match(/^T-(\d+)$/);
    if (m) {
      const n = parseInt(m[1], 10);
      if (n > maxNum) maxNum = n;
    }
  });
  const newId = 'T-' + ('000' + (maxNum + 1)).slice(-3);

  const newRow = [
    newId,
    inputName,
    String(termObj.meaning || '').trim(),
    String(termObj.field || '').trim(),
    String(termObj.major || '').trim(),
    String(termObj.minor || '').trim(),
    String(termObj.questionNo || '').trim(),
    String(termObj.source || '').trim(),
    String(termObj.level || '要復習'),
    today
  ];

  sheet.appendRow(newRow);

  return {
    merged: false,
    terms: getTermsInternal(sheet)
  };
}

/**
 * 既存用語の内容・理解度の更新
 */
function updateTerm(termId, updates) {
  const sheet = initTermSheetIfNeeded();
  const terms = getTermsInternal(sheet);
  const target = terms.find(t => t.id === termId);
  if (!target) throw new Error('対象の用語が見つかりませんでした。');

  const rIdx = target.rowIndex;
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');

  const newName = updates.name !== undefined ? String(updates.name).trim() : target.name;
  const newMeaning = updates.meaning !== undefined ? String(updates.meaning).trim() : target.meaning;
  const newField = updates.field !== undefined ? String(updates.field).trim() : target.field;
  const newMajor = updates.major !== undefined ? String(updates.major).trim() : target.major;
  const newMinor = updates.minor !== undefined ? String(updates.minor).trim() : target.minor;
  const newLevel = updates.level !== undefined ? String(updates.level) : target.level;
  const newDate = updates.updateDate ? today : target.lastReviewed;

  sheet.getRange(rIdx, 2, 1, 5).setValues([[newName, newMeaning, newField, newMajor, newMinor]]);
  sheet.getRange(rIdx, 9, 1, 2).setValues([[newLevel, newDate]]);

  return {
    success: true,
    terms: getTermsInternal(sheet)
  };
}

/**
 * 用語の削除
 */
function deleteTerm(termId) {
  const sheet = initTermSheetIfNeeded();
  const terms = getTermsInternal(sheet);
  const target = terms.find(t => t.id === termId);
  if (!target) throw new Error('対象の用語が見つかりませんでした。');

  sheet.deleteRow(target.rowIndex);
  return {
    success: true,
    terms: getTermsInternal(sheet)
  };
}

function importCsvToSheet(csvText, mode) {
  const sheet = initSheetIfNeeded();
  const rows = Utilities.parseCsv(csvText);
  if (!rows || rows.length <= 1) {
    throw new Error('有効なデータ行が見つかりませんでした。');
  }

  const dataRows = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (r.length < 6 || (!r[0] && !r[5])) continue;

    const sourceCell = r[5] ? String(r[5]).trim() : '';

    dataRows.push([
      r[0] || '',
      r[1] || '',
      r[2] || '',
      r[3] || '',
      r[4] || '',
      sourceCell,
      r[6] || '',
      false,
      ''
    ]);
  }

  if (dataRows.length === 0) {
    throw new Error('インポート可能な行がありません。');
  }

  if (mode === 'replace' && sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length).clearContent();
  }

  const startRow = mode === 'replace' ? 2 : sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, dataRows.length, HEADERS.length).setValues(dataRows);
  sheet.getRange(startRow, 8, dataRows.length, 1).insertCheckboxes();

  return getDashboardData();
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('SG学習アプリ')
    .addItem('アプリを開く（URL案内）', 'showAppUrlDialog')
    .addToUi();
}

function showAppUrlDialog() {
  const html = HtmlService.createHtmlOutput(`
    <div style="font-family: sans-serif; padding: 8px;">
      <p style="font-size: 13px; margin-bottom: 8px;">以下のURLから学習ダッシュボードを開けます：</p>
      <input type="text" value="${WEB_APP_URL}" readonly
             style="width: 100%; padding: 6px; font-size: 12px; margin-bottom: 10px;"
             onclick="this.select();">
      <a href="${WEB_APP_URL}" target="_blank"
         style="display: inline-block; padding: 6px 12px; background: #4f46e5; color: #fff; text-decoration: none; border-radius: 6px; font-size: 12px;">
        新しいタブで開く ↗
      </a>
    </div>
  `).setWidth(420).setHeight(150);
  SpreadsheetApp.getUi().showModalDialog(html, '学習ダッシュボード URL');
}