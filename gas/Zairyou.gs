// =============================================
// H23-H30 材料デスク管理スプレッドシート用 GAS
// =============================================

const SHEET_NAME = 'H23_H30材料データ';
const SUPPLIER_COL = 1;
const DATA_START_ROW = 5;

// =============================================
// メニュー登録
// =============================================
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('材料デスク')
      .addItem('▶ ボタンをシートに配置（初回のみ）', 'setupButtons')
      .addSeparator()
      //.addItem('📊 前月計を挿入（M列を選択してから実行）', '塗りつぶしと計算')
      .addItem('🔢 K・L・M列に数式を設定', 'setupFormulas')
      //.addItem('✅ 差額のある行のO列に✓を一括入力', 'checkIncorrectRows')
      .addSeparator()
      //.addItem('🎨 全シートの書式を一括設定（H〜M列）', 'formatAllSheets')
      .addToUi();
  } catch(e) {}
}

// =============================================
// onEdit: L列に「計」を含む文字を入力したとき
// 直前の月計行を探してM列にSUMIFを自動設定
// 見つからない場合は3行目から集計
// =============================================
function onEdit(e) {
  if (!e) return;
  const range = e.range;
  const sheet = range.getSheet();
  const row = range.getRow();
  const col = range.getColumn();
  const val = e.value;

  // E2のチェックボックスクリック → 一番下の行へジャンプ
  if (row === 2 && col === 5 && val === 'TRUE') {
    jumpToLastRow();
    range.setValue(false);
    return;
  }

  if (col !== 12 || row < DATA_START_ROW) return;
  if (!val || val.indexOf('計') === -1) return;

  const searchRows = row - DATA_START_ROW;
  let sumStartRow = 3; // 見つからなければ3行目から

  if (searchRows > 0) {
    const upperValues = sheet.getRange(DATA_START_ROW, 12, searchRows, 1).getDisplayValues();
    for (let i = upperValues.length - 1; i >= 0; i--) {
      const cellVal = upperValues[i][0];
      if (cellVal && cellVal.indexOf('計') !== -1) {
        sumStartRow = i + DATA_START_ROW + 1;
        break;
      }
    }
  }

  const sumEndRow = row - 1;
  if (sumStartRow <= sumEndRow) {
    sheet.getRange(row, 13).setFormula('=SUMIF(M' + sumStartRow + ':M' + sumEndRow + ',"<>0")');
    sheet.getRange(row, 1, 1, 13).setBackground('#FCD5B4');
    SpreadsheetApp.getActiveSpreadsheet().toast(
      'M' + sumStartRow + ':M' + sumEndRow + ' を集計しました。', '自動集計', 3
    );
  }
}

// =============================================
// 一番下の行へジャンプ（B列基準）
// =============================================
function jumpToLastRow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ws = ss.getActiveSheet();

  const bValues = ws.getRange(3, 2, ws.getLastRow() - 2, 1).getValues();
  let lastRow = 3;
  for (let r = bValues.length - 1; r >= 0; r--) {
    if (bValues[r][0] !== '' && bValues[r][0] !== null) {
      lastRow = r + 3;
      break;
    }
  }

  ws.setActiveRange(ws.getRange(lastRow, 2));
  ss.toast('B' + lastRow + ' へジャンプしました。', '完了', 2);
}

// =============================================
// 初期セットアップ
// =============================================
function setupButtons() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ws = ss.getActiveSheet();

  // E2：一番下の行へジャンプボタン（チェックボックス）
  const jumpBtn = ws.getRange(2, 5);
  jumpBtn.insertCheckboxes();
  jumpBtn.setBackground('#34A853');
  jumpBtn.setHorizontalAlignment('center');
  jumpBtn.setNote('クリックでシートの一番下の行へジャンプ');
  ws.setRowHeight(2, 24);

  ss.toast('ボタンを配置しました。', '設置完了', 4);
}

// =============================================
// 前月計を挿入
// =============================================
function 塗りつぶしと計算() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ws = ss.getActiveSheet();
  const sel = ss.getActiveRange();

  if (sel.getColumn() > 13 || sel.getLastColumn() < 13) {
    ss.toast('M列を選択してから実行してください。', '⚠️ エラー', 4);
    return;
  }

  const startRow = sel.getRow();
  const endRow = sel.getLastRow();
  const summaryRow = endRow + 1;
  const blankRow = summaryRow + 1;

  const now = new Date();
  let prevMonth = now.getMonth();
  let reiwaYear = now.getFullYear() - 2018;
  if (prevMonth === 0) { prevMonth = 12; reiwaYear--; }
  const label = 'R' + reiwaYear + '.' + String(prevMonth).padStart(2, '0') + '月計';
  const supplierVal = ws.getRange(startRow, 1).getValue();

  ws.getRange(summaryRow, 13).setFormula('=SUMIF(M' + startRow + ':M' + endRow + ',"<>0")');
  ws.getRange(summaryRow, 1, 1, 13).setBackground('#FCD5B4');
  ws.getRange(summaryRow, 12).setValue(label);
  ws.insertRowAfter(summaryRow);
  ws.getRange(blankRow, 1, 1, 13).setBackground(null);
  if (supplierVal) ws.getRange(blankRow, 1).setValue(supplierVal);

  ss.toast(label + ' を挿入しました。', '完了', 4);
}

// =============================================
// K・L・M列に数式を一括設定
// rounddownSheets に記載あり → 切り捨て（ROUNDDOWN）
// rounddownSheets に記載なし → 四捨五入（ROUND）
// halfUpSheets に記載あり → .5 は繰り上げ（ROUNDUP）
// =============================================
function setupFormulas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ws = ss.getActiveSheet();
  const sheetName = ws.getName();

  const rounddownSheets = ['日本ｽﾃﾝﾚｽ', '清水特殊鋼'];
  const halfUpSheets = ['清水特殊鋼'];
  const isRounddown = rounddownSheets.indexOf(sheetName) !== -1;
  const shouldRoundHalfUp = halfUpSheets.indexOf(sheetName) !== -1;
  const roundMethod = isRounddown ? 'ROUNDDOWN' : 'ROUND';

  const allValues = ws.getRange(3, 1, ws.getLastRow() - 2, 13).getValues();
  let lastRow = 3;
  for (let r = allValues.length - 1; r >= 0; r--) {
    const hasContent = allValues[r].some(function(v) { return v !== '' && v !== null; });
    if (hasContent) { lastRow = r + 3; break; }
  }

  const FORMULA_START_ROW = 3;
  const lData = ws.getRange(FORMULA_START_ROW, 12, lastRow - FORMULA_START_ROW + 1, 1).getValues();
  // L列に既に数式が入っているか判定するため取得
  const lFormulas = ws.getRange(FORMULA_START_ROW, 12, lastRow - FORMULA_START_ROW + 1, 1).getFormulas();

  let count = 0;
  for (let i = 0; i < lData.length; i++) {
    const row = i + FORMULA_START_ROW;
    const lVal = lData[i][0];
    if (typeof lVal === 'string' && lVal.includes('計')) continue;

    // すでにL列に数式が設定されている行はスキップ
    if (lFormulas[i][0] && lFormulas[i][0].indexOf('=') === 0) continue;

    ws.getRange(row, 11).setFormula(
      '=IFERROR(IF(IFERROR(SEARCH("立替運賃",C' + row + '),0)>0,J' + row +
      ',IF(AND(H' + row + '<>"",OR(I' + row + '="",I' + row + '=0)),J' + row +
      ',IF(OR(14177=0,L' + row + '/H' + row + '=0),"",ROUND(L' + row + '/H' + row + ',3)))),"")'
    );
    ws.getRange(row, 12).setFormula(
      '=IFERROR(IF(IFERROR(SEARCH("立替運賃",C' + row + '),0)>0,J' + row +
      ',IF(AND(H' + row + '<>"",OR(I' + row + '="",I' + row + '=0)),ROUND(H' + row + '*J' + row + ',1),' +
      'IF(OR(I' + row + '="",I' + row + '=0),"",IF(O' + row + '="✓",ROUND(H' + row + '*J' + row + ',1),ROUND(I' + row + '*J' + row + ',1))))),"")'
    );
    const roundedValueExpression = shouldRoundHalfUp
      ? 'IF(MOD(L' + row + ',1)=0.5,ROUNDUP(L' + row + ',0),' + roundMethod + '(L' + row + ',0))'
      : roundMethod + '(L' + row + ',0)';

    ws.getRange(row, 13).setFormula(
      '=IFERROR(IF(IFERROR(SEARCH("立替運賃",C' + row + '),0)>0,J' + row +
      ',IF(L' + row + '=0,"",' + roundedValueExpression + ')),"")'
    );
    count++;
    if (count % 500 === 0) {
      SpreadsheetApp.flush();
      ss.toast(count + ' 行処理中...', '数式設定中', 2);
    }
  }

  SpreadsheetApp.flush();
  // toastの表示もisRounddownで判定（正確に表示）
  ss.toast(count + ' 行に数式を設定しました（' + (isRounddown ? '切り捨て' : '四捨五入') + '）。既存の数式行はスキップしています。', '完了', 5);
}

// =============================================
// S列が✕の行のO列に✓を一括入力
// =============================================
function checkIncorrectRows() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ws = ss.getActiveSheet();
  const lastRow = ws.getLastRow();

  if (lastRow < DATA_START_ROW) {
    ss.toast('データが存在しません。', '⚠️', 3);
    return;
  }

  const sData = ws.getRange(DATA_START_ROW, 19, lastRow - DATA_START_ROW + 1, 1).getValues();
  const oRange = ws.getRange(DATA_START_ROW, 15, lastRow - DATA_START_ROW + 1, 1);
  const oData = oRange.getValues();

  let count = 0;
  for (let i = 0; i < sData.length; i++) {
    if (sData[i][0] === '✕' || sData[i][0] === 'X') {
      oData[i][0] = '✓';
      count++;
    }
  }

  oRange.setValues(oData);
  SpreadsheetApp.flush();
  ss.toast(count + ' 件のO列に「✓」を入力しました。', '一括入力完了', 5);
}

// =============================================
// 全シート書式を一括設定
// =============================================
function formatAllSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.getSheets().forEach(function(sheet) {
    const lastRow = sheet.getLastRow();
    if (lastRow < 3) return;
    const numRows = lastRow - 2;
    sheet.getRange(3, 8, numRows, 6).setHorizontalAlignment('right');
    sheet.getRange(3, 8,  numRows, 1).setNumberFormat('#,##0');
    sheet.getRange(3, 9,  numRows, 1).setNumberFormat('#,##0.00');
    sheet.getRange(3, 10, numRows, 1).setNumberFormat('#,##0.00');
    sheet.getRange(3, 11, numRows, 1).setNumberFormat('#,##0.00');
    sheet.getRange(3, 12, numRows, 1).setNumberFormat('#,##0.0');
    sheet.getRange(3, 13, numRows, 1).setNumberFormat('#,##0');
  });
  ss.toast('全シートのH〜M列の書式を設定しました。', '書式設定完了', 5);
}
