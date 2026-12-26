/**
 * ============================================================
 * Outgoing.gs — 出庫中シート方式の出庫・返却・客先送付・材料整理（2026-12 作り直し）
 *
 * 【考え方】
 *   ・在庫マスタには「倉庫にある材料」だけを置く。出庫で0本になった行は消す（使い切りシートには入れない）。
 *     「済」の行・CO/DM の分割行は作らない。
 *   ・持ち出し中の材料は「出庫中」シートに1出庫＝1行で入れる。返却・使い切りで行を消す。
 *   ・客先送付は「客先送付」シートに残す（出庫中には入れない）。戻りは返却操作の「客先返却」で入れる。
 *   ・持ち出しログは履歴。出庫の行は A列＝出庫ID。返却の行も A列＝出庫ID（記録なし返却は在庫ID）。
 *
 * 【列構成】
 *   在庫マスタ : A ID / B 材質 / C 径 / D 長さ / E 公差 / F 厚さ / G 在庫数 / H ロットNo / I 端材 / J 手配番号 /
 *                K 持出状況(未) / L 最終出庫者 / M 受入ID / N 受入名称 / O ミルシート番号
 *   出庫中     : A 出庫ID / B 材質 / C 径 / D 長さ / E 公差 / F 厚さ / G 持ち出し本数 / H ロットNo / I 端材 /
 *                J 手配番号 / K 出庫区分(専用在庫/フリー/手配番号なし) / L 出庫者 / M 受入ID / N 受入名称 /
 *                O ミルシート番号 / P 出庫日時 / Q 在庫ID / R バッチID
 *   客先送付   : A 送付ID / B〜I 在庫と同じ / J 手配番号(空) / K 状態(送付済/戻りあり) / L 処理者 / M 受入ID /
 *                N 受入名称 / O ミルシート番号 / P 送付日 / Q 送付先 / R 在庫ID / S 戻り日 / T 戻り本数 / U 新ロットNo
 *   使い切り   : A ID / B〜F / G 使い切り本数 / H ロットNo / I 端材 / J 手配番号 / K 持出状況(出庫中/在庫) /
 *                L 最終出庫者 / M 受入ID / N 受入名称 / O ミルシート番号 / P 使い切り日 / Q 使い切り処理
 *   持ち出しログ: A ID / B 材質 / C 径 / D 長さ / E 公差 / F 厚さ / G 本数 / H ロットNo / I 端材 / J 手配番号 /
 *                K 名前 / L 出庫日時 / M 返却日時 / N 区分 / O バッチID
 * ★材料管理アプリ（login-gas/Code.js）も出庫中シート・使い切りシートを読み書きする。列を変えたら両方直すこと。
 * ============================================================
 */

const OUT_SHEET_NAME  = "出庫中";
const SEND_SHEET_NAME = "客先送付";
const CONSUMED_SHEET_NAME = "使い切り";
const OUT_HEADERS  = ["出庫ID","材質","径","長さ","公差","厚さ","持ち出し本数","ロットNo","端材","手配番号","出庫区分","出庫者","受入ID","受入名称","ミルシート番号","出庫日時","在庫ID","バッチID"];
const SEND_HEADERS = ["送付ID","材質","径","長さ","公差","厚さ","送付本数","ロットNo","端材","手配番号","状態","処理者","受入ID","受入名称","ミルシート番号","送付日","送付先","在庫ID","戻り日","戻り本数","新ロットNo"];
const CONSUMED_HEADERS = ["ID","材質","径","長さ","公差","厚さ","使い切り本数","ロットNo","端材","手配番号","持出状況","最終出庫者","受入ID","受入名称","ミルシート番号","使い切り日","使い切り処理"];
const NEW_ALIAS_NOTICE_PROP = "NEW_ALIAS_NOTICES";
// 棚卸しアプリ（login-gas/Code.js の tanaRegisterNewMats_）が新規タブの新しい材質を通称名シートB列に足したときの記録。
// スプレッドシートの開発者用メタデータに [{name, date}] で入っている。★キーを変えるときは両方直すこと。
const TANA_NEW_ALIAS_KEY = "zairyo_tana_new_alias";

// 文字のまま入れる列（1始まり）。公差 "+0.03-0" が数式に、ロット "260001" が数値になるのを防ぐ
const TEXT_COLS_STOCK = [1, 2, 5, 6, 8, 10, 13];

// ---------------------------------------------------------
// 共通
// ---------------------------------------------------------

function getOrCreateSheetWithHeaders_(name, headers) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}
function getOutSheet_()  { return getOrCreateSheetWithHeaders_(OUT_SHEET_NAME, OUT_HEADERS); }
function getSendSheet_() { return getOrCreateSheetWithHeaders_(SEND_SHEET_NAME, SEND_HEADERS); }

/** 書き込み系はスクリプトロックの中で行う（行番号を読んでから消すまでの間に、他の人の操作で行がずれないように） */
function withWriteLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return fn();
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

function todayStr_()    { return Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd"); }
function cellDateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, "JST", "yyyy/MM/dd");
  return String(v || "").substring(0, 10).replace(/-/g, "/");
}

/**
 * 長さの列はカンマ付き（2,000）で表示する。会社別シートの長さと同じ書式（#,##0）。
 * 値は数値のままなので、照合・計算には影響しない（表示だけ）。長さはどのシートも整数。
 * 行を書いたあとに呼ぶ。列全体（2行目〜シートの最後の行）に当てるので、新しく増えた行にも付く。
 */
const LENGTH_COL_BY_SHEET_ = { "在庫マスタ": 4, "出庫中": 4, "持ち出しログ": 4, "使い切り": 4, "客先送付": 4, "中断保管": 6, "手配不足": 5 };
const LENGTH_FORMAT_ = "#,##0";
function ensureLengthFormat_(sheet) {
  if (!sheet) return;
  const col = LENGTH_COL_BY_SHEET_[sheet.getName()];
  const n = sheet.getMaxRows() - 1;
  if (col && n > 0) sheet.getRange(2, col, n, 1).setNumberFormat(LENGTH_FORMAT_);
}

/**
 * 一度だけ手で実行：長さの列（在庫マスタ・出庫中・持ち出しログ・使い切り・客先送付・中断保管・手配不足）を
 * カンマ付きの表示にする。値は変えない。以後は書き込むたびに ensureLengthFormat_ が付ける。
 */
function oneTimeFormatLengthColumns() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const done = [];
  Object.keys(LENGTH_COL_BY_SHEET_).forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    ensureLengthFormat_(sh);
    done.push(name);
  });
  Logger.log("長さの列をカンマ付きにしました：" + done.join("・"));
  return done;
}

/**
 * シートの最後に1行（または複数行）を書く。textCols の列は文字列のまま入れる。
 * ★材料管理アプリ（タブレット・別のGAS）も同じシートに書くため、ロックが別々でも行がぶつからないように、
 *   appendRow（1回で行を確保できる）で目印だけ書いて行を確保し、その行を探して中身を書く。
 */
function appendRowsAsText_(sheet, rows, textCols) {
  if (!rows || rows.length === 0) return;
  const width = rows[0].length;
  rows.forEach(r => {
    const token = "__RESERVE__" + Utilities.getUuid();
    sheet.appendRow([token]);
    const hit = sheet.getRange(1, 1, sheet.getLastRow(), 1).createTextFinder(token).matchEntireCell(true).findNext();
    if (!hit) throw new Error("シートへの書き込み位置が見つかりませんでした。もう一度お試しください。");
    const row = hit.getRow();
    (textCols || []).forEach(c => { if (c <= width) sheet.getRange(row, c).setNumberFormat('@'); });
    sheet.getRange(row, 1, 1, width).setValues([r.map(v => (v === null || v === undefined) ? "" : v)]);
  });
  ensureLengthFormat_(sheet); // 長さはカンマ付き（2,000）
}

function readAll_(sheet) {
  const values = sheet.getDataRange().getValues();
  return values; // values[0] はヘッダー
}

function findRowIndexById_(values, id) {
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) return i;
  }
  return -1;
}

/** 在庫・出庫中の規格が同じか（材質・径・長さ・公差・厚さ・ロット）。表記ゆれは正規化して比べる */
function sameSpecLot_(a, b) {
  return normalizeSpecValue_(a[1]) === normalizeSpecValue_(b[1]) &&
         normalizeSpecValue_(String(a[2]).replace("φ", "")) === normalizeSpecValue_(String(b[2]).replace("φ", "")) &&
         normalizeSpecValue_(a[3]) === normalizeSpecValue_(b[3]) &&
         displayTolerance_(a[4]) === displayTolerance_(b[4]) &&
         normalizeSpecValue_(a[5]) === normalizeSpecValue_(b[5]) &&
         String(a[7] || "").trim() === String(b[7] || "").trim();
}

/** 持ち出しログに行を足す（15列） */
function appendLogRows_(rows) {
  if (!rows || rows.length === 0) return;
  const logSheet = getTargetSheet("持ち出しログ");
  if (!logSheet) throw new Error("持ち出しログシートが見つかりません。");
  appendRowsAsText_(logSheet, rows, [1, 2, 5, 6, 8, 10, 12, 13]); // L出庫日時・M返却日時も yyyy/MM/dd の文字列
}

/** 使い切りシートに行を足す（A〜Q の17列）。見出しP/Qが無ければ入れる */
function appendConsumedRows_(rows) {
  if (!rows || rows.length === 0) return;
  const sh = getOrCreateSheetWithHeaders_(CONSUMED_SHEET_NAME, CONSUMED_HEADERS);
  const head = sh.getRange(1, 16, 1, 2);
  const hv = head.getValues()[0];
  if (String(hv[0]).trim() !== "使い切り日" || String(hv[1]).trim() !== "使い切り処理") {
    head.setValues([["使い切り日", "使い切り処理"]]);
  }
  appendRowsAsText_(sh, rows, [1, 2, 5, 6, 8, 10, 13, 16]); // P使い切り日も yyyy/MM/dd の文字列
}

/** 出庫中の行（配列）→ 使い切りシートの行。count＝使い切った本数 */
function outRowToConsumedRow_(outRow, count, how) {
  const isOffcut = String(outRow[8]) === "1";
  return [
    outRow[0], outRow[1], outRow[2], outRow[3], outRow[4], outRow[5],
    isOffcut ? "" : count, outRow[7], outRow[8], outRow[9],
    "出庫中", outRow[11], outRow[12], outRow[13], outRow[14],
    todayStr_(), how
  ];
}

/** 出庫中の行 → 画面用オブジェクト（返却カード・材料整理で使う） */
function createOutObj_(row) {
  const isOffcut = String(row[8]) === "1";
  const outDate = cellDateStr_(row[15]);
  return {
    id:        String(row[0] || ""),
    material:  String(row[1] || ""),
    diameter:  String(row[2] || "").replace("φ", ""),
    length:    row[3] || 0,
    tolerance: String(row[4] || ""),
    thickness: String(row[5] || ""),
    count:     isOffcut ? "" : (Number(row[6]) || 0),
    lot:       String(row[7] || ""),
    isOffcut:  isOffcut ? "1" : "0",
    type:      isOffcut ? "端材" : "定尺",
    jobNum:    String(row[9] || ""),
    checkoutCategory: String(row[10] || ""),
    userName:  String(row[11] || ""),
    receiptId: String(row[12] || ""),
    outDate:   outDate,
    checkoutDate: formatShortDateMD_(outDate),
    stockId:   String(row[16] || ""),
    status:    "出庫中"
  };
}

function readOutRows_() {
  const sh = getOutSheet_();
  const values = sh.getDataRange().getValues();
  values.shift();
  return values.filter(r => String(r[0] || "").trim() !== "");
}

// ---------------------------------------------------------
// 出庫
// ---------------------------------------------------------

/**
 * 出庫：在庫マスタから本数を減らし（0本・端材は行を消す）、出庫中シートに1行足す。
 * @param {string} jobNumber - 空欄なら「手配番号なし」出庫
 */
/**
 * 出庫1件。releaseRest=true は、専用在庫（手配番号付き）を本数を残して出庫する時だけ効く：
 * 残りの本数の手配番号を外して、フリー在庫にする（記録・お知らせなし）。省略・false は今までどおり（残りも手配番号のまま）。
 */
function execCheckOut(id, userName, outCount, jobNumber, batchId, releaseRest) {
  assertSystemUnlocked_();
  userName  = String(userName || "").trim();
  jobNumber = String(jobNumber || "").trim();
  if (!userName) throw new Error("担当者を選んでください。");

  return withWriteLock_(() => {
    const sheet = getTargetSheet("在庫マスタ");
    const data  = sheet.getDataRange().getValues();
    const i = findRowIndexById_(data, id);
    if (i === -1) throw new Error("在庫マスタに対象の材料が見つかりません（他の人が先に出庫した可能性があります）。画面を再読み込みしてください。");
    const row = data[i];

    const isOffcut = String(row[8]) === "1";
    const rowJob   = String(row[9] || "").trim();
    const category = !jobNumber ? "手配番号なし" : (rowJob ? "専用在庫" : "フリー");
    if (!jobNumber && rowJob) throw new Error("手配番号の付いた材料は「手配番号なし」では出庫できません。");
    const outJob = !jobNumber ? "" : (rowJob || jobNumber);

    let take = 1;
    if (!isOffcut) {
      const current = Number(row[6]) || 0;
      take = Math.floor(Number(outCount) || 0);
      if (take < 1 || take > current) throw new Error(`出庫本数が不正です（在庫:${current}本、指定:${take}本）`);
      // 中断保管から再開する材料は全部出庫する（一部だけ出すと残りの中断保管の扱いがあいまいになるため）
      if (take < current && getSuspendedStockIdSet_().has(String(row[0]))) {
        throw new Error(`中断保管した材料は全部（${current}本）出庫してください。`);
      }
      if (take < current) {
        sheet.getRange(i + 1, 7).setValue(current - take);
        // 専用在庫を本数を残して出庫した時、「残りの手配番号を外す」を選んだ分は、残りをフリー在庫にする（手配番号の欄を空にする）。
        // お知らせ欄・手配不足への記録は残さない（余分に手配しただけなので、ただ外すだけ）。
        if ((releaseRest === true || releaseRest === "true") && rowJob) sheet.getRange(i + 1, 10).setValue("");
      }
      else sheet.deleteRow(i + 1);
    } else {
      sheet.deleteRow(i + 1);
    }
    // 中断保管から再開した行が出庫されたら、お知らせ欄の中断中の記録を消す
    removeSuspendEntryById_(String(row[0]));

    const outId = generateRandomID();
    const today = todayStr_();
    appendRowsAsText_(getOutSheet_(), [[
      outId, row[1], row[2], row[3], row[4], row[5],
      isOffcut ? "" : take, row[7], isOffcut ? "1" : "", outJob,
      category, userName, row[12], row[13], row[14],
      today, row[0], batchId || ""
    ]], [1, 2, 5, 6, 8, 10, 13, 16, 17, 18]);

    appendLogRows_([[
      outId, row[1], String(row[2]).replace("φ", ""), row[3], row[4], row[5],
      isOffcut ? "" : take, row[7], isOffcut ? "1" : "", outJob,
      userName, today, "", category, batchId || ""
    ]]);
    return "完了";
  });
}

/** 手配番号なし出庫：材質の候補（材料通称名シートB列・重複は1つ・在庫マスタのフリー在庫にあるものだけ）と、材質ごとの径 */
function getFreeStockMaterials() {
  // 候補：材料通称名シートB列（通称名）のうちフリー在庫があるもの＋在庫マスタのフリー在庫にあって通称名シートに無い材質
  // 同じ名前（大文字小文字・全角半角の違いだけ）は1つにまとめる
  const aliasKeys = aliasHasNameKeys_();
  const aliasNames = {};
  aliasDisplayNames_().forEach(m => {
    const k = aliasKey_(m);
    if (!aliasNames[k]) aliasNames[k] = m;
  });

  // 径：在庫マスタのフリー在庫（手配番号なし・在庫あり or 端材）から、材質ごとに集める
  const data = getTargetSheet("在庫マスタ").getDataRange().getValues();
  data.shift();
  const map = {}, stockNames = {};
  data.forEach(r => {
    if (!String(r[0] || "").trim() || String(r[9] || "").trim() !== "") return;
    if (String(r[8]) !== "1" && (Number(r[6]) || 0) <= 0) return;
    const m = String(r[1] || "").trim();
    if (!m) return;
    const k = aliasKey_(m);
    if (!stockNames[k]) stockNames[k] = m;
    const d = String(r[2] || "").replace("φ", "").trim();
    (map[k] = map[k] || {})[d] = true;
  });
  const materials = [], noAlias = [], diameters = {};
  Object.keys(map).forEach(k => {
    const name = aliasNames[k] || stockNames[k];
    materials.push(name);
    if (!aliasKeys.has(k)) noAlias.push(name);
    diameters[name] = Object.keys(map[k]).sort((a, b) => (Number(a) - Number(b)) || a.localeCompare(b));
  });
  materials.sort((a, b) => a.localeCompare(b));
  noAlias.sort((a, b) => a.localeCompare(b));
  return { materials: materials, diameters: diameters, noAlias: noAlias };
}

/**
 * 材質名を半角にそろえる（受入名称・通称名をシートに登録するとき用）
 *   ・全角の英数字・記号（！〜～）は半角に、全角スペースは半角スペースに
 *   ・ハイフン類は文脈で判断（英数字の隣は"-"、それ以外は長音"ー"）
 *   ・カタカナ・漢字はそのまま
 *   ・前後のスペースは消し、続いたスペースは1つにする
 */
function toHalfMat_(s) {
  let r = String(s == null ? "" : s)
    .replace(/[\uFF01-\uFF5E]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/\u3000/g, " ");
  r = normalizeHyphensByContext(r);
  return r.replace(/\s+/g, " ").trim();
}

/** 材質名の比較用キー（全角半角・大文字小文字・スペースの有無の違いは同じとみなす） */
function aliasKey_(v) {
  return normalizeSpecValue_(toHalfMat_(v)).replace(/\s+/g, "").toUpperCase();
}

/** 材料通称名シートの各行の表示名：B列（通称名）、B列が空欄ならA列（受入名称） */
function aliasDisplayNames_() {
  const sh = getTargetSheet("材料通称名");
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .map(r => String(r[1] || "").trim() || String(r[0] || "").trim())
    .filter(m => m);
}

/** 通称名（B列）が登録済みの名前の比較用キー：B列の名前と、B列が入っている行のA列の名前 */
function aliasHasNameKeys_() {
  const set = new Set();
  aliasSheetRows_().forEach(r => { if (r.b) { set.add(aliasKey_(r.b)); if (r.a) set.add(aliasKey_(r.a)); } });
  return set;
}

/**
 * 材料名 → 通称名 の引き当て（大文字小文字・全角半角の数字・ハイフンの違いは同じとみなす）
 *   1. 通称名シートA列（受入名称）に当たれば、その行のB列（空欄ならA列）
 *   2. B列に当たれば、そのB列の名前
 *   どちらにも無ければ "" を返す
 */
function aliasResolver_() {
  const key = aliasKey_;
  const byA = {}, byB = {};
  const sh = getTargetSheet("材料通称名");
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
      const a = String(r[0] || "").trim(), b = String(r[1] || "").trim();
      if (a && !(key(a) in byA)) byA[key(a)] = b || a;
      if (b && !(key(b) in byB)) byB[key(b)] = b;
    });
  }
  return name => {
    const n = String(name || "").trim();
    if (!n) return "";
    return byA[key(n)] || byB[key(n)] || "";
  };
}

/** 在庫マスタの行の表示名：受入名称（N列）の通称名 → 材質（B列）の通称名 → 受入名称 → 材質 */
function stockDisplayMaterial_(resolve, row) {
  const mat = String(row[1] || "").trim(), recv = String(row[13] || "").trim();
  return resolve(recv) || resolve(mat) || recv || mat;
}

/** A列・B列のどちらかに載っている名前の比較用キー（受入で新しい名前かどうかの判定用） */
function aliasRegisteredKeys_() {
  const set = new Set();
  const sh = getTargetSheet("材料通称名");
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
      [r[0], r[1]].forEach(v => {
        const m = String(v || "").trim();
        if (m) set.add(aliasKey_(m));
      });
    });
  }
  return set;
}

/**
 * 材料通称名シートに1行足す：A列・B列で最後に名前が入っている行の「すぐ下」に書く。
 *   appendRow はシートのどこか（C列以降・スペースだけのセル・消し忘れの値など）に何か残っていると
 *   その下に足してしまい、見た目の一番下の次の行にならないことがあるため、A列・B列だけを見て決める。
 *   ★呼び出し側で withWriteLock_ の中から呼ぶこと（同時に2人が足しても同じ行に書かないように）
 * @returns {number} 書いた行番号
 */
function appendAliasRow_(sheet, a, b) {
  const last = sheet.getLastRow();
  let row = 2;
  if (last >= 2) {
    const vals = sheet.getRange(2, 1, last - 1, 2).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0] || "").trim() || String(vals[i][1] || "").trim()) { row = i + 3; break; }
    }
  }
  if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), row - sheet.getMaxRows());
  const rg = sheet.getRange(row, 1, 1, 2);
  rg.setNumberFormat('@');
  rg.setValues([[a || "", b || ""]]);
  aliasBorder_(rg);
  return row;
}

/** 通称名シートの枠（今の行と同じ：A列・B列の各セルに黒の細い実線） */
function aliasBorder_(range) {
  range.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
}

/**
 * 通称名シートの並べ替え（A列・B列の両方が入ったときに呼ぶ）
 *   ・A列・B列の両方が入っている行：A列の昇順（シートの「A→Zで並べ替え」と同じ順。シートの機能で並べ替える）
 *   ・どちらかが空欄の行（お知らせに出ている行）：その下に、今の順のまま置く
 *   ・途中の空行は詰める
 *   ★呼び出し側で withWriteLock_ の中から呼ぶこと
 */
function sortAliasSheet_(sheet) {
  const last = sheet.getLastRow();
  if (last < 3) return;
  const vals = sheet.getRange(2, 1, last - 1, 2).getValues()
    .map(r => [String(r[0] == null ? "" : r[0]).trim(), String(r[1] == null ? "" : r[1]).trim()]);
  const both = vals.filter(r => r[0] && r[1]);
  const half = vals.filter(r => (r[0] || r[1]) && !(r[0] && r[1]));
  const rows = both.concat(half);
  const all = sheet.getRange(2, 1, vals.length, 2);
  all.setNumberFormat('@');
  all.setValues(rows.concat(Array.from({ length: vals.length - rows.length }, () => ["", ""])));
  if (rows.length) aliasBorder_(sheet.getRange(2, 1, rows.length, 2));
  if (rows.length < vals.length) sheet.getRange(2 + rows.length, 1, vals.length - rows.length, 2).setBorder(false, false, false, false, false, false);
  if (both.length > 1) sheet.getRange(2, 1, both.length, 2).sort({ column: 1, ascending: true });
}

/** 材料通称名シートの中身（行番号・A列・B列）。シートが無ければ空 */
function aliasSheetRows_() {
  const sh = getTargetSheet("材料通称名");
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().map((r, i) => ({
    row: i + 2, a: String(r[0] || "").trim(), b: String(r[1] || "").trim()
  }));
}

/**
 * 上部のお知らせ用：通称名・受入名称の未登録
 * @returns {{
 *   noAlias: Array<{name, rows, row}>,  // 通称名（B列）が未登録の受入名称。row=通称名シートの行（シートに無ければ0）
 *   noRecv:  Array<{name, rows, row, date}>, // 受入名称（A列）が未登録の通称名（B列だけの行）
 *   aliasNames: string[]                // 登録済みの通称名（ポップアップの候補）
 * }}
 */
function getAliasNotices() {
  const rows = aliasSheetRows_();
  const hasAlias = {};   // キー → 通称名がある（A列でB列あり、またはB列そのもの）
  const aOnly = {};      // A列だけの行
  const bOnly = {};      // B列だけの行
  const aliasNames = {};
  rows.forEach(r => {
    if (r.a && r.b) hasAlias[aliasKey_(r.a)] = true;
    if (r.b) { hasAlias[aliasKey_(r.b)] = true; if (!aliasNames[aliasKey_(r.b)]) aliasNames[aliasKey_(r.b)] = r.b; }
    if (r.a && !r.b) { const k = aliasKey_(r.a); if (!aOnly[k]) aOnly[k] = { name: r.a, rows: 0, row: r.row }; }
    if (!r.a && r.b) { const k = aliasKey_(r.b); if (!bOnly[k]) bOnly[k] = { name: r.b, rows: 0, row: r.row, date: "" }; }
  });
  // B列だけの行がA列のある行にも通称名として出てくるなら、受入名称は登録済み
  rows.forEach(r => { if (r.a && r.b) delete bOnly[aliasKey_(r.b)]; });

  const extra = {};
  const data = getTargetSheet("在庫マスタ").getDataRange().getValues();
  data.shift();
  data.forEach(r => {
    if (!String(r[0] || "").trim()) return;
    const mat = String(r[1] || "").trim(), recv = String(r[13] || "").trim();
    const km = aliasKey_(mat), kr = aliasKey_(recv);
    if (mat && bOnly[km]) bOnly[km].rows++;
    if ((recv && hasAlias[kr]) || (mat && hasAlias[km])) return;
    if (mat && aOnly[km]) { aOnly[km].rows++; return; }
    if (recv && aOnly[kr]) { aOnly[kr].rows++; return; }
    const name = recv || mat;
    if (!name) return;
    const k = aliasKey_(name);
    (extra[k] = extra[k] || { name: name, rows: 0, row: 0 }).rows++;
  });

  const dates = {};
  const srcs = {};
  getNewAliasNotices().forEach(n => { dates[aliasKey_(n.name)] = n.date || ""; srcs[aliasKey_(n.name)] = n.src || "記録なし返却"; });
  const byName = (a, b) => a.name.localeCompare(b.name);
  const noAlias = Object.keys(aOnly).map(k => aOnly[k])
    .concat(Object.keys(extra).filter(k => !aOnly[k]).map(k => extra[k])).sort(byName);
  const noRecv = Object.keys(bOnly).map(k => Object.assign(bOnly[k], { date: dates[k] || "", src: dates[k] ? srcs[k] : "" })).sort(byName);
  return {
    noAlias: noAlias,
    noRecv: noRecv,
    aliasNames: Object.keys(aliasNames).map(k => aliasNames[k]).sort((a, b) => a.localeCompare(b))
  };
}

/** 旧お知らせ（在庫マスタにあって通称名の無い材質）：getAliasNotices().noAlias と同じもの */
function getMaterialsWithoutAlias() {
  return getAliasNotices().noAlias.map(n => ({ name: n.name, rows: n.rows }));
}

/** 受入名称のポップアップの候補：会社別シートに出てくる材質名のうち、まだ通称名シートA列に無いもの（半角にそろえる） */
function getRecvNameCandidates() {
  const aKeys = {};
  aliasSheetRows_().forEach(r => { if (r.a) aKeys[aliasKey_(r.a)] = true; });
  const vendors = getInboundSelectors().vendors || [];
  const out = {};
  vendors.forEach(v => {
    let mats = [];
    try { mats = getMaterialsByVendor(v).materials || []; } catch (e) { mats = []; }
    mats.forEach(m => {
      const h = toHalfMat_(m), k = aliasKey_(h);
      if (h && !aKeys[k] && !out[k]) out[k] = h;
    });
  });
  return Object.keys(out).map(k => out[k]).sort((a, b) => a.localeCompare(b));
}

/** 在庫マスタ・出庫中の材質（B列）で、キーが fromKey のものを name に書き換える。書き換えた行数を返す */
function renameStockMaterial_(fromKey, name) {
  let n = 0;
  ["在庫マスタ", OUT_SHEET_NAME].forEach(sn => {
    const sh = getTargetSheet(sn);
    if (!sh || sh.getLastRow() < 2) return;
    const vals = sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues();
    vals.forEach((r, i) => {
      const m = String(r[0] || "").trim();
      if (m && m !== name && aliasKey_(m) === fromKey) {
        sh.getRange(i + 2, 2).setNumberFormat('@').setValue(name);
        n++;
      }
    });
  });
  return n;
}

/**
 * お知らせのポップアップから：受入名称に通称名を登録する（どちらも半角にそろえて登録）
 *   ・通称名シートにその受入名称の行（A列）があれば、そのB列に入れる
 *   ・無ければ A列＝受入名称、B列＝通称名 の行を最後に足す
 *   ・在庫マスタ・出庫中の材質がその受入名称のままの行は、通称名に書き換える
 */
function registerAliasForRecv(recvName, aliasName) {
  assertSystemUnlocked_();
  const recv = toHalfMat_(recvName);
  let alias = toHalfMat_(aliasName);
  if (!recv) throw new Error("受入名称がありません。");
  if (!alias) throw new Error("通称名を入れてください。");
  return withWriteLock_(() => {
    const sh = getTargetSheet("材料通称名");
    if (!sh) throw new Error("材料通称名シートが見つかりません。");
    const rows = aliasSheetRows_();
    // 登録済みの通称名と大文字小文字・全角半角・スペースだけの違いなら、登録済みの書き方にそろえる
    const same = rows.find(r => r.b && aliasKey_(r.b) === aliasKey_(alias));
    if (same) alias = same.b;
    const rk = aliasKey_(recv);
    const hit = rows.find(r => r.a && aliasKey_(r.a) === rk);
    let added = false;
    if (hit) {
      if (hit.b) throw new Error("「" + hit.a + "」には、すでに通称名「" + hit.b + "」が登録されています。");
      sh.getRange(hit.row, 2).setNumberFormat('@').setValue(alias);
    } else {
      appendAliasRow_(sh, recv, alias);
      added = true;
    }
    sortAliasSheet_(sh);
    const renamed = renameStockMaterial_(rk, alias);
    CacheService.getScriptCache().removeAll(["inboundSelectors", "checkoutInitialData", "returnInitialData"]);
    return { success: true, recv: hit ? hit.a : recv, alias: alias, added: added, renamed: renamed };
  });
}

/**
 * お知らせのポップアップから：通称名（B列だけの行）に受入名称を登録する（半角にそろえてA列に入れる）
 */
function registerRecvForAlias(aliasName, recvName) {
  assertSystemUnlocked_();
  const alias = String(aliasName || "").trim();
  const recv = toHalfMat_(recvName);
  if (!alias) throw new Error("通称名がありません。");
  if (!recv) throw new Error("受入名称を入れてください。");
  return withWriteLock_(() => {
    const sh = getTargetSheet("材料通称名");
    if (!sh) throw new Error("材料通称名シートが見つかりません。");
    const rows = aliasSheetRows_();
    const rk = aliasKey_(recv);
    const dup = rows.find(r => r.a && aliasKey_(r.a) === rk);
    if (dup) throw new Error("受入名称「" + dup.a + "」は、すでに通称名シートの" + dup.row + "行目（通称名「" + (dup.b || "空欄") + "」）にあります。");
    const ak = aliasKey_(alias);
    const hit = rows.find(r => !r.a && r.b && aliasKey_(r.b) === ak);
    if (!hit) throw new Error("通称名「" + alias + "」の受入名称が空欄の行が見つかりません（ほかの人が先に登録したかもしれません）。");
    sh.getRange(hit.row, 1).setNumberFormat('@').setValue(recv);
    sortAliasSheet_(sh);
    // 記録なし返却のお知らせ用の記録からも消す
    const props = PropertiesService.getScriptProperties();
    const list = JSON.parse(props.getProperty(NEW_ALIAS_NOTICE_PROP) || "[]").filter(n => aliasKey_(n.name) !== ak);
    props.setProperty(NEW_ALIAS_NOTICE_PROP, JSON.stringify(list));
    removeTanaNewAlias_(ak); // 棚卸しで足した名前なら、その記録からも消す
    CacheService.getScriptCache().removeAll(["inboundSelectors", "checkoutInitialData", "returnInitialData"]);
    const moved = aliasSheetRows_().find(r => r.a === recv && r.b === hit.b);  // 並べ替えの後の行
    return { success: true, alias: hit.b, recv: recv, row: moved ? moved.row : hit.row };
  });
}

/** 径の一致（手入力の「8」と「8.0」も同じとみなす） */
function sameDiameter_(a, b) {
  const x = normalizeSpecValue_(a), y = normalizeSpecValue_(b);
  if (x === y) return true;
  return x !== "" && y !== "" && !isNaN(Number(x)) && !isNaN(Number(y)) && Number(x) === Number(y);
}

/** 手配番号なし出庫：材質（＋径）でフリー在庫を一覧
 *  material は材質1つ（文字列）か、部分一致で当たった材質の配列。大文字小文字・全角半角は区別しない */
function getFreeStockBy(material, diameter) {
  const key = aliasKey_;
  const mats = (Array.isArray(material) ? material : [material]).map(key).filter(m => m);
  if (!mats.length) return [];
  const dia = normalizeSpecValue_(String(diameter || "").replace("φ", ""));
  const data = getTargetSheet("在庫マスタ").getDataRange().getValues();
  data.shift();
  return data.filter(r => {
    if (!String(r[0] || "").trim() || String(r[9] || "").trim() !== "") return false;
    if (String(r[8]) !== "1" && (Number(r[6]) || 0) <= 0) return false;
    if (mats.indexOf(key(r[1])) < 0) return false;
    if (dia && !sameDiameter_(String(r[2]).replace("φ", ""), dia)) return false;
    return true;
  }).map(r => {
    const o = createObj(r);
    // 画面へ返す値に日付型が混ざると google.script.run が null を返すので、文字列にそろえる
    Object.keys(o).forEach(k => { if (o[k] instanceof Date) o[k] = String(o[k]); });
    return o;
  }).sort((a, b) => String(a.material).localeCompare(String(b.material)) ||
                    (Number(a.diameter) - Number(b.diameter)) || (String(a.type).localeCompare(String(b.type))) ||
                    (Number(b.length) - Number(a.length)) || String(a.lot).localeCompare(String(b.lot)));
}

// ---------------------------------------------------------
// 返却画面：出庫中の材料を探す
// ---------------------------------------------------------

function getReturnInitialData() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("returnInitialData");
  if (cached) return JSON.parse(cached);
  const result = getReturnInitialDataUncached_();
  cache.put("returnInitialData", JSON.stringify(result), CHECKOUT_RETURN_CACHE_TTL_SECONDS);
  return result;
}
function refreshReturnInitialData() {
  CacheService.getScriptCache().remove("returnInitialData");
  return getReturnInitialData();
}
function getReturnInitialDataUncached_() {
  const jobs = [...new Set(readOutRows_().map(r => String(r[9] || "").trim()).filter(j => j))].sort();
  return { jobNumbers: jobs };
}

function getReturnNameList() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("returnNameList");
  if (cached) return JSON.parse(cached);
  const result = getReturnNameListUncached_();
  cache.put("returnNameList", JSON.stringify(result), CHECKOUT_RETURN_CACHE_TTL_SECONDS);
  return result;
}
function refreshReturnNameList() {
  CacheService.getScriptCache().remove("returnNameList");
  return getReturnNameList();
}
function getReturnNameListUncached_() {
  const names = [...new Set(readOutRows_().map(r => String(r[11] || "").trim()).filter(n => n))].sort();
  return { names: names };
}

function sortOutObjs_(list) {
  return list.sort((a, b) => a.outDate.localeCompare(b.outDate));
}

/** 手配番号で出庫中の材料を探す（手配番号なしの出庫は出てこない） */
function getCompletedStockByJob(jobNum) {
  const job = String(jobNum || "").trim();
  if (!job) return [];
  return sortOutObjs_(readOutRows_().filter(r => String(r[9] || "").trim() === job).map(createOutObj_));
}

/** 担当者で出庫中の材料を探す（手配番号なしの出庫も出てくる） */
function getCompletedStockByName(userName) {
  const name = String(userName || "").trim();
  if (!name) return [];
  return sortOutObjs_(readOutRows_().filter(r => String(r[11] || "").trim() === name).map(createOutObj_));
}

/** 出庫画面の案内用：その人が出庫中の手配番号 */
function getCheckedOutJobsByName(name) {
  const n = String(name || "").trim();
  return [...new Set(readOutRows_()
    .filter(r => String(r[11] || "").trim() === n)
    .map(r => String(r[9] || "").trim()).filter(j => j))];
}

// ---------------------------------------------------------
// 返却（通常返却・中断保管返却）
// ---------------------------------------------------------

/**
 * 通常返却。1回で完結：返さなかった残りは使い切りとして使い切りシート・ログに記録し、出庫中の行は消す。
 * 定尺はいつもフリー在庫に戻す（同じ規格・ロット・受入IDのフリー在庫の行があれば本数を足す）。端材は新しい行。
 */
function execReturnToStock(items, jobNumber, category, batchId) {
  return returnOutgoing_(items, { suspend: false, category: category || "", batchId: batchId || "" });
}

/**
 * 中断保管返却：手配番号を残したまま在庫に戻し、中断保管シートに記録する。
 * @param {Object} pauseInfo - { requester, drawingNo, reason }
 */
function execSuspendReturn(items, jobNumber, pauseInfo, batchId) {
  return returnOutgoing_(items, { suspend: true, category: "中断保管", batchId: batchId || "", pauseInfo: pauseInfo || {} });
}

function returnOutgoing_(items, opt) {
  assertSystemUnlocked_();
  if (!items || items.length === 0) return "返却するものがありません。";

  return withWriteLock_(() => {
    const outSheet   = getOutSheet_();
    const stockSheet = getTargetSheet("在庫マスタ");
    const today      = todayStr_();
    const suspendSheet = opt.suspend ? getOrCreateSuspendSheet() : null;
    const p = opt.pauseInfo || {};
    const requester = String(p.requester || "").trim();
    const drawingNo = String(p.drawingNo || "").trim();
    const reason    = String(p.reason || "").trim();
    if (opt.suspend && !requester) throw new Error("加工依頼元を入力してください。");

    const grouped = {};
    items.forEach(it => { (grouped[it.id] = grouped[it.id] || []).push(it); });

    const skipped = [];
    Object.keys(grouped).forEach(outId => {
      const group = grouped[outId];
      const outValues = outSheet.getDataRange().getValues();
      const oi = findRowIndexById_(outValues, outId);
      if (oi === -1) { skipped.push(outId); return; }
      const o = outValues[oi];

      const isOffcut = String(o[8]) === "1";
      const outCount = isOffcut ? 1 : (Number(o[6]) || 0);
      const stdCount = group.filter(g => g.isReturnOffcut === false)
        .reduce((s, g) => s + Math.max(0, Math.floor(Number(g.returnCount) || 0)), 0);
      const offLens  = group.filter(g => g.isReturnOffcut === true).map(g => Number(g.returnLength) || 0);
      if (isOffcut && stdCount > 0) throw new Error(`${o[1]}：端材は定尺として返却できません。`);
      if (offLens.some(l => !(l > 0) || (Number(o[3]) > 0 && l > Number(o[3])))) {
        throw new Error(`${o[1]}：端材の長さが不正です（元の長さ ${o[3]}mm まで）。`);
      }
      if (stdCount + offLens.length > outCount) {
        throw new Error(`${o[1]}：返却合計本数が持ち出し数（${outCount}本）を超えています。`);
      }

      const homeJob = opt.suspend ? String(o[9] || "").trim() : "";
      if (opt.suspend && !homeJob) throw new Error(`${o[1]}：手配番号のない材料は中断保管できません。`);
      const logRows = [];
      const newStockRows = [];
      const suspendTargets = []; // [{ stockId, length }]

      // 定尺の返却：同じ規格・ロット・受入ID・手配番号（通常はフリー＝空）の行に足す。無ければ新しい行
      //   ※中断保管は足さずにいつも新しい行にする（中断保管した分だけを、再出庫で全部出せるように）
      if (stdCount > 0) {
        const sData = stockSheet.getDataRange().getValues();
        let target = -1;
        for (let i = 1; i < sData.length && !opt.suspend; i++) {
          const r = sData[i];
          if (!String(r[0] || "").trim()) continue;
          if (String(r[8]) === "1") continue;
          if (String(r[9] || "").trim() !== homeJob) continue;
          if (String(r[12] || "").trim() !== String(o[12] || "").trim()) continue;
          if (!sameSpecLot_(r, o)) continue;
          target = i; break;
        }
        if (target !== -1) {
          stockSheet.getRange(target + 1, 7).setValue((Number(sData[target][6]) || 0) + stdCount);
          stockSheet.getRange(target + 1, 12).setValue(o[11] || "");
          suspendTargets.push({ stockId: String(sData[target][0]) });
        } else {
          const nid = generateRandomID();
          newStockRows.push([nid, o[1], o[2], o[3], o[4], o[5], stdCount, o[7], "", homeJob, "未", o[11] || "", o[12], o[13], o[14]]);
          suspendTargets.push({ stockId: nid });
        }
        logRows.push([outId, o[1], String(o[2]).replace("φ", ""), o[3], o[4], o[5], stdCount, o[7], "",
                      o[9], o[11] || "不明", "", today, opt.category, opt.batchId]);
      }

      // 端材の返却：1本ずつ新しい行
      offLens.forEach(len => {
        const nid = generateRandomID();
        newStockRows.push([nid, o[1], o[2], len, o[4], o[5], "", o[7], "1", homeJob, "未", o[11] || "", o[12], o[13], o[14]]);
        suspendTargets.push({ stockId: nid, length: len });
        logRows.push([outId, o[1], String(o[2]).replace("φ", ""), len, o[4], o[5], "", o[7], "1",
                      o[9], o[11] || "不明", "", today, opt.category, opt.batchId]);
      });

      appendRowsAsText_(stockSheet, newStockRows, TEXT_COLS_STOCK);

      // 返さなかった残り → 使い切り（1回で完結）
      const remain = outCount - stdCount - offLens.length;
      if (remain > 0) {
        appendConsumedRows_([outRowToConsumedRow_(o, remain, "返却画面（返却しなかった残り）")]);
        logRows.push([outId, o[1], String(o[2]).replace("φ", ""), o[3], o[4], o[5], isOffcut ? "" : remain, o[7], o[8],
                      o[9], o[11] || "不明", "", "使い切り", o[10], opt.batchId]);
      }
      appendLogRows_(logRows);

      if (opt.suspend) {
        suspendTargets.forEach(t => {
          recordSuspendEntry_(suspendSheet, t.stockId, homeJob, o, requester, drawingNo, reason, today, t.length);
        });
      }

      // 出庫中の行を消す（書き込みの間に行がずれていないか確かめてから）
      const again = outSheet.getDataRange().getValues();
      const di = findRowIndexById_(again, outId);
      if (di !== -1) outSheet.deleteRow(di + 1);
    });

    clearCheckoutReturnCaches_();
    let msg = opt.suspend ? "中断保管として返却しました（手配番号を残したまま在庫に戻しました）。" : "返却処理が完了しました。";
    if (skipped.length) msg += `\n（${skipped.length}件は出庫中に見つからなかったため処理していません。他の人が先に処理した可能性があります）`;
    return msg;
  });
}

/**
 * 使い切り（返却画面）：出庫中の行を使い切りシートに移し、ログの出庫の行に「使い切り」を書き、出庫中から消す。
 */
function execConsumed(items, jobNumber) {
  const ids = (items || []).map(it => String(it.id));
  return consumeOutgoing_(ids, "返却画面");
}

function consumeOutgoing_(ids, how) {
  assertSystemUnlocked_();
  return withWriteLock_(() => {
    const outSheet = getOutSheet_();
    const logSheet = getTargetSheet("持ち出しログ");
    let count = 0;
    ids.forEach(id => {
      const values = outSheet.getDataRange().getValues();
      const i = findRowIndexById_(values, id);
      if (i === -1) return;
      const o = values[i];
      const n = String(o[8]) === "1" ? 1 : (Number(o[6]) || 0);
      appendConsumedRows_([outRowToConsumedRow_(o, n, how)]); // 失敗したら例外になり、消さない
      outSheet.deleteRow(i + 1);
      count++;

      if (logSheet) {
        const logData = logSheet.getDataRange().getValues();
        let stamped = false;
        for (let j = logData.length - 1; j >= 1; j--) {
          if (String(logData[j][0]) === String(id) && logData[j][11] && !logData[j][12]) {
            logSheet.getRange(j + 1, 13).setValue("使い切り");
            stamped = true;
            break;
          }
        }
        if (!stamped) {
          appendLogRows_([[id, o[1], String(o[2]).replace("φ", ""), o[3], o[4], o[5], String(o[8]) === "1" ? "" : n, o[7], o[8],
                           o[9], o[11] || "", "", "使い切り", o[10], ""]]);
        }
      }
    });
    clearCheckoutReturnCaches_();
    return { success: true, count: count, msg: `${count}件を使い切りにしました。` };
  });
}

function clearCheckoutReturnCaches_() {
  CacheService.getScriptCache().removeAll(["returnInitialData", "returnNameList", "checkoutInitialData"]);
}

// ---------------------------------------------------------
// 記録なし返却（持ち出しの記録が無い材料を、材料の情報だけでフリー在庫に戻す）
// ---------------------------------------------------------

/** 記録なし返却の画面用：名前・材質（通称名シートB列＋在庫マスタの材質）・材質ごとの在庫にある径・通称名の一覧 */
function getUnrecordedReturnInit() {
  const nameSheet = getTargetSheet("名前マスタ");
  let names = [];
  if (nameSheet && nameSheet.getLastRow() >= 1) {
    names = nameSheet.getRange(1, 1, nameSheet.getLastRow(), 1).getValues()
      .map(r => String(r[0] || "").trim()).filter(n => n && n !== "名前");
  }
  const aliasSet = {};
  aliasDisplayNames_().forEach(v => { aliasSet[v] = true; });
  const diaMap = {};
  const data = getTargetSheet("在庫マスタ").getDataRange().getValues();
  data.shift();
  data.forEach(r => {
    const m = String(r[1] || "").trim();
    if (!m) return;
    aliasSet[m] = true;
    const d = String(r[2] || "").replace("φ", "").trim();
    if (d) (diaMap[m] = diaMap[m] || {})[d] = true;
  });
  const diameters = {};
  Object.keys(diaMap).forEach(m => {
    diameters[m] = Object.keys(diaMap[m]).sort((a, b) => (Number(a) - Number(b)) || a.localeCompare(b));
  });
  return { names: names, materials: Object.keys(aliasSet).sort(), diameters: diameters };
}

/** 記録なし返却の画面用：在庫マスタ・出庫中・使い切りに入っている、その材質・径の公差と厚さ（多い順） */
function getStockSpecCandidates(material, diameter) {
  const mat = normalizeSpecValue_(material);
  const dia = normalizeSpecValue_(String(diameter || "").replace("φ", ""));
  const tols = {}, thks = {};
  [getTargetSheet("在庫マスタ"), getTargetSheet(OUT_SHEET_NAME), getTargetSheet(CONSUMED_SHEET_NAME)].forEach(sh => {
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(r => {
      if (normalizeSpecValue_(r[1]) !== mat || normalizeSpecValue_(String(r[2]).replace("φ", "")) !== dia) return;
      const t = displayTolerance_(r[4]);
      if (t) tols[t] = (tols[t] || 0) + 1;
      const k = String(r[5] || "").trim();
      if (k) thks[k] = (thks[k] || 0) + 1;
    });
  });
  return {
    tolerances: Object.keys(tols).sort((a, b) => tols[b] - tols[a]).map(t => ({ tolerance: t, count: tols[t] })),
    thicknesses: Object.keys(thks).sort((a, b) => thks[b] - thks[a]).map(t => ({ thickness: t, count: thks[t] }))
  };
}

/**
 * 記録なし返却の実行。
 * @param {Object} p - { userName, material, diameter, tolerance, thickness, batchId,
 *                       rows: [{ offcut: bool, length, count, lot ("" = ロット不明) }] }
 */
function execUnrecordedReturn(p) {
  assertSystemUnlocked_();
  const userName = String(p.userName || "").trim();
  // 材質は文字の制限なし。英数字・記号・スペースは半角にそろえる（カタカナ・漢字はそのまま）
  let material = toHalfMat_(p.material);
  const diameter = String(p.diameter || "").replace(/[０-９．]/g, c => c === "．" ? "." : String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).trim();
  const tolerance = String(p.tolerance || "").trim();
  const thickness = String(p.thickness || "").trim();
  const rows = (p.rows || []).map(r => Object.assign({}, r, { length: String(r.length == null ? "" : r.length).replace(/,/g, "") })); // 長さのカンマを外す
  if (!userName) throw new Error("返却する人を選んでください。");
  if (!material) throw new Error("材質を入れてください。");
  if (!(Number(diameter) > 0)) throw new Error("径を入れてください。");
  if (rows.length === 0) throw new Error("返却する材料を入れてください。");
  rows.forEach(r => {
    if (!(Number(r.length) > 0)) throw new Error("長さが入っていない行があります。");
    if (!(Math.floor(Number(r.count)) >= 1)) throw new Error("本数が入っていない行があります。");
    if (r.lot && !/^[0-9A-Za-z]{1,6}$/.test(String(r.lot))) throw new Error("ロットNoは半角英数字6文字までで入れてください。");
  });

  return withWriteLock_(() => {
    // 材質：通称名シート・在庫マスタに無い名前なら、そのままB列（通称名）の最後に足す（A列＝受入名称は空欄）
    //   大文字小文字・全角半角・スペースだけの違いは同じ名前とみなし、登録済みの書き方にそろえる
    const aliasSheet = getTargetSheet("材料通称名");
    let isNew = false;
    const known = getUnrecordedReturnInit().materials;
    const exact = known.find(m => m === material) || known.find(m => aliasKey_(m) === aliasKey_(material));
    if (exact) {
      material = exact;
    } else {
      if (aliasSheet) {
        appendAliasRow_(aliasSheet, "", material);
        isNew = true;
      }
    }

    const stockSheet = getTargetSheet("在庫マスタ");
    const today = todayStr_();
    const newRows = [], logRows = [];
    const diaVal = Number(diameter);

    rows.forEach(r => {
      const len = Number(r.length);
      const cnt = Math.floor(Number(r.count));
      const lot = String(r.lot || "").trim();
      const spec = ["", material, diaVal, len, tolerance, thickness, "", lot];
      if (!r.offcut) {
        // 同じ規格・ロットで手配番号・受入IDの無いフリー在庫の行があれば足す
        const sData = stockSheet.getDataRange().getValues();
        let target = -1;
        for (let i = 1; i < sData.length; i++) {
          const s = sData[i];
          if (!String(s[0] || "").trim() || String(s[8]) === "1") continue;
          if (String(s[9] || "").trim() !== "" || String(s[12] || "").trim() !== "") continue;
          if (!sameSpecLot_(s, spec)) continue;
          target = i; break;
        }
        // 同じ返却の中で前の行が新しく作った行に足す
        const pending = newRows.find(nr => String(nr[8]) !== "1" && sameSpecLot_(nr, spec));
        let stockId;
        if (target !== -1) {
          stockSheet.getRange(target + 1, 7).setValue((Number(sData[target][6]) || 0) + cnt);
          stockSheet.getRange(target + 1, 12).setValue(userName);
          stockId = String(sData[target][0]);
        } else if (pending) {
          pending[6] = Number(pending[6]) + cnt;
          stockId = pending[0];
        } else {
          stockId = generateRandomID();
          newRows.push([stockId, material, diaVal, len, tolerance, thickness, cnt, lot, "", "", "未", userName, "", "", ""]);
        }
        logRows.push([stockId, material, diameter, len, tolerance, thickness, cnt, lot, "", "", userName, "", today, "記録なし返却", p.batchId || ""]);
      } else {
        for (let k = 0; k < cnt; k++) {
          const nid = generateRandomID();
          newRows.push([nid, material, diaVal, len, tolerance, thickness, "", lot, "1", "", "未", userName, "", "", ""]);
          logRows.push([nid, material, diameter, len, tolerance, thickness, "", lot, "1", "", userName, "", today, "記録なし返却", p.batchId || ""]);
        }
      }
    });
    appendRowsAsText_(stockSheet, newRows, TEXT_COLS_STOCK);
    appendLogRows_(logRows);

    if (isNew) addNewAliasNotice_(material);
    CacheService.getScriptCache().removeAll(["inboundSelectors", "checkoutInitialData"]);
    return { success: true, material: material, newAlias: isNew };
  });
}

/** 記録なし返却で新しい通称名が足された日の記録（受入名称が未登録のお知らせに日付を出す。受入名称を登録すると消える） */
function addNewAliasNotice_(name) {
  const props = PropertiesService.getScriptProperties();
  const list = JSON.parse(props.getProperty(NEW_ALIAS_NOTICE_PROP) || "[]");
  if (!list.some(n => n.name === name)) list.push({ name: name, date: todayStr_() });
  props.setProperty(NEW_ALIAS_NOTICE_PROP, JSON.stringify(list));
}
function getNewAliasNotices() {
  const own = JSON.parse(PropertiesService.getScriptProperties().getProperty(NEW_ALIAS_NOTICE_PROP) || "[]");
  return own.concat(readTanaNewAlias_().map(n => ({ name: n.name, date: n.date, src: "棚卸し" })));
}
/** 棚卸しアプリで足した通称名の記録（開発者用メタデータ） */
function tanaNewAliasMeta_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID).createDeveloperMetadataFinder().withKey(TANA_NEW_ALIAS_KEY).find();
}
function readTanaNewAlias_() {
  const found = tanaNewAliasMeta_();
  if (!found.length) return [];
  try { return JSON.parse(found[0].getValue() || "[]") || []; } catch (e) { return []; }
}
/** 受入名称を登録した名前を、棚卸しの記録からも消す */
function removeTanaNewAlias_(key) {
  const found = tanaNewAliasMeta_();
  if (!found.length) return;
  const list = readTanaNewAlias_().filter(n => aliasKey_(n.name) !== key);
  if (list.length) found[0].setValue(JSON.stringify(list)); else found[0].remove();
}
function ackNewAliasNotice(name) {
  const props = PropertiesService.getScriptProperties();
  const list = JSON.parse(props.getProperty(NEW_ALIAS_NOTICE_PROP) || "[]").filter(n => n.name !== name);
  props.setProperty(NEW_ALIAS_NOTICE_PROP, JSON.stringify(list));
  return list;
}

// ---------------------------------------------------------
// 客先送付（在庫マスタタブの手配付与から）
// ---------------------------------------------------------

/**
 * 客先送付：在庫から減らして客先送付シートに記録する。手配番号は付けない。
 * @param {Object} params - { id, outCount, cutLength, userName(処理者), destination(送付先・空欄可) }
 */
function execDirectCheckOut(params) {
  assertSystemUnlocked_();
  const id = params.id;
  const userName = String(params.userName || "").trim();
  const destination = String(params.destination || "").trim();
  const cutLength = params.cutLength ? Number(String(params.cutLength).replace(/,/g, "")) : 0;
  if (!userName) throw new Error("処理者を選んでください。");

  return withWriteLock_(() => {
    const sheet = getTargetSheet("在庫マスタ");
    const data  = sheet.getDataRange().getValues();
    const ri = findRowIndexById_(data, id);
    if (ri === -1) throw new Error("対象の在庫が見つかりません。");
    const row = data[ri];
    const isOffcut = String(row[8]) === "1";
    const today = todayStr_();
    const sendId = generateRandomID();
    let sendLength = row[3], sendCount = "", sendOffcut = isOffcut ? "1" : "";
    const newStockRows = [];

    if (cutLength) {
      const curLen = Number(row[3]) || 0;
      if (!(cutLength > 0) || cutLength >= curLen) throw new Error(`切り出す長さが不正です（現在の長さ:${curLen}mm、指定:${cutLength}mm）`);
      const remaining = curLen - cutLength;
      sendLength = cutLength; sendOffcut = "1";
      if (isOffcut) {
        sheet.getRange(ri + 1, 4).setValue(remaining);
      } else {
        const stock = Number(row[6]) || 0;
        if (stock <= 1) {
          sheet.getRange(ri + 1, 4).setValue(remaining);
          sheet.getRange(ri + 1, 7).setValue("");
          sheet.getRange(ri + 1, 9).setValue("1");
        } else {
          sheet.getRange(ri + 1, 7).setValue(stock - 1);
          newStockRows.push([generateRandomID(), row[1], row[2], remaining, row[4], row[5], "", row[7], "1", row[9] || "", "未", "", row[12], row[13], row[14]]);
        }
      }
    } else if (isOffcut) {
      sheet.deleteRow(ri + 1);
      removeSuspendEntryById_(String(row[0]));
    } else {
      const stock = Number(row[6]) || 0;
      const n = Math.floor(Number(params.outCount) || 0);
      if (n < 1 || n > stock) throw new Error(`数量が不正です（在庫:${stock}本、指定:${n}本）`);
      sendCount = n;
      if (n < stock) sheet.getRange(ri + 1, 7).setValue(stock - n);
      else { sheet.deleteRow(ri + 1); removeSuspendEntryById_(String(row[0])); }
    }
    appendRowsAsText_(sheet, newStockRows, TEXT_COLS_STOCK);

    appendRowsAsText_(getSendSheet_(), [[
      sendId, row[1], row[2], sendLength, row[4], row[5], sendCount, row[7], sendOffcut, "",
      "送付済", userName, row[12], row[13], row[14], today, destination, row[0], "", "", ""
    ]], [1, 2, 5, 6, 8, 10, 13, 16, 17, 18, 21]);

    appendLogRows_([[sendId, row[1], String(row[2]).replace("φ", ""), sendLength, row[4], row[5], sendCount, row[7], sendOffcut,
                     "", "", today, "", "客先送付", ""]]);

    const what = sendOffcut === "1" ? `${sendLength}mm（${cutLength ? "切り出し" : "端材"}）` : `${sendCount}本`;
    return { success: true, msg: `客先送付しました: ${row[1]} φ${String(row[2]).replace("φ", "")} ${what}` };
  });
}

/** 客先送付の送付先候補（過去に入れたもの・多い順） */
function getSendDestinations() {
  const sh = getTargetSheet(SEND_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  const cnt = {};
  sh.getRange(2, 17, sh.getLastRow() - 1, 1).getValues().forEach(r => {
    const v = String(r[0] || "").trim();
    if (v) cnt[v] = (cnt[v] || 0) + 1;
  });
  return Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a] || a.localeCompare(b));
}

// ---------------------------------------------------------
// 客先返却（返却操作の「客先返却」から）
// ---------------------------------------------------------

/** 客先返却の候補：客先送付シートで状態が「送付済」の行（新しい順） */
function getCustomerSentList() {
  const sh = getTargetSheet(SEND_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 21).getValues()
    .filter(r => String(r[0] || "").trim() && String(r[10] || "").trim() === "送付済")
    .map(r => ({
      sendId: String(r[0]), material: String(r[1] || ""), diameter: String(r[2] || "").replace("φ", ""),
      length: r[3], tolerance: String(r[4] || ""), thickness: String(r[5] || ""),
      count: String(r[8]) === "1" ? "" : (Number(r[6]) || 0), lot: String(r[7] || ""),
      isOffcut: String(r[8]) === "1" ? "1" : "0", userName: String(r[11] || ""),
      sendDate: cellDateStr_(r[15]), destination: String(r[16] || "")
    }))
    .sort((a, b) => b.sendDate.localeCompare(a.sendDate));
}

/**
 * 客先返却（返却操作の「客先返却」から）。通常返却と同じ形で、戻ってきた分だけを入力する。
 *   ・定尺はフリー在庫に戻す（同じ規格・ロット・受入IDのフリー在庫の行があれば本数を足す）。端材は新しい行
 *   ・ロットNoは、客先に送ったときのまま
 *   ・戻らなかった残り（送った本数 − 戻った定尺 − 戻った端材）は、自動で使い切りとして記録する
 *   ・客先送付シートの行は、1回の処理で閉じる（状態：戻りあり。1本も戻らなければ「使い切り」）
 * @param {Array<Object>} items - 返却カード1件ごと。{ id(送付ID), isReturnOffcut, returnCount, returnLength }
 *   （端材は1本ずつ別のitem、定尺は1件のitem。通常返却の execReturnToStock と同じ形）
 * @param {string} batchId - 1回の操作で共通のバッチID
 */
function execCustomerReturnBatch(items, batchId) {
  assertSystemUnlocked_();
  if (!items || items.length === 0) return "返却するものがありません。";

  return withWriteLock_(() => {
    const sendSheet  = getSendSheet_();
    const stockSheet = getTargetSheet("在庫マスタ");
    const today      = todayStr_();

    const grouped = {};
    items.forEach(it => { (grouped[it.id] = grouped[it.id] || []).push(it); });

    const skipped = [];
    let backTotal = 0, consumedTotal = 0;
    Object.keys(grouped).forEach(sendId => {
      const group = grouped[sendId];
      const values = sendSheet.getDataRange().getValues();
      const si = findRowIndexById_(values, sendId);
      if (si === -1 || String(values[si][10] || "").trim() !== "送付済") { skipped.push(sendId); return; }
      const o = values[si];

      const isOffcut  = String(o[8]) === "1";
      const sentCount = isOffcut ? 1 : (Number(o[6]) || 0);
      const stdCount  = group.filter(g => g.isReturnOffcut === false)
        .reduce((s, g) => s + Math.max(0, Math.floor(Number(g.returnCount) || 0)), 0);
      const offLens   = group.filter(g => g.isReturnOffcut === true).map(g => Number(g.returnLength) || 0);
      if (isOffcut && stdCount > 0) throw new Error(`${o[1]}：端材は定尺として返却できません。`);
      if (offLens.some(l => !(l > 0) || (Number(o[3]) > 0 && l > Number(o[3])))) {
        throw new Error(`${o[1]}：端材の長さが不正です（送った長さ ${o[3]}mm まで）。`);
      }
      if (stdCount + offLens.length > sentCount) {
        throw new Error(`${o[1]}：返却合計本数が送付数（${sentCount}本）を超えています。`);
      }
      if (stdCount + offLens.length < 1) { skipped.push(sendId); return; }

      const lot = String(o[7] || ""); // ロットは送付時のまま
      const logRows = [];
      const newStockRows = [];

      // 定尺：同じ規格・ロット・受入IDのフリー在庫の行に足す。無ければ新しい行
      if (stdCount > 0) {
        const sData = stockSheet.getDataRange().getValues();
        let target = -1;
        for (let i = 1; i < sData.length; i++) {
          const r = sData[i];
          if (!String(r[0] || "").trim()) continue;
          if (String(r[8]) === "1") continue;
          if (String(r[9] || "").trim() !== "") continue;
          if (String(r[12] || "").trim() !== String(o[12] || "").trim()) continue;
          if (!sameSpecLot_(r, o)) continue;
          target = i; break;
        }
        if (target !== -1) {
          stockSheet.getRange(target + 1, 7).setValue((Number(sData[target][6]) || 0) + stdCount);
        } else {
          newStockRows.push([generateRandomID(), o[1], o[2], o[3], o[4], o[5], stdCount, lot, "", "", "未", "", o[12], o[13], o[14]]);
        }
        logRows.push([sendId, o[1], String(o[2]).replace("φ", ""), o[3], o[4], o[5], stdCount, lot, "",
                      "", "", "", today, "客先返却", batchId || ""]);
      }
      // 端材：1本ずつ新しい行
      offLens.forEach(len => {
        newStockRows.push([generateRandomID(), o[1], o[2], len, o[4], o[5], "", lot, "1", "", "未", "", o[12], o[13], o[14]]);
        logRows.push([sendId, o[1], String(o[2]).replace("φ", ""), len, o[4], o[5], "", lot, "1",
                      "", "", "", today, "客先返却", batchId || ""]);
      });
      appendRowsAsText_(stockSheet, newStockRows, TEXT_COLS_STOCK);

      // 戻らなかった残り → 使い切り（1回で完結）
      const back   = stdCount + offLens.length;
      const remain = sentCount - back;
      if (remain > 0) {
        appendConsumedRows_([[
          sendId, o[1], o[2], o[3], o[4], o[5], isOffcut ? "" : remain, lot, o[8], o[9],
          "客先送付", o[11], o[12], o[13], o[14], today, "客先返却（戻らなかった分）"
        ]]);
        logRows.push([sendId, o[1], String(o[2]).replace("φ", ""), o[3], o[4], o[5], isOffcut ? "" : remain, lot, o[8],
                      "", "", "", "使い切り", "客先返却", batchId || ""]);
        consumedTotal += remain;
      }
      appendLogRows_(logRows);
      backTotal += back;

      // 客先送付シートの行を閉じる（書き込みの間に行がずれていないか確かめてから）
      const again = sendSheet.getDataRange().getValues();
      const ri = findRowIndexById_(again, sendId);
      if (ri !== -1) {
        sendSheet.getRange(ri + 1, 11).setValue("戻りあり");
        sendSheet.getRange(ri + 1, 19, 1, 3).setNumberFormat('@').setValues([[today, String(back), lot]]);
      }
    });

    CacheService.getScriptCache().remove("inboundSelectors");
    clearCheckoutReturnCaches_();
    if (backTotal === 0 && consumedTotal === 0) return `処理した材料はありません。\n（${skipped.length}件は、既に処理済みか、返却する本数が入っていません）`;
    let msg = `客先返却を登録しました（在庫に戻した ${backTotal}本${consumedTotal ? '、戻らなかった ' + consumedTotal + '本は使い切りとして記録' : ''}）。`;
    if (skipped.length) msg += `\n（${skipped.length}件は処理していません。既に処理済みか、返却する本数が入っていません）`;
    return msg;
  });
}

// ---------------------------------------------------------
// 材料整理
// ---------------------------------------------------------

/** 材料整理「出庫中の材料」：出庫中シートの全行（出庫日の古い順・経過日数つき） */
function getOutgoingListForOrganize() {
  const today = new Date(todayStr_());
  return readOutRows_().map(r => {
    const o = createOutObj_(r);
    const d = o.outDate ? new Date(o.outDate) : null;
    o.days = d && !isNaN(d) ? Math.round((today - d) / 86400000) : "";
    return o;
  }).sort((a, b) => a.outDate.localeCompare(b.outDate));
}

/** 材料整理「出庫中の材料」：選んだ行を使い切り扱いにする */
function execOrganizeConsume(ids) {
  return consumeOutgoing_((ids || []).map(String), "材料整理タブ");
}

/** 材料整理「倉庫の材料」：在庫マスタの全行 */
function getWarehouseStockList() {
  return loadMasterList();
}

/**
 * 材料整理「倉庫の材料」：選んだ在庫マスタの行を消す（使い切りシートへ。K=在庫、Q=材料整理タブ（理由））
 * @param {Array<string>} ids
 * @param {string} reason - 廃棄 / 入力ミス / 紛失
 */
function execDeleteWarehouseStock(ids, reason) {
  assertSystemUnlocked_();
  reason = String(reason || "").trim();
  if (!reason) throw new Error("理由を選んでください。");
  const idSet = new Set((ids || []).map(String));
  return withWriteLock_(() => {
    const sheet = getTargetSheet("在庫マスタ");
    const data = sheet.getDataRange().getValues();
    const rows = [];
    for (let i = 1; i < data.length; i++) {
      if (!idSet.has(String(data[i][0]))) continue;
      const r = data[i];
      rows.push([r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], "在庫", r[11], r[12], r[13], r[14],
                 todayStr_(), `材料整理タブ（${reason}）`]);
    }
    appendConsumedRows_(rows); // 先に全部コピー。失敗したら1件も消さない
    let count = 0;
    for (let i = data.length - 1; i >= 1; i--) {
      if (idSet.has(String(data[i][0]))) {
        sheet.deleteRow(i + 1);
        removeSuspendEntryById_(String(data[i][0]));
        count++;
      }
    }
    return { success: true, msg: `${count}件を在庫から消しました（使い切りシートに移しました）。` };
  });
}

/** 材料整理の「⚠ 最新ロット」用：最後に発行したロットNo（最新ロットNoシート）。無ければ在庫マスタの最大 */
function getLatestLotNo() {
  const counter = getLotCounterSheet_();
  const v = counter ? String(counter.getRange("A2").getValue() || "").trim() : "";
  if (/^\d{6}$/.test(v)) return v; // 最新ロットNoシートの値（年2桁＋連番4桁）
  const sheet = getTargetSheet("在庫マスタ");
  if (!sheet || sheet.getLastRow() <= 1) return "";
  const lots = sheet.getRange(2, 8, sheet.getLastRow() - 1, 1).getValues().flat()
    .map(l => String(l || "").trim()).filter(l => l);
  return lots.reduce((max, l) => (l > max ? l : max), "");
}

// ---------------------------------------------------------
// テストデータの移し替え（一度だけ）
// ---------------------------------------------------------

/** 試し実行（シートは変えない。何が移るかをログに出す） */
function oneTimeMigrateToOutgoingDryRun() { return migrateToOutgoing_(true); }
/** 本実行（先に在庫マスタ・持ち出しログのコピーを取っておくこと） */
function oneTimeMigrateToOutgoingRun()    { return migrateToOutgoing_(false); }

function migrateToOutgoing_(dryRun) {
  const stockSheet = getTargetSheet("在庫マスタ");
  const logSheet   = getTargetSheet("持ち出しログ");
  const master = stockSheet.getDataRange().getValues();
  const logs   = logSheet.getDataRange().getValues();
  const masterById = {};
  master.slice(1).forEach((r, i) => { if (String(r[0] || "").trim()) masterById[String(r[0])] = { row: r, index: i + 1 }; });

  const pending = buildLatestPendingCheckoutById_(logs.slice(1));
  const catOf = (logCat, job) => {
    const c = String(logCat || "").trim();
    if (c === "専用在庫" || c === "フリー") return c;
    if (c === "寸法出し" || !job) return "手配番号なし";
    return "フリー";
  };

  const outRows = [], newLogRows = [], deleteIdx = [], report = [];
  const skippedSend = [], skippedOther = [];
  const usedPending = {};

  // ① 在庫マスタの「済」の行
  master.slice(1).forEach((r, i) => {
    if (String(r[10] || "").trim() !== "済") return;
    const id = String(r[0]);
    const lg = pending[id];
    usedPending[id] = true;
    const isOffcut = String(r[8]) === "1";
    const job = String((lg && lg[9]) || r[9] || "").trim();
    const cat = catOf(lg && lg[13], job);
    const count = isOffcut ? "" : (lg ? (Number(lg[6]) || 0) : 0);
    const name = String((lg && lg[10]) || r[11] || "").trim();
    const date = lg ? cellDateStr_(lg[11]) : "";
    const batch = lg ? String(lg[14] || "") : "";
    const outId = generateRandomID();
    outRows.push([outId, r[1], r[2], r[3], r[4], r[5], count, r[7], isOffcut ? "1" : "", job, cat, name, r[12], r[13], r[14], date, id, batch]);
    newLogRows.push([outId, r[1], String(r[2]).replace("φ", ""), r[3], r[4], r[5], count, r[7], isOffcut ? "1" : "", job, name, date, "", cat, batch]);
    deleteIdx.push(i + 1);
    report.push(`在庫マスタ「済」→出庫中: ${r[1]} φ${r[2]} ${r[3]} ロット${r[7]} ${isOffcut ? "端材" : count + "本"} ${job || "(手配番号なし)"} ${name} ${date}${lg ? "" : " ※ログなし"}`);
  });

  // ② 在庫マスタに行が無い、未返却の出庫ログ
  Object.keys(pending).forEach(id => {
    if (usedPending[id]) return;
    const lg = pending[id];
    if (String(lg[13] || "").trim() === "客先送付") { skippedSend.push(id); return; }
    if (masterById[id]) { skippedOther.push(`${id}（在庫マスタに「${master[masterById[id].index][10]}」で残っている）`); return; }
    const isOffcut = String(lg[8]) === "1";
    const job = String(lg[9] || "").trim();
    const cat = catOf(lg[13], job);
    const count = isOffcut ? "" : (Number(lg[6]) || 0);
    const date = cellDateStr_(lg[11]);
    const outId = generateRandomID();
    outRows.push([outId, lg[1], lg[2], lg[3], lg[4], lg[5], count, lg[7], isOffcut ? "1" : "", job, cat, String(lg[10] || ""), "", "", "", date, id, String(lg[14] || "")]);
    newLogRows.push([outId, lg[1], lg[2], lg[3], lg[4], lg[5], count, lg[7], isOffcut ? "1" : "", job, String(lg[10] || ""), date, "", cat, String(lg[14] || "")]);
    report.push(`ログのみ→出庫中: ${lg[1]} φ${lg[2]} ${lg[3]} ロット${lg[7]} ${isOffcut ? "端材" : count + "本"} ${job || "(手配番号なし)"} ${lg[10]} ${date} [${cat}]`);
  });

  const summary = [
    dryRun ? "【試し実行】シートは変えていません" : "【本実行】",
    `出庫中シートへ移す: ${outRows.length}件（在庫マスタ「済」${deleteIdx.length}件・ログのみ ${outRows.length - deleteIdx.length}件）`,
    `在庫マスタから消す「済」の行: ${deleteIdx.length}件`,
    `持ち出しログ: ${logs.length - 1}行を消して、出庫の記録 ${newLogRows.length}行を入れ直す`,
    `対象外（客先送付のログ）: ${skippedSend.length}件`,
    `対象外（その他）: ${skippedOther.length}件 ${skippedOther.join(" / ")}`,
    "---"
  ].concat(report).join("\n");
  Logger.log(summary);
  if (dryRun) return summary;

  withWriteLock_(() => {
    const outSheet = getOutSheet_();
    if (outSheet.getLastRow() > 1) throw new Error("出庫中シートに既にデータがあります。移し替えは一度だけ実行してください。");
    appendRowsAsText_(outSheet, outRows, [1, 2, 5, 6, 8, 10, 13, 16, 17, 18]);
    deleteIdx.sort((a, b) => b - a).forEach(idx => stockSheet.deleteRow(idx + 1));
    if (logSheet.getLastRow() > 1) logSheet.getRange(2, 1, logSheet.getLastRow() - 1, logSheet.getLastColumn()).clearContent();
    appendLogRows_(newLogRows);
  });
  clearCheckoutReturnCaches_();
  return summary;
}
