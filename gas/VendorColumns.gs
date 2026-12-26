/**
 * 会社別シートの列の入れ替え（1回だけ行う作業）
 *
 *   入れ替え前： R=ミルシート番号, S=完了フラグ, T=ロットNo
 *   入れ替え後： R=ロットNo,       S=完了フラグ, T=ミルシート番号, U=ミルシート受領
 *
 * ★アプリ側は1行目の見出しで列を調べて動くので（Main.gs vendorCols_）、
 *   この入れ替えの前でも後でも、デプロイは先でも後でも大丈夫。
 *
 * 【使い方】
 *   1. まず必ずスプレッドシート全体のコピーを取る（Drive で「コピーを作成」）。
 *   2. 「試し実行」：migrateVendorColumnsDryRun を実行。何も書き換えず、ログに会社ごとの件数と判定が出る。
 *   3. 写しで確認したい時は、スクリプトのプロパティ MIGRATE_TARGET_ID に「写しのスプレッドシートID」を入れてから
 *      migrateVendorColumns を実行（本番は触らない）。確認が済んだらそのプロパティを削除する。
 *   4. 本番：プロパティ MIGRATE_TARGET_ID を空にして、migrateVendorColumns を実行。
 *   途中で止まっても、見出しで「済み／未」を判定するので、もう一度実行して大丈夫（済みの会社は飛ばす）。
 */

/** 試し実行（何も書き換えない） */
function migrateVendorColumnsDryRun() { return migrateVendorColumns_(true); }

/** 本実行（先にスプレッドシートのコピーを取っておくこと） */
function migrateVendorColumns() { return migrateVendorColumns_(false); }

function migrateVendorTargetSs_() {
  const id = PropertiesService.getScriptProperties().getProperty("MIGRATE_TARGET_ID");
  return SpreadsheetApp.openById(id ? id : SPREADSHEET_ID);
}

/**
 * [R,S,T] の3列ぶんの行（1行目から）を、[T,S,R]（ロットNoをR、ミルシート番号をT）に並べ替える。純粋関数。
 * 3行目以降（データ行）のロットNo・ミルシート番号は、先頭の0が落ちないよう文字にそろえる。
 */
function swapVendorColumnRows_(rows) {
  const txt = v => (v === null || v === undefined || v === "") ? "" : String(v);
  return rows.map((r, i) => {
    const mill = r[0], flag = r[1], lot = r[2];
    return i >= 2 ? [txt(lot), flag, txt(mill)] : [lot, flag, mill]; // 1〜2行目（見出し・メモ）はそのまま入れ替え
  });
}

function migrateVendorColumns_(dry) {
  const ss = migrateVendorTargetSs_();
  const vs = ss.getSheetByName("業者マスタ");
  if (!vs || vs.getLastRow() < 2) throw new Error("業者マスタが見つかりません。");
  const names = vs.getRange(2, 1, vs.getLastRow() - 1, 1).getValues().flat().map(v => String(v).trim()).filter(v => v);
  const out = [];
  out.push("対象スプレッドシート：" + ss.getName() + (dry ? "（試し実行・書き換えなし）" : "（本実行）"));
  let done = 0, skip = 0, bad = 0;
  names.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) { out.push("・" + name + "：シートが見つかりません"); bad++; return; }
    const head = sh.getRange(1, 1, 1, Math.min(21, sh.getMaxColumns())).getValues()[0].map(v => String(v == null ? "" : v).replace(/\s/g, ""));
    const hR = head[17] || "", hT = head[19] || "";
    if (hR === VENDOR_HEAD_LOT_ && hT === VENDOR_HEAD_MILL_) { out.push("・" + name + "：入れ替え済み（飛ばします）"); skip++; return; }
    if (hR !== VENDOR_HEAD_MILL_ || hT !== VENDOR_HEAD_LOT_) {
      out.push("・" + name + "：1行目の見出しが想定と違います（R=「" + hR + "」, T=「" + hT + "」）。飛ばします"); bad++; return;
    }
    const lastRow = sh.getLastRow();
    if (dry) { out.push("・" + name + "：入れ替えます（" + lastRow + "行）"); done++; return; }

    if (sh.getMaxColumns() < 21) sh.insertColumnsAfter(sh.getMaxColumns(), 21 - sh.getMaxColumns());
    const rg = sh.getRange(1, 18, lastRow, 3); // R〜T
    const swapped = swapVendorColumnRows_(rg.getValues());
    // 文字のままにする（先頭の0を落とさない）：データ行のR（ロットNo）・T（ミルシート番号）
    if (lastRow >= 3) {
      sh.getRange(3, 18, lastRow - 2, 1).setNumberFormat("@");
      sh.getRange(3, 20, lastRow - 2, 1).setNumberFormat("@");
    }
    rg.setValues(swapped);
    sh.getRange(1, 21).setValue(VENDOR_HEAD_RCPT_);
    out.push("・" + name + "：入れ替えました（" + lastRow + "行）");
    done++;
  });
  out.push("入れ替え" + (dry ? "予定" : "済み") + " " + done + "社／すでに済み " + skip + "社／要確認 " + bad + "社");
  const msg = out.join("\n");
  Logger.log(msg);
  return msg;
}
