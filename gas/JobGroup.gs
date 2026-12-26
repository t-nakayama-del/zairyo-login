// =========================================================
// JobGroup.gs ─ 付随の手配番号（共用手配）
//
// 1本の材料から、図面（手配）が数枚分とれる場合の管理。
//   代表の手配番号（例 12.1-1）…在庫マスタ・出庫中・持ち出しログに載る番号（いちばん若い番号）
//   付随の手配番号（例 12.1-2, 12.1-3）…同じ材料を一緒に使う番号。「共用手配」シートに記録する
//
// 「共用手配」シート：A=代表手配番号 B=付随手配番号 C=登録日 D=登録者
//   ・シートが無ければ、初めて使うときに自動で作る
//   ・付随番号は、ほかの手配番号・ほかの代表の付随と同じ番号でも登録できる（年をまたいで残った材料と番号がぶつかることがあるため）。
//     確認が要るのは「手配番号として」入力するとき（受入の inbound_findSameJob が調べる）。付随番号の入力では確認しない
//   ・同じ代表に、同じ付随番号は2つ入らない（入力しても受け付けない）
//   ・代表番号の材料が在庫マスタ・出庫中のどちらにも無くなった行は「古い記録」とみなして、画面からは無視する
// =========================================================

const JOBGROUP_SHEET_NAME = "共用手配";
const JOBGROUP_JOB_RE_ = /^(\d{1,2})\.(\d{1,2})-(\d+)$/;

function getOrCreateJobGroupSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(JOBGROUP_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(JOBGROUP_SHEET_NAME);
    sheet.getRange(1, 1, 1, 4).setValues([["代表手配番号", "付随手配番号", "登録日", "登録者"]]);
    sheet.getRange(1, 1, 1, 4).setFontWeight("bold");
    sheet.getRange(1, 1, sheet.getMaxRows(), 3).setNumberFormat("@"); // 手配番号は文字のまま（日付に化けない）
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** 手配番号の表記ゆれ（全角・ハイフンの種類・空白）をそろえる */
function jobGroupNorm_(v) {
  return String(v == null ? "" : v)
    .replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/[．。]/g, ".")
    .replace(/[－ー―−‐‑–—]/g, "-")
    .replace(/[\s\u3000]/g, "");
}

/**
 * 付随番号の入力を、フル表記（例 12.1-2）にそろえる。
 * 数字だけ（"2"）なら、代表番号の「月.日-」を頭に付ける。形式が合わなければ "" を返す。
 */
function jobGroupFullSub_(rep, sub) {
  const s = jobGroupNorm_(sub);
  if (!s) return "";
  if (/^\d+$/.test(s)) {
    const m = JOBGROUP_JOB_RE_.exec(jobGroupNorm_(rep));
    if (!m) return "";
    return m[1] + "." + m[2] + "-" + Number(s);
  }
  return JOBGROUP_JOB_RE_.test(s) ? s : "";
}

/** 在庫マスタ・出庫中に、今ある手配番号（J列）の集合 */
function jobGroupLiveJobs_() {
  const live = new Set();
  try {
    const sSheet = getTargetSheet("在庫マスタ");
    if (sSheet && sSheet.getLastRow() >= 2) {
      sSheet.getRange(2, 10, sSheet.getLastRow() - 1, 1).getValues()
        .forEach(r => { const j = jobGroupNorm_(r[0]); if (j) live.add(j); });
    }
  } catch (e) { Logger.log("jobGroupLiveJobs_(在庫マスタ)失敗: " + e); }
  try {
    readOutRows_().forEach(r => { const j = jobGroupNorm_(r[9]); if (j) live.add(j); });
  } catch (e) { Logger.log("jobGroupLiveJobs_(出庫中)失敗: " + e); }
  return live;
}

/** シートの全行（1行目の見出しは除く）。[{row, rep, sub}] */
function jobGroupRows_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, 4).getValues()
    .map((r, i) => ({ row: i + 2, rep: jobGroupNorm_(r[0]), sub: jobGroupNorm_(r[1]) }))
    .filter(x => x.rep && x.sub);
}

/**
 * 付随番号の入力を確かめる（読むだけ。書かない）。
 * entries: [{rep, subs:[...]}]（subs は数字だけでも、フル表記でもよい）
 * 戻り値: [{rep, subs:[フル表記]}]（正規化済み。同じ代表の中で同じ番号は1つにまとめる）。
 * 止めるのは、形式が違う・代表と同じ番号・同じ受入の別の内訳の代表番号と同じ、のときだけ（Error を投げる）。
 * ほかの手配番号・ほかの代表の付随と同じ番号でも止めない。
 */
function jobGroupValidate_(entries) {
  const out = [];
  const reps = new Set(entries.map(e => jobGroupNorm_(e.rep)).filter(Boolean));

  entries.forEach(e => {
    const rep = jobGroupNorm_(e.rep);
    const rawSubs = (e.subs || []).map(s => String(s == null ? "" : s)).filter(s => jobGroupNorm_(s));
    if (rawSubs.length === 0) return;
    if (!JOBGROUP_JOB_RE_.test(rep)) {
      throw new Error("付随番号を付けるには、代表の手配番号を「月.日-枚目」の形式で入れてください（例: 12.1-1）。");
    }
    const subs = [];
    rawSubs.forEach(raw => {
      const sub = jobGroupFullSub_(rep, raw);
      if (!sub) throw new Error("付随番号「" + raw + "」の形式が正しくありません（例: 12.1-2、または 2）。");
      if (sub === rep) throw new Error("付随番号「" + sub + "」が、代表の手配番号と同じです。");
      if (reps.has(sub)) throw new Error("付随番号「" + sub + "」は、同じ受入の別の内訳で手配番号として使われています。");
      if (!subs.includes(sub)) subs.push(sub);
    });
    out.push({ rep: rep, subs: subs });
  });
  return out;
}

/**
 * 付随番号を書き込む（ロックは呼び出し側で取る）。
 * validated: jobGroupValidate_ の戻り値。同じ代表・同じ付随の組が、もう書いてあれば足さない。
 * 戻り値: 新しく足した付随番号のフル表記の配列
 */
function jobGroupWrite_(validated, userName) {
  const sheet = getOrCreateJobGroupSheet_();
  const rows = jobGroupRows_(sheet);
  const today = todayStr_();
  const added = [];
  const toAppend = [];
  validated.forEach(e => {
    e.subs.forEach(sub => {
      if (rows.some(x => x.rep === e.rep && x.sub === sub)) return; // すでに登録済み
      toAppend.push([e.rep, sub, today, String(userName || "")]);
      added.push(sub);
    });
  });
  if (toAppend.length > 0) {
    const start = sheet.getLastRow() + 1;
    sheet.getRange(start, 1, toAppend.length, 4).setNumberFormat("@").setValues(toAppend);
  }
  return added;
}

/** 付随番号の手配不足を解消する。count は代表番号の材料の本数 */
function jobGroupResolveShortage_(subs, count) {
  const warnings = [];
  (subs || []).forEach(sub => {
    try { resolveShortageOnInbound(sub, count); }
    catch (e) { warnings.push("付随番号 " + sub + " の手配不足の更新に失敗しました"); Logger.log("jobGroupResolveShortage_失敗: " + e); }
  });
  return warnings;
}

function jobGroupClearCaches_() {
  const cache = CacheService.getScriptCache();
  cache.remove("checkoutInitialData");
  cache.remove("returnInitialData");
}

/**
 * 画面用：今も材料がある代表番号と、その付随番号の一覧。
 * 戻り値: { repToSubs: {代表: [付随...]}, pairs: [[付随, 代表]...], subToRep: {付随: 代表（同じ付随が複数の代表にあるときは最後の1つ）} }
 */
function jobgroup_getMap() {
  const result = { repToSubs: {}, pairs: [], subToRep: {} };
  try {
    const sheet = getOrCreateJobGroupSheet_();
    const rows = jobGroupRows_(sheet);
    if (rows.length === 0) return result;
    const live = jobGroupLiveJobs_();
    rows.forEach(x => {
      if (!live.has(x.rep)) return;
      if (!result.repToSubs[x.rep]) result.repToSubs[x.rep] = [];
      if (result.repToSubs[x.rep].includes(x.sub)) return;
      result.repToSubs[x.rep].push(x.sub);
      result.pairs.push([x.sub, x.rep]);
      result.subToRep[x.sub] = x.rep;
    });
  } catch (e) {
    Logger.log("jobgroup_getMap失敗: " + e);
  }
  return result;
}

/** 付随番号が入力された手配番号から、代表の手配番号に直す（代表番号ならそのまま返す） */
function jobGroupToRep_(job) {
  const j = jobGroupNorm_(job);
  if (!j) return String(job == null ? "" : job);
  const map = jobgroup_getMap();
  return map.subToRep[j] || String(job);
}

/**
 * 在庫マスタ「付随を登録」：代表番号に付随番号を足す。
 * params: { rep, subs:[...], userName }
 * 戻り値: { ok, added:[...], error?, warnings:[...] }
 */
function jobgroup_addSubs(params) {
  try {
    const rep = jobGroupNorm_(params && params.rep);
    const subs = (params && params.subs) || [];
    return withWriteLock_(() => {
      const validated = jobGroupValidate_([{ rep: rep, subs: subs }]);
      if (validated.length === 0) return { ok: false, error: "付随番号を入力してください。" };
      // 代表番号の材料が今ある場合だけ付けられる
      if (!jobGroupLiveJobs_().has(rep)) return { ok: false, error: "手配番号「" + rep + "」の材料が、在庫マスタ・出庫中にありません。" };
      const added = jobGroupWrite_(validated, params && params.userName);
      // 手配不足の解消：代表番号の在庫本数（在庫マスタのG列の合計）ぶん
      let warnings = [];
      if (added.length > 0) {
        let total = 0;
        const sSheet = getTargetSheet("在庫マスタ");
        if (sSheet && sSheet.getLastRow() >= 2) {
          sSheet.getRange(2, 1, sSheet.getLastRow() - 1, 10).getValues().forEach(r => {
            if (jobGroupNorm_(r[9]) === rep && String(r[8]) !== "1") total += Number(r[6]) || 0;
          });
        }
        if (total > 0) warnings = jobGroupResolveShortage_(added, total);
      }
      jobGroupClearCaches_();
      return { ok: true, added: added, warnings: warnings };
    });
  } catch (e) {
    return { ok: false, error: String(e && e.message ? e.message : e) };
  }
}

/** 在庫マスタ：付随番号をひとつ外す。params: { rep, sub } */
function jobgroup_removeSub(params) {
  try {
    const rep = jobGroupNorm_(params && params.rep);
    const sub = jobGroupNorm_(params && params.sub);
    return withWriteLock_(() => {
      const sheet = getOrCreateJobGroupSheet_();
      const rows = jobGroupRows_(sheet).filter(x => x.rep === rep && x.sub === sub);
      rows.map(x => x.row).sort((a, b) => b - a).forEach(r => sheet.deleteRow(r));
      jobGroupClearCaches_();
      return { ok: true, removed: rows.length };
    });
  } catch (e) {
    return { ok: false, error: String(e && e.message ? e.message : e) };
  }
}
