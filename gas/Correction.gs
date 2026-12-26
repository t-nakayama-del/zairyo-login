/**
 * Correction.gs — 「訂正」メニュー（材料に関する項目の訂正）
 *
 *   ・パスワードが合わないと、検索も訂正もできない（毎回サーバー側で確認する）。
 *     パスワードはスクリプトのプロパティ CORRECTION_PASSWORD。無ければ既定値（下の CORRECTION_PASSWORD_DEFAULT_）。
 *   ・訂正できるのは「在庫マスタに残っている材料」だけ。受入ID・元IDなどの個別のIDは直せない。
 *   ・金額は直さない（金額登録で直す）。
 *   ・1回の受入＝会社別シートの1行（受入ID）と、同じ元IDを持つ在庫マスタの行たち（内訳）をまとめて直す。
 *   ・出庫・返却の記録があるロットの「材質・径・長さ・公差・厚さ・本数・ロットNo」は直せない（記録とずれるため）。
 *     受入日・手配番号・ミルシート番号・チャージNo・備考は、いつでも直せる。
 *   ・ロットNoを直す時は、他の受入と同じ番号にならないかを必ず調べる。「最新ロットNo」は変えない。
 */
const CORRECTION_PASSWORD_DEFAULT_ = "5678";
const CORRECTION_MAX_RESULTS_ = 200;
// 出庫・返却の記録が残るシート（H列＝ロットNo）
const CORRECTION_LOT_SHEETS_ = ["出庫中", "持ち出しログ", "使い切り", "客先送付"];

function correctionPasswordOk_(pw) {
  const p = PropertiesService.getScriptProperties().getProperty("CORRECTION_PASSWORD") || CORRECTION_PASSWORD_DEFAULT_;
  return String(pw == null ? "" : pw) === String(p);
}

/** パスワード確認（画面を開く時） */
function correction_checkPassword(pw) {
  return { success: correctionPasswordOk_(pw), msg: correctionPasswordOk_(pw) ? "" : "パスワードが違います。" };
}

// ── 文字・日付のそろえ方 ────────────────────────────────
function corrNum_(v) { return Number(String(v == null ? "" : v).replace(/,/g, "").trim()); }
function corrStr_(v) { return String(v == null ? "" : v).trim(); }
function corrDia_(v) { return corrStr_(v).replace("φ", "").trim(); }
function corrDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, "JST", "yyyy-MM-dd");
  const s = corrStr_(v).replace(/\//g, "-");
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  return m ? m[1] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[3]).slice(-2) : s;
}
/** 備考列の文字を「半切の有無・チャージNo・備考」に分ける／つなぐ（Main.gs の splitVendorRemark_ と共通） */
function corrSplitRemark_(q) { return splitVendorRemark_(q); }
function corrJoinRemark_(half, charge, remark) { return joinVendorRemark_(half, charge, remark); }

// ── データの読み込み ───────────────────────────────────
function corrLoad_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const stock = ss.getSheetByName("在庫マスタ");
  if (!stock) throw new Error("在庫マスタが見つかりません。");
  const sLast = stock.getLastRow();
  const stockRows = sLast >= 2 ? stock.getRange(2, 1, sLast - 1, 15).getValues() : [];

  // 会社別シート：受入ID → { vendor, sheet, rowNum, row, cols }
  const vIndex = {}, vLots = {};
  const vs = ss.getSheetByName("業者マスタ");
  const names = vs && vs.getLastRow() >= 2 ? vs.getRange(2, 1, vs.getLastRow() - 1, 1).getValues().flat().map(corrStr_).filter(x => x) : [];
  names.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 3) return;
    const cols = vendorCols_(sh);
    readVendorRows_(sh).forEach((row, i) => {
      const id = corrStr_(row[0]);
      if (!id) return;
      vIndex[id] = { vendor: name, rowNum: i + 3, row: row, cols: cols };
      const lot = vendorSheetLot_(row, cols);
      if (lot) (vLots[lot] = vLots[lot] || []).push(id);
    });
  });

  // 出庫・返却の記録があるロット
  const used = new Set();
  CORRECTION_LOT_SHEETS_.forEach(n => {
    const sh = ss.getSheetByName(n);
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 8, sh.getLastRow() - 1, 1).getValues().forEach(r => { const l = corrStr_(r[0]); if (l) used.add(l); });
  });
  return { ss: ss, stock: stock, stockRows: stockRows, vIndex: vIndex, vLots: vLots, usedLots: used };
}

/** 在庫マスタの行を「受入」ごとにまとめる（元IDが同じ行＝1回の受入の内訳。元IDが空なら行ごと） */
function corrGroups_(D) {
  const groups = {};
  D.stockRows.forEach((r, i) => {
    const id = corrStr_(r[0]);
    if (!id) return;
    const key = corrStr_(r[12]) || id;
    (groups[key] = groups[key] || []).push({ row: r, rowNum: i + 2 });
  });
  return groups;
}

function corrBuildItem_(key, stockList, D) {
  const v = D.vIndex[key];
  const first = stockList[0].row;
  const rm = v ? corrSplitRemark_(v.row[16]) : { half: false, charge: "", remark: "" };
  const lot = v ? (vendorSheetLot_(v.row, v.cols) || corrStr_(first[7])) : corrStr_(first[7]);
  const stockTotal = stockList.reduce((s, x) => s + (Number(x.row[6]) || 0), 0);
  const recvCount = v ? corrNum_(v.row[8]) : stockTotal;
  const expected = rm.half ? recvCount * 2 : recvCount;
  const hasOffcut = stockList.some(x => corrStr_(x.row[8]) === "1");
  const usedLot = !!lot && D.usedLots.has(lot);
  const usedByCount = !!v && stockTotal !== expected;
  const locked = usedLot || usedByCount || hasOffcut;
  return {
    key: key,
    hasVendor: !!v,
    vendor: v ? v.vendor : "",
    date: v ? corrDate_(v.row[2]) : "",
    material: v ? corrStr_(v.row[3]) : (corrStr_(first[13]) || corrStr_(first[1])),
    diameter: v ? corrDia_(v.row[4]) : corrDia_(first[2]),
    length: v ? corrNum_(v.row[5]) : corrNum_(first[3]),
    tolerance: v ? corrStr_(v.row[6]) : corrStr_(first[4]),
    thickness: v ? corrStr_(v.row[7]) : corrStr_(first[5]),
    count: recvCount,
    lot: lot,
    mill: v ? corrStr_(v.row[v.cols.mill - 1]) : corrStr_(first[14]),
    charge: rm.charge,
    remark: rm.remark,
    halfCut: rm.half,
    locked: locked,
    lockReason: !locked ? "" : (usedLot ? "出庫・返却の記録があるロットです" : (hasOffcut ? "端材に分けられています" : "在庫の本数が受入と合っていません（出庫済みの分があります）")),
    stock: stockList.map(x => ({ id: corrStr_(x.row[0]), count: Number(x.row[6]) || 0, jobNum: corrStr_(x.row[9]), offcut: corrStr_(x.row[8]) === "1", length: corrNum_(x.row[3]) }))
  };
}

// ── 検索 ────────────────────────────────────────────
function corrContains_(hay, needle) {
  const n = corrStr_(needle).toLowerCase();
  return !n || String(hay == null ? "" : hay).toLowerCase().indexOf(n) !== -1;
}

function correction_search(pw, f) {
  if (!correctionPasswordOk_(pw)) return { success: false, msg: "パスワードが違います。" };
  f = f || {};
  const D = corrLoad_();
  const groups = corrGroups_(D);
  const out = [];
  Object.keys(groups).forEach(key => {
    const it = corrBuildItem_(key, groups[key], D);
    if (f.dateFrom && !(it.date && it.date >= f.dateFrom)) return;
    if (f.dateTo && !(it.date && it.date <= f.dateTo)) return;
    if (f.vendor && it.vendor !== f.vendor) return;
    if (!corrContains_(it.material, f.material)) return;
    if (corrStr_(f.diameter) && corrDia_(it.diameter) !== corrDia_(f.diameter)) return;
    if (corrStr_(f.length) && corrNum_(it.length) !== corrNum_(f.length)) return;
    if (!corrContains_(it.tolerance, f.tolerance)) return;
    if (corrStr_(f.jobNum) && !it.stock.some(s => corrContains_(s.jobNum, f.jobNum))) return;
    if (!corrContains_(it.lot, f.lot)) return;
    if (!corrContains_(it.charge, f.charge)) return;
    if (!corrContains_(it.mill, f.mill)) return;
    if (!corrContains_(it.remark, f.remark)) return;
    out.push(it);
  });
  out.sort((a, b) => (b.date || "").localeCompare(a.date || "") || String(b.lot).localeCompare(String(a.lot)));
  return { success: true, total: out.length, items: out.slice(0, CORRECTION_MAX_RESULTS_), vendors: Object.keys(D.vIndex).length ? corrVendorNames_(D) : [] };
}

function corrVendorNames_(D) {
  const set = {};
  Object.keys(D.vIndex).forEach(k => { set[D.vIndex[k].vendor] = 1; });
  return Object.keys(set).sort();
}

/** 受入業者の選択肢（訂正画面を開いた時） */
function correction_vendors(pw) {
  if (!correctionPasswordOk_(pw)) return { success: false, msg: "パスワードが違います。" };
  const vs = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("業者マスタ");
  const names = vs && vs.getLastRow() >= 2 ? vs.getRange(2, 1, vs.getLastRow() - 1, 1).getValues().flat().map(corrStr_).filter(x => x) : [];
  return { success: true, vendors: names };
}

// ── 訂正 ────────────────────────────────────────────
/** 在庫マスタのB列（通称名）に入れる材質名（受入と同じ決め方） */
function corrStockMaterial_(ss, cleanMat) {
  const aliasSheet = ss.getSheetByName("材料通称名");
  if (aliasSheet && aliasSheet.getLastRow() >= 2) {
    const hit = aliasSheet.getRange(2, 1, aliasSheet.getLastRow() - 1, 2).getValues().find(r => corrStr_(r[0]) === cleanMat);
    if (hit) return corrStr_(hit[1]) || cleanMat;
    return aliasResolver_()(cleanMat) || cleanMat;
  }
  return cleanMat;
}

// 訂正できる項目（payload.changes のキー）
const CORRECTION_FIELDS_ = ["date", "material", "diameter", "length", "tolerance", "thickness", "count", "lot", "mill", "charge", "remark"];
const CORRECTION_LOCKED_FIELDS_ = ["material", "diameter", "length", "tolerance", "thickness", "count", "lot"];

/**
 * 訂正する。
 * @param {string} pw
 * @param {Object} p - { key: 受入ID(または在庫ID), changes: {項目: 新しい値}, jobNums: [{id: 在庫マスタの行のID, jobNum}] }
 */
function correction_apply(pw, p) {
  if (!correctionPasswordOk_(pw)) return { success: false, msg: "パスワードが違います。" };
  assertSystemUnlocked_();
  return withWriteLock_(() => {
    const D = corrLoad_();
    const groups = corrGroups_(D);
    const key = corrStr_(p && p.key);
    if (!groups[key]) return { success: false, msg: "対象の材料が在庫マスタに見つかりません（すでに使い切りなどで無くなっています）。" };
    const it = corrBuildItem_(key, groups[key], D);
    const v = D.vIndex[key];
    const ch = (p && p.changes) || {};
    const done = [];

    // 1) 何が変わるか（今の値と比べる）と、直せるかの確認
    const diff = {};
    CORRECTION_FIELDS_.forEach(f => {
      if (!(f in ch)) return;
      let nv = ch[f];
      if (f === "length" || f === "count") nv = corrNum_(nv);
      else if (f === "diameter") nv = corrDia_(nv);
      else nv = corrStr_(nv);
      if (nv !== it[f]) diff[f] = nv;
    });
    const jobChanges = ((p && p.jobNums) || []).filter(j => {
      const cur = it.stock.find(s => s.id === corrStr_(j.id));
      return cur && cur.jobNum !== corrStr_(j.jobNum);
    });
    if (!Object.keys(diff).length && !jobChanges.length) return { success: false, msg: "変更がありません。" };

    if (!it.hasVendor) {
      const vOnly = ["date", "charge", "remark"].filter(f => f in diff);
      if (vOnly.length) return { success: false, msg: "会社別シートに受入の記録が無い材料なので、受入日・チャージNo・備考は直せません。" };
    }
    const lockedHit = CORRECTION_LOCKED_FIELDS_.filter(f => f in diff);
    if (it.locked && lockedHit.length) return { success: false, msg: "この材料は直せない項目があります（" + it.lockReason + "）。受入日・手配番号・ミルシート番号・チャージNo・備考だけ直せます。" };

    // 2) 入力の確認
    if ("date" in diff && !/^\d{4}-\d{2}-\d{2}$/.test(diff.date)) return { success: false, msg: "受入日の形式が正しくありません。" };
    if ("material" in diff && !diff.material) return { success: false, msg: "材質が空欄です。" };
    if ("diameter" in diff && !diff.diameter) return { success: false, msg: "径が空欄です。" };
    if ("length" in diff) {
      if (!(diff.length > 0)) return { success: false, msg: "長さが正しくありません。" };
      if (it.halfCut && diff.length % 2 !== 0) return { success: false, msg: "半切の材料なので、長さは偶数にしてください。" };
    }
    if ("count" in diff) {
      if (!(diff.count >= 1) || Math.floor(diff.count) !== diff.count) return { success: false, msg: "本数は1以上の整数にしてください。" };
      if (it.stock.length !== 1) return { success: false, msg: "手配番号やフリー在庫に分かれている材料の本数は、ここでは直せません（内訳が複数あります）。" };
    }
    if ("mill" in diff) diff.mill = toHalfWidthAlnum(diff.mill);
    if ("charge" in diff) {
      diff.charge = toHalfWidthAlnum(diff.charge);
      if (diff.charge && !/^[A-Za-z0-9\-]{1,20}$/.test(diff.charge)) return { success: false, msg: "チャージNoは半角英数字とハイフンだけ（20文字まで）で入れてください。" };
    }
    if ("remark" in diff) diff.remark = toHalfWidthRemark(diff.remark);
    if ("lot" in diff) {
      diff.lot = toHalfWidthAlnum(diff.lot);
      if (!/^[0-9A-Za-z]{1,6}$/.test(diff.lot)) return { success: false, msg: "ロットNoは半角英数字6文字までで入れてください。" };
      // 重複チェック：他の受入（会社別シート・在庫マスタ・出庫記録）で使われている番号は止める
      const others = (D.vLots[diff.lot] || []).filter(id => id !== key);
      const inStock = D.stockRows.some(r => corrStr_(r[7]) === diff.lot && (corrStr_(r[12]) || corrStr_(r[0])) !== key);
      if (others.length || inStock || D.usedLots.has(diff.lot)) return { success: false, msg: "ロットNo「" + diff.lot + "」は、ほかの受入ですでに使われています。" };
    }

    // 3) 書き込み
    const stockSheet = D.stock;
    const setStock = (col, val, text) => it.stock.forEach(s => {
      const rn = groups[key].find(x => corrStr_(x.row[0]) === s.id).rowNum;
      const rg = stockSheet.getRange(rn, col);
      if (text) rg.setNumberFormat("@");
      rg.setValue(val);
    });
    let vSheet = null, vCols = null;
    if (v) { vSheet = D.ss.getSheetByName(v.vendor); vCols = v.cols; }
    const setVendor = (col, val, text) => {
      if (!vSheet) return;
      const rg = vSheet.getRange(v.rowNum, col);
      if (text) rg.setNumberFormat("@");
      rg.setValue(val);
    };

    if ("date" in diff) { setVendor(3, diff.date.replace(/-/g, "/"), true); done.push("受入日"); }
    if ("material" in diff) {
      const clean = toHalfMat_(diff.material);
      setVendor(4, clean, true);
      setStock(14, clean, true);
      setStock(2, corrStockMaterial_(D.ss, clean), true);
      done.push("材質");
    }
    if ("diameter" in diff) { setVendor(5, diff.diameter, true); setStock(3, diff.diameter, false); done.push("径"); }
    if ("length" in diff) {
      setVendor(6, diff.length, false);
      if (vSheet) vSheet.getRange(v.rowNum, 6).setNumberFormat("#,##0");
      setStock(4, it.halfCut ? diff.length / 2 : diff.length, false);
      done.push("長さ");
    }
    if ("tolerance" in diff) { setVendor(7, diff.tolerance, true); setStock(5, diff.tolerance, true); done.push("公差"); }
    if ("thickness" in diff) { setVendor(8, diff.thickness, true); setStock(6, diff.thickness, true); done.push("厚さ"); }
    if ("count" in diff) { setVendor(9, diff.count, false); setStock(7, it.halfCut ? diff.count * 2 : diff.count, false); done.push("本数"); }
    if ("lot" in diff) { setVendor(vCols ? vCols.lot : 20, diff.lot, true); setStock(8, diff.lot, true); done.push("ロットNo"); }
    if ("mill" in diff) { setVendor(vCols ? vCols.mill : 18, diff.mill, true); setStock(15, diff.mill, true); done.push("ミルシート番号"); }
    if ("charge" in diff || "remark" in diff) {
      const charge = "charge" in diff ? diff.charge : it.charge;
      const remark = "remark" in diff ? diff.remark : it.remark;
      setVendor(17, corrJoinRemark_(it.halfCut, charge, remark), true);
      if ("charge" in diff) done.push("チャージNo");
      if ("remark" in diff) done.push("備考");
    }
    if (jobChanges.length) {
      jobChanges.forEach(j => {
        const rn = groups[key].find(x => corrStr_(x.row[0]) === corrStr_(j.id)).rowNum;
        stockSheet.getRange(rn, 10).setNumberFormat("@").setValue(corrStr_(j.jobNum));
      });
      done.push("手配番号");
    }
    if ("length" in diff) ensureLengthFormat_(stockSheet);
    CacheService.getScriptCache().remove("inboundSelectors");
    return { success: true, msg: "訂正しました：" + done.join("、"), done: done };
  });
}
