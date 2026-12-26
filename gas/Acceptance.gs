/**
 * 半角カタカナ（濁点・半濁点を含む）を全角カタカナへ変換する。
 * 例:「ﾋﾟｰﾘﾝｸﾞ」→「ピーリング」、「ﾊｲｻﾙﾌｧｰ」→「ハイサルファー」
 * ※濁点(ﾞ)・半濁点(ﾟ)は直前の半角カタカナと組み合わせて1文字の全角カタカナにする。
 */
const HALFWIDTH_DAKUTEN_MAP = {
  'ｶ':'ガ','ｷ':'ギ','ｸ':'グ','ｹ':'ゲ','ｺ':'ゴ',
  'ｻ':'ザ','ｼ':'ジ','ｽ':'ズ','ｾ':'ゼ','ｿ':'ゾ',
  'ﾀ':'ダ','ﾁ':'ヂ','ﾂ':'ヅ','ﾃ':'デ','ﾄ':'ド',
  'ﾊ':'バ','ﾋ':'ビ','ﾌ':'ブ','ﾍ':'ベ','ﾎ':'ボ',
  'ｳ':'ヴ'
};
const HALFWIDTH_HANDAKUTEN_MAP = {
  'ﾊ':'パ','ﾋ':'ピ','ﾌ':'プ','ﾍ':'ペ','ﾎ':'ポ'
};
const HALFWIDTH_KATAKANA_MAP = {
  '｡':'。','｢':'「','｣':'」','､':'、','･':'・',
  'ｦ':'ヲ','ｧ':'ァ','ｨ':'ィ','ｩ':'ゥ','ｪ':'ェ','ｫ':'ォ','ｬ':'ャ','ｭ':'ュ','ｮ':'ョ','ｯ':'ッ','ｰ':'ー',
  'ｱ':'ア','ｲ':'イ','ｳ':'ウ','ｴ':'エ','ｵ':'オ',
  'ｶ':'カ','ｷ':'キ','ｸ':'ク','ｹ':'ケ','ｺ':'コ',
  'ｻ':'サ','ｼ':'シ','ｽ':'ス','ｾ':'セ','ｿ':'ソ',
  'ﾀ':'タ','ﾁ':'チ','ﾂ':'ツ','ﾃ':'テ','ﾄ':'ト',
  'ﾅ':'ナ','ﾆ':'ニ','ﾇ':'ヌ','ﾈ':'ネ','ﾉ':'ノ',
  'ﾊ':'ハ','ﾋ':'ヒ','ﾌ':'フ','ﾍ':'ヘ','ﾎ':'ホ',
  'ﾏ':'マ','ﾐ':'ミ','ﾑ':'ム','ﾒ':'メ','ﾓ':'モ',
  'ﾔ':'ヤ','ﾕ':'ユ','ﾖ':'ヨ',
  'ﾗ':'ラ','ﾘ':'リ','ﾙ':'ル','ﾚ':'レ','ﾛ':'ロ',
  'ﾜ':'ワ','ﾝ':'ン','ﾞ':'゛','ﾟ':'゜'
};

function toFullWidthKatakana(str) {
  let s = String(str || "");
  // 濁点付き（ｶﾞ→ガ 等）→ 半濁点付き（ﾊﾟ→パ 等）→ 残りの単独半角カタカナ・記号 の順で変換する
  s = s.replace(/[ｶ-ｺｻ-ｿﾀ-ﾄﾊ-ﾎｳ]ﾞ/g, m => HALFWIDTH_DAKUTEN_MAP[m[0]] || m);
  s = s.replace(/[ﾊ-ﾎ]ﾟ/g, m => HALFWIDTH_HANDAKUTEN_MAP[m[0]] || m);
  s = s.replace(/[｡-ﾟ]/g, c => HALFWIDTH_KATAKANA_MAP[c] || c);
  return s;
}

/**
 * 材質などの入力値：全角英数字・全角括弧を半角に変換する。
 * それ以外の文字（漢字・かな・記号など）はそのまま残す＝入力自体は全ての文字を許可する。
 *
 * ハイフン類（－ー―−‐‑‒–—、および半角"-"自体も含む、見た目がハイフンに似た文字全般）は
 * 文脈で判断し、既存データの状態に関わらず毎回正しい形に矯正する：
 *   ・半角/全角の英数字に隣接している場合は「区切りのハイフン」とみなして半角"-"にする
 *     例:「TB340−G」「SUS304ーDG」→ ハイフンを半角化
 *   ・カタカナに挟まれている等、英数字に隣接しない場合は「長音符（伸ばし棒）」とみなして"ー"にする
 *     例:「ハイサルファー」はそのまま／「ハイサルファ-」のように誤って半角ハイフンになっていても「ー」に戻す
 *
 * ★以前は「既に半角"-"ならそれ以上は触らない」実装だったため、過去の一括変換で
 *   長音符が半角ハイフンに壊れてしまったデータ（例:「ピ-リング」「センタ-レス」）を
 *   再度この関数に通しても直せなかった。半角"-"も判定対象に含めることで、
 *   今のデータ状態によらず常に同じ結果に収束する（冪等）ようにした。
 *
 * js_inbound.html の normalizeMaterialInput() と同じルールをサーバー側でも適用するための保険。
 */
// ハイフン・長音符に見える文字の一覧（半角ハイフン本体＋全角ハイフン/長音符/水平線/
// 数学マイナス/各種ダッシュ類）。新規入力の変換・過去データの復元どちらでも同じ集合を使う。
const HYPHEN_LIKE_CHARS = '－ー―−‐‑‒–—';
const ALL_HYPHEN_LIKE_CHARS = '-' + HYPHEN_LIKE_CHARS;

/**
 * ハイフン類の文字を、前後の文字が英数字かどうかで半角"-"／全角"ー"に振り分ける。
 * 半角"-"も判定対象に含めるため、既に（誤って）半角化されているデータも正しく戻せる。
 */
function normalizeHyphensByContext(str) {
  const isAlnum = c => !!c && /[A-Za-z0-9]/.test(c);
  const re = new RegExp(`[${ALL_HYPHEN_LIKE_CHARS}]`, 'g');
  return String(str || "").replace(re, (match, offset, full) => {
    const before = full[offset - 1];
    const after  = full[offset + 1];
    return (isAlnum(before) || isAlnum(after)) ? '-' : 'ー';
  });
}

/**
 * 備考：全角の英数字・記号・スペースを半角にする（漢字・かなはそのまま）。
 */
function toHalfWidthRemark(str) {
  return String(str || "")
    .replace(/[\uFF01-\uFF5E]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/\u3000/g, " ")
    .trim();
}

function toHalfWidthAlnum(str) {
  let result = String(str || "");
  result = result.replace(/[Ａ-Ｚａ-ｚ０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
  result = normalizeHyphensByContext(result);
  result = result.replace(/（/g, '(').replace(/）/g, ')');
  return result;
}

// 受入画面のマスタ候補（業者・径・材質）用キャッシュのTTL（秒）。
// これらはそこまで頻繁には変わらないデータのため、5分間はキャッシュから返す。
// execInbound()で新規登録が成功した時は、該当するキャッシュを明示的に削除しているので、
// 新しい材質・径を登録した本人には（TTLを待たず）次回取得時から即座に反映される。
const INBOUND_MASTER_CACHE_TTL_SECONDS = 300;

/**
 * 1. 受入画面用：プルダウンデータの取得（径・業者のみ）
 *
 * 【修正履歴】
 *   - 前回修正：業者リストを業者マスタの登録順で返すよう変更
 *               旧: [...new Set(...)].sort() → 新: [...new Set(...)]（sortを削除）
 *               材質・径はソートを維持
 *   - 前回修正：材質は「選択した業者ごと」に取得する方式に変更したため、
 *               ここでは扱わない（getMaterialsByVendor() を参照）。
 *   - 今回修正：受入操作タブを開くたびに在庫マスタ・業者マスタを毎回フルスキャンしていて
 *               遅いため、CacheService（全ユーザー共通キャッシュ）で結果を使い回すようにした。
 */
function getInboundSelectors() {
  const cache = CacheService.getScriptCache();
  const cacheKey = "inboundSelectors";
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const mSheet = getTargetSheet("在庫マスタ");
  const vSheet = getTargetSheet("業者マスタ");
  let diameters = [], vendors = [];

  if (mSheet) {
    const mValues = mSheet.getDataRange().getValues();
    if (mValues.length > 1) {
      mValues.shift();
      // 径はアルファベット順・数値昇順でソート（変更なし、在庫マスタC列基準のまま）
      diameters = [...new Set(mValues.map(row => String(row[2] || "").replace("φ", "").trim()).filter(v => v !== ""))].sort();
    }
  }

  if (vSheet) {
    const vValues = vSheet.getDataRange().getValues();
    if (vValues.length > 1) {
      vValues.shift();
      // ★業者マスタの登録順をそのまま使用（.sort() を削除）
      vendors = [...new Set(vValues.map(row => String(row[0] || "").trim()).filter(v => v !== ""))];
    }
  }

  const result = { diameters: diameters, vendors: vendors };
  cache.put(cacheKey, JSON.stringify(result), INBOUND_MASTER_CACHE_TTL_SECONDS);
  return result;
}

/**
 * 材質候補の取得：選択された業者（＝会社別材料マスタのシート名）のD列・E列を対象にする。
 * 受入業者を選び直すたびにこの関数を呼び出し、その会社シートの材質だけを候補として表示する。
 * 諸経費行（送料・梱包費・立替運賃等）や月計行はisMiscCostRow()・「月計」判定で除外する。
 *
 * 【修正履歴】
 *   - 前回修正：材質を選んだ時に径も自動サジェストできるよう、材質(D列)→径(E列)の
 *               対応表（materialDiameterMap）も合わせて返すようにした（この時点では材質1件につき径1件のみ）
 *   - 前回修正：径が「候補として選べるプルダウンの選択肢自体に反映されない」問題を修正するため、
 *               材質1件につき径を配列（重複除去・数値昇順ソート）で返すよう変更。
 *               これにより受入画面側で「この業者×この材質で過去に使われた径」だけを
 *               径プルダウンの選択肢として絞り込み表示できるようになる。
 *   - 今回修正：業者選択のたびに会社別シート全体をスキャンしていて遅いため、
 *               業者ごとにCacheServiceで結果をキャッシュするようにした。
 */
function getMaterialsByVendor(vendorName) {
  const cache = CacheService.getScriptCache();
  const cacheKey = "materialsByVendor_" + vendorName;
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const sheet = getTargetSheet(vendorName);
  if (!sheet) return { materials: [], materialDiameterMap: {} };
  const lastRow = sheet.getLastRow();
  // ★1行目=ヘッダー、2行目=ジャンプ用チェックボックス行のため、データ行は3行目から
  if (lastRow < 3) return { materials: [], materialDiameterMap: {} };
  const values = sheet.getRange(3, 4, lastRow - 2, 2).getValues(); // D列:E列（材質・径）
  const materialSet = new Set();
  const materialDiameterSets = {}; // material -> Set(diameter)
  values.forEach(row => {
    const mat = String(row[0] || "").trim();
    const dia = String(row[1] || "").replace("φ", "").trim();
    if (mat && !isMiscCostRow(mat) && mat.indexOf('月計') === -1) {
      materialSet.add(mat);
      if (dia) {
        if (!materialDiameterSets[mat]) materialDiameterSets[mat] = new Set();
        materialDiameterSets[mat].add(dia);
      }
    }
  });
  const materialDiameterMap = {};
  Object.keys(materialDiameterSets).forEach(mat => {
    materialDiameterMap[mat] = [...materialDiameterSets[mat]].sort((a, b) => Number(a) - Number(b));
  });

  const result = { materials: [...materialSet].sort(), materialDiameterMap: materialDiameterMap };
  cache.put(cacheKey, JSON.stringify(result), INBOUND_MASTER_CACHE_TTL_SECONDS);
  return result;
}

/**
 * 公差候補の取得：選択された業者×材質×径に一致する行から、過去に登録された
 * 公差（G列、"0-0.04"形式の統合文字列）をユニークに集め、件数の多い順に返す。
 * 受入画面で「よく使う公差」を候補として選べるようにするための補助機能で、
 * 手入力を置き換えるものではない（候補が無ければ空配列を返すだけ）。
 *
 * @param {string} vendorName - 業者名（＝会社別シート名）
 * @param {string} material   - 材質（getMaterialsByVendorが返す材質と同じ表記）
 * @param {string} diameter   - 径（φは除去済みの値）
 * @returns {Array<{tolerance: string, count: number}>} 件数の多い順
 */
function getToleranceCandidates(vendorName, material, diameter) {
  const sheet = getTargetSheet(vendorName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return [];

  const matNorm = String(material || "").trim();
  const diaNorm = String(diameter || "").replace("φ", "").trim();
  if (!matNorm || !diaNorm) return [];

  const values = sheet.getRange(3, 4, lastRow - 2, 4).getValues(); // D:材質 E:径 F:長さ G:公差
  const countMap = {};
  values.forEach(row => {
    const mat = String(row[0] || "").trim();
    const dia = String(row[1] || "").replace("φ", "").trim();
    const tol = displayTolerance_(row[3]);  // 古い形の公差も新しい形にそろえて数える
    if (mat !== matNorm || dia !== diaNorm || !tol) return;
    countMap[tol] = (countMap[tol] || 0) + 1;
  });

  return Object.keys(countMap)
    .map(tol => ({ tolerance: tol, count: countMap[tol] }))
    .sort((a, b) => b.count - a.count);
}

/**
 * 厚さ候補の取得：選択された業者×材質×径に一致する行から、過去に登録された
 * 厚さ（H列）をユニークに集め、件数の多い順に返す。getToleranceCandidates()と同じ考え方。
 *
 * @param {string} vendorName - 業者名（＝会社別シート名）
 * @param {string} material   - 材質
 * @param {string} diameter   - 径（φは除去済みの値）
 * @returns {Array<{thickness: string, count: number}>} 件数の多い順
 */
function getThicknessCandidates(vendorName, material, diameter) {
  const sheet = getTargetSheet(vendorName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return [];

  const matNorm = String(material || "").trim();
  const diaNorm = String(diameter || "").replace("φ", "").trim();
  if (!matNorm || !diaNorm) return [];

  const values = sheet.getRange(3, 4, lastRow - 2, 5).getValues(); // D:材質 E:径 F:長さ G:公差 H:厚さ
  const countMap = {};
  values.forEach(row => {
    const mat = String(row[0] || "").trim();
    const dia = String(row[1] || "").replace("φ", "").trim();
    const thickness = String(row[4] || "").trim();
    if (mat !== matNorm || dia !== diaNorm || !thickness) return;
    countMap[thickness] = (countMap[thickness] || 0) + 1;
  });

  return Object.keys(countMap)
    .map(t => ({ thickness: t, count: countMap[t] }))
    .sort((a, b) => b.count - a.count);
}

/**
 * 業者×材質×径が確定した時点で、公差候補と厚さ候補を紐づけて一度にまとめて取得する。
 * 受入画面側は個別に2回呼び出す代わりにこの関数を1回呼ぶだけでよい。
 *
 * @returns {{tolerances: Array<{tolerance: string, count: number}>, thicknesses: Array<{thickness: string, count: number}>}}
 */
function getInboundCandidates(vendorName, material, diameter) {
  return {
    tolerances: getToleranceCandidates(vendorName, material, diameter),
    thicknesses: getThicknessCandidates(vendorName, material, diameter)
  };
}

/**
 * 3. ロットNo採番
 *
 * 【修正履歴】
 *   - 前回修正：材料マスタL列（col 12）を参照するよう変更
 *   - 前回修正：L列の値が数値型で格納されている場合に
 *               String() で "260300.0" 等になりフィルターで弾かれる問題を修正
 *               parseInt() で整数化してから6桁文字列に変換することで対応
 *   - 前回修正：ロットNoの発行元を材料マスタから在庫マスタに変更。
 *   - 今回修正：在庫マスタをスキャンして最大値+1を求める方式をやめ、専用の
 *               「最新ロットNo」シート（A2セルに最後に発行した値を1つだけ保持）を
 *               参照する方式に変更した。
 *               理由：在庫マスタの行は「使い切り」（execConsumed）や材料整理タブの
 *               一括削除（execDeleteExhaustedStock）で物理削除されることがあり、
 *               もしその年で一番新しいロット番号の行が削除されると、次回の採番が
 *               そのロット番号まで巻き戻ってしまい、番号が重複して発行される
 *               事故が起きうるため（在庫マスタは削除されうるデータなので、
 *               採番の基準にしてはいけない）。
 */
const LOT_COUNTER_SHEET_NAME = "最新ロットNo";

/**
 * 「最新ロットNo」シートを取得する。
 */
function getLotCounterSheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(LOT_COUNTER_SHEET_NAME);
}

/**
 * 現在保持されている最新ロット番号(currentLot)と対象年(yearPart, 2桁)から、
 * 次に発行すべきロット番号を計算する（副作用なしの純粋関数）。
 *   ・currentLotの年部分が対象年と一致する場合 → 連番部分を+1
 *   ・一致しない場合（年をまたいだ／currentLotが空欄）→ yearPart + "0001" から開始
 */
function computeNextLotNumber_(currentLot, yearPart) {
  // ロットNoは「年2桁＋連番4桁」（例：260001 ＝ 2026年の1番目、263901 ＝ 2026年の3901番目、270001 ＝ 2027年の1番目）
  // ・基本は「最新ロットNo」に＋1（260001 の次は 260002）。年の部分は最新ロットNoのものを引き継ぐ
  // ・入庫日の年が最新ロットNoの年より新しい（年が変わった）時だけ、連番を 0000 に戻して＋1 ＝ 新しい年＋0001（例：263901 → 270001）
  // ・最新ロットNoが空・読めない時は 入庫日の年＋0001
  const m = normalizeLotCounter_(currentLot).match(/^(\d{2})(\d{4})$/);
  if (!m) return yearPart + "0001";
  const lastYear = m[1], lastSeq = parseInt(m[2], 10);
  const seq = (yearPart > lastYear) ? 0 : lastSeq; // 年が変わったら連番の初期値は 0000
  const year = (yearPart > lastYear) ? yearPart : lastYear;
  return year + String(seq + 1).padStart(4, '0');
}

/**
 * 「最新ロットNo」シートの値を6桁の文字列にそろえる。
 * セルが数値として保存されると先頭の0が落ちる（000126 → 126）ので、数字だけなら0を足して6桁に戻す。
 */
function normalizeLotCounter_(v) {
  const s = String(v == null ? "" : v).trim();
  return /^\d{1,6}$/.test(s) ? s.padStart(6, '0') : s;
}

/**
 * 次回ロットNoのプレビュー取得（副作用なし・受入操作画面の「今回発行されるロットNo」表示用）。
 * 「最新ロットNo」シートのA2を参照して次の番号を計算するだけで、値は書き換えない
 * （実際の発行・確定は issueNextLotNumber() が行う）。
 */
function getNextLotPreview(dateStr) {
  const dateObj = dateStr ? new Date(dateStr) : new Date();
  const yearPart = Utilities.formatDate(dateObj, "JST", "yy");

  const sheet = getLotCounterSheet_();
  const currentLot = sheet ? normalizeLotCounter_(sheet.getRange("A2").getValue()) : "";
  // ★年が変わった（最新ロットNoシートの年が今年と違う）時は、在庫マスタを調べずに 0001＋年 から始める。
  //   旧方式（連番4桁＋年2桁）のロットが在庫マスタに残っているため、走査すると別の年のロットと取り違える
  return computeNextLotNumber_(currentLot, yearPart);
}

/**
 * シートの末尾に、複数行を1回の書き込みでまとめて書く（途中の行までしか書かれない、を無くすため）。
 * textCols（1始まり）は先に「文字のまま」の書式にしてから書く（先頭の0が落ちたり、数式・日付になったりしないように）。
 * 呼ぶ側で withWriteLock_ の中に入れること（末尾の行番号を読んでから書くまでに、他の人の書き込みが入らないように）。
 * 書いた先頭の行番号を返す。
 */
function appendBlockAsText_(sheet, rows, textCols) {
  const n = rows.length, width = rows[0].length;
  const start = sheet.getLastRow() + 1;
  const need = start + n - 1;
  if (sheet.getMaxRows() < need) sheet.insertRowsAfter(sheet.getMaxRows(), need - sheet.getMaxRows());
  if (sheet.getMaxColumns() < width) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
  (textCols || []).forEach(c => { if (c <= width) sheet.getRange(start, c, n, 1).setNumberFormat('@'); });
  sheet.getRange(start, 1, n, width).setValues(rows.map(r => r.map(v => (v === null || v === undefined) ? "" : v)));
  return start;
}

/**
 * 受入の書き込みに失敗した時の巻き戻し：newId（受入ID）の行を、在庫マスタ（M列＝元ID）と会社別シート（A列）から消す。
 * 消せなかった場所の名前の一覧を返す（全部消せたら空）。
 */
function rollbackInbound_(vendorSheet, stockSheet, newId) {
  const left = [];
  try {
    withWriteLock_(() => {
      try {
        const last = stockSheet.getLastRow();
        if (last >= 2) {
          const m = stockSheet.getRange(2, 13, last - 1, 1).getValues();
          for (let i = m.length - 1; i >= 0; i--) if (String(m[i][0]) === String(newId)) stockSheet.deleteRow(i + 2);
        }
      } catch (e) { left.push("在庫マスタ"); Logger.log("巻き戻し(在庫マスタ)失敗: " + e); }
      try {
        const lastV = vendorSheet.getLastRow();
        if (lastV >= 1) {
          const ids = vendorSheet.getRange(1, 1, lastV, 1).getValues();
          for (let i = ids.length - 1; i >= 1; i--) if (String(ids[i][0]) === String(newId)) vendorSheet.deleteRow(i + 1);
        }
      } catch (e) { left.push("会社別シート"); Logger.log("巻き戻し(会社別シート)失敗: " + e); }
    });
  } catch (e) {
    Logger.log("巻き戻しのロック失敗: " + e);
    return ["会社別シート", "在庫マスタ"];
  }
  return left;
}

/**
 * 受入1件のロットNoを決める。
 *   ・formData.lot（まとめて登録リストの予定ロット）が「最新ロットNo」より先の番号なら、その番号を使い、最新ロットNoをそこまで進める
 *   ・保留の再登録（formData.lotHeld）で、その番号が在庫マスタにまだ無ければ、取り置いた番号をそのまま使う
 *   ・それ以外（予定が古い＝他の端末で先に採番された）は、従来どおり新しく発行する
 */
function allocateInboundLot_(formData) {
  const reserved = String(formData.lot || "").trim();
  if (/^\d{6}$/.test(reserved)) {
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const sheet = getLotCounterSheet_();
      if (!sheet) throw new Error(`「${LOT_COUNTER_SHEET_NAME}」シートが見つかりません。`);
      const cur = normalizeLotCounter_(sheet.getRange("A2").getValue());
      if (reserved > cur) {
        sheet.getRange("A2").setNumberFormat('@').setValue(reserved);
        return reserved;
      }
      if ((formData.lotHeld === true || formData.lotHeld === "true") && !lotExistsInStock_(reserved)) return reserved;
    } finally {
      lock.releaseLock();
    }
  }
  return issueNextLotNumber(formData.date);
}

/** 在庫マスタのH列（ロットNo）にそのロットがあるか */
function lotExistsInStock_(lot) {
  const sh = getTargetSheet("在庫マスタ");
  if (!sh || sh.getLastRow() < 2) return false;
  return sh.getRange(2, 8, sh.getLastRow() - 1, 1).getValues().some(r => String(r[0] || "").trim() === String(lot));
}

/**
 * ロットNoを実際に1件発行し、「最新ロットNo」シートのA2に確定値として書き込む。
 * execInbound()内でのみ呼び出すこと（呼ぶたびに1つ消費されるため、画面プレビュー用途では
 * 絶対に使わず、代わりに副作用の無い getNextLotPreview() を使うこと）。
 * 「まとめて登録」機能等で短時間に複数回呼ばれても重複発行しないよう、
 * LockServiceで読み取り→加算→書き込みを排他制御する。
 */
function issueNextLotNumber(dateStr) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const dateObj = dateStr ? new Date(dateStr) : new Date();
    const yearPart = Utilities.formatDate(dateObj, "JST", "yy");

    const sheet = getLotCounterSheet_();
    if (!sheet) throw new Error(`「${LOT_COUNTER_SHEET_NAME}」シートが見つかりません。`);

    const currentLot = normalizeLotCounter_(sheet.getRange("A2").getValue());
    const nextLot = computeNextLotNumber_(currentLot, yearPart);
    // 先頭の0が落ちないよう、文字として書く（000127 が 127 にならないように）
    sheet.getRange("A2").setNumberFormat('@').setValue(nextLot);
    return nextLot;
  } finally {
    lock.releaseLock();
  }
}

/**
 * 会社名に対応する材料マスタシート（会社別シート）を取得する。
 * まだ無い場合は、業者マスタに登録済みの既存の会社シートをテンプレートとしてコピーし、
 * ヘッダー行(1行目)・ジャンプ用チェックボックス行(2行目)は残したまま
 * データ行（3行目以降）だけクリアして新規作成する。
 */
function getOrCreateVendorMaterialSheet(vendorName) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(vendorName);
  if (sheet) return sheet;

  const vendorSheet = ss.getSheetByName("業者マスタ");
  if (!vendorSheet) throw new Error("業者マスタシートが見つかりません。");
  const vendors = vendorSheet.getRange(2, 1, vendorSheet.getLastRow() - 1, 1)
    .getValues().flat().map(v => String(v).trim()).filter(v => v !== "");

  const templateName = vendors.find(v => v !== vendorName && ss.getSheetByName(v));
  if (!templateName) throw new Error("シート作成用のテンプレート（既存の会社シート）が見つかりません。");

  const template = ss.getSheetByName(templateName);
  sheet = template.copyTo(ss).setName(vendorName);

  const lastRow = sheet.getLastRow();
  if (lastRow > 2) {
    sheet.getRange(3, 1, lastRow - 2, sheet.getLastColumn()).clearContent();
  }
  return sheet;
}

/**
 * 4. 受入実行
 *
 * 【修正履歴】
 *   - 今回修正：材料マスタを会社別シート化。formData.vendorに対応するシートへ登録する
 *               （無ければ自動作成）。列構成も旧ファイル準拠の新構成に全面対応。
 *
 * 【材料マスタ（会社別シート）列構成】
 *   A=ID, B=受入業者, C=入庫日, D=材質, E=径, F=長さ, G=公差, H=厚さ,
 *   I=受入数, J=重量(kg), K=単価, L=本単価, M=金額(生), N=総額(最終),
 *   O=(空欄), P=本×単価チェック, Q=備考, R=ロットNo, S=完了フラグ,
 *   T=ミルシート番号, U=ミルシート受領（「受領済」）
 *   ※列の位置は1行目の見出しで調べる（vendorCols_）。入れ替え前のシートは R=ミルシート番号, T=ロットNo
 *
 * 【在庫マスタ列構成】（長さ・公差入替、厚さ列追加、M=元ID・N=受入名称・O=ミルシート番号 追加後）
 *   A=ID, B=材質, C=径, D=長さ, E=公差（統合）, F=厚さ, G=在庫数,
 *   H=ロットNo, I=端材フラグ, J=手配番号, K=ステータス, L=最終出庫者,
 *   M=元ID（端材分割時のみ設定）, N=受入名称（受入時にB列へ登録した元の材質名。
 *   B列が材料通称名で統一名に置き換わっても、元の名称をここで参照できる）,
 *   O=ミルシート番号（受入時にformData.millSheetをそのまま記録。同じ入荷の内訳行は全て
 *   同じ値を共有する＝H列ロットNoと同じ考え方。受入後にミルシート登録タブで
 *   会社別シート側のミルシート番号を追記・修正した場合、この列は自動では追従しない点に注意）
 *
 * @param {Object} formData - js_inbound.html の runInbound() から渡されるフォームデータ
 *   formData.tolerance: 公差統合文字列（例: "0-0.04", "-0.03-0", "-15-30", "0+0.03"）
 *                       ※ js_inbound.html 側で MIN/MAX を結合して渡す
 *   formData.breakdown: [{count, jobNum}, ...]
 *                       1回の入荷を手配番号ごと／フリー在庫ごとに分けた内訳リスト。
 *                       jobNum=""はフリー在庫。合計(count)を会社別シートの受入数として
 *                       1行だけ登録し、在庫マスタには内訳の件数分の行を作る（同じロットNoを共有）。
 */
function execInbound(formData) {
  assertSystemUnlocked_(); // システムロック中は止める（Main.gs）
  if (formData && formData.length != null) formData.length = String(formData.length).replace(/,/g, "").trim(); // 長さは画面でカンマ付き（2,000）→ 数字だけにする
  try {
    const mSheet = getOrCreateVendorMaterialSheet(formData.vendor);
    const sSheet = getTargetSheet("在庫マスタ");
    if (!mSheet || !sSheet) throw new Error("シートが見つかりません。");

    const newId    = generateRandomID();
    // ★入庫日が常に実行時刻(今)になってしまっていた問題を修正。
    //   フォームで選択された日付(formData.date)を「日付のみ」の文字列として保存する
    //   （Dateオブジェクトで保存すると、JSTのシート上でUTC基準のズレにより
    //    時刻が付加されて表示されてしまうため、文字列のまま書き込む）
    const inboundDate = (formData.date || Utilities.formatDate(new Date(), "JST", "yyyy-MM-dd")).replace(/-/g, '/');
    // ★getNextLotPreview()は画面プレビュー専用（副作用なし）。実際に発行・消費する
    //   ここでは issueNextLotNumber() を使う（「最新ロットNo」シートへ確定値を書き込む）
    // ★在庫マスタに登録しない（個人使用の材料など）：ロットも発行せず、会社別シートにだけ記録する
    const noStock = formData.noStock === true || formData.noStock === "true";
    // ★リストの「まとめて登録」では、積んだ時点の予定ロットNoを formData.lot で受け取り、そのまま使う
    //   （途中の1件が登録できなくても、他の材料の番号がずれない）。普通の登録は formData.lot なし＝従来どおり発行する
    const finalLot = noStock ? "" : allocateInboundLot_(formData);
    const cleanDia = String(formData.diameter || "").replace("φ", "").trim();
    // ★材質（受入名称）は文字の制限なし。英数字・記号・スペースは半角にそろえて登録する
    //   （カタカナ・漢字はそのまま。前後のスペースは消し、続いたスペースは1つに）。
    //   通称名との照合は大文字小文字・全角半角・スペースの有無を区別しない（aliasKey_）
    //   例：入力「ＳＵＳ３０３　センターレス」→ 登録「SUS303 センターレス」
    const cleanMat = toHalfMat_(formData.material);

    // ★材料通称名シート：A列（受入時の材質名の表記ゆれ）→B列（統一後の通称名）の対応表。
    //   会社別シート（D列）・在庫マスタN列（受入名称）には受入時の元の名称(cleanMat)をそのまま残し、
    //   在庫マスタB列（材質）だけをこの通称名に変換して登録する
    //   （oneTimeCopyVendorMaterialsToStockMasterの変換ルールと同じ考え方）。
    //   対応表に無い名称はそのままcleanMatを使う。
    let stockMaterial = cleanMat;
    const aliasSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("材料通称名");
    if (aliasSheet) {
      const aliasLastRow = aliasSheet.getLastRow();
      if (aliasLastRow >= 2) {
        const aliasRow = aliasSheet.getRange(2, 1, aliasLastRow - 1, 2).getValues()
          .find(row => String(row[0] || "").trim() === cleanMat);
        if (aliasRow) stockMaterial = String(aliasRow[1] || "").trim() || cleanMat;
        // 完全一致が無いときは、大文字小文字の違いを無視してA列→B列の順に探す（B列だけの行＝前に受入で足した新しい材料にも当たる）
        else stockMaterial = aliasResolver_()(cleanMat) || cleanMat;
      }
    }
    // ★新しい材料（A列にもB列にも無い名前）は、受入の登録が済んでから、その受入名称で通称名シートA列の最後に足す（B列＝通称名は空欄）。
    //   通称名が未登録の受入名称は上部のお知らせに出て、押すと通称名を登録できる。
    //   大文字小文字・全角半角・スペースだけの違いは同じ名前とみなして足さない
    const newAliasName = (!noStock && aliasSheet && !aliasRegisteredKeys_().has(aliasKey_(cleanMat))) ? cleanMat : "";

    // js_inbound.html の runInbound() で MIN/MAX を結合済み
    // 例: 0 と -0.04 → "0-0.04"、-0.03 と -0.05 → "-0.03-0.05"、0 と +0.03 → "0+0.03"
    const tolerance = formData.tolerance || "";

    // ★内訳リスト：1回の物理的な入荷を、手配番号ごと／フリー在庫ごとに複数の内訳に
    //   分けて登録できる（例：60本入荷のうち10本→手配A、30本→手配B、20本→フリー）。
    //   jobNumが空欄の内訳はフリー在庫として登録する。
    const breakdown = [];
    // 手配番号が同じ内訳（フリー在庫どうしも）は1件にまとめて、在庫マスタに同じ手配番号の行が分かれて並ばないようにする
    (formData.breakdown || [])
      .map(b => ({
        count: Number(b.count) || 0,
        jobNum: String(b.jobNum || "").trim(),
        // ★付随の手配番号（代表の手配番号があるときだけ）。数字だけ（"2"）でもフル表記（"12.1-2"）でもよい
        subs: String(b.jobNum || "").trim() && Array.isArray(b.subs) ? b.subs.map(x => String(x == null ? "" : x).trim()).filter(x => x) : []
      }))
      .filter(b => b.count > 0)
      .forEach(b => {
        const same = breakdown.find(x => x.jobNum === b.jobNum);
        if (same) { same.count += b.count; b.subs.forEach(x => { if (!same.subs.includes(x)) same.subs.push(x); }); }
        else breakdown.push(b);
      });
    // ★付随番号の確認は、何かを書き込む前にやる（付けられない番号があれば、ここで止めて何も登録しない）
    let jobGroups = [];
    if (!noStock && breakdown.some(b => b.jobNum && b.subs.length > 0)) {
      const vg = jobGroupValidate_(breakdown.filter(b => b.jobNum).map(b => ({ rep: b.jobNum, subs: b.subs })));
      jobGroups = vg; // 付随番号のある代表番号だけが入る
    }
    const breakdownTotal = breakdown.reduce((sum, b) => sum + b.count, 0); // 内訳の合計本数

    // ★半切：納品書どおり（例 4000mm・2本）を会社別シートに、在庫マスタには半分の長さ（2000mm）・
    //   2倍の本数で登録する。内訳（breakdown）は「切った後の本数」で渡ってくる。
    //   在庫マスタの各行の元ID（M列）は、会社別シートの受入行と同じ newId のまま。
    const halfCut = !noStock && (formData.halfCut === true || formData.halfCut === "true");
    const lengthNum = Number(formData.length);
    if (halfCut) {
      if (!(lengthNum > 0) || lengthNum % 2 !== 0) throw new Error("半切の長さが奇数です。半分にできません。");
      if (breakdownTotal % 2 !== 0) throw new Error("半切の内訳の合計（切った後の本数）が奇数です。");
    }
    const stockLength = halfCut ? String(lengthNum / 2) : formData.length; // 在庫マスタの長さ
    const rawCount = halfCut ? breakdownTotal / 2 : breakdownTotal;        // 会社別シートに登録する合計受入数（納品書の本数）
    // 備考列は「半切 h5-0231 備考」の順（ある項目だけ、スペース区切り。チャージNoは「チャージ:」を付けず、半角にした値のまま）
    const chargeNo = toHalfWidthAlnum(String(formData.chargeNo || "")).replace(/[^A-Za-z0-9\-]/g, "").slice(0, 20);
    const received = formData.received === true || formData.received === "true"; // ミルシート受領済み
    const remarkText = [halfCut ? "半切" : "", chargeNo, toHalfWidthRemark(formData.remark)].filter(x => x).join(" ");

    // ── 書き込み（会社別シート → 在庫マスタ）────────────────────
    // ★途中までしか書かれない状態を残さないための手順：
    //   1) 書く内容を先にすべて作る（ここまでは何も書かない）
    //   2) ロックの中で、会社別シートに1行 → 読み戻して確認 → 在庫マスタの内訳行を1回でまとめて → 読み戻して確認
    //   3) どこかで失敗・不一致なら、書いた分を消して元に戻す（巻き戻し）
    //   4) 手配不足の解消・通称名の登録などの後始末は、書き込みが済んでから。ここの失敗は受入の失敗にしない（警告だけ）
    //
    // 在庫マスタの行は内訳の件数分。全行が同じロットNo（finalLot）・同じ元ID（newId＝会社別シートの受入行）・
    // 同じミルシート番号を共有する。B列（材質）は通称名、N列「受入名称」には元の名称（cleanMat）を残す。
    // ★ロットNo・ミルシート番号・受領の列の位置は、会社別シートの見出しで調べる（vendorCols_）
    const mCols = vendorCols_(mSheet);
    ensureRcptColumn_(mSheet, mCols); // U列（ミルシート受領）が無いシートは列と見出しを足す
    const mWidth = Math.max(VENDOR_READ_COLS_, mCols.rcpt);
    const vendorRow = new Array(mWidth).fill("");
    vendorRow[0]  = newId;                    // A: ID
    vendorRow[1]  = formData.vendor;          // B: 受入業者
    vendorRow[2]  = inboundDate;              // C: 入庫日
    vendorRow[3]  = cleanMat;                 // D: 材質
    vendorRow[4]  = cleanDia;                 // E: 径
    vendorRow[5]  = Number(formData.length);  // F: 長さ
    vendorRow[6]  = tolerance;                // G: 公差（統合 例:"0-0.04"）
    vendorRow[7]  = formData.thickness || ""; // H: 厚さ（チェックOFF時は空欄）
    vendorRow[8]  = rawCount;                 // I: 受入数（内訳の合計本数）
    vendorRow[16] = remarkText;               // Q: 備考（半切・チャージNoを含む。全角英数字・記号・スペースは半角に）
    vendorRow[18] = "受入";                   // S: 完了フラグ
    vendorRow[mCols.lot - 1]  = finalLot;                        // ロットNo（在庫マスタH列と同じ番号）
    vendorRow[mCols.mill - 1] = formData.millSheet || "";        // ミルシート番号
    vendorRow[mCols.rcpt - 1] = received ? VENDOR_RECEIVED_ : ""; // ミルシート受領（受領済）
    const vendorTextCols = [4, 5, 7, 8, 17, mCols.lot, mCols.mill, mCols.rcpt]; // 文字のまま入れる列

    const stockEntries = noStock ? [] : breakdown;
    const stockRows = stockEntries.map(entry => [
      generateRandomID(),        // A列 : ID
      stockMaterial,             // B列 : 材質（通称名）
      cleanDia,                  // C列 : 径
      Number(stockLength),       // D列 : 長さ（半切のときは半分の長さ）
      tolerance,                 // E列 : 公差
      formData.thickness || "",  // F列 : 厚さ
      entry.count,               // G列 : 在庫数
      finalLot,                  // H列 : ロットNo
      "",                        // I列 : 端材フラグ（受入時は空欄）
      entry.jobNum,              // J列 : 手配番号（空欄＝フリー在庫）
      "未",                      // K列 : ステータス
      "",                        // L列 : 最終出庫者
      newId,                     // M列 : 元ID
      cleanMat,                  // N列 : 受入名称（受入時の元の名称）
      formData.millSheet || ""   // O列 : ミルシート番号
    ]);
    const stockTextCols = [2, 5, 6, 8, 10, 13, 14, 15];
    const stockTotal = stockEntries.reduce((sum, e) => sum + e.count, 0);

    let writeStarted = false;
    try {
      withWriteLock_(() => {
        writeStarted = true;
        // 1) 会社別シートに1行 → 読み戻して確認
        const vRow = appendBlockAsText_(mSheet, [vendorRow], vendorTextCols);
        mSheet.getRange(vRow, 6).setNumberFormat('#,##0'); // F列: 長さはカンマ付き（2,000）
        SpreadsheetApp.flush();
        const vBack = mSheet.getRange(vRow, 1, 1, mWidth).getValues()[0];
        if (String(vBack[0]) !== newId || String(vBack[mCols.lot - 1]) !== String(finalLot) ||
            String(vBack[3]) !== cleanMat || Number(vBack[8]) !== rawCount) {
          throw new Error("会社別シートに書いた内容を読み戻して確認したところ、一致しませんでした。");
        }
        // 2) 在庫マスタの内訳行を1回でまとめて → 読み戻して確認
        if (stockRows.length > 0) {
          const sRow = appendBlockAsText_(sSheet, stockRows, stockTextCols);
          SpreadsheetApp.flush();
          const sBack = sSheet.getRange(sRow, 1, stockRows.length, 15).getValues();
          let backTotal = 0;
          sBack.forEach(r => {
            if (String(r[12]) !== newId || String(r[7]) !== String(finalLot)) throw new Error("在庫マスタに書いた内容を読み戻して確認したところ、一致しませんでした。");
            backTotal += Number(r[6]) || 0;
          });
          if (backTotal !== stockTotal) throw new Error("在庫マスタの本数の合計が、書いたはずの数と一致しませんでした。");
        }
      });
    } catch (we) {
      // 3) 失敗：書いた分を消して元に戻す
      Logger.log("execInbound書き込み失敗: " + we.toString() + "\n" + (we.stack || ""));
      if (writeStarted) {
        const left = rollbackInbound_(mSheet, sSheet, newId);
        if (left.length > 0) {
          throw new Error("書き込みに失敗し、元に戻す処理も一部失敗しました。前回の書き込みが残っている可能性があります。"
            + "（" + left.join("・") + "／ロット " + (finalLot || "なし") + "）会社別シートと在庫マスタを確認してください。 原因：" + we);
        }
        throw new Error("書き込みに失敗したため、元に戻しました（何も登録されていません）。もう一度登録してください。 原因：" + we);
      }
      throw we;
    }

    // 4) 後始末（ここから先の失敗は、受入の失敗にしない。警告として知らせる）
    const warnings = [];
    stockEntries.forEach(entry => {
      // ★手配番号に対する未解消の不足があれば、その内訳の本数分だけ自動で充当する
      //   （照合は手配番号のみで行う。受入登録は手配番号が必須のため、これだけで十分に対応関係を特定できる）
      if (!entry.jobNum) return;
      try { resolveShortageOnInbound(entry.jobNum, entry.count); }
      catch (e) { warnings.push("手配番号 " + entry.jobNum + " の手配不足の更新に失敗しました"); Logger.log("resolveShortageOnInbound失敗: " + e); }
    });
    // ★付随の手配番号を「共用手配」シートに記録し、付随番号の手配不足も解消する
    if (jobGroups.length > 0) {
      try {
        const jgUser = String(formData.userName || formData.user || "");
        const addedSubs = withWriteLock_(() => jobGroupWrite_(jobGroups, jgUser));
        jobGroupClearCaches_();
        jobGroups.forEach(g => {
          const ent = stockEntries.find(e => e.jobNum === g.rep);
          if (ent) jobGroupResolveShortage_(g.subs, ent.count).forEach(w => warnings.push(w));
        });
      } catch (e) {
        warnings.push("付随番号の記録に失敗しました（在庫マスタの「付随を登録」から足してください）");
        Logger.log("jobGroupWrite_失敗: " + e);
      }
    }
    if (!noStock) { try { ensureLengthFormat_(sSheet); } catch (e) { Logger.log("ensureLengthFormat_失敗: " + e); } } // 在庫マスタの長さはカンマ付き（2,000）

    // ★新しい材質・径が今回の登録で追加された可能性があるため、該当するキャッシュを
    //   削除しておく（TTL満了を待たず、次回取得時から即座に反映されるようにするため）
    const cache = CacheService.getScriptCache();
    cache.remove("materialsByVendor_" + formData.vendor);
    cache.remove("inboundSelectors");

    // 通称名シートへの追加はロックの中で（同時に同じ新しい材料を受入しても二重にならないよう、ロックの中で調べ直す）
    let aliasAdded = !!newAliasName;
    if (newAliasName) {
      try {
        withWriteLock_(() => {
          if (!aliasRegisteredKeys_().has(aliasKey_(newAliasName))) appendAliasRow_(aliasSheet, newAliasName, "");
        });
      } catch (e) {
        aliasAdded = false;
        warnings.push("通称名シートへの追加に失敗しました（「" + newAliasName + "」。後から通称名を登録してください）");
        Logger.log("通称名の追加失敗: " + e);
      }
    }
    return {
      success: true,
      msg: (noStock ? "受入登録完了（会社別シートのみ。在庫マスタ・ロットなし）" : "受入登録完了\nロット: " + finalLot)
        + (aliasAdded ? "\n新しい材料のため、通称名シートのA列（受入名称）に「" + newAliasName + "」を追加しました。\n通称名はまだ未登録です。画面上部のお知らせから登録してください。" : "")
        + (warnings.length ? "\n\n⚠ 受入は登録できましたが、次の後処理に失敗しました：\n・" + warnings.join("\n・") + "\n（お知らせ欄などを確認してください）" : ""),
      newAlias: aliasAdded ? newAliasName : "",
      warnings: warnings
    };
  } catch (e) {
    // ★デバッグログ：例外発生時にスタックトレースも残す（原因調査用、上のformData受信値ログと合わせて確認する）
    Logger.log("execInboundエラー: " + e.toString() + "\n" + (e.stack || ""));
    const em = (e && e.message) ? String(e.message) : String(e);
    // 書き込みの失敗（巻き戻し済み・巻き戻し失敗）は、そのまま分かりやすい文で返す
    return { success: false, msg: em.indexOf("書き込みに失敗") === 0 ? em : "サーバーエラー: " + e.toString() };
  }
}
/**
 * 受入画面：同じ手配番号の材料が、在庫マスタにすでにあるかを調べる（読むだけ。書き込みなし）。
 * 内訳（formData.breakdown）の手配番号ごとに、在庫マスタのJ列が同じ行を返す。
 * 規格（材質・径・長さ・公差・厚さ）まで同じ行は same=true。
 *   ・材質は通称名にそろえて比べる（受入と同じ変換）。長さは、半切のときは半分の長さ（在庫マスタに載る長さ）で比べる。
 * 分納の入荷もありうるので、ここでは止めない。画面側が「キャンセルかOK」の確認を出す材料にする。
 * @returns {{dups: Array<{job:string, rows:Array}>, hasSame:boolean}}
 */
function inbound_findSameJob(formData) {
  const out = { dups: [], hasSame: false };
  if (!formData) return out;
  if (formData.noStock === true || formData.noStock === "true") return out; // 在庫マスタに登録しないものは対象外
  const jobs = [];
  (formData.breakdown || []).forEach(b => {
    const j = String(b && b.jobNum || "").trim();
    if (j && jobs.indexOf(j) < 0) jobs.push(j);
  });
  if (!jobs.length) return out;

  const sheet = getTargetSheet("在庫マスタ");
  if (!sheet || sheet.getLastRow() < 2) return out;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 10).getValues(); // A〜J

  // 比べる規格（受入で在庫マスタに載る形にそろえる）
  const cleanMat = toHalfMat_(formData.material);
  let stockMat = cleanMat;
  try { stockMat = aliasResolver_()(cleanMat) || cleanMat; } catch (e) { /* 通称名が引けなければそのまま */ }
  const dia = Number(String(formData.diameter || "").replace("φ", "").trim());
  const half = formData.halfCut === true || formData.halfCut === "true";
  const len0 = Number(String(formData.length || "").replace(/,/g, "").trim());
  const len = half && len0 > 0 ? len0 / 2 : len0;
  const tol = String(formData.tolerance || "").trim();
  const thick = String(formData.thickness || "").trim();
  const s = v => String(v == null ? "" : v).trim();

  jobs.forEach(job => {
    const found = [];
    rows.forEach(r => {
      if (s(r[9]) !== job) return;
      const same = aliasKey_(s(r[1])) === aliasKey_(stockMat) && Number(r[2]) === dia && Number(r[3]) === len &&
                   s(r[4]) === tol && s(r[5]) === thick;
      found.push({ mat: s(r[1]), dia: s(r[2]), len: s(r[3]), tol: s(r[4]), thick: s(r[5]), cnt: s(r[6]), lot: s(r[7]), same: same });
    });
    if (found.length) {
      out.dups.push({ job: job, rows: found });
      if (found.some(f => f.same)) out.hasSame = true;
    }
  });
  return out;
}
