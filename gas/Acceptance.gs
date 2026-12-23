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
  const cur = String(currentLot || "").trim();
  const m = cur.match(/^(\d{2})(\d{4})$/);
  if (m && m[1] === yearPart) {
    const nextNum = parseInt(m[2], 10) + 1;
    return yearPart + String(nextNum).padStart(4, '0');
  }
  return yearPart + "0001";
}

/**
 * 移行・年またぎ用の安全策：「最新ロットNo」シートの値が対象年と一致しない場合
 * （導入直後でまだ何も書き込まれていない、または年が変わった直後）に、
 * 念のため在庫マスタ側にその年のロット番号が既に存在しないか確認し、あれば
 * その最大値を返す（無ければ空文字）。旧方式（在庫マスタスキャン）と同じロジック。
 */
function getLegacyMaxLotFromStockMaster_(yearPart) {
  const sSheet = getTargetSheet("在庫マスタ");
  if (!sSheet) return "";
  const lastRow = sSheet.getLastRow();
  if (lastRow <= 1) return "";

  const lots = sSheet.getRange(2, 8, lastRow - 1, 1).getValues().flat();
  const currentYearLots = lots
    .map(l => String(parseInt(l) || ""))
    .filter(l => l.startsWith(yearPart) && l.length === 6)
    .map(l => Number(l.slice(2)))
    .filter(n => !isNaN(n));

  if (currentYearLots.length === 0) return "";
  const maxNum = Math.max(...currentYearLots);
  return yearPart + String(maxNum).padStart(4, '0');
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
  let currentLot = sheet ? String(sheet.getRange("A2").getValue() || "").trim() : "";

  const m = currentLot.match(/^(\d{2})(\d{4})$/);
  if (!m || m[1] !== yearPart) {
    const legacyMax = getLegacyMaxLotFromStockMaster_(yearPart);
    if (legacyMax) currentLot = legacyMax;
  }

  return computeNextLotNumber_(currentLot, yearPart);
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

    let currentLot = String(sheet.getRange("A2").getValue() || "").trim();
    const m = currentLot.match(/^(\d{2})(\d{4})$/);
    if (!m || m[1] !== yearPart) {
      // 年が変わった直後、または導入直後でA2がまだ空の場合の安全策
      const legacyMax = getLegacyMaxLotFromStockMaster_(yearPart);
      if (legacyMax) currentLot = legacyMax;
    }

    const nextLot = computeNextLotNumber_(currentLot, yearPart);
    sheet.getRange("A2").setValue(nextLot);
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
 *   O=(空欄), P=本×単価チェック, Q=備考, R=ミルシート番号, S=完了フラグ,
 *   T=ロットNo（受入時に記載。2026-12-15 にO列から移した。過去分は手入力）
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
    const finalLot = noStock ? "" : issueNextLotNumber(formData.date);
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
      .map(b => ({ count: Number(b.count) || 0, jobNum: String(b.jobNum || "").trim() }))
      .filter(b => b.count > 0)
      .forEach(b => {
        const same = breakdown.find(x => x.jobNum === b.jobNum);
        if (same) same.count += b.count; else breakdown.push(b);
      });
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
    const remarkText = (halfCut ? "半切" : "") + ((halfCut && toHalfWidthRemark(formData.remark)) ? " " : "") + toHalfWidthRemark(formData.remark);

    // ── 材料マスタ（会社別シート）への登録 ──────────────────────
    // ★内訳が何件に分かれていても、1回の入荷として常に1行・1ロットだけ登録する。
    mSheet.appendRow([
      newId,                     // A: ID
      formData.vendor,           // B: 受入業者
      inboundDate,               // C: 入庫日
      cleanMat,                  // D: 材質
      cleanDia,                  // E: 径
      formData.length,           // F: 長さ
      tolerance,                 // G: 公差（統合 例:"0-0.04"）
      formData.thickness || "",  // H: 厚さ（チェックOFF時は空欄）
      rawCount,                  // I: 受入数（内訳の合計本数）
      "",                        // J: 重量(kg)（金額登録時に記載）
      "",                        // K: 単価（金額登録時に記載）
      "",                        // L: 本単価（金額登録時に記載）
      "",                        // M: 金額(生)（金額登録時に記載）
      "",                        // N: 総額(最終)（金額登録時に記載）
      "",                        // O: (空欄)
      "",                        // P: 本×単価チェック（金額登録時に記載）
      remarkText,                // Q: 備考（半切なら先頭に「半切」。全角英数字・記号・スペースは半角に）
      formData.millSheet || "",  // R: ミルシート番号
      "受入",                    // S: 完了フラグ
      finalLot                   // T: ロットNo（在庫マスタH列と同じ番号。受入IDが無い行でもロットNoで受入元を辿れるようにする）
    ]);
    // ★材質名が数字だけ（例: 新規入力で"304"のように入力された場合）だと、setValue()は
    //   「ユーザーがUIで入力したのと同じように」値を解釈するため、Sheetsが自動的に数値と
    //   みなしてしまい、セルが右詰め表示になる（本来は文字列として左詰め表示であるべき）。
    //   書き込み直後に書式を「プレーンテキスト」に固定したうえで値を再設定することで、
    //   数値への自動変換を防ぎ、常に文字列として左詰め表示にする。
    mSheet.getRange(mSheet.getLastRow(), 4).setNumberFormat('@').setValue(cleanMat); // D列: 材質
    // ★備考（Q列）も文字のまま残す（"1-2" が日付に、"3.3" が数値に変わらないように）
    if (remarkText) mSheet.getRange(mSheet.getLastRow(), 17).setNumberFormat('@').setValue(remarkText);
    // ★公差（G列）・厚さ（H列）も文字のまま残す。"+0.03-0" のような公差が数式として計算されたり、
    //   厚さ "2.0" が数値の 2 になったりしないようにする
    mSheet.getRange(mSheet.getLastRow(), 7, 1, 2).setNumberFormat('@').setValues([[tolerance, formData.thickness || ""]]);
    mSheet.getRange(mSheet.getLastRow(), 20).setNumberFormat('@').setValue(finalLot); // T列: ロットNo（文字のまま）
    mSheet.getRange(mSheet.getLastRow(), 6).setNumberFormat('#,##0'); // F列: 長さはカンマ付き（2,000。今の行と同じ書式）

    // ── 在庫マスタへの登録 ──────────────────────────────────
    // ★B列（材質）は材料通称名シートで変換した統一名（stockMaterial）を登録し、
    //   N列「受入名称」には受入時にそのまま登録した元の名称（cleanMat）を残す（B列とは別に保持）。
    //
    // 内訳の件数分だけ行を作る。全行が同じロットNo（finalLot）・同じ元ID（newId＝
    // 会社別シートの受入行）・同じミルシート番号を共有するため、1回の入荷から生まれた
    // 行であることを後から追跡できる（手配番号やフリー在庫に分かれていても同じ値になる）。
    (noStock ? [] : breakdown).forEach(entry => {
      sSheet.appendRow([
        generateRandomID(),       // A列 : ID
        stockMaterial,             // B列 : 材質（通称名）
        cleanDia,                 // C列 : 径
        stockLength,              // D列 : 長さ（半切のときは半分の長さ）
        tolerance,                 // E列 : 公差（統合 例:"0-0.04"）
        formData.thickness || "", // F列 : 厚さ
        entry.count,              // G列 : 在庫数
        finalLot,                 // H列 : ロットNo（材料マスタのfinalLotをコピー）
        "",                       // I列 : 端材フラグ（受入時は空欄）
        entry.jobNum,             // J列 : 手配番号（空欄＝フリー在庫）
        "未",                     // K列 : ステータス
        "",                       // L列 : 最終出庫者（出庫時に記載）
        newId,                    // M列 : 元ID（会社別シートの受入行＝newIdを辿れるようにする）
        cleanMat,                 // N列 : 受入名称（受入時の元の名称）
        formData.millSheet || ""  // O列 : ミルシート番号（内訳行すべてで共通）
      ]);
      // ★会社別シートのD列と同じ理由（数字だけの材質名が数値扱いされて右詰め表示に
      //   なってしまう）で、B列（材質）・N列（受入名称）も書式をプレーンテキストに固定する。
      const sRow = sSheet.getLastRow();
      sSheet.getRange(sRow, 2).setNumberFormat('@').setValue(stockMaterial);  // B列: 材質
      sSheet.getRange(sRow, 14).setNumberFormat('@').setValue(cleanMat);      // N列: 受入名称
      sSheet.getRange(sRow, 5, 1, 2).setNumberFormat('@').setValues([[tolerance, formData.thickness || ""]]); // E列: 公差・F列: 厚さ（文字のまま）

      // ★手配番号に対する未解消の不足があれば、その内訳の本数分だけ自動で充当する
      //   （照合は手配番号のみで行う。受入登録は手配番号が必須のため、これだけで十分に対応関係を特定できる）
      if (entry.jobNum) {
        resolveShortageOnInbound(entry.jobNum, entry.count);
      }
    });
    if (!noStock) ensureLengthFormat_(sSheet); // 在庫マスタの長さはカンマ付き（2,000）

    // ★新しい材質・径が今回の登録で追加された可能性があるため、該当するキャッシュを
    //   削除しておく（TTL満了を待たず、次回取得時から即座に反映されるようにするため）
    const cache = CacheService.getScriptCache();
    cache.remove("materialsByVendor_" + formData.vendor);
    cache.remove("inboundSelectors");

    // 通称名シートへの追加はロックの中で（同時に同じ新しい材料を受入しても二重にならないよう、ロックの中で調べ直す）
    if (newAliasName) withWriteLock_(() => {
      if (!aliasRegisteredKeys_().has(aliasKey_(newAliasName))) appendAliasRow_(aliasSheet, newAliasName, "");
    });
    return { success: true, msg: (noStock ? "受入登録完了（会社別シートのみ。在庫マスタ・ロットなし）" : "受入登録完了\nロット: " + finalLot) + (newAliasName ? "\n新しい材料のため、通称名シートのA列（受入名称）に「" + newAliasName + "」を追加しました。\n通称名はまだ未登録です。画面上部のお知らせから登録してください。" : ""), newAlias: newAliasName };
  } catch (e) {
    // ★デバッグログ：例外発生時にスタックトレースも残す（原因調査用、上のformData受信値ログと合わせて確認する）
    Logger.log("execInboundエラー: " + e.toString() + "\n" + (e.stack || ""));
    return { success: false, msg: "サーバーエラー: " + e.toString() };
  }
}