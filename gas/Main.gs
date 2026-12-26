/**
 * 設定：操作したいスプレッドシートのID
 */
const SPREADSHEET_ID = '1GEvRhWk19BSmoyK4YSCW-oNwgR7VVPKdfc8s0F86-uc';

function getTargetSheet(name) {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(name);
}

/**
 * 在庫マスタ・ログ取得用
 */
function loadMasterList() {
  const sheet = getTargetSheet("在庫マスタ");
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  data.shift();

  // ★出庫中シート方式（Outgoing.gs）では、在庫マスタには倉庫にある材料だけが入る
  //   （出庫で0本になった行は消す・「済」の行は作らない）ので、IDのある行を全部出す。
  // ★表示する材質は通称名（材料通称名シート）。通称名が無ければ受入名称（在庫マスタの材質列はそのまま）
  const resolve = aliasResolver_();
  return data
    .filter(row => String(row[0] || "").trim() !== "")
    .map(row => {
      const o = createObj(row);
      o.stockMaterial = o.material;
      o.material = stockDisplayMaterial_(resolve, row);
      return o;
    });
}

function getMaterialList() { return loadMasterList(); }

/**
 * 持ち出しログ取得
 *
 * 【修正履歴】
 *   - 今回修正：金額登録(price_getPendingByVendor)と同様に、
 *               startDate/endDateを指定すると出庫日（L列）で期間絞り込みできるよう変更。
 *   - 今回修正：期間絞り込みを「出庫日（L列）か返却日（M列）が期間内」に変更（返却の行も出るように）。
 *               両方未指定の場合は従来どおり全件を返す。
 *   - 今回修正：持ち出しログの列構成変更（在庫マスタに合わせ径→長さ→公差→厚さの並びに、
 *               厚さ列を新設）に伴い列番号を全面的に見直し。
 *               新列構成: A=ID,B=材質,C=径,D=長さ,E=公差,F=厚さ,G=本数,H=ロットNo,
 *                         I=端材フラグ,J=手配番号,K=名前,L=出庫日時,M=返却日時,N=区分
 *
 * @param {string} [startDate] - 期間開始日（"yyyy-MM-dd"）
 * @param {string} [endDate]   - 期間終了日（"yyyy-MM-dd"）
 */
function getCheckoutLogs(startDate, endDate) {
  try {
    const sheet = getTargetSheet("持ち出しログ");
    if (!sheet) return [];
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) return [];
    values.shift();

    const start = startDate ? new Date(startDate).getTime() : null;
    const end   = endDate   ? new Date(endDate).getTime()   : null;

    // ★出庫日（L列）か返却日（M列）のどちらかが期間内の行を読み込む。
    //   返却の行は出庫日が空（返却日だけが入る）ため、以前のように出庫日だけで絞ると
    //   期間指定時に返却の記録が1件も出ず、「出庫中のみ」で返却済みの材料まで出庫中に見えていた。
    //   M列が「使い切り」の行は日付ではないので、出庫日のほうで判定される。
    const toTime = cellValue => {
      if (cellValue instanceof Date) {
        return new Date(Utilities.formatDate(cellValue, "JST", "yyyy-MM-dd")).getTime();
      }
      const dStr = String(cellValue || "").substring(0, 10).replace(/\//g, '-');
      return new Date(dStr).getTime(); // 空欄・「使い切り」は NaN になり、期間外として扱われる
    };
    const inRange = t => t >= start && t <= end;
    const filtered = (start && end) ? values.filter(row =>
      inRange(toTime(row[11])) || // L列：出庫日時
      inRange(toTime(row[12]))    // M列：返却日時
    ) : values;

    return filtered.map(row => {
      return row.map((cell, index) => {
        if (cell === null || cell === undefined) return "";
        // 出庫日時(index11)・返却日時(index12)のDate型セルを日付文字列に整形
        if ((index === 11 || index === 12) && cell instanceof Date) {
          return Utilities.formatDate(cell, "JST", "yyyy/MM/dd");
        }
        return String(cell);
      });
    }).reverse();
  } catch(e) { throw new Error("ログ取得エラー: " + e.message); }
}

function loadCheckoutLogs(startDate, endDate) { return getCheckoutLogs(startDate, endDate); }

/**
 * オブジェクト作成（共通：在庫マスタ用）
 *
 * 新列構成（長さ・公差入替、厚さ列追加後）:
 *   row[0]=ID, row[1]=材質, row[2]=径, row[3]=長さ,
 *   row[4]=公差("0-0.04"形式), row[5]=厚さ, row[6]=在庫数,
 *   row[7]=ロットNo, row[8]=端材フラグ, row[9]=手配番号,
 *   row[10]=持出状況, row[11]=最終出庫者
 *
 * 公差文字列のパース（js_tolerance.html と同じ規則）:
 *   "0-0.03"(0と-0.03) / "-0.03-0"(-0.03と0) / "-15-30"(-15と-30)
 *   "0+0.03"(0と+0.03) / "-0.01+0.02" / "+0.03-0"(+0.03と0)
 *   左右の値を符号付きのまま並べる（左の0は "0"、右の0は "-0"）
 *   → { min: "0" | "-0.03" | "+0.02", max: 同じ }（公差なしは { min:"", max:"" }）
 */
function parseTolerance(tolStr) {
  return parseToleranceStr(tolStr);
}

function tolNormalizeText_(v) {
  return String(v == null ? '' : v)
    .replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/[．]/g, '.')
    .replace(/[＋]/g, '+')
    .replace(/[－ー―−‐‑‒–—]/g, '-')
    .replace(/\s+/g, '');
}

function tolIsZero_(absStr) {
  return absStr === '' || Number(absStr) === 0;
}

/** 符号付きの1つの値（"0" / "-0.03" / "+0.02"）を作る。0 は符号なし "0" */
function tolSigned_(sign, absStr) {
  return tolIsZero_(absStr) ? '0' : sign + absStr;
}

/**
 * 公差の文字列を左右の符号付き文字列に分ける。
 * 戻り値：{ min: "0" | "-0.03" | "+0.02", max: 同じ }。公差なしは { min: "", max: "" }
 */
function parseToleranceStr(tolStr) {
  const s = tolNormalizeText_(tolStr);
  if (!s) return { min: '', max: '' };

  // 区切り＝数字の直後にある「+」か「-」（最後のもの）
  let idx = -1;
  for (let i = s.length - 1; i > 0; i--) {
    if ((s[i] === '+' || s[i] === '-') && /[\d.]/.test(s[i - 1])) { idx = i; break; }
  }
  if (idx < 0) {
    // 数字が1つだけ（古いデータの崩れ等）。マイナス始まりなら右側の値として扱う
    if (s[0] === '-') return { min: '0', max: tolSigned_('-', s.slice(1)) };
    if (s[0] === '+') return { min: tolSigned_('+', s.slice(1)), max: '0' };
    return { min: tolSigned_('-', s), max: '0' };
  }

  const left = s.slice(0, idx);
  const right = s.slice(idx);
  const leftSign = (left[0] === '+' || left[0] === '-') ? left[0] : '-';  // 符号なしの左はマイナス扱い
  const leftAbs = (left[0] === '+' || left[0] === '-') ? left.slice(1) : left;
  return { min: tolSigned_(leftSign, leftAbs), max: tolSigned_(right[0], right.slice(1)) };
}

/**
 * 左右の符号付き文字列から保存用の公差文字列を作る。両方空なら ""。
 */
function formatToleranceStr(minSigned, maxSigned) {
  const a = tolNormalizeText_(minSigned);
  const b = tolNormalizeText_(maxSigned);
  if (!a && !b) return '';
  const split = v => (v[0] === '+' || v[0] === '-') ? { sign: v[0], abs: v.slice(1) } : { sign: '-', abs: v };
  const L = split(a || '0');
  const R = split(b || '0');
  const leftStr = tolIsZero_(L.abs) ? '0' : L.sign + L.abs;    // 左の0は符号なし "0"
  const rightStr = tolIsZero_(R.abs) ? '-0' : R.sign + R.abs;  // 右の0は "-0"（区切りの「-」を兼ねる）
  return leftStr + rightStr;
}

/** 表示・比較用：古い形のデータも新しい形にそろえる（公差なしは ""） */
function displayTolerance_(tolStr) {
  const p = parseToleranceStr(tolStr);
  return formatToleranceStr(p.min, p.max);
}

function createObj(row) {
  const isOffcutBool = String(row[8]) === "1";
  const tol = parseTolerance(row[4]);

  return {
    id:           String(row[0] || ""),
    material:     String(row[1] || ""),
    diameter:     String(row[2] || "").replace("φ", ""),
    length:       row[3] || 0,
    tolerance:    String(row[4] || ""),           // 統合公差文字列（表示用）
    toleranceMin: tol.min,                        // パース済みMIN（互換用）
    toleranceMax: tol.max,                        // パース済みMAX（互換用）
    thickness:    String(row[5] || ""),           // 新設：厚さ
    count:        isOffcutBool ? "" : (Number(row[6]) || 0),
    lot:          String(row[7] || ""),
    isOffcut:     isOffcutBool ? "1" : "0",
    jobNum:       String(row[9] || ""),
    status:       String(row[10] || ""),
    type:         isOffcutBool ? "端材" : "定尺",
    userName:     String(row[11] || "")
  };
}

/**
 * 出庫・返却用ロジック
 */

// 出庫・返却画面の手配番号/担当者一覧キャッシュのTTL（秒）。
// 在庫マスタの手配番号・ステータスは受入/出庫/返却/手配付与など複数の操作で変化するため、
// 書き込み側で個別にキャッシュを消す実装はせず（消し忘れのリスクが高いため）、
// あえて短いTTLだけに頼るシンプルな方式にしている。最大でもこの秒数だけ待てば
// 必ず最新状態に揃う。それより早く確実に最新化したい場合は、各画面の「再読み込み」
// ボタン（refreshCheckoutInitialData / refreshReturnInitialData / refreshReturnNameList）
// でキャッシュを無視して強制取得できる。
const CHECKOUT_RETURN_CACHE_TTL_SECONDS = 30;

/**
 * 出庫画面の初期データ（手配番号一覧・担当者名一覧）をキャッシュ付きで取得する。
 */
function getInitialData() {
  const cache = CacheService.getScriptCache();
  const cacheKey = "checkoutInitialData";
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const result = getInitialDataUncached_();
  cache.put(cacheKey, JSON.stringify(result), CHECKOUT_RETURN_CACHE_TTL_SECONDS);
  return result;
}

/**
 * 出庫画面「再読み込み」ボタン用：キャッシュを無視して強制的に最新データを取得する。
 */
function refreshCheckoutInitialData() {
  CacheService.getScriptCache().remove("checkoutInitialData");
  return getInitialData();
}

function getInitialDataUncached_() {
  try {
    const stockSheet = getTargetSheet("在庫マスタ");
    const nameSheet  = getTargetSheet("名前マスタ");
    const data = stockSheet.getDataRange().getValues();
    data.shift();
    // ステータス row[10]="未" かつ 手配番号 row[9]!="" の行から手配番号一覧を作成
    const jobNumbers = [...new Set(
      data.filter(row => String(row[10]) === "未" && String(row[9]) !== "")
          .map(row => String(row[9]))
    )].sort();
    let nameList = [];
    if (nameSheet) {
      const nameData = nameSheet.getRange(1, 1, nameSheet.getLastRow(), 1).getValues();
      nameList = nameData.map(row => row[0]).filter(n => n !== "" && n !== "名前");
    }
    // ★付随の手配番号（共用手配）：出庫画面の手配番号の選択肢に足す。[付随番号, 代表番号] の組の一覧
    //   （代表番号の材料が、いま出庫できる状態で在庫マスタにあるものだけ。同じ付随番号が複数の代表にあってもよい）
    let jobAliases = [];
    try {
      jobgroup_getMap().pairs.forEach(p => { if (jobNumbers.includes(p[1])) jobAliases.push(p); });
    } catch (e) { jobAliases = []; }
    return { jobNumbers: jobNumbers, names: nameList, jobAliases: jobAliases };
  } catch (e) { return { jobNumbers: [], names: [], jobAliases: [] }; }
}

/**
 * フリー在庫のスペック照合用に文字列を正規化する。
 * ・前後の空白を除去
 * ・全角数字を半角に変換
 * ・ハイフンに見える文字（全角ハイフン・長音符・各種ダッシュ等）を半角マイナスに統一
 * これにより「見た目は同じ0なのに表記違いで一致しない」といった取りこぼしを防ぐ。
 * 材質名の正規化（toHalfWidthAlnum等）と違い、公差・径・厚さは数値専用なので
 * 長音符との文脈判定は不要。ハイフンらしき文字は常にマイナス記号として扱ってよい。
 */
function normalizeSpecValue_(v) {
  return String(v || "")
    .trim()
    .replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/[－ー―−‐‑‒–—]/g, '-');
}

function getStockByJob(selectedJob) {
  const data = getTargetSheet("在庫マスタ").getDataRange().getValues();
  data.shift();
  // ステータス row[10]="未"（出庫可能な行）
  const activeRows = data.filter(row => String(row[10]) === "未");
  // 手配番号 row[9] が指定手配番号と一致する行
  let allocated = activeRows
    .filter(row => String(row[9]) === String(selectedJob))
    .map(row => createObj(row));
  // ★付随の手配番号が選ばれたときは、代表の手配番号の材料を出す
  if (allocated.length === 0 && selectedJob) {
    const rep = jobGroupToRep_(selectedJob);
    if (rep && rep !== String(selectedJob)) {
      allocated = activeRows.filter(row => String(row[9]) === rep).map(row => createObj(row));
    }
  }

  // ★専用在庫の中に、中断保管から再開する材料（＝中断保管シートに記録が残っている行）が
  //   あれば、出庫画面側で「前回、中断返却された材料です」の注意書きを出すためのフラグを付ける。
  if (allocated.length > 0) {
    const suspendedIds = getSuspendedStockIdSet_();
    allocated.forEach(item => { item.wasSuspended = suspendedIds.has(item.id); });
  }

  // スペックキー: 材質row[1], 径row[2], 公差row[4]（統合）, 厚さrow[5]
  // ★表記ゆれ（全角数字・ハイフン種別の違い等）を吸収するため、正規化してから比較する
  const targetSpecs = allocated.map(item => ({
    mat: normalizeSpecValue_(item.material),
    dia: normalizeSpecValue_(item.diameter),
    tol: displayTolerance_(item.tolerance),
    thick: normalizeSpecValue_(item.thickness)
  }));

  const free = activeRows.filter(row => {
    if (String(row[9]) !== "") return false;  // 手配番号が空（フリー在庫）のみ対象
    const rowMat   = normalizeSpecValue_(row[1]);
    const rowDia   = normalizeSpecValue_(String(row[2]).replace("φ", ""));
    const rowTol   = displayTolerance_(row[4]);
    const rowThick = normalizeSpecValue_(row[5]);
    return targetSpecs.some(spec =>
      rowMat   === spec.mat &&
      rowDia   === spec.dia &&
      rowTol   === spec.tol &&
      rowThick === spec.thick
    );
  }).map(row => createObj(row));

  return { allocated: allocated, free: free };
}


/**
 * 【一時利用】UrlFetchApp（外部へのHTTP送信）の権限を承認させるためのテスト専用関数。
 * Apps Scriptの権限確認は「実際に実行した関数が使うAPI」に対して行われるため、
 * UrlFetchAppを呼ばないgetLatestLotNo等を実行しても承認ダイアログは出ない。
 * このプロジェクトを「デプロイ」した側のGoogleアカウントで、エディタ上からこの関数を
 * 直接実行し、「承認が必要です」ダイアログが出たら許可すること（デプロイに使った
 * アカウントと、今エディタで開いているアカウントが違うと意味が無いので要注意）。
 * 承認が確認できたらこの関数は削除してよい。
 */
function oneTimeAuthorizeExternalRequest() {
  const res = UrlFetchApp.fetch("https://www.google.com", { muteHttpExceptions: true });
  Logger.log("UrlFetchApp疎通確認: HTTPステータス " + res.getResponseCode());
}


/**
 * 持ち出しログのIDごとに「一番新しい記録」を調べ、それが出庫のみでまだ
 * 返却されていない行であれば、そのIDの最新ログ行として採用する。
 *
 * ★端材は同じIDのまま出庫→返却→再出庫…を繰り返す（定尺のフリー在庫と違い、
 *   出庫のたびに新しいIDが発行されるわけではない）。そのため「このIDは過去に
 *   一度でも返却記録があるか」という単純な判定だと、過去に返却済みの端材を
 *   再出庫しても「返却済みのはず」と誤って除外されてしまう（返却対象一覧に
 *   出てこなくなるバグの原因だった）。「このIDの一番新しい記録が未返却の
 *   出庫かどうか」で判定することで、この問題を避ける。
 *
 * @param {Array} logData - 持ち出しログのデータ（ヘッダー行は除いたもの）
 * @returns {Object} ID → その最新ログ行（配列）のマップ。返却済み・記録なしのIDは含まない。
 */
function buildLatestPendingCheckoutById_(logData) {
  const latestRowById = {};
  logData.forEach(row => {
    const id = String(row[0] || "").trim();
    if (id) latestRowById[id] = row; // 後に出てくる行で上書きされるため、最終的に最新行が残る
  });
  const result = {};
  Object.keys(latestRowById).forEach(id => {
    const row = latestRowById[id];
    const hasCheckoutDate = String(row[11] || "").trim() !== ""; // L列: 出庫日時
    const hasReturnDate   = String(row[12] || "").trim() !== ""; // M列: 返却日時
    if (hasCheckoutDate && !hasReturnDate) {
      result[id] = row;
    }
  });
  return result;
}

/**
 * 持ち出しログのL列（出庫日時）を、返却画面のロットまとめ表示用に「MM/dd」形式へ整形する。
 * L列はDateオブジェクト・"yyyy/MM/dd"文字列のどちらで入ってくる場合もある。
 */
function formatShortDateMD_(cellValue) {
  const s = (cellValue instanceof Date)
    ? Utilities.formatDate(cellValue, "JST", "yyyy/MM/dd")
    : String(cellValue || "");
  const parts = s.split('/');
  return parts.length === 3 ? `${parts[1]}/${parts[2]}` : s;
}


// 中断保管（手配番号を残したまま返却し、後で同じ手配番号で再開する）
// =========================================================

const SUSPEND_SHEET_NAME = "中断保管";
// 列構成: A=ID(このレコード自体の一意ID), B=在庫ID(中断保管中の在庫マスタ行のID), C=手配番号,
//         D=材質, E=径, F=長さ, G=公差, H=厚さ, I=ロットNo, J=最終出庫者, K=依頼元, L=図番, M=理由, N=中断日
// ★A列（レコードのID）とB列（在庫マスタ行のID）は別物。B列は検索・削除のキーとして使い、
//   A列はこのシート自身の各行を一意に識別するためのID（将来、1つの在庫マスタ行に対して
//   中断記録を入れ替える際の目印、またシート上で行を特定しやすくする目的）。

/**
 * 「中断保管」シートを取得する。存在しなければヘッダー付きで新規作成する（手配不足シートと同じ考え方）。
 */
function getOrCreateSuspendSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SUSPEND_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SUSPEND_SHEET_NAME);
    sheet.getRange(1, 1, 1, 14).setValues([[
      "ID", "在庫ID", "手配番号", "材質", "径", "長さ", "公差", "厚さ", "ロットNo", "最終出庫者", "依頼元", "図番", "理由", "中断日"
    ]]);
  }
  return sheet;
}

/**
 * 共通お知らせ欄用：中断保管中（再開待ち）の材料を全件取得する。
 */
function getSuspendedMaterials() {
  const sheet = getOrCreateSuspendSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  return sheet.getRange(2, 1, lastRow - 1, 14).getValues()
    .filter(row => String(row[0] || "").trim() !== "")
    .map(row => ({
      id: String(row[0]), stockId: String(row[1]), jobNum: String(row[2]), material: String(row[3]),
      diameter: String(row[4]), length: String(row[5]), tolerance: String(row[6]),
      thickness: String(row[7]), lotNo: String(row[8]), lastUser: String(row[9]),
      requester: String(row[10]), drawingNo: String(row[11]), reason: String(row[12]),
      // ★スプレッドシートが日付らしい文字列を自動でDate型に変換してしまうことがあるため、
      //   表示用に必ず「yyyy/MM/dd」形式へ整形する（getCheckoutLogs等と同じ考え方）。
      pausedDate: row[13] instanceof Date ? Utilities.formatDate(row[13], "JST", "yyyy/MM/dd") : String(row[13])
    }));
}

/**
 * 中断保管シートに、指定した在庫マスタ行（stockId）の記録を1件追加する。
 * ★同じ在庫マスタ行に対する古い中断記録が残っていた場合（例：返却の合算先がすでに
 *   中断保管中だった場合）、先に削除してから追加する。1つの在庫マスタ行につき
 *   中断保管の記録が重複して残らないようにするため。
 * @param {number} [overrideLength] - 端材分として別行になったケースで、元の長さではなく
 *   実際に返却された長さを記録したい場合に指定する。
 */
function recordSuspendEntry_(suspendSheet, stockId, jobNum, targetRow, requester, drawingNo, reason, dateStr, overrideLength) {
  removeSuspendEntriesByStockId_(suspendSheet, stockId);
  suspendSheet.appendRow([
    generateRandomID(),                              // A: このレコード自体のID
    stockId,                                         // B: 在庫マスタ行のID
    jobNum,
    targetRow[1],                                    // 材質
    String(targetRow[2]).replace("φ", ""),          // 径
    overrideLength !== undefined ? overrideLength : targetRow[3], // 長さ
    targetRow[4],                                    // 公差
    targetRow[5],                                    // 厚さ
    targetRow[7],                                    // ロットNo
    targetRow[11] || "",                             // 最終出庫者
    requester,
    drawingNo,
    reason,
    dateStr
  ]);
  keepLotText_(suspendSheet, 9, targetRow[7]); // ロットNo（先頭の0が落ちないよう文字のまま）
  ensureLengthFormat_(suspendSheet); // 長さはカンマ付き（2,000）
}

/**
 * 中断保管シートから、指定した在庫マスタ行ID（stockId）に紐づく記録をすべて削除する
 * （すでに開いているsuspendSheetに対して操作する内部ヘルパー）。
 */
function removeSuspendEntriesByStockId_(suspendSheet, stockId) {
  if (!stockId) return;
  const lastRow = suspendSheet.getLastRow();
  if (lastRow < 2) return;

  const stockIds = suspendSheet.getRange(2, 2, lastRow - 1, 1).getValues(); // B列=在庫ID
  for (let i = stockIds.length - 1; i >= 0; i--) {
    if (String(stockIds[i][0]) === String(stockId)) {
      suspendSheet.deleteRow(i + 2);
    }
  }
}

/**
 * 出庫画面用：中断保管シートに記録が残っている在庫マスタ行IDの集合を取得する。
 * （「太字のものは前回、中断返却された材料です」の注意書きをどの行に出すか判定するため）
 */
function getSuspendedStockIdSet_() {
  const sheet = getOrCreateSuspendSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return new Set();

  const stockIds = sheet.getRange(2, 2, lastRow - 1, 1).getValues(); // B列=在庫ID
  return new Set(stockIds.map(r => String(r[0])).filter(v => v !== ""));
}

/**
 * 中断保管シートから、指定した在庫マスタ行IDの記録を削除する。
 * 再度その行が出庫された（再開された）時、または使い切り・削除された時に呼び出し、
 * お知らせ欄に古い「中断中」情報が残らないようにする。
 */
function removeSuspendEntryById_(stockId) {
  if (!stockId) return;
  removeSuspendEntriesByStockId_(getOrCreateSuspendSheet(), stockId);
}


/**
 * ランダムID生成
 */
function generateRandomID() {
  const charSet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
  let id = '';
  for (let i = 0; i < 12; i++) {
    id += charSet.charAt(Math.floor(Math.random() * charSet.length));
  }
  return id;
}

/**
 * 【一時利用】材料マスタ（会社別シート）の過去データに、ID・完了フラグを一括で付与する。
 * 業者マスタに登録されている会社名＝シート名として、各シートを走査する。
 * 材質（D列）が入っている行だけを実データ行とみなし、月計行・空行はスキップする。
 *   - A列（ID）が空 → generateRandomID()で新規付与
 *   - S列（完了フラグ）が空 → "完了" を設定
 * 実行前に必ず対象シートのバックアップ（コピー）を取ること。
 * 実行後はこの関数を削除してよい。
 *
 * 【材料マスタ列構成】
 *   A=ID, B=受入業者, C=入庫日, D=材質, E=径, F=長さ, G=公差, H=厚さ,
 *   I=受入数, J=重量(kg), K=単価, L=本単価, M=金額(生), N=総額(最終),
 *   O=(空欄), P=本×単価チェック, Q=備考, R=ミルシート番号, S=完了フラグ
 */
function oneTimeBackfillHistoricalMaterialData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const vendorSheet = ss.getSheetByName("業者マスタ");
  if (!vendorSheet) throw new Error("業者マスタシートが見つかりません。");

  const vendors = vendorSheet.getRange(2, 1, vendorSheet.getLastRow() - 1, 1)
    .getValues().flat().map(v => String(v).trim()).filter(v => v !== "");

  const report = [];

  vendors.forEach(vendorName => {
    const sheet = ss.getSheetByName(vendorName);
    if (!sheet) { report.push(`${vendorName}: シートが見つかりません`); return; }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) { report.push(`${vendorName}: データなし`); return; }

    const range = sheet.getRange(2, 1, lastRow - 1, 19); // A〜S列
    const data  = range.getValues();
    let idCount = 0, flagCount = 0;

    data.forEach(row => {
      const material = row[3]; // D列: 材質
      if (!material) return;   // 月計行・空行はスキップ（実データ行のみ対象）

      if (!row[0]) {           // A列: ID未設定
        row[0] = generateRandomID();
        idCount++;
      }
      if (!row[18]) {          // S列: 完了フラグ未設定
        row[18] = "完了";
        flagCount++;
      }
    });

    range.setValues(data);
    report.push(`${vendorName}: ID付与${idCount}件 / 完了フラグ付与${flagCount}件`);
  });

  const summary = report.join("\n");
  Logger.log(summary);
  return summary;
}

/**
 * 【一時利用】材料マスタ（会社別シート）の材質名（D列）に対して、
 *   ① 半角カタカナを全角カタカナへ統一（toFullWidthKatakana）
 *   ② ①の結果に対して、英数字に隣接するハイフン類だけを半角化し、
 *      カタカナに挟まれる長音符はそのまま残す（toHalfWidthAlnum、文脈判定ルール）
 *   ③ 途中の空白（半角・全角）を削除
 * を順番に適用する統合クリーンアップ関数。
 *
 * 半角カタカナのままでも②のハイフン判定自体は変わらない（カタカナは半角/全角どちらも
 * 英数字ではないため）が、材質名の表記を全角カタカナに統一したい場合はこちらを使う。
 * 業者マスタに登録されている全社を対象に一括実行する。
 * 実行前に必ず対象シートのバックアップ（コピー）を取ること。
 * 実行後はこの関数を削除してよい。
 */
function oneTimeFixKatakanaAndHyphenAllVendors() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const vendorSheet = ss.getSheetByName("業者マスタ");
  if (!vendorSheet) throw new Error("業者マスタシートが見つかりません。");

  const vendors = vendorSheet.getRange(2, 1, vendorSheet.getLastRow() - 1, 1)
    .getValues().flat().map(v => String(v).trim()).filter(v => v !== "");

  const report = [];

  vendors.forEach(vendorName => {
    const sheet = ss.getSheetByName(vendorName);
    if (!sheet) { report.push(`${vendorName}: シートが見つかりません`); return; }

    const lastRow = sheet.getLastRow();
    if (lastRow < 3) { report.push(`${vendorName}: データなし`); return; }

    const range = sheet.getRange(3, 4, lastRow - 2, 1); // D列（材質）
    const values = range.getValues();
    let updateCount = 0;

    const newValues = values.map(row => {
      const original = String(row[0] || "");
      if (!original) return [original]; // 空欄はそのまま
      const fixed = toHalfWidthAlnum(toFullWidthKatakana(original)).replace(/[\s　]/g, '');
      if (fixed !== original) updateCount++;
      return [fixed];
    });

    if (updateCount > 0) range.setValues(newValues);
    report.push(`${vendorName}: ${updateCount}件をカタカナ統一・ハイフン整形`);
  });

  const summary = report.join("\n");
  Logger.log(summary);
  return summary;
}

/**
 * 「材料通称名」シートA列（会社ごとの表記ゆれ）→B列（統一後の通称名）の対応表を作る。
 * oneTimeCopyVendorMaterialsToStockMaster等で使っているアリアスマップの作り方と同じ。
 */
function getMaterialAliasMap_() {
  const sheet = getTargetSheet("材料通称名");
  const map = {};
  if (!sheet) return map;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return map;
  sheet.getRange(2, 1, lastRow - 1, 2).getValues().forEach(row => {
    const key = String(row[0] || "").trim();
    const val = String(row[1] || "").trim();
    if (key) map[key] = val || key;
  });
  return map;
}

/**
 * 受入操作：材質を選択した際に、その材質の通称名（材料通称名シートでの登録値）を
 * 入力欄の下に表示するために使う。見つからない場合はfound:falseを返し、
 * クライアント側で「通称名は未登録です」と表示する。
 * @param {string} material - 受入画面で選択された材質名（会社別シートD列の表記そのまま）
 */
function getMaterialAlias(material) {
  const key = String(material || "").trim();
  if (!key) return { found: false, alias: "" };
  const map = getMaterialAliasMap_();
  const alias = map[key];
  if (alias !== undefined) return { found: true, alias: alias };
  // A列が空欄でB列だけの行（受入で新しく足された材料など）は、B列の名前をそのまま通称名とみなす
  const k = normalizeSpecValue_(key).toUpperCase();
  const hit = aliasDisplayNames_().find(m => normalizeSpecValue_(m).toUpperCase() === k);
  return hit ? { found: true, alias: hit } : { found: false, alias: "" };
}

/**
 * 【一時利用】「材料通称名」シートのA列・B列に対して、
 * oneTimeFixKatakanaAndHyphenAllVendors() と同じルール
 * （①半角カタカナ→全角カタカナ、②英数字に隣接するハイフン類だけ半角化し
 *   カタカナに挟まれる長音符はそのまま残す、③途中の空白を削除）を適用する。
 * 会社別材料マスタと違い、1行目=ヘッダーのみでジャンプ用チェックボックス行が無いため、
 * データ行は2行目からとする。
 * 実行前に必ず対象シートのバックアップ（コピー）を取ること。
 * 実行後はこの関数を削除してよい。
 */
function oneTimeFixKatakanaAndHyphenAliasNames() {
  const sheet = getTargetSheet("材料通称名");
  if (!sheet) throw new Error("材料通称名シートが見つかりません。");

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    Logger.log("データなし");
    return "データなし";
  }

  const range = sheet.getRange(2, 1, lastRow - 1, 2); // A列:B列
  const values = range.getValues();
  let updateCount = 0;

  const newValues = values.map(row => {
    return row.map(cell => {
      const original = String(cell || "");
      if (!original) return original; // 空欄はそのまま
      const fixed = toHalfWidthAlnum(toFullWidthKatakana(original)).replace(/[\s　]/g, '');
      if (fixed !== original) updateCount++;
      return fixed;
    });
  });

  if (updateCount > 0) range.setValues(newValues);

  const summary = `材料通称名: ${updateCount}件をカタカナ統一・ハイフン整形`;
  Logger.log(summary);
  return summary;
}

/**
 * 【一時利用】会社別材料マスタ（全社）の実データ行を在庫マスタへ一括コピーする。
 *
 * 【列対応】
 *   会社別材料マスタ A(ID)          → 在庫マスタ A(ID)　※同じIDをそのまま流用（照合用）
 *   会社別材料マスタ D(材質)        → 材料通称名A列で一致検索→B列の値を在庫マスタ B(材質) へ
 *                                     （一致しない場合は元の材質名をそのまま使用）
 *   会社別材料マスタ E(径)          → 在庫マスタ C(径)　※φは除去
 *   会社別材料マスタ F(長さ)        → 在庫マスタ D(長さ)
 *   会社別材料マスタ G(公差)        → 在庫マスタ E(公差)
 *   会社別材料マスタ H(厚さ)        → 在庫マスタ F(厚さ)
 *   会社別材料マスタ I(受入数)      → 在庫マスタ G(在庫数)
 *   （元データなし）                → 在庫マスタ H(ロットNo)=空欄, I(端材フラグ)=空欄,
 *                                     J(手配番号)=空欄, K(ステータス)="未"固定, L(最終出庫者)=空欄
 *
 * 【対象行】材質（D列）が入っている行のうち、諸経費行（isMiscCostRow）は除外。
 *           完了フラグ（受入/完了）は問わず対象にする。
 * 【重複防止】在庫マスタに既に同じID（会社別材料マスタのID）が存在する行はスキップする。
 *           これにより、既にexecInbound()経由で在庫マスタに書き込み済みの新しいデータと、
 *           まだ在庫マスタに存在しない過去の履歴データを自動的に区別できる。
 *
 * 業者マスタに登録されている全社を対象に一括実行する。
 * 実行前に必ず在庫マスタ・会社別材料マスタのバックアップ（コピー）を取ること。
 * 実行後はこの関数を削除してよい。
 */
function oneTimeCopyVendorMaterialsToStockMaster() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const vendorSheet = ss.getSheetByName("業者マスタ");
  if (!vendorSheet) throw new Error("業者マスタシートが見つかりません。");

  const vendors = vendorSheet.getRange(2, 1, vendorSheet.getLastRow() - 1, 1)
    .getValues().flat().map(v => String(v).trim()).filter(v => v !== "");

  // 材料通称名：A列（会社ごとの表記ゆれ）→B列（統一後の通称名）の対応表を先に読み込む
  const aliasSheet = ss.getSheetByName("材料通称名");
  const aliasMap = {};
  if (aliasSheet) {
    const aliasLastRow = aliasSheet.getLastRow();
    if (aliasLastRow >= 2) {
      aliasSheet.getRange(2, 1, aliasLastRow - 1, 2).getValues().forEach(row => {
        const key = String(row[0] || "").trim();
        const val = String(row[1] || "").trim();
        if (key) aliasMap[key] = val || key;
      });
    }
  }

  // 諸経費種別マスタ：A列2行目以降に登録されている名目（自由入力で追加された諸経費種別）を
  // 材質名と照合し、該当行は在庫ではなく諸経費行とみなして除外する。
  // 材質名が名目そのまま（完全一致）の場合も、他の文字と混ざっている場合（例:"SUS303検査費用"）も
  // どちらも対象にするため、部分一致（indexOf）で判定する（isMiscCostRowの「立替運賃」等と同じ考え方）。
  const miscTypeList = [];
  const miscTypeSheet = ss.getSheetByName("諸経費種別マスタ");
  if (miscTypeSheet) {
    const miscTypeLastRow = miscTypeSheet.getLastRow();
    if (miscTypeLastRow >= 2) {
      miscTypeSheet.getRange(2, 1, miscTypeLastRow - 1, 1).getValues().flat()
        .map(v => String(v).trim()).filter(v => v !== "")
        .forEach(v => miscTypeList.push(v));
    }
  }

  const stockSheet = ss.getSheetByName("在庫マスタ");
  if (!stockSheet) throw new Error("在庫マスタシートが見つかりません。");

  // 既存の在庫マスタIDセット（重複防止）
  const existingLastRow = stockSheet.getLastRow();
  const existingIds = new Set(
    existingLastRow >= 2
      ? stockSheet.getRange(2, 1, existingLastRow - 1, 1).getValues().flat()
          .map(v => String(v).trim()).filter(v => v !== "")
      : []
  );

  const report = [];
  const newRows = [];

  vendors.forEach(vendorName => {
    const sheet = ss.getSheetByName(vendorName);
    if (!sheet) { report.push(`${vendorName}: シートが見つかりません`); return; }

    const lastRow = sheet.getLastRow();
    if (lastRow < 3) { report.push(`${vendorName}: データなし`); return; }

    const values = sheet.getRange(3, 1, lastRow - 2, 19).getValues(); // A〜S列
    let copyCount = 0, skipCount = 0, unmatchedCount = 0, miscTypeSkipCount = 0, noIdCount = 0;
    const noIdMaterials = []; // ID未設定でスキップされた材質名（原因調査用）

    values.forEach(row => {
      const id = String(row[0] || "").trim();
      const material = String(row[3] || "").trim();
      if (!material) return;              // 月計行・空行はスキップ
      if (isMiscCostRow(material)) return; // 諸経費行は在庫ではないため除外
      if (miscTypeList.some(t => material.indexOf(t) !== -1)) { miscTypeSkipCount++; return; } // 諸経費種別マスタ登録名も除外（完全一致・部分一致どちらも対象）
      // ★材質は入っているのにID（A列）が空の行は、在庫マスタ側で照合できずコピー対象外になる。
      //   カナ・記号など材質名の文字種によるスキップはこの関数では一切行っていないため、
      //   コピーされない材質があるとすれば、その多くはこの「ID未設定」に該当する
      //   （oneTimeBackfillHistoricalMaterialDataでID付与が漏れている行がある可能性）。
      if (!id) { noIdCount++; noIdMaterials.push(material); return; }
      if (existingIds.has(id)) { skipCount++; return; } // 既に在庫マスタに存在

      const diameter  = String(row[4] || "").replace("φ", "").trim();
      const length    = row[5];
      const tolerance = row[6];
      const thickness = row[7];
      const count     = row[8];

      let stockMaterial = aliasMap[material];
      if (stockMaterial === undefined) { stockMaterial = material; unmatchedCount++; }

      newRows.push([
        id, stockMaterial, diameter, length, tolerance, thickness, count,
        "",   // H: ロットNo（元データに無いため空欄）
        "",   // I: 端材フラグ
        "",   // J: 手配番号
        "未", // K: ステータス
        ""    // L: 最終出庫者
      ]);
      existingIds.add(id); // 同一実行内での重複追加も防ぐ
      copyCount++;
    });

    let line = `${vendorName}: ${copyCount}件コピー / 重複${skipCount}件スキップ / 諸経費種別${miscTypeSkipCount}件スキップ / ID未設定${noIdCount}件スキップ / 通称名未登録${unmatchedCount}件`;
    if (noIdMaterials.length > 0) {
      line += ` [ID未設定の材質: ${noIdMaterials.join(', ')}]`;
    }
    report.push(line);
  });

  // ★診断用：実際に書き込み先として使っているスプレッドシート・書き込み前後の最終行を
  //   ログに残す。「実行ログは成功しているのに在庫マスタに反映されていない」場合、
  //   ここに出るURLが、実際にブラウザで開いている在庫マスタのURLと一致しているか、
  //   最終行が本当に増えているかを確認すれば原因を切り分けられる。
  const beforeLastRow = stockSheet.getLastRow();
  let afterLastRow = beforeLastRow;

  if (newRows.length > 0) {
    const startRow = beforeLastRow + 1;
    stockSheet.getRange(startRow, 1, newRows.length, 12).setValues(newRows);
    afterLastRow = stockSheet.getLastRow();
  }

  const debugInfo = `[診断] 書き込み先スプレッドシートURL: ${ss.getUrl()}\n` +
    `[診断] 在庫マスタ 書き込み前最終行: ${beforeLastRow} → 書き込み後最終行: ${afterLastRow}`;

  const summary = debugInfo + "\n\n" + report.join("\n") + `\n\n合計追加行数: ${newRows.length}`;
  Logger.log(summary);
  return summary;
}

/**
 * 【一時利用】会社別材料マスタ（全社）の実データ行のうち、まだ在庫マスタに
 * 反映されていないものを、現行の仕様（A列＝在庫マスタ専用の新規ID、M列＝会社別シートの
 * ID）に揃えて在庫マスタへコピーする。
 *
 * oneTimeCopyVendorMaterialsToStockMaster()は旧仕様（A列＝会社別シートIDをそのまま流用、
 * M列は書き込まない）のままのため、今これを再実行すると古い形式の行が増えてしまう。
 * 会社別シートの未反映データを追加で在庫マスタに取り込みたい場合は、こちらを使うこと。
 *
 * 【列対応】oneTimeCopyVendorMaterialsToStockMaster()と同じ変換ルールだが、
 *   A列：会社別シートのIDではなく、generateRandomID()で新規発行（在庫マスタ専用）
 *   M列：会社別シートのID（会社別シートへの唯一のリンクになる。execInbound()と同じ考え方）
 *   N列：会社別シートD列（受入時の元の名称）をそのまま保存（execInbound()と同じ考え方）
 *
 * 【対象行】材質（D列）が入っている行のうち、諸経費行（isMiscCostRow・諸経費種別マスタ登録名）は除外。
 * 【重複防止】在庫マスタのA列（oneTimeCopyVendorMaterialsToStockMaster()で既にコピー済みの
 *           旧形式の行）・M列（execInbound()やこの関数で既に取り込まれている行）のどちらかに、
 *           対象の会社別シートIDが既に存在する場合はスキップする。
 *
 * 業者マスタに登録されている全社を対象に一括実行する。
 * 実行前に必ず在庫マスタ・会社別材料マスタのバックアップ（コピー）を取ること。
 * 実行後はこの関数を削除してよい。
 */
function oneTimeCopyVendorMaterialsToStockMasterWithNewId() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const vendorSheet = ss.getSheetByName("業者マスタ");
  if (!vendorSheet) throw new Error("業者マスタシートが見つかりません。");

  const vendors = vendorSheet.getRange(2, 1, vendorSheet.getLastRow() - 1, 1)
    .getValues().flat().map(v => String(v).trim()).filter(v => v !== "");

  // 材料通称名：A列（会社ごとの表記ゆれ）→B列（統一後の通称名）の対応表を先に読み込む
  const aliasSheet = ss.getSheetByName("材料通称名");
  const aliasMap = {};
  if (aliasSheet) {
    const aliasLastRow = aliasSheet.getLastRow();
    if (aliasLastRow >= 2) {
      aliasSheet.getRange(2, 1, aliasLastRow - 1, 2).getValues().forEach(row => {
        const key = String(row[0] || "").trim();
        const val = String(row[1] || "").trim();
        if (key) aliasMap[key] = val || key;
      });
    }
  }

  // 諸経費種別マスタ：自由入力で追加された諸経費名目を材質名と照合して除外する
  const miscTypeList = [];
  const miscTypeSheet = ss.getSheetByName("諸経費種別マスタ");
  if (miscTypeSheet) {
    const miscTypeLastRow = miscTypeSheet.getLastRow();
    if (miscTypeLastRow >= 2) {
      miscTypeSheet.getRange(2, 1, miscTypeLastRow - 1, 1).getValues().flat()
        .map(v => String(v).trim()).filter(v => v !== "")
        .forEach(v => miscTypeList.push(v));
    }
  }

  const stockSheet = ss.getSheetByName("在庫マスタ");
  if (!stockSheet) throw new Error("在庫マスタシートが見つかりません。");

  // 既に在庫マスタに取り込まれている会社別シートIDの集合
  // （A列＝旧仕様で既にコピー済みの行、M列＝現行仕様で取り込まれている行、の両方を見る）
  const existingLastRow = stockSheet.getLastRow();
  const existingVendorIds = new Set();
  if (existingLastRow >= 2) {
    stockSheet.getRange(2, 1, existingLastRow - 1, 13).getValues().forEach(row => { // A〜M列
      const ownId = String(row[0] || "").trim();
      if (ownId) existingVendorIds.add(ownId);
      const sourceId = String(row[12] || "").trim(); // M列: 元ID
      if (sourceId) existingVendorIds.add(sourceId);
    });
  }

  const report = [];
  const newRows = [];

  vendors.forEach(vendorName => {
    const sheet = ss.getSheetByName(vendorName);
    if (!sheet) { report.push(`${vendorName}: シートが見つかりません`); return; }

    const lastRow = sheet.getLastRow();
    if (lastRow < 3) { report.push(`${vendorName}: データなし`); return; }

    const values = sheet.getRange(3, 1, lastRow - 2, 19).getValues(); // A〜S列
    let copyCount = 0, skipCount = 0, unmatchedCount = 0, miscTypeSkipCount = 0, noIdCount = 0;
    const noIdMaterials = []; // ID未設定でスキップされた材質名（原因調査用）

    values.forEach(row => {
      const id = String(row[0] || "").trim();
      const material = String(row[3] || "").trim();
      if (!material) return;              // 月計行・空行はスキップ
      if (isMiscCostRow(material)) return; // 諸経費行は在庫ではないため除外
      if (miscTypeList.some(t => material.indexOf(t) !== -1)) { miscTypeSkipCount++; return; }
      if (!id) { noIdCount++; noIdMaterials.push(material); return; }
      if (existingVendorIds.has(id)) { skipCount++; return; } // 既に在庫マスタに（旧・新いずれかの形式で）存在

      const diameter  = String(row[4] || "").replace("φ", "").trim();
      const length    = row[5];
      const tolerance = row[6];
      const thickness = row[7];
      const count     = row[8];

      let stockMaterial = aliasMap[material];
      if (stockMaterial === undefined) { stockMaterial = material; unmatchedCount++; }

      newRows.push([
        generateRandomID(), // A: ID（在庫マスタ専用の新規ID。会社別シートIDとは別物）
        stockMaterial,       // B: 材質（通称名）
        diameter,            // C: 径
        length,              // D: 長さ
        tolerance,           // E: 公差
        thickness,           // F: 厚さ
        count,               // G: 在庫数
        "",                  // H: ロットNo（元データに無いため空欄）
        "",                  // I: 端材フラグ
        "",                  // J: 手配番号
        "未",                // K: ステータス
        "",                  // L: 最終出庫者
        id,                  // M: 元ID（会社別シートのID。これが唯一のリンク）
        material             // N: 受入名称（受入時の元の名称）
      ]);
      existingVendorIds.add(id); // 同一実行内での重複追加も防ぐ
      copyCount++;
    });

    let line = `${vendorName}: ${copyCount}件コピー / 重複${skipCount}件スキップ / 諸経費種別${miscTypeSkipCount}件スキップ / ID未設定${noIdCount}件スキップ / 通称名未登録${unmatchedCount}件`;
    if (noIdMaterials.length > 0) {
      line += ` [ID未設定の材質: ${noIdMaterials.join(', ')}]`;
    }
    report.push(line);
  });

  const beforeLastRow = stockSheet.getLastRow();
  let afterLastRow = beforeLastRow;

  if (newRows.length > 0) {
    const startRow = beforeLastRow + 1;
    stockSheet.getRange(startRow, 1, newRows.length, 14).setValues(newRows); // A〜N列
    afterLastRow = stockSheet.getLastRow();
  }

  const debugInfo2 = `[診断] 書き込み先スプレッドシートURL: ${ss.getUrl()}\n` +
    `[診断] 在庫マスタ 書き込み前最終行: ${beforeLastRow} → 書き込み後最終行: ${afterLastRow}`;

  const summary2 = debugInfo2 + "\n\n" + report.join("\n") + `\n\n合計追加行数: ${newRows.length}`;
  Logger.log(summary2);
  return summary2;
}

/**
 * 【一時利用】在庫マスタのN列「受入名称」に、各社材料マスタ（会社別シート）の
 * D列（材質＝受入時そのままの名称）をID突合で書き込む。
 *
 * 在庫マスタB列は oneTimeCopyVendorMaterialsToStockMaster() で通称名（材料通称名シートで
 * 変換後の統一名）に置き換えられているため、「受入時に会社別シートへ登録した元の名称」が
 * 分からなくなっている。この関数はA列（ID）をキーに各社材料マスタのD列（材質）を突合し、
 * 受入時の元の名称をN列に復元する（B列は変更しない）。
 *
 * IDは在庫マスタ・会社別材料マスタの両方でexecInbound()実行時に同じ値が発行され、
 * oneTimeCopyVendorMaterialsToStockMaster()もそのIDをそのまま引き継いでコピーしているため、
 * 材質名やその他の項目で突合するより、ID突合が確実（表記ゆれ・重複名の影響を受けない）。
 *
 * 実行前に必ず在庫マスタのバックアップ（コピー）を取ること。
 * 実行後はこの関数を削除してよい。
 */
function oneTimeBackfillReceivedMaterialNameToStockMaster() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const vendorSheet = ss.getSheetByName("業者マスタ");
  if (!vendorSheet) throw new Error("業者マスタシートが見つかりません。");

  const vendors = vendorSheet.getRange(2, 1, vendorSheet.getLastRow() - 1, 1)
    .getValues().flat().map(v => String(v).trim()).filter(v => v !== "");

  // 各社材料マスタ：ID(A列) → 材質(D列・受入時の元の名称) の対応表を先に作る
  const idToMaterial = {};
  vendors.forEach(vendorName => {
    const sheet = ss.getSheetByName(vendorName);
    if (!sheet) return;
    const lastRow = sheet.getLastRow();
    if (lastRow < 3) return;

    sheet.getRange(3, 1, lastRow - 2, 4).getValues().forEach(row => { // A〜D列
      const id = String(row[0] || "").trim();
      const material = String(row[3] || "").trim();
      if (id && material) idToMaterial[id] = material;
    });
  });

  const stockSheet = ss.getSheetByName("在庫マスタ");
  if (!stockSheet) throw new Error("在庫マスタシートが見つかりません。");

  const lastRow = stockSheet.getLastRow();
  if (lastRow < 2) return "データなし";

  const ids = stockSheet.getRange(2, 1, lastRow - 1, 1).getValues(); // A列: ID
  const nValues = ids.map(row => {
    const id = String(row[0] || "").trim();
    return [idToMaterial[id] || ""];
  });

  stockSheet.getRange(2, 14, nValues.length, 1).setValues(nValues); // N列

  const matchedCount = nValues.filter(row => row[0] !== "").length;
  const unmatchedCount = nValues.length - matchedCount;

  const summary = `在庫マスタ: ${nValues.length}件中 ${matchedCount}件にN列（受入名称）を設定 / ${unmatchedCount}件は対応する会社別シートの行が見つからず未設定`;
  Logger.log(summary);
  return summary;
}

/**
 * 【一時利用】在庫マスタのH列（ロットNo）が未設定のまま溜まってしまったデータに対し、
 * 2行目から順に "260001"（＝年"26"+4桁連番"0001"）, "260002", "260003"...と
 * データが存在する最終行まで連番のロットNoを一括で付与する。
 *
 * getNextLotPreview() は年ごとにH列のロットNoから最大値を探して次の番号を決めるため、
 * H列が空のままだと常に「該当年の最初の番号（例:260001）」を返してしまう。
 * これを解消するため、既存の在庫マスタ行に連番を振っておく。
 *
 * 実行前に必ず在庫マスタのバックアップ（コピー）を取ること。
 * 実行後はこの関数を削除してよい。
 */
function oneTimeAssignSequentialLotNumbersToStockMaster() {
  const sheet = getTargetSheet("在庫マスタ");
  if (!sheet) throw new Error("在庫マスタシートが見つかりません。");

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    Logger.log("データなし");
    return "データなし";
  }

  const count = lastRow - 1;
  const lots = [];
  for (let i = 0; i < count; i++) {
    lots.push(["26" + String(i + 1).padStart(4, '0')]);
  }
  sheet.getRange(2, 8, count, 1).setValues(lots); // H列: ロットNo

  const summary = `在庫マスタ: ${count}件に連番ロットNo（260001〜${lots[count - 1][0]}）を付与しました。`;
  Logger.log(summary);
  return summary;
}

/**
 * 会社別材料シート：F2のチェックボックスをONにすると、そのシートの最終行へジャンプする。
 * （旧Zairyou.gsの仕組みを移植。ID列追加によりチェックボックスがE2→F2に、
 *   最終行判定に使う列がB列→C列（入庫日）にずれている点に対応）
 *
 * このプロジェクトはスプレッドシートにバインドされているため、
 * onEditという関数名にしておくだけで自動的にシンプルトリガーとして動作する
 * （インストール型トリガーの追加設定は不要）。
 */
function onEdit(e) {
  if (!e) return;
  const range = e.range;
  const sheet = range.getSheet();
  const row   = range.getRow();
  const col   = range.getColumn();
  const val   = e.value;

  // F2のチェックボックスがONになった時だけ反応する
  if (row === 2 && col === 6 && val === 'TRUE') {
    jumpToLastRowInSheet(sheet);
    range.setValue(false); // チェックを自動で戻す（ボタンのように使うため）
  }
}

/**
 * 指定シートのC列（入庫日）を下から走査し、値が入っている最後の行へアクティブセルを移動する。
 */
function jumpToLastRowInSheet(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;

  const cValues = sheet.getRange(3, 3, lastRow - 2, 1).getValues(); // C列: 入庫日
  let targetRow = 3;
  for (let r = cValues.length - 1; r >= 0; r--) {
    if (cValues[r][0] !== '' && cValues[r][0] !== null) {
      targetRow = r + 3;
      break;
    }
  }

  sheet.setActiveRange(sheet.getRange(targetRow, 3));
  SpreadsheetApp.getActiveSpreadsheet().toast('C' + targetRow + ' へジャンプしました。', '完了', 2);
}

/**
 * 金額登録：会社別の丸めルール（旧Zairyou.gsのsetupFormulas相当）。
 * ここに書いた内容は「初期値」。金額登録画面（通常登録）で会社ごとに変更すると、
 * PropertiesService（VENDOR_ROUNDING_OVERRIDE_PROP_KEY）に上書き保存され、以降はその値が優先される。
 */
const VENDOR_ROUNDING_RULES = {
  "日本ｽﾃﾝﾚｽ": "ROUNDDOWN",
  "清水特殊鋼": "ROUNDDOWN_HALFUP"  // 通常は切り捨て、小数部がちょうど.5の場合のみ切り上げ
  // 未定義の会社はデフォルトで四捨五入（ROUND）
};

const VENDOR_ROUNDING_OVERRIDE_PROP_KEY = "VENDOR_ROUNDING_RULES_OVERRIDE";
const VALID_ROUNDING_RULES = ["ROUND", "ROUNDDOWN", "ROUNDUP", "ROUNDDOWN_HALFUP"];

function getVendorRoundingOverrides_() {
  const raw = PropertiesService.getScriptProperties().getProperty(VENDOR_ROUNDING_OVERRIDE_PROP_KEY);
  if (!raw) return {};
  try {
    return JSON.parse(raw) || {};
  } catch (e) {
    return {};
  }
}

/**
 * 会社の現在の丸めルールを取得する（上書き保存があればそれを優先、無ければ初期値のVENDOR_ROUNDING_RULES）。
 */
function getVendorRoundingRule(vendor) {
  const overrides = getVendorRoundingOverrides_();
  if (overrides[vendor]) return overrides[vendor];
  return VENDOR_ROUNDING_RULES[vendor] || "ROUND";
}

/**
 * 会社の丸めルールを変更して保存する。以降、この会社の既定ルールとして使われる。
 */
function setVendorRoundingRule(vendor, rule) {
  if (VALID_ROUNDING_RULES.indexOf(rule) === -1) {
    throw new Error("不正な丸めルールです: " + rule);
  }
  const overrides = getVendorRoundingOverrides_();
  overrides[vendor] = rule;
  PropertiesService.getScriptProperties().setProperty(VENDOR_ROUNDING_OVERRIDE_PROP_KEY, JSON.stringify(overrides));
}

/**
 * 金額登録画面（通常登録）用：会社の現在の丸めルールをクライアントに返す。
 */
function price_getVendorRoundingRule(vendor) {
  return getVendorRoundingRule(vendor);
}

/**
 * 金額登録画面（通常登録）用：会社の丸めルールを変更して保存する。
 */
function price_setVendorRoundingRule(vendor, rule) {
  setVendorRoundingRule(vendor, rule);
  return { success: true, rule: rule };
}

/**
 * @param {string} [overrideRule] - 金額修正画面「チェック行を再計算」用：指定時はこの回だけ
 *   このルールを使う（会社の既定ルールは変更しない）。未指定時は通常通り会社の既定ルールを使う。
 */
function applyVendorRounding(value, vendor, overrideRule) {
  const rule = overrideRule || getVendorRoundingRule(vendor);
  // ★浮動小数点の誤差対策：例えば 5.6 * 1380 は本来7728だが、
  //   JS内部では7727.999999999999のような値になることがあり、
  //   そのままMath.floor()すると7727に切り捨てられてしまう（1円少なくなるバグ）。
  //   丸め処理の前に小数点以下6桁で一度補正し、誤差を吸収してからfloor/ceilする。
  const safeValue = Math.round(value * 1e6) / 1e6;
  if (rule === "ROUNDDOWN") return Math.floor(safeValue);
  if (rule === "ROUNDUP") return Math.ceil(safeValue);
  if (rule === "ROUNDDOWN_HALFUP") {
    return (Math.abs(safeValue % 1) === 0.5) ? Math.ceil(safeValue) : Math.floor(safeValue);
  }
  return Math.round(safeValue);
}

/**
 * 数値を指定した小数点以下の桁数に四捨五入する（例: places=2 → 小数点3桁目を四捨五入）。
 */
function roundToDecimalPlaces(value, places) {
  const factor = Math.pow(10, places);
  return Math.round((Number(value) || 0) * factor) / factor;
}

/**
 * 金額登録：L列（本単価/参考本単価）の丸めルール。
 * VENDOR_ROUNDING_RULESと同じ形式で管理し、会社ごとに異なる丸め方を
 * 後から追加できるようにしておく（例: "会社名": "ROUNDDOWN"）。
 * 現状は全社「小数点3桁目を四捨五入」（結果は小数点2桁までの値）で統一。
 */
const VENDOR_UNIT_PRICE_ROUNDING_RULES = {
  // 未定義の会社はデフォルトで四捨五入（ROUND）
};

function applyUnitPriceRounding(value, vendor) {
  const rule = VENDOR_UNIT_PRICE_ROUNDING_RULES[vendor] || "ROUND";
  if (rule === "ROUNDDOWN") return Math.floor((Number(value) || 0) * 100) / 100;
  return roundToDecimalPlaces(value, 2); // ROUND: 小数点3桁目を四捨五入
}

/**
 * 材質名が「立替運賃」「送料」「梱包」を含む場合は諸経費行とみなし、
 * 単価をそのまま金額として扱う（数量・重量で乗算しない）。
 * 実データ（H23_H30材料データ）を確認し、この3パターンが同じ扱いだったことを確認済み。
 */
function isMiscCostRow(material) {
  const m = String(material || "");
  return m.indexOf("立替運賃") !== -1 || m.indexOf("送料") !== -1 || m.indexOf("梱包") !== -1;
}

/**
 * 金額登録用：会社別シートから「受入」（未登録）データを取得
 *
 * 材料マスタ（会社別シート）列構成:
 *   A=ID, B=受入業者, C=入庫日, D=材質, E=径, F=長さ, G=公差, H=厚さ,
 *   I=受入数, J=重量(kg), K=単価, L=本単価, M=金額(生), N=総額(最終),
 *   O=(空欄), P=本×単価チェック, Q=備考, R=ロットNo, S=完了フラグ, T=ミルシート番号, U=ミルシート受領
 *   （列の位置は1行目の見出しで調べる。入れ替え前のシートは R=ミルシート番号, T=ロットNo。vendorCols_ 参照）
 *
 * @param {string} vendor - 会社名（＝シート名）
 * @param {string} [startDate] - 期間開始日（"yyyy-MM-dd"）
 * @param {string} [endDate]   - 期間終了日（"yyyy-MM-dd"）
 */
function price_getPendingByVendor(vendor, startDate, endDate) {
  const sheet = getTargetSheet(vendor);
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];

  const start = startDate ? new Date(startDate).getTime() : null;
  const end   = endDate   ? new Date(endDate).getTime()   : null;

  return values.slice(1).filter(row => {
    if (String(row[18]).trim() !== "受入") return false;  // S列: 完了フラグ
    if (!start || !end) return true;

    let cellValue = row[2]; // C列: 入庫日
    let rowTime   = 0;
    if (cellValue instanceof Date) {
      rowTime = new Date(Utilities.formatDate(cellValue, "JST", "yyyy-MM-dd")).getTime();
    } else {
      const dStr = String(cellValue || "").substring(0, 10).replace(/\//g, '-');
      rowTime = new Date(dStr).getTime();
    }

    return rowTime >= start && rowTime <= end;
  }).map(row => createPriceObj(row, vendor));
}

/**
 * 金額登録画面への表示用オブジェクト作成（会社別材料マスタシート用）
 */
function createPriceObj(row, vendor) {
  const s = (v) => (v === 0 || v) ? String(v) : "";
  let dateDisp = "";

  if (row[2] instanceof Date) {
    dateDisp = Utilities.formatDate(row[2], "JST", "yyyy/MM/dd");
  } else {
    dateDisp = s(row[2]).replace(/-/g, '/');
  }

  return {
    id:        s(row[0]),
    vendor:    vendor,
    date:      dateDisp,
    material:  s(row[3]),
    diameter:  s(row[4]),
    length:    s(row[5]),
    tolerance: s(row[6]),
    thickness: s(row[7]),
    count:     s(row[8]),
    status:    s(row[18])
  };
}

/**
 * 金額登録・月計計算モード用：会社別シートから「完了」（金額登録済み）データを
 * 期間指定で取得する。月計計算を実行する前に、対象になる明細を一覧確認するために使う。
 * 月計行（完了フラグ="月計"）は対象に含めない。
 *
 * 【材料マスタ（会社別シート）列構成】
 *   A=ID, B=受入業者, C=入庫日, D=材質, E=径, F=長さ, G=公差, H=厚さ,
 *   I=受入数, J=重量(kg), K=単価, L=本単価, M=金額(生), N=総額(最終), ... S=完了フラグ
 *
 * @param {string} vendor    - 会社名（＝シート名）
 * @param {string} [startDate] - 期間開始日（"yyyy-MM-dd"）
 * @param {string} [endDate]   - 期間終了日（"yyyy-MM-dd"）
 */
function price_getCompletedByVendor(vendor, startDate, endDate) {
  const sheet = getTargetSheet(vendor);
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];

  const start = startDate ? new Date(startDate).getTime() : null;
  const end   = endDate   ? new Date(endDate).getTime()   : null;

  return values.slice(1).filter(row => {
    if (String(row[18]).trim() !== "完了") return false; // S列: 完了フラグ（月計・受入は除外）
    if (!start || !end) return true;

    let cellValue = row[2]; // C列: 入庫日
    let rowTime   = 0;
    if (cellValue instanceof Date) {
      rowTime = new Date(Utilities.formatDate(cellValue, "JST", "yyyy-MM-dd")).getTime();
    } else {
      const dStr = String(cellValue || "").substring(0, 10).replace(/\//g, '-');
      rowTime = new Date(dStr).getTime();
    }

    return rowTime >= start && rowTime <= end;
  }).map(row => createCompletedPriceObj(row, vendor));
}

/**
 * 月計プレビュー・金額修正一覧表示用オブジェクト作成（会社別材料マスタシート用）
 * createPriceObj() と異なり、既に確定済みの金額関連列（重量・単価・本単価・総額・
 * 本×単価チェック）も含める。金額修正モードで、登録済みの値を入力欄に再表示するために使う。
 */
function createCompletedPriceObj(row, vendor) {
  const s = (v) => (v === 0 || v) ? String(v) : "";
  let dateDisp = "";

  if (row[2] instanceof Date) {
    dateDisp = Utilities.formatDate(row[2], "JST", "yyyy/MM/dd");
  } else {
    dateDisp = s(row[2]).replace(/-/g, '/');
  }

  return {
    id:              s(row[0]),
    vendor:          vendor,
    date:            dateDisp,
    material:        s(row[3]),
    diameter:        s(row[4]),
    length:          s(row[5]),
    tolerance:       s(row[6]),
    thickness:       s(row[7]),
    count:           s(row[8]),
    kg:              s(row[9]),
    unitPrice:       s(row[10]),
    refUnitPrice:    s(row[11]),
    finalAmount:     s(row[13]) || "0",
    unitTypeChecked: String(row[15] || "").trim() === "✓"  // P列: 本×単価チェック
  };
}

/**
 * 金額登録用：単価・重量・総額・参考本単価を計算して確定保存する。
 * 会社別丸めルール・立替運賃/送料/梱包の特殊ルールをサーバー側で適用する
 * （画面側の小計はあくまでプレビューで、ここで再計算した値を正として書き込む）。
 *
 * @param {Object} data - { id, vendor, unitPrice, unitType('本'|'kg'), kg,
 *   roundingOverride } roundingOverrideは金額修正画面「チェック行を再計算」専用：
 *   指定時はこの保存だけそのルールを使う（会社の既定ルールは変更しない）。
 */
function price_updateAmount(data) {
  const sheet = getTargetSheet(data.vendor);
  if (!sheet) return { success: false, msg: "対象の会社シートが見つかりません。" };

  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(data.id)) {
      const material = String(values[i][3] || "");  // D列: 材質
      const count    = Number(values[i][8]) || 0;    // I列: 受入数

      // 画面の重量・単価はカンマ付き（1,071）で入る：数字だけにしてから使う
      if (data.kg != null) data.kg = String(data.kg).replace(/,/g, "");
      if (data.unitPrice != null) data.unitPrice = String(data.unitPrice).replace(/,/g, "");
      const kgRaw     = (data.kg !== undefined && data.kg !== "" && data.kg !== null) ? Number(data.kg) : "";
      const kg        = kgRaw === "" ? "" : roundToDecimalPlaces(kgRaw, 2); // J列: 小数点2桁まで
      const unitPrice = roundToDecimalPlaces(Number(data.unitPrice) || 0, 2); // K列: 小数点2桁まで
      const unitType  = data.unitType; // '本' or 'kg' or '直接'（重量未入力時、単価をそのまま受入金額とする）
      const roundingOverride = data.roundingOverride || null;

      let rawAmount, finalAmount, refUnitPrice;
      if (isMiscCostRow(material) || unitType === '直接') {
        // ★重量(kg)が未入力の場合：単価そのものを受入金額とする（諸経費行と同じ扱い）
        rawAmount    = unitPrice;
        finalAmount  = unitPrice;
        refUnitPrice = applyUnitPriceRounding(unitPrice, data.vendor);
      } else if (unitType === '本') {
        rawAmount    = unitPrice * count;
        finalAmount  = applyVendorRounding(rawAmount, data.vendor, roundingOverride);
        refUnitPrice = applyUnitPriceRounding(unitPrice, data.vendor);
      } else {
        rawAmount    = unitPrice * (Number(kg) || 0);
        finalAmount  = applyVendorRounding(rawAmount, data.vendor, roundingOverride);
        refUnitPrice = count ? applyUnitPriceRounding(finalAmount / count, data.vendor) : "";
      }
      rawAmount = roundToDecimalPlaces(rawAmount, 1); // M列: 小数点1桁まで

      const rowNum = i + 1;
      // ★金額修正画面でのみdataに日付（"yyyy-MM-dd"）が渡される（通常登録の確定・一括登録は
      //   日付を変更しないため渡さない）。execInbound()と同じく「yyyy/MM/dd」の文字列として
      //   保存する（Dateオブジェクトで保存すると、JSTのシート上でUTC基準のズレにより
      //   時刻が付加されて表示されてしまうため）。
      if (data.date) {
        sheet.getRange(rowNum, 3).setValue(String(data.date).replace(/-/g, '/')); // C列: 入庫日
      }
      // setNumberFormatで".00"等の末尾ゼロを表示上も維持する（値自体は引き続き数値のまま。
      // セルを文字列化すると集計式・並べ替え等に影響が出るため、表示形式だけを指定する）。
      // K・L・Mは金額のため桁区切りカンマ付き（"#,##0.00"/"#,##0.0"）にする。
      sheet.getRange(rowNum, 10).setValue(kg).setNumberFormat("0.00");                  // J: 重量(kg)
      sheet.getRange(rowNum, 11).setValue(unitPrice).setNumberFormat("#,##0.00");      // K: 単価
      sheet.getRange(rowNum, 12).setValue(refUnitPrice).setNumberFormat("#,##0.00");   // L: 本単価
      sheet.getRange(rowNum, 13).setValue(rawAmount).setNumberFormat("#,##0.0");        // M: 金額(生)
      sheet.getRange(rowNum, 14).setValue(finalAmount).setNumberFormat("#,##0");        // N: 総額(最終)
      sheet.getRange(rowNum, 16).setValue(unitType === '本' ? "✓" : ""); // P: 本×単価チェック
      sheet.getRange(rowNum, 19).setValue("完了");                     // S: 完了フラグ
      return { success: true, msg: "金額を登録し、完了しました。", finalAmount: finalAmount };
    }
  }
  return { success: false, msg: "対象データが見つかりません。" };
}

/**
 * 月計：令和ラベルを生成する（例: 2026/01/15 → "R8.01月計"）
 */
function formatReiwaLabel(dateStr) {
  const d = new Date(dateStr);
  const reiwaYear = d.getFullYear() - 2018;
  const month = String(d.getMonth() + 1).padStart(2, '0');
  return `R${reiwaYear}.${month}月計`;
}

/**
 * 月計：指定会社・期間の「完了」データを集計し、期間内最終行の直後に月計行を挿入する。
 * ラベルは選択した期間の開始日から令和年月を算出して生成する（月をまたぐ期間は想定しない）。
 *
 * 既に同じラベルの月計行が存在する場合、forceUpdateがfalse（未指定）なら
 * duplicate:trueを返すだけで書き込みは行わない（呼び出し元で確認ダイアログを出す想定）。
 * forceUpdateがtrueの場合は、新規行を挿入せず既存の月計行の合計金額（N列）を上書き更新する。
 *
 * @param {string} vendor       - 会社名（＝シート名）
 * @param {string} startDate    - 期間開始日（"yyyy-MM-dd"）
 * @param {string} endDate      - 期間終了日（"yyyy-MM-dd"）
 * @param {boolean} [forceUpdate] - trueの場合、既存の月計行があれば上書き更新する
 */
function price_insertMonthlyTotal(vendor, startDate, endDate, forceUpdate) {
  const sheet = getTargetSheet(vendor);
  if (!sheet) return { success: false, msg: "対象の会社シートが見つかりません。" };

  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return { success: false, msg: "データがありません。" };

  const start = new Date(startDate).getTime();
  const end   = new Date(endDate).getTime();

  let total = 0;
  let lastMatchRow = -1;

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (String(row[18]).trim() !== "完了") continue; // S列: 完了フラグ（月計行・未登録行は除外）

    let cellValue = row[2]; // C列: 入庫日
    let rowTime = 0;
    if (cellValue instanceof Date) {
      rowTime = new Date(Utilities.formatDate(cellValue, "JST", "yyyy-MM-dd")).getTime();
    } else {
      const dStr = String(cellValue || "").substring(0, 10).replace(/\//g, '-');
      rowTime = new Date(dStr).getTime();
    }

    if (rowTime >= start && rowTime <= end) {
      total += Number(row[13]) || 0; // N列: 総額(最終)
      lastMatchRow = i + 1;          // 1-indexed行番号
    }
  }

  if (lastMatchRow === -1) return { success: false, msg: "該当データがありません。" };

  const label = formatReiwaLabel(startDate);

  // ★修正：以前は「期間内の最後のデータ行の“すぐ次の行”が月計行かどうか」しか
  //   見ておらず、月計を計算した後にその期間内へ新しいデータが追加されると
  //   最後のデータ行の位置がずれて月計行の直前ではなくなり、このチェックが
  //   素通りして重複挿入されてしまっていた。シート全体から同じラベルの月計行を
  //   探す方式に変更し、見つかった位置が直後かどうかに関わらず検出できるようにする。
  // ★S列（完了フラグ）は「受入」「完了」の2値のみが正しい運用で、月計の判定条件には使わない
  //   （古い手入力の月計行はS列が空欄等のものがあり、S列を条件に含めると取りこぼす）。
  //   M列のラベル文字列（例:「R8.03月計」）は通常データ行では金額の数値のため、
  //   このラベル一致だけで月計行を確実に判別できる。
  let existingLabelRow = -1; // 1-indexed行番号
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][12]).trim() === label) {
      existingLabelRow = i + 1;
      break;
    }
  }

  // 月計行の背景色（旧Zairyou.gsのsetupFormulas相当。A〜P列=16列分を塗る）
  const MONTHLY_TOTAL_ROW_COLOR = '#FCD5B4';

  if (existingLabelRow !== -1) {
    if (!forceUpdate) {
      return { success: false, msg: `既に「${label}」が挿入されています。`, duplicate: true };
    }
    sheet.getRange(existingLabelRow, 14).setValue(total).setNumberFormat("#,##0"); // N: 総額(最終)を上書き
    sheet.getRange(existingLabelRow, 1, 1, 16).setBackground(MONTHLY_TOTAL_ROW_COLOR); // A〜P列
    return { success: true, msg: `${label}（合計: ${total.toLocaleString()}円）を更新しました。` };
  }

  sheet.insertRowAfter(lastMatchRow);
  const newRow = lastMatchRow + 1;
  sheet.getRange(newRow, 2).setValue(vendor);   // B: 受入業者
  sheet.getRange(newRow, 13).setValue(label);   // M: 金額(生)列にラベルを表示
  sheet.getRange(newRow, 14).setValue(total).setNumberFormat("#,##0"); // N: 総額(最終)列に合計金額
  sheet.getRange(newRow, 19).setValue("月計");   // S: 完了フラグ→専用マーカー
  sheet.getRange(newRow, 1, 1, 16).setBackground(MONTHLY_TOTAL_ROW_COLOR); // A〜P列

  return { success: true, msg: `${label}（合計: ${total.toLocaleString()}円）を挿入しました。` };
}

/**
 * 諸経費：デフォルトの種別一覧
 */
const DEFAULT_MISC_COST_TYPES = ["送料", "梱包費", "立替運賃", "送料.梱包"];

/**
 * 諸経費：選択可能な種別一覧を取得（デフォルト＋諸経費種別マスタに保存された自由入力分）
 */
function getMiscCostTypes() {
  const sheet = getTargetSheet("諸経費種別マスタ");
  if (!sheet) return DEFAULT_MISC_COST_TYPES.slice();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return DEFAULT_MISC_COST_TYPES.slice();

  const custom = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat()
    .map(v => String(v).trim()).filter(Boolean);
  return [...DEFAULT_MISC_COST_TYPES, ...custom.filter(c => !DEFAULT_MISC_COST_TYPES.includes(c))];
}

/**
 * 諸経費：自由入力で新しい種別名が使われた場合、諸経費種別マスタに保存する
 * （シートが無ければ自動作成する）
 */
function saveMiscCostTypeIfNew(costType) {
  const type = String(costType || "").trim();
  if (!type || DEFAULT_MISC_COST_TYPES.includes(type)) return;

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName("諸経費種別マスタ");
  if (!sheet) {
    sheet = ss.insertSheet("諸経費種別マスタ");
    sheet.getRange(1, 1).setValue("種別名");
  }

  const lastRow = sheet.getLastRow();
  const existing = lastRow >= 2
    ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(v => String(v).trim())
    : [];
  if (!existing.includes(type)) {
    sheet.appendRow([type]);
  }
}

/**
 * 諸経費：指定した材料行と同じ入庫日で、その行の直後に諸経費行（送料・梱包費・立替運賃等）を追加する。
 * 実データ（H23_H30材料データ）で、これらの費目が材料行と同じ入庫日・直後の行に
 * 記載されていたことを踏まえた仕様（数量1固定・単価をそのまま総額として登録）。
 *
 * @param {Object} params - { vendor, sourceId, costType, amount }
 */
function price_addMiscCost(params) {
  const sheet = getTargetSheet(params.vendor);
  if (!sheet) return { success: false, msg: "対象の会社シートが見つかりません。" };

  const values    = sheet.getDataRange().getValues();
  const rowIndex  = values.findIndex(row => String(row[0]) === String(params.sourceId));
  if (rowIndex === -1) return { success: false, msg: "元の材料データが見つかりません。" };

  const sourceRow    = values[rowIndex];
  const inboundDate  = sourceRow[2]; // C列: 入庫日（同じ日付を引き継ぐ）
  const amount       = roundToDecimalPlaces(Number(String(params.amount == null ? "" : params.amount).replace(/,/g, "")) || 0, 2); // K列: 小数点2桁まで（画面はカンマ付き）
  const refAmount    = applyUnitPriceRounding(amount, params.vendor);       // L列: 小数点3桁目を四捨五入
  const rawAmount    = roundToDecimalPlaces(amount, 1);                     // M列: 小数点1桁まで
  const costType     = String(params.costType || "").trim();
  const newId        = generateRandomID();

  sheet.insertRowAfter(rowIndex + 1);
  const newRowValues = [
    newId,          // A: ID
    params.vendor,  // B: 受入業者
    inboundDate,    // C: 入庫日（元の材料と同じ）
    costType,       // D: 材質欄に種別ラベル
    "", "", "", "", // E径, F長さ, G公差, H厚さ：空欄
    1,              // I: 受入数＝1固定
    "",             // J: 重量(kg)
    amount,         // K: 単価
    refAmount,      // L: 本単価
    rawAmount,      // M: 金額(生)
    amount,         // N: 総額(最終)
    "",             // O: (空欄)
    "",             // P: 本×単価チェック
    "",             // Q: 備考
    "",             // R: ミルシート番号
    "完了"          // S: 完了フラグ
  ];
  sheet.getRange(rowIndex + 2, 1, 1, newRowValues.length).setValues([newRowValues]);
  // K・L・M・Nは金額のため桁区切りカンマ付きで表示形式を維持する（値は数値のまま、表示形式のみ指定）
  sheet.getRange(rowIndex + 2, 11, 1, 2).setNumberFormat("#,##0.00"); // K: 単価, L: 本単価
  sheet.getRange(rowIndex + 2, 13).setNumberFormat("#,##0.0");        // M: 金額(生)
  sheet.getRange(rowIndex + 2, 14).setNumberFormat("#,##0");          // N: 総額(最終)

  saveMiscCostTypeIfNew(costType);

  return { success: true, msg: `${costType}（${amount.toLocaleString()}円）を追加しました。` };
}

/**
 * 在庫マスタ：ID(A列) → ロットNo(H列) の対応表を作る。
 * 会社別材料マスタにはロットNo列が無いため、ミルシート登録一覧にロットNoを
 * 表示する際はこの対応表でID突合して補う。
 *
 * ★2026-10-19修正：execInbound()の内訳リスト機能により、1回の受入で複数の
 *   在庫マスタ行（手配番号ごと・フリー在庫ごと）が作られるようになったため、
 *   在庫マスタ行のID（A列）はもう会社別シート行のIDと同じ値を使わない
 *   （内訳の件数分、独自の新しいIDが発行される）。会社別シート行のIDは
 *   M列（元ID）に残るため、A列だけでなくM列でも会社別シートのIDと突合できる
 *   ようにする。これが無いと、新しい受入操作で登録したロットがミルシート登録で
 *   「データがありません」になってしまう（手配付与等で在庫マスタ行を分割した
 *   場合のM列は分割元の在庫マスタ行IDを指すため、会社別シートのIDとは一致せず、
 *   ここに加えても実害はない）。
 */
function buildIdToLotMap(ss) {
  const map = {};
  const stockSheet = ss.getSheetByName("在庫マスタ");
  if (!stockSheet) return map;
  const lastRow = stockSheet.getLastRow();
  if (lastRow < 2) return map;

  stockSheet.getRange(2, 1, lastRow - 1, 13).getValues().forEach(row => { // A〜M列
    const lot = String(row[7] || "").trim(); // H列: ロットNo
    if (!lot) return;

    // ★会社別シートへの手がかりは、まずM列（元ID）を優先的に使う。M列は受入時に
    //   会社別シートのIDをそのまま書き込み、以降の分割でも常にコピーされ続ける値のため、
    //   2026-10-19以降に作られた行は基本的にこちらで解決する。
    //   M列が空の行は、受入時にA列＝会社別シートIDをそのまま使っていた古い仕様の名残りの
    //   ため、その場合のみA列（自分自身のID）を使う。
    const sourceId = String(row[12] || "").trim(); // M列: 元ID
    const id = sourceId || String(row[0] || "").trim(); // 無ければA列
    if (id) map[id] = lot;
  });
  // ★出庫中・客先送付・使い切りシートの行も、M列（受入ID）から辿る（A列は出庫ID等で受入元ではないので使わない）
  ["出庫中", "客先送付", "使い切り"].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 1, sh.getLastRow() - 1, 13).getValues().forEach(row => {
      const lot = String(row[7] || "").trim();
      const rid = String(row[12] || "").trim();
      if (lot && rid && !map[rid]) map[rid] = lot;
    });
  });
  return map;
}

/**
 * ミルシート登録：指定したロットNo（複数可）に該当する材料を、会社を問わず全社横断で抽出する。
 * 会社別材料マスタにはロットNo列が無いため、まず在庫マスタ（H列: ロットNo）から
 * 該当するID（A列）の集合を求め、そのIDを各社材料マスタと突合して行データを取得する
 * （在庫マスタ・会社別材料マスタのIDはexecInbound()実行時に同じ値が発行されているため、
 *   ID突合で確実に紐付けられる）。
 *
 * ★ロットNoは配列で複数指定できる（タグ追加式UIでまとめて抽出するため）。
 *   従来の単一文字列指定（lotNo単体）も互換のため引き続き受け付ける。
 *
 * @param {string|Array<string>} lotNos - 抽出対象のロットNo（例: "260001" または ["260001","260002"]）
 * @returns {Array} createMillSheetObj() ベースのオブジェクト配列（会社名を含む）
 */
function millsheet_getByLot(lotNos) {
  const lotList = Array.isArray(lotNos) ? lotNos : [lotNos];
  const targetLots = new Set(lotList.map(l => String(l || "").trim()).filter(l => l !== ""));
  if (targetLots.size === 0) return [];

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  const idToLot = buildIdToLotMap(ss);
  const targetIds = new Set(Object.keys(idToLot).filter(id => targetLots.has(idToLot[id])));
  // ★受入ID（在庫マスタM列）で辿れない行も、会社別シートのロットNo（T列。移す前の行はO列）で見つける
  //   （棚卸しで作った行は受入IDが空欄のため。どちらか一方が紐付いていれば辿れる）

  const vendorSheet = ss.getSheetByName("業者マスタ");
  if (!vendorSheet) return [];
  const vendors = vendorSheet.getRange(2, 1, vendorSheet.getLastRow() - 1, 1)
    .getValues().flat().map(v => String(v).trim()).filter(v => v !== "");

  const results = [];

  vendors.forEach(vendorName => {
    const sheet = ss.getSheetByName(vendorName);
    if (!sheet) return;
    const lastRow = sheet.getLastRow();
    if (lastRow < 3) return;

    const cols = vendorCols_(sheet);
    const values = readVendorRows_(sheet); // A〜U列
    values.forEach(row => {
      const id = String(row[0] || "").trim();
      const vendorLot = vendorSheetLot_(row, cols); // ロットNo（移す前の行はO列）
      if (!targetIds.has(id) && !(vendorLot && targetLots.has(vendorLot))) return;

      const material = String(row[3] || "").trim();
      if (!material) return;              // 月計行・空行はスキップ
      if (isMiscCostRow(material)) return; // 諸経費行はミルシート対象外

      results.push(createMillSheetObj(row, vendorName, idToLot, cols));
    });
  });

  return results;
}

/**
 * ミルシート登録画面への表示用オブジェクト作成（会社別材料マスタシート用）
 * @param {Object} [idToLot] - buildIdToLotMap()の結果。渡された場合はロットNoも含める。
 */
// ─────────────────────────────────────────────────────────
// 会社別シートの「ロットNo」「ミルシート番号」「ミルシート受領」の列の位置
// ─────────────────────────────────────────────────────────
// 並びは 1行目の見出しで調べる（R=ロットNo、T=ミルシート番号、U=ミルシート受領 が新しい並び。
// 入れ替え前のシートは R=ミルシート番号、T=ロットNo のまま。どちらでも動くので、
// 列の入れ替え（migrateVendorColumns）の前後どちらにデプロイしても大丈夫）。
// 見出しが読めない時は、入れ替え前の並びとして扱う。
const VENDOR_HEAD_LOT_  = "ロットNo";
const VENDOR_HEAD_MILL_ = "ミルシート番号";
const VENDOR_HEAD_RCPT_ = "ミルシート受領";
const VENDOR_RECEIVED_  = "受領済";
const VENDOR_READ_COLS_ = 21; // A〜U

/** 見出し行（配列）から列の位置（1始まり）を決める。純粋関数。 */
function vendorColsFromHeader_(header) {
  const h = (header || []).map(v => String(v == null ? "" : v).replace(/\s/g, ""));
  const iL = h.indexOf(VENDOR_HEAD_LOT_), iM = h.indexOf(VENDOR_HEAD_MILL_), iR = h.indexOf(VENDOR_HEAD_RCPT_);
  const cols = { lot: 20, mill: 18, rcpt: 21, hasRcpt: false };
  if (iL >= 0 && iM >= 0) { cols.lot = iL + 1; cols.mill = iM + 1; }
  if (iR >= 0) { cols.rcpt = iR + 1; cols.hasRcpt = true; }
  return cols;
}

function vendorCols_(sheet) {
  try {
    const n = Math.min(Math.max(sheet.getLastColumn(), 1), sheet.getMaxColumns());
    return vendorColsFromHeader_(sheet.getRange(1, 1, 1, n).getValues()[0]);
  } catch (e) {
    return vendorColsFromHeader_([]);
  }
}

/** 会社別シートのデータ行（3行目以降）を A〜U の21列ぶん読む（列が足りないシートは空欄でそろえる） */
function readVendorRows_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return [];
  const w = Math.min(VENDOR_READ_COLS_, sheet.getMaxColumns());
  return sheet.getRange(3, 1, lastRow - 2, w).getValues().map(r => {
    while (r.length < VENDOR_READ_COLS_) r.push("");
    return r;
  });
}

/** U列（ミルシート受領）に書き込めるよう、列と見出しを用意する */
function ensureRcptColumn_(sheet, cols) {
  if (sheet.getMaxColumns() < cols.rcpt) sheet.insertColumnsAfter(sheet.getMaxColumns(), cols.rcpt - sheet.getMaxColumns());
  const head = sheet.getRange(1, cols.rcpt);
  if (!String(head.getValue() || "").trim()) head.setValue(VENDOR_HEAD_RCPT_);
}

/**
 * 会社別シートの1行（A〜U列を読んだもの）からロットNoを取り出す。
 * cols を渡すとその列を、渡さなければ入れ替え前のT列を見る。
 * 手で移し終わるまでの行はO列に入っているので、ロットNoの列が数字でなければO列を見る。
 * O列には昔のメモ（例：分納）もあるため、数字だけの値でなければロットNoとみなさない。
 */
function vendorSheetLot_(row, cols) {
  const idx = (cols && cols.lot ? cols.lot : 20) - 1;
  const t = String(row[idx] == null ? "" : row[idx]).trim();
  if (/^\d+$/.test(t)) return t;
  const o = String(row[14] == null ? "" : row[14]).trim();
  return /^\d+$/.test(o) ? o : "";
}

/**
 * 備考列の文字を「半切の有無・チャージNo・備考」に分ける。純粋関数。
 * 備考列は「半切 h5-0231 直送」の順（ある項目だけ、スペース区切り）。
 * チャージNoは、半切の次の最初の言葉が「半角英数字とハイフンだけで、数字を1つ以上含む」時だけ、チャージNoとみなす。
 * （昔の「チャージ:h5-0231」の書き方も読める）
 */
function splitVendorRemark_(q) {
  let r = String(q == null ? "" : q).trim(), half = false, charge = "";
  if (/^半切(\s|$)/.test(r)) { half = true; r = r.replace(/^半切\s*/, ""); }
  const old = r.match(/^チャージ[:：]\s*([A-Za-z0-9\-]+)\s*/);
  if (old) { charge = old[1]; r = r.slice(old[0].length); }
  else {
    const m = r.match(/^(\S+)(\s+|$)/);
    if (m && /^[A-Za-z0-9\-]+$/.test(m[1]) && /\d/.test(m[1])) { charge = m[1]; r = r.slice(m[0].length); }
  }
  return { half: half, charge: charge, remark: r.trim() };
}
function joinVendorRemark_(half, charge, remark) {
  return [half ? "半切" : "", charge || "", remark || ""].filter(x => x).join(" ");
}

function createMillSheetObj(row, vendor, idToLot, cols) {
  const s = (v) => (v === 0 || v) ? String(v) : "";
  const c = cols || vendorColsFromHeader_([]);
  const id = s(row[0]);
  const remark = s(row[16]);
  const rm = splitVendorRemark_(remark);
  return {
    id:        id,
    vendor:    vendor,
    material:  s(row[3]),
    diameter:  s(row[4]),
    length:    s(row[5]),
    tolerance: s(row[6]),
    thickness: s(row[7]),
    count:     s(row[8]),
    lot:       (idToLot && idToLot[id]) || vendorSheetLot_(row, c), // 在庫マスタから分からなければ会社別シートのロットNo
    millSheet: s(row[c.mill - 1]),                                  // ミルシート番号
    received:  s(row[c.rcpt - 1]).trim() === VENDOR_RECEIVED_,      // ミルシート受領済みか
    chargeNo:  rm.charge,                                           // 備考の先頭にあるチャージNo
    remark:    remark
  };
}

/**
 * ミルシート登録：1行分のミルシート番号（と受領）を保存する。
 * 入力画面側では文字種を制限していないため、保存時に必ずtoHalfWidthAlnum()を通して
 * 英数字を半角に統一する（データ上の表記ゆれを防ぐため、ここが最終的な正規化の場所になる）。
 * @param {Object} data - { id, vendor, millSheet, received }
 *   millSheet が undefined の時は番号に触らない。received が true/false の時だけ受領の列を書く（undefined は触らない）。
 */
function millsheet_updateMillSheet(data) {
  assertSystemUnlocked_(); // システムロック中は止める
  const sheet = getTargetSheet(data.vendor);
  if (!sheet) return { success: false, msg: "対象の会社シートが見つかりません。" };

  const cols = vendorCols_(sheet);
  const ids = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) {
    if (String(ids[i][0]) === String(data.id)) {
      if (data.millSheet !== undefined && data.millSheet !== null) {
        const normalized = toHalfWidthAlnum(String(data.millSheet || "").trim());
        sheet.getRange(i + 1, cols.mill).setNumberFormat('@').setValue(normalized);
      }
      if (data.received === true || data.received === false) {
        ensureRcptColumn_(sheet, cols);
        sheet.getRange(i + 1, cols.rcpt).setNumberFormat('@').setValue(data.received ? VENDOR_RECEIVED_ : "");
      }
      return { success: true, msg: "ミルシートを登録しました。" };
    }
  }
  return { success: false, msg: "対象データが見つかりません。" };
}

/**
 * ミルシート登録：選んだ行の「受領済」をまとめて付ける／外す（番号には触らない）。
 * @param {Array} items - [{ id, vendor }]
 * @param {boolean} received - true＝受領済にする、false＝外す
 */
function millsheet_setReceived(items, received) {
  assertSystemUnlocked_();
  const byVendor = {};
  (items || []).forEach(it => { (byVendor[it.vendor] = byVendor[it.vendor] || []).push(String(it.id)); });
  let n = 0;
  Object.keys(byVendor).forEach(v => {
    const sheet = getTargetSheet(v);
    if (!sheet) return;
    const cols = vendorCols_(sheet);
    ensureRcptColumn_(sheet, cols);
    const ids = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
    const want = new Set(byVendor[v]);
    for (let i = 1; i < ids.length; i++) {
      if (want.has(String(ids[i][0]))) {
        sheet.getRange(i + 1, cols.rcpt).setNumberFormat('@').setValue(received ? VENDOR_RECEIVED_ : "");
        n++;
      }
    }
  });
  return { success: true, msg: n + "件を" + (received ? "「受領済」にしました。" : "受領なしに戻しました。"), count: n };
}

/** 在庫マスタ・持ち出しログのロットNoを押した時：そのロットのミルシート番号・受領を返す（読むだけ） */
function millsheet_getLotInfo(lot) {
  lot = String(lot || "").trim();
  if (!lot) return [];
  let items;
  try {
    items = millsheet_getByLotFast_(lot);
  } catch (e) {
    items = millsheet_getByLot([lot]); // 速い探し方が使えない時だけ、全シートを順に読む従来の方法
  }
  return items.map(it => ({
    vendor: it.vendor, material: it.material, diameter: it.diameter, length: it.length,
    millSheet: it.millSheet, received: it.received, chargeNo: it.chargeNo, lot: it.lot
  }));
}

/**
 * 1つのロットNoだけを、速く探す（読むだけ）。
 * 全部の会社別シートを順に読むと数十秒かかり、ポップアップが「読み込み中」で止まって見えるため、
 * スプレッドシートの検索（TextFinder）で、そのロットNo・受入IDのあるセルだけを見つけてから、該当の行だけ読む。
 */
function millsheet_getByLotFast_(lot) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const vendorSheet = ss.getSheetByName("業者マスタ");
  if (!vendorSheet || vendorSheet.getLastRow() < 2) return [];
  const vendorSet = new Set(vendorSheet.getRange(2, 1, vendorSheet.getLastRow() - 1, 1)
    .getValues().flat().map(v => String(v).trim()).filter(v => v !== ""));

  const idToLot = buildIdToLotMap(ss);
  const targetIds = new Set(Object.keys(idToLot).filter(id => idToLot[id] === lot));

  const cells = []; // [シート名, 行]
  const seen = new Set();
  const addHits = (text) => {
    ss.createTextFinder(text).matchEntireCell(true).findAll().forEach(rg => {
      const sh = rg.getSheet(), name = sh.getName();
      if (!vendorSet.has(name) || rg.getRow() < 3) return;
      const key = name + "\u0001" + rg.getRow();
      if (seen.has(key)) return;
      seen.add(key); cells.push([name, rg.getRow()]);
    });
  };
  addHits(lot);
  targetIds.forEach(id => addHits(id));

  const colsCache = {};
  const results = [];
  cells.forEach(([name, rowNo]) => {
    const sh = ss.getSheetByName(name);
    const cols = colsCache[name] || (colsCache[name] = vendorCols_(sh));
    const w = Math.min(VENDOR_READ_COLS_, sh.getMaxColumns());
    const row = sh.getRange(rowNo, 1, 1, w).getValues()[0];
    while (row.length < VENDOR_READ_COLS_) row.push("");
    const id = String(row[0] || "").trim();
    const vLot = vendorSheetLot_(row, cols);
    if (!targetIds.has(id) && vLot !== lot) return; // 別の列にたまたま同じ文字があっただけの行
    const material = String(row[3] || "").trim();
    if (!material || isMiscCostRow(material)) return;
    results.push(createMillSheetObj(row, name, idToLot, cols));
  });
  return results;
}

/** 受入画面の備考欄の候補：その受入業者の会社別シートにある備考を、新しい順に重複なしで返す */
function getVendorRemarks(vendor) {
  const sheet = getTargetSheet(String(vendor || "").trim());
  if (!sheet || sheet.getLastRow() < 3) return [];
  const vals = sheet.getRange(3, 17, sheet.getLastRow() - 2, 1).getValues().flat();
  const seen = new Set(), out = [];
  for (let i = vals.length - 1; i >= 0; i--) {
    let r = String(vals[i] == null ? "" : vals[i]).trim();
    if (!r) continue;
    r = splitVendorRemark_(r).remark; // 半切・チャージNoの部分は備考の候補から外す
    if (!r || seen.has(r)) continue;
    seen.add(r); out.push(r);
  }
  return out;
}

// 最新単価取得（棚卸し用）
// =========================================================

/**
 * 棚卸し用：指定した期間内に受入登録された材料を、業者をまたいで
 * 材質・径・長さ・公差・厚さが完全一致するものでグループ化し、
 * グループごとに一番新しい入庫日の本単価（L列＝参考本単価）を取得する。
 * 平均ではなく「期間内で一番新しい単価」を採用する。
 *
 * 対象は完了フラグ（S列）="完了"（金額登録済み）の行のみ。諸経費行（isMiscCostRow）は除外。
 * 材質名は材料通称名シートのエイリアスで正規化してからグループ化する
 * （oneTimeCopyVendorMaterialsToStockMasterと同じ表記ゆれ吸収の考え方）。
 *
 * @param {string} startDate - 期間開始日（"yyyy-MM-dd"）
 * @param {string} endDate   - 期間終了日（"yyyy-MM-dd"）
 * @returns {Array} グループごとの最新単価＋個別受入記録（entries）の配列
 */
// 最新単価取得のキャッシュTTL（秒）。全業者シートをフルスキャンする、このアプリで
// 最も重い処理のため、受入・金額登録のたびにキャッシュを消す実装はせず、
// 棚卸し参照用途として多少古くても実害が小さい前提で長めのTTLに設定している。
const LATEST_PRICE_CACHE_TTL_SECONDS = 300;

function getLatestPriceBySpec(startDate, endDate) {
  const cache = CacheService.getScriptCache();
  const cacheKey = "latestPrice_" + startDate + "_" + endDate;
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const result = getLatestPriceBySpecUncached_(startDate, endDate);
  // ★結果のサイズがCacheServiceの1件あたり上限（100KB）を超える場合は
  //   put()が例外を投げるため、超えた時はキャッシュせず結果だけ返す
  try {
    cache.put(cacheKey, JSON.stringify(result), LATEST_PRICE_CACHE_TTL_SECONDS);
  } catch (e) {
    // キャッシュ保存に失敗しても取得自体は成功しているので無視してよい
  }
  return result;
}

function getLatestPriceBySpecUncached_(startDate, endDate) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const vendorSheet = ss.getSheetByName("業者マスタ");
  if (!vendorSheet) return [];

  const vendors = vendorSheet.getRange(2, 1, vendorSheet.getLastRow() - 1, 1)
    .getValues().flat().map(v => String(v).trim()).filter(v => v !== "");

  // 材料通称名：表記ゆれ吸収用のエイリアス表
  const aliasSheet = ss.getSheetByName("材料通称名");
  const aliasMap = {};
  if (aliasSheet) {
    const aliasLastRow = aliasSheet.getLastRow();
    if (aliasLastRow >= 2) {
      aliasSheet.getRange(2, 1, aliasLastRow - 1, 2).getValues().forEach(row => {
        const key = String(row[0] || "").trim();
        const val = String(row[1] || "").trim();
        if (key) aliasMap[key] = val || key;
      });
    }
  }

  const start = startDate ? new Date(startDate).getTime() : null;
  const end   = endDate   ? new Date(endDate).getTime()   : null;

  const groups = {};

  vendors.forEach(vendorName => {
    const sheet = ss.getSheetByName(vendorName);
    if (!sheet) return;
    const lastRow = sheet.getLastRow();
    if (lastRow < 3) return;

    const values = sheet.getRange(3, 1, lastRow - 2, 19).getValues(); // A〜S列
    values.forEach(row => {
      const rawMaterial = String(row[3] || "").trim(); // D列: 材質
      if (!rawMaterial) return;                          // 月計行・空行はスキップ
      if (isMiscCostRow(rawMaterial)) return;             // 諸経費行は対象外
      if (String(row[18]).trim() !== "完了") return;      // S列: 完了フラグ（金額未登録は対象外）

      const cellValue = row[2]; // C列: 入庫日
      let rowTime = 0;
      if (cellValue instanceof Date) {
        rowTime = new Date(Utilities.formatDate(cellValue, "JST", "yyyy-MM-dd")).getTime();
      } else {
        const dStr = String(cellValue || "").substring(0, 10).replace(/\//g, '-');
        rowTime = new Date(dStr).getTime();
      }
      if (start && rowTime < start) return;
      if (end && rowTime > end) return;

      const material  = aliasMap[rawMaterial] || rawMaterial;
      const diameter  = String(row[4] || "").replace("φ", "").trim();
      const length    = String(row[5] || "").trim();
      const tolerance = String(row[6] || "").trim();
      const thickness = String(row[7] || "").trim();
      // L列: 参考本単価。古いデータ等で小数点3桁目以降が残っている場合があるため、
      // その業者に決まっている丸めルール（applyUnitPriceRounding）を表示時にも再適用し、
      // 必ず各社のルール通りの桁数（現状は小数点2桁まで）で揃える。
      const price = applyUnitPriceRounding(Number(row[11]) || 0, vendorName);

      const dateDisp = (cellValue instanceof Date)
        ? Utilities.formatDate(cellValue, "JST", "yyyy/MM/dd")
        : String(cellValue || "").substring(0, 10).replace(/-/g, '/');

      // グループ化キー：マスタの列順（材質→径→長さ→公差→厚さ）に合わせる
      const specKey = [material, diameter, length, displayTolerance_(tolerance), thickness].join("|");

      if (!groups[specKey]) {
        groups[specKey] = {
          material: material, diameter: diameter, length: length, tolerance: displayTolerance_(tolerance), thickness: thickness,
          latestPrice: price, latestDate: dateDisp, latestVendor: vendorName, latestTime: rowTime,
          entries: []
        };
      }
      const g = groups[specKey];
      g.entries.push({
        vendor: vendorName, material: material, diameter: diameter,
        length: length, tolerance: tolerance, thickness: thickness,
        date: dateDisp, price: price
      });

      if (rowTime >= g.latestTime) {
        g.latestTime   = rowTime;
        g.latestPrice  = price;
        g.latestDate   = dateDisp;
        g.latestVendor = vendorName;
      }
    });
  });

  return Object.values(groups)
    .map(g => {
      g.entries.sort((a, b) => (a.date < b.date ? 1 : -1)); // 新しい順
      delete g.latestTime;
      return g;
    })
    .sort((a, b) =>
      a.material.localeCompare(b.material, 'ja', { numeric: true }) ||
      (Number(a.diameter) - Number(b.diameter))
    );
}

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('材料管理システム')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// =========================================================
// システムロック（棚卸しなどで入出庫を止める）
// =========================================================
/**
 * ロックの印は、スプレッドシート全体に付ける「デベロッパー メタデータ」（シートやセルには出ない隠しメモ）に置く。
 *   キー: SYSTEM_LOCK_KEY、値: {"since":"yyyy/MM/dd HH:mm"}。印があればロック中。
 * ★材料管理アプリ（login-gas/Code.js）も同じキーを読んで、使い切り・棚卸しを判断する。キーを変えるときは両方直すこと。
 * ★ロック／解除のパスワードは、このGASのスクリプトプロパティ LOCK_PASSWORD に入れておく（コードには書かない）。
 */
const SYSTEM_LOCK_KEY = "zairyo_system_lock";

function readSystemLock_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const found = ss.createDeveloperMetadataFinder().withKey(SYSTEM_LOCK_KEY).find();
  if (!found.length) return { locked: false, since: "" };
  let since = "";
  try { since = String(JSON.parse(found[0].getValue() || "{}").since || ""); } catch (e) {}
  return { locked: true, since: since };
}

/** 画面用：今ロック中かどうか */
function getSystemLockState() {
  return readSystemLock_();
}

/**
 * 画面用：ロックする（lock=true）／解除する（lock=false）。どちらもパスワードが必要。
 * @returns {{success:boolean, msg?:string, state?:Object}}
 */
function setSystemLock(password, lock) {
  const expected = PropertiesService.getScriptProperties().getProperty("LOCK_PASSWORD");
  if (!expected) {
    return { success: false, msg: "ロック用のパスワードがまだ設定されていません。\nGASの「プロジェクトの設定」→「スクリプト プロパティ」に LOCK_PASSWORD を追加してください。" };
  }
  if (String(password || "") !== expected) return { success: false, msg: "パスワードが違います。" };

  const lk = LockService.getScriptLock();
  if (!lk.tryLock(10000)) return { success: false, msg: "ただいま混み合っています。少し待ってからもう一度お試しください。" };
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const found = ss.createDeveloperMetadataFinder().withKey(SYSTEM_LOCK_KEY).find();
    if (lock) {
      if (!found.length) {
        const since = Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd HH:mm");
        ss.addDeveloperMetadata(SYSTEM_LOCK_KEY, JSON.stringify({ since: since }),
          SpreadsheetApp.DeveloperMetadataVisibility.DOCUMENT);
      }
    } else {
      found.forEach(m => m.remove());
    }
    return { success: true, state: readSystemLock_() };
  } finally {
    lk.releaseLock();
  }
}

/** 在庫マスタなどを書き換える処理の最初に呼ぶ。ロック中なら止める */
function assertSystemUnlocked_() {
  if (readSystemLock_().locked) {
    throw new Error("現在システムロック中です（棚卸しのため、入出庫などの操作を止めています）。");
  }
}

// =========================================================
// 使い切りシートへの退避
// =========================================================

/**
 * 在庫マスタの行を削除する前に、その行（A〜O列）を「使い切り」シートへそのままコピーし、
 * P列に使い切り日、Q列に使い切り処理（どこで処理したか）を書く。誤操作で消したときの保険。
 * ★コピーできなかった場合は例外になるので、呼び出し側は削除まで進まない。
 * ★材料管理アプリ（login-gas/Code.js の archiveStockRowToConsumed_）も同じ処理。列構成を変えたら両方直すこと。
 * @param {Sheet}  stockSheet - 在庫マスタ
 * @param {number} rowNumber  - コピーする行番号（1始まり）
 * @param {string} how        - 使い切り処理（例: "返却画面"）
 */
function archiveStockRowToConsumed_(stockSheet, rowNumber, how) {
  const COPY_COLS = 15; // A〜O（ID〜ミルシート番号）
  const ss = stockSheet.getParent();
  let dest = ss.getSheetByName("使い切り");
  if (!dest) {
    dest = ss.insertSheet("使い切り");
    stockSheet.getRange(1, 1, 1, COPY_COLS).copyTo(dest.getRange(1, 1));
  }
  const head = dest.getRange(1, COPY_COLS + 1, 1, 2);
  const hv = head.getValues()[0];
  if (String(hv[0]).trim() !== "使い切り日" || String(hv[1]).trim() !== "使い切り処理") {
    head.setValues([["使い切り日", "使い切り処理"]]);
  }

  // 書き込む行を確保：appendRow は同時に呼ばれても別の行になるので、目印を書いてからその行を探す
  const token = "__consume_" + Utilities.getUuid();
  dest.appendRow([token]);
  const found = dest.getRange(1, 1, dest.getLastRow(), 1)
    .createTextFinder(token).matchEntireCell(true).findNext();
  if (!found) throw new Error("使い切りシートへのコピーに失敗しました。");
  const destRow = found.getRow();

  try {
    stockSheet.getRange(rowNumber, 1, 1, COPY_COLS).copyTo(dest.getRange(destRow, 1, 1, COPY_COLS));
    dest.getRange(destRow, COPY_COLS + 1, 1, 2)
      .setValues([[Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd HH:mm"), how]]);
    ensureLengthFormat_(dest); // 長さはカンマ付き（2,000）
    if (String(dest.getRange(destRow, 1).getValue()) !== String(stockSheet.getRange(rowNumber, 1).getValue())) {
      throw new Error("使い切りシートへのコピーに失敗しました。");
    }
  } catch (err) {
    dest.getRange(destRow, 1, 1, COPY_COLS + 2).clearContent(); // 目印や書きかけを残さない
    throw err;
  }
}

// ※出庫・返却・使い切り・客先送付・材料整理の処理は Outgoing.gs（出庫中シート方式）にある。

// =========================================================
// allocateExistingStock / allocateBulkStock
// =========================================================

/**
 * 単体手配：フリー在庫1行に手配番号を付与
 */
function allocateExistingStock(params) {
  assertSystemUnlocked_(); // システムロック中は止める
  const { id, allocateCount, jobNum } = params;
  const sheet = getTargetSheet("在庫マスタ");
  if (!sheet) throw new Error("在庫マスタシートが見つかりません。");

  const data     = sheet.getDataRange().getValues();
  const rowIndex = data.findIndex(row => String(row[0]) === String(id));
  if (rowIndex === -1) throw new Error("対象の在庫が見つかりません。");

  const row           = data[rowIndex];
  const isOffcut      = String(row[8]) === "1";        // 端材フラグ
  const currentJobNum = String(row[9] || "").trim();   // 手配番号

  if (currentJobNum !== "") {
    throw new Error("この材料は既に手配済みです。フリー在庫のみ選択可能です。");
  }

  // 端材の場合
  if (isOffcut) {
    sheet.getRange(rowIndex + 1, 10).setValue(jobNum);  // J列: 手配番号
    resolveShortageOnInbound(jobNum, 1);
    return {
      success: true,
      msg: `手配完了（端材）: ${row[1]} φ${String(row[2]).replace("φ","")}\n[${jobNum}] に割り当てました。`
    };
  }

  // 定尺の場合
  const currentStock = Number(row[6]) || 0;  // 在庫数
  const count        = Number(allocateCount);

  if (count < 1 || count > currentStock) {
    throw new Error(`数量が不正です（在庫:${currentStock}本、指定:${count}本）`);
  }

  if (count === currentStock) {
    // ★全量を手配する場合：分割の必要が無いため、新しい行は作らず元の行に直接
    //   手配番号を書き込む。在庫数（G列）は変更しない（現物はまだ倉庫にあり、
    //   出庫操作画面はこの在庫数をそのまま「出庫できる本数」として使うため）。
    sheet.getRange(rowIndex + 1, 10).setValue(jobNum);  // J列: 手配番号

    resolveShortageOnInbound(jobNum, count);

    return {
      success: true,
      msg: `手配完了: ${row[1]} φ${String(row[2]).replace("φ","")}\n${count}本を [${jobNum}] に割り当てました。`
    };
  }

  // 一部だけを手配する場合：元の行は残りの本数だけ減らして残し（フリー在庫のまま）、
  // 手配した本数分を新しいIDの行として追加する
  const remaining = currentStock - count;
  sheet.getRange(rowIndex + 1, 7).setValue(remaining);  // G列: 在庫数（元の行は減らすだけ）

  // ★M列（元ID）：execExtractFromAllocated等の分割行と同じ考え方で、大元のIDを記録する。
  //   元の行が既にM列（元ID）を持っていればそれ（＝さらに大元）を引き継ぎ、
  //   持っていなければ元の行自身のIDを元IDとして記録する。
  //   これが無いと、この分割行からさらに材料抜き出しをした際に元IDの連鎖が切れてしまう。
  const originalIdForAllocate = row[12] || ""; // 受入ID（M列）は引き継ぐだけ。空欄なら空欄のまま（A列は受入元ではないのでコピーしない）
  const newId = "AL" + Math.random().toString(36).substring(2, 11).toUpperCase();
  sheet.appendRow([
    newId,
    row[1],   // B: 材質
    row[2],   // C: 径
    row[3],   // D: 長さ
    row[4],   // E: 公差（統合）
    row[5],   // F: 厚さ
    count,    // G: 手配数量（在庫数）
    row[7],   // H: ロットNo
    "",       // I: 端材フラグ（定尺なので空）
    jobNum,   // J: 手配番号
    "未",     // K: ステータス
    "",       // L: 担当者
    originalIdForAllocate, // M: 元ID
    row[13],  // N: 受入名称（分割元の行からそのまま引き継ぐ）
    row[14]   // O: ミルシート番号（分割元の行からそのまま引き継ぐ）
  ]);
  keepLotText_(sheet, 8, row[7]); // ロットNo（先頭の0が落ちないよう文字のまま）
  ensureLengthFormat_(sheet); // 長さはカンマ付き（2,000）

  resolveShortageOnInbound(jobNum, count);

  return {
    success: true,
    msg: `手配完了: ${row[1]} φ${String(row[2]).replace("φ","")}\n${count}本を [${jobNum}] に割り当てました。`
  };
}

/**
 * 在庫マスタから「手配を外す」：手配番号の付いた定尺の在庫を、手配番号なし（フリー在庫）にする。
 * 余分に手配しただけの材料を戻す使い方なので、お知らせ欄・手配不足シートへの記録は残さない。
 * 一部だけ外す時は、外す本数ぶんを新しい行（フリー在庫）に分け、残りは元の行に手配番号を付けたまま。
 * @param {Object} params - { id, count }  count 省略・在庫数と同じ＝全部を外す
 */
function releaseJobNumFromStock(params) {
  assertSystemUnlocked_(); // システムロック中は止める
  return withWriteLock_(() => {
    const sheet = getTargetSheet("在庫マスタ");
    if (!sheet) throw new Error("在庫マスタシートが見つかりません。");
    const data = sheet.getDataRange().getValues();
    const i = findRowIndexById_(data, params && params.id);
    if (i === -1) throw new Error("対象の在庫が見つかりません（他の人が先に変更した可能性があります）。画面を再読み込みしてください。");
    const row = data[i];
    if (String(row[8]) === "1") throw new Error("端材は手配を外せません。");
    const jobNum = String(row[9] || "").trim();
    if (!jobNum) throw new Error("この在庫には手配番号が付いていません。");
    if (getSuspendedStockIdSet_().has(String(row[0]))) throw new Error("中断保管中の材料は手配を外せません。先に出庫（再開）してください。");
    const current = Number(row[6]) || 0;
    const count = (params.count === undefined || params.count === null || params.count === "") ? current : Math.floor(Number(params.count));
    if (!(count >= 1) || count > current) throw new Error(`本数が不正です（在庫:${current}本、指定:${count}本）`);

    if (count === current) {
      sheet.getRange(i + 1, 10).setValue(""); // J列: 手配番号を空にする（この行がそのままフリー在庫になる）
      return { success: true, msg: `手配番号「${jobNum}」を外しました。${current}本はフリー在庫になりました。` };
    }
    // 一部だけ：元の行は本数を減らし、外す本数ぶんをフリー在庫の新しい行にする
    sheet.getRange(i + 1, 7).setValue(current - count);
    sheet.appendRow([
      generateRandomID(),
      row[1], row[2], row[3], row[4], row[5],
      count,
      row[7],   // H: ロットNo
      "",       // I: 端材フラグ（定尺）
      "",       // J: 手配番号なし
      "未", "",
      row[12] || "", // M: 元ID（受入ID）は引き継ぐだけ
      row[13], row[14]
    ]);
    keepLotText_(sheet, 8, row[7]); // ロットNo（先頭の0が落ちないよう文字のまま）
    ensureLengthFormat_(sheet);     // 長さはカンマ付き（2,000）
    return { success: true, msg: `手配番号「${jobNum}」のうち${count}本を外しました（フリー在庫）。残り${current - count}本は「${jobNum}」のままです。` };
  });
}

/**
 * 一括手配：複数行（定尺・端材混在可）に同一手配番号を付与
 */
function allocateBulkStock(params) {
  assertSystemUnlocked_(); // システムロック中は止める
  const { items, jobNum } = params;
  const sheet = getTargetSheet("在庫マスタ");
  if (!sheet) throw new Error("在庫マスタシートが見つかりません。");

  const messages = [];

  items.forEach(item => {
    const data     = sheet.getDataRange().getValues();
    const rowIndex = data.findIndex(r => String(r[0]) === String(item.id));
    if (rowIndex === -1) { messages.push(`ID:${item.id} が見つかりません`); return; }

    const row      = data[rowIndex];
    const isOffcut = String(row[8]) === "1";  // 端材フラグ
    const mat      = row[1];
    const dia      = String(row[2]).replace("φ", "");

    // 端材
    if (isOffcut) {
      sheet.getRange(rowIndex + 1, 10).setValue(jobNum);  // J列: 手配番号
      resolveShortageOnInbound(jobNum, 1);
      messages.push(`端材 ${mat} φ${dia} → [${jobNum}]`);
      return;
    }

    // 定尺
    const currentStock = Number(row[6]) || 0;  // 在庫数
    const count        = Number(item.allocateCount);

    if (count < 1 || count > currentStock) {
      messages.push(`${mat} φ${dia}: 数量エラー（在庫${currentStock}本、指定${count}本）`);
      return;
    }

    if (count === currentStock) {
      // ★全量を手配する場合：分割の必要が無いため、新しい行は作らず元の行に直接
      //   手配番号を書き込む。在庫数（G列）は変更しない（単体手配=allocateExistingStockと同じ理由）。
      sheet.getRange(rowIndex + 1, 10).setValue(jobNum);  // J列: 手配番号
      resolveShortageOnInbound(jobNum, count);
      messages.push(`定尺 ${mat} φ${dia} ${count}本 → [${jobNum}]`);
      return;
    }

    // 一部だけを手配する場合：元の行は残りの本数だけ減らして残し、手配した本数分を
    // 新しいIDの行として追加する
    const remaining = currentStock - count;
    sheet.getRange(rowIndex + 1, 7).setValue(remaining);  // G列: 在庫数（元の行は減らすだけ）

    // 新列順: ID,材質,径,長さ,公差,厚さ,在庫数(手配数量),ロットNo,端材フラグ,手配番号,ステータス,担当者,元ID
    // ★M列（元ID）：allocateExistingStockと同じ理由で大元のIDを記録する（Main.gs該当箇所参照）
    const originalIdForBulk = row[12] || ""; // 受入ID（M列）は引き継ぐだけ。空欄なら空欄のまま（A列は受入元ではないのでコピーしない）
    const newId = "AL" + Math.random().toString(36).substring(2, 11).toUpperCase();
    sheet.appendRow([
      newId, row[1], row[2], row[3], row[4], row[5],
      count, row[7], "", jobNum, "未", "", originalIdForBulk,
      row[13], row[14] // N: 受入名称, O: ミルシート番号（分割元の行からそのまま引き継ぐ）
    ]);
    keepLotText_(sheet, 8, row[7]); // ロットNo（先頭の0が落ちないよう文字のまま）
    ensureLengthFormat_(sheet); // 長さはカンマ付き（2,000）
    resolveShortageOnInbound(jobNum, count);
    messages.push(`定尺 ${mat} φ${dia} ${count}本 → [${jobNum}]`);
  });

  return { success: true, msg: "一括手配完了:\n" + messages.join("\n") };
}

// 手配不足管理（材料抜き出し・不足の自動充当・共通お知らせ欄）
// =========================================================

const SHORTAGE_SHEET_NAME = "手配不足";
// 列構成: A=ID, B=手配番号, C=材質, D=径, E=長さ, F=公差, G=厚さ, H=不足本数, I=発生日, J=種別
// 種別："不足"＝材料抜き出しで一部を抜いた後も同じ手配番号が在庫に残っているケース
//       "解除"＝材料抜き出しで手配番号ごと在庫から外した（在庫はフリー化した）ケース

/**
 * 「手配不足」シートを取得する。存在しなければヘッダー付きで新規作成する。
 */
function getOrCreateShortageSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHORTAGE_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHORTAGE_SHEET_NAME);
    sheet.getRange(1, 1, 1, 10).setValues([[
      "ID", "手配番号", "材質", "径", "長さ", "公差", "厚さ", "不足本数", "発生日", "種別"
    ]]);
  }
  return sheet;
}

/**
 * 共通お知らせ欄用：現在未解消（不足本数が1以上）の行を全件取得する。
 * どのタブを開いていても表示する想定のため、業者は問わず全件返す。
 */
function getOpenShortages() {
  const sheet = getOrCreateShortageSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  return sheet.getRange(2, 1, lastRow - 1, 10).getValues()
    .filter(row => String(row[0] || "").trim() !== "" && (Number(row[7]) || 0) > 0)
    .map(row => ({
      id: String(row[0]), jobNum: String(row[1]), material: String(row[2]),
      diameter: String(row[3]), length: String(row[4]), tolerance: String(row[5]),
      thickness: String(row[6]), shortCount: Number(row[7]) || 0, occurredDate: String(row[8]),
      kind: String(row[9] || "不足")
    }));
}

/**
 * 共通お知らせ欄：手配番号クリックからの受入画面自動入力用。
 * 手配番号・材質（在庫マスタB列＝通称名）・径から在庫マスタの該当行を特定し、
 * そのID（端材化等でM列に元IDがあればそちら）を使って、指定した業者の会社別シートを検索する。
 * 材質は会社別シートのD列（受入時の元の材質名）を返す。
 * 径は「材質から辿った候補」ではなく、会社別シートの同じ行のE列（径）が、今回特定した径と
 * 実際に一致している場合にのみ、確定値として一緒に返す（一致しなければ径は自動入力しない）。
 * 該当行が見つからない、または指定業者のシートにそのIDが無ければ材質・径ともに空文字を返す
 * （＝その業者では自動入力できないので、受入画面側で材質欄・径欄は空のままにする）。
 *
 * @param {string} jobNum
 * @param {string} vendorName - 受入画面で選択中の業者名
 * @param {string} material   - 在庫マスタB列の材質名（通称名）
 * @param {string} diameter   - φ有無いずれでも可
 * @returns {{material: string, diameter: string}} 見つからなければ両方空文字
 */
function getReceivedMaterialNameForJob(jobNum, vendorName, material, diameter) {
  const stockSheet = getTargetSheet("在庫マスタ");
  if (!stockSheet) return { material: "", diameter: "" };

  const cleanDia = String(diameter || "").replace("φ", "").trim();
  const data = stockSheet.getDataRange().getValues();
  const row = data.slice(1).find(r =>
    String(r[9] || "").trim() === String(jobNum).trim() &&
    String(r[1] || "").trim() === String(material).trim() &&
    String(r[2] || "").replace("φ", "").trim() === cleanDia
  );
  if (!row) return { material: "", diameter: "" };

  const sourceId = String(row[12] || row[0] || "").trim(); // M列: 受入ID（無ければ自身のID＝古い仕様の行）
  const lotNo    = String(row[7] || "").trim();             // H列: ロットNo（受入IDで見つからない時に使う）

  const vendorSheet = getTargetSheet(vendorName);
  if (!vendorSheet) return { material: "", diameter: "" };
  const lastRow = vendorSheet.getLastRow();
  if (lastRow < 3) return { material: "", diameter: "" };

  const vCols = vendorCols_(vendorSheet);
  const values = readVendorRows_(vendorSheet); // A〜U列
  const match = values.find(v => sourceId && String(v[0] || "").trim() === sourceId)
             || values.find(v => lotNo && vendorSheetLot_(v, vCols) === lotNo); // 受入IDで無ければロットNoで
  if (!match) return { material: "", diameter: "" };

  const foundMaterial = String(match[3] || "").trim();       // D列: 材質
  const foundDiameter = String(match[4] || "").replace("φ", "").trim(); // E列: 径
  // 会社別シート側の径が、今回特定した径と実際に一致する場合のみ径を返す
  const diameterConfirmed = (foundDiameter === cleanDia) ? cleanDia : "";

  return { material: foundMaterial, diameter: diameterConfirmed };
}

/**
 * 材料抜き出し：在庫マスタの「手配済み」行から一部の本数を、新しい手配番号に付け替える。
 * 仕組みはallocateExistingStock（フリー在庫への手配付与）と同じ：
 *   - 元の行（現在の手配番号）は本数を減らすだけで、行自体はそのまま残す
 *   - 抜き出した本数分は、新しい手配番号を持つ別の行として新規追加する
 * 通常の出庫（execCheckOut）とは異なり、持ち出しログには記録しない
 *   （現物が倉庫から出て行くわけではなく、手配の割り当て先が変わるだけのため）。
 * 元の手配番号側は、抜き出した本数分が「不足」扱いになるため「手配不足」シートに記録し、
 * 共通お知らせ欄で表示する。
 *
 * @param {Object} params - { id, extractCount, newJobNum }
 */
function execExtractFromAllocated(params) {
  assertSystemUnlocked_(); // システムロック中は止める
  const id                = params.id;
  const extractCount      = Number(params.extractCount);
  const newJobNum         = String(params.newJobNum || "").trim();
  const clearOriginalJobNum = !!params.clearOriginalJobNum;

  const sheet = getTargetSheet("在庫マスタ");
  if (!sheet) throw new Error("在庫マスタシートが見つかりません。");
  if (!newJobNum) throw new Error("新しい手配番号を入力してください。");

  const data     = sheet.getDataRange().getValues();
  const rowIndex = data.findIndex(row => String(row[0]) === String(id));
  if (rowIndex === -1) throw new Error("対象の在庫が見つかりません。");

  const row      = data[rowIndex];
  const isOffcut = String(row[8]) === "1";  // I列: 端材フラグ
  if (isOffcut) throw new Error("端材は材料抜き出しの対象外です。");

  const currentStock = Number(row[6]) || 0;           // G列: 在庫数
  const currentJobNum = String(row[9] || "").trim();  // J列: 手配番号
  if (!currentJobNum) throw new Error("手配番号が付与されていない在庫です。");
  if (!(extractCount > 0) || extractCount > currentStock) {
    throw new Error(`数量が不正です（在庫:${currentStock}本、指定:${extractCount}本）`);
  }

  const remaining = currentStock - extractCount;
  const now = Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd");
  const shortageSheet = getOrCreateShortageSheet();

  if (remaining === 0) {
    // ★全量を抜き出す場合：新しい行を作る必要が無いため、元の行の手配番号を
    //   新しい手配番号に直接書き換える（在庫数は変更しない＝現物は減っていない）。
    //   元の手配番号は完全に在庫から外れるため、不足の種別は常に「解除」。
    sheet.getRange(rowIndex + 1, 10).setValue(newJobNum); // J列: 手配番号を新しい番号に書き換え

    shortageSheet.appendRow([
      generateRandomID(), currentJobNum, row[1], String(row[2]).replace("φ", ""),
      row[3], row[4], row[5], currentStock, now, "解除"
    ]);
    ensureLengthFormat_(shortageSheet); // 長さはカンマ付き（2,000）

    const msg = `手配番号${currentJobNum}の${currentStock}本をすべて手配番号[${newJobNum}]に付け替えました。手配番号${currentJobNum}は在庫から外れました。再手配してください。`;
    return { success: true, msg };
  }

  // 一部だけを抜き出す場合：元の行は残りの本数だけ減らして残し、抜き出した本数分を
  // 新しい手配番号を持つ別行として追加する
  sheet.getRange(rowIndex + 1, 7).setValue(remaining); // G列: 在庫数
  if (clearOriginalJobNum) {
    sheet.getRange(rowIndex + 1, 10).setValue(""); // J列: 手配番号を外してフリー在庫化
  }

  // 抜き出した本数分を、新しい手配番号を持つ別行として追加（allocateExistingStockと同じ列構成）
  const newId = "AL" + Math.random().toString(36).substring(2, 11).toUpperCase();
  // ★M列（元ID）：寸法出し返却の端材行作成（execDimensionReturn）と同じ考え方で、
  //   分割元の行のIDを残しておく。抜き出し元の行自体が過去の分割で出来た行だった場合は
  //   そのM列（row[12]）を、無ければ抜き出し元行自身のID（row[0]）をたどって引き継ぐ。
  const originalId = row[12] || ""; // 受入ID（M列）は引き継ぐだけ。空欄なら空欄のまま（A列は受入元ではないのでコピーしない）
  sheet.appendRow([
    newId,
    row[1],        // B: 材質
    row[2],        // C: 径
    row[3],        // D: 長さ
    row[4],        // E: 公差（統合）
    row[5],        // F: 厚さ
    extractCount,  // G: 抜き出した本数
    row[7],        // H: ロットNo
    "",            // I: 端材フラグ（定尺なので空）
    newJobNum,     // J: 新しい手配番号
    "未",          // K: ステータス
    "",            // L: 担当者
    originalId,    // M: 元ID
    row[13],       // N: 受入名称（分割元の行からそのまま引き継ぐ）
    row[14]        // O: ミルシート番号（分割元の行からそのまま引き継ぐ）
  ]);
  ensureLengthFormat_(sheet); // 長さはカンマ付き（2,000）

  // 手配不足シートに記録を追加（元の手配番号側の不足として）
  // clearOriginalJobNumがtrueの場合は、元の手配番号を在庫から完全に外すため、
  // 元の割当本数(currentStock)全部が再手配の対象になる（抜き出した本数だけではない）
  const shortCount = clearOriginalJobNum ? currentStock : extractCount;
  const kind        = clearOriginalJobNum ? "解除" : "不足";
  shortageSheet.appendRow([
    generateRandomID(), currentJobNum, row[1], String(row[2]).replace("φ", ""),
    row[3], row[4], row[5], shortCount, now, kind
  ]);
  ensureLengthFormat_(shortageSheet); // 長さはカンマ付き（2,000）

  const msg = clearOriginalJobNum
    ? `手配番号${currentJobNum}から${extractCount}本を抜き出し、手配番号[${newJobNum}]に割り当てました。残り${remaining}本はフリー在庫になり、手配番号${currentJobNum}は在庫から外れました。再手配してください。`
    : `手配番号${currentJobNum}から${extractCount}本を抜き出し、手配番号[${newJobNum}]に割り当てました。残り${remaining}本は引き続き手配番号${currentJobNum}のままです。`;

  return { success: true, msg };
}

/**
 * 受入登録時に呼び出す：入荷した手配番号に一致する未解消の不足があれば、
 * 実際に手配番号側へ残った本数（allocatedCount）分だけ不足本数を減らす。
 * 照合は手配番号のみで行う（受入登録は手配番号が必須のため、材質等まで
 * 一致させなくても手配番号だけで確実に対応する不足を特定できる。
 * 材質・径・長さ等まで厳密一致させていた旧実装は、シート側の数値自動変換等で
 * 一致判定に失敗するケースがあったため廃止した）。
 * 同じ手配番号に複数の不足行がある場合は、古い記録から順に本数を充当していく。
 * 0以下になった行は削除する（自動解消）。不足本数をマイナスにはしない
 * （必要以上に届いた分は通常のフリー在庫としてそのまま残る）。
 *
 * @param {string} jobNum
 * @param {number} allocatedCount - 今回の受入で、手配番号側に残った（充当できる）本数
 */
function resolveShortageOnInbound(jobNum, allocatedCount) {
  if (!jobNum || !(allocatedCount > 0)) return;

  const sheet = getOrCreateShortageSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const values = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  let remaining = allocatedCount;
  const rowsToDelete = [];

  for (let i = 0; i < values.length && remaining > 0; i++) {
    const row = values[i];
    if (String(row[1]).trim() !== String(jobNum).trim()) continue;

    const shortCount = Number(row[7]) || 0;
    if (shortCount <= 0) continue;

    const applied  = Math.min(shortCount, remaining);
    const newShort = shortCount - applied;
    remaining -= applied;

    const sheetRow = i + 2; // ヘッダー分+1
    if (newShort <= 0) {
      rowsToDelete.push(sheetRow);
    } else {
      sheet.getRange(sheetRow, 8).setValue(newShort);
    }
  }

  // 行番号がズレるため、削除は大きい行番号から先に行う
  rowsToDelete.sort((a, b) => b - a).forEach(r => sheet.deleteRow(r));
}

/**
 * 直前に appendRow した行（最終行）のロットNo列を、文字のまま書き直す。
 * ロットNoは「年2桁＋連番4桁」（例：260001）。数字だけの文字列は appendRow だと数値になるため、文字のまま書き直す。
 */
function keepLotText_(sheet, col, lot) {
  const v = String(lot == null ? "" : lot);
  if (!v) return;
  sheet.getRange(sheet.getLastRow(), col).setNumberFormat('@').setValue(v);
}
