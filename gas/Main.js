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
  // A列にIDが入力されている行のみを抽出する（空行・ゴミ行を除外するため）
  return data
    .filter(row => String(row[0] || "").trim() !== "")
    .map(row => createObj(row));
}

function getMaterialList() { return loadMasterList(); }

/**
 * 持ち出しログ取得
 *
 * 【修正履歴】
 *   - 今回修正：金額登録(price_getPendingByVendor)と同様に、
 *               startDate/endDateを指定すると出庫日（L列）で期間絞り込みできるよう変更。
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

    const filtered = (start && end) ? values.filter(row => {
      const cellValue = row[11]; // L列：出庫日時
      let rowTime = 0;
      if (cellValue instanceof Date) {
        rowTime = new Date(Utilities.formatDate(cellValue, "JST", "yyyy-MM-dd")).getTime();
      } else {
        const dStr = String(cellValue || "").substring(0, 10).replace(/\//g, '-');
        rowTime = new Date(dStr).getTime();
      }
      return rowTime >= start && rowTime <= end;
    }) : values;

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
 * 公差文字列のパース:
 *   "0-0.04"   → toleranceMin="0",   toleranceMax="-0.04"
 *   "-0.03-0.05" → toleranceMin="-0.03", toleranceMax="-0.05"
 *   ルール: 末尾の "-数値" を MAX、残りを MIN とする
 */
function parseTolerance(tolStr) {
  const s = String(tolStr || "").trim();
  if (!s) return { min: "", max: "" };

  // 末尾の "-数値" を切り出す（負の数値も含む）
  const match = s.match(/^(.*?)(-[\d.]+)$/);
  if (!match) return { min: s, max: "" };

  return { min: match[1], max: match[2] };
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
    return { jobNumbers: jobNumbers, names: nameList };
  } catch (e) { return { jobNumbers: [], names: [] }; }
}

function getStockByJob(selectedJob) {
  const data = getTargetSheet("在庫マスタ").getDataRange().getValues();
  data.shift();
  // ステータス row[10]="未"（出庫可能な行）
  const activeRows = data.filter(row => String(row[10]) === "未");
  // 手配番号 row[9] が指定手配番号と一致する行
  const allocated = activeRows
    .filter(row => String(row[9]) === String(selectedJob))
    .map(row => createObj(row));

  // スペックキー: 材質row[1], 径row[2], 公差row[4]（統合）
  const targetSpecs = allocated.map(item => ({
    mat: item.material,
    dia: item.diameter,
    tol: item.tolerance
  }));

  const free = activeRows.filter(row => {
    if (String(row[9]) !== "") return false;  // 手配番号が空（フリー在庫）のみ対象
    return targetSpecs.some(spec =>
      String(row[1]) === spec.mat &&
      String(row[2]).replace("φ", "") === spec.dia &&
      String(row[4]) === spec.tol            // 公差を1列で比較（row[4]）
    );
  }).map(row => createObj(row));

  return { allocated: allocated, free: free };
}

/**
 * 在庫マスタ列位置（長さ・公差入替、厚さ列追加後）:
 *   [0]ID [1]材質 [2]径 [3]長さ [4]公差 [5]厚さ [6]在庫数
 *   [7]ロットNo [8]端材フラグ [9]手配番号 [10]ステータス [11]最終出庫者
 * 持ち出しログの列構成自体は変更していない（A=ID,B=材質,C=径,D=公差,E=長さ,F=本数,
 * G=ロットNo,H=端材フラグ,I=手配番号,J=名前,K=出庫日時,L=返却日時,M=区分）ため、
 * appendRowの並び順は変えず、在庫マスタ側の読み取りindexだけを新列に合わせている。
 */
function execCheckOut(id, userName, outCount, jobNumber, batchId) {
  const sheet = getTargetSheet("在庫マスタ");
  const data  = sheet.getDataRange().getValues();
  const now   = new Date();
  const formattedDate = Utilities.formatDate(now, "JST", "yyyy/MM/dd");

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      const isOffcut = String(data[i][8]) === "1";  // 端材フラグ

      if (!isOffcut) {
        const newCount = Math.max(0, (Number(data[i][6]) || 0) - Number(outCount));
        sheet.getRange(i + 1, 7).setValue(newCount);  // G列: 在庫数
      } else {
        sheet.getRange(i + 1, 7).setValue("");         // G列: 在庫数
      }

      sheet.getRange(i + 1, 11).setValue("済");        // K列: ステータス
      sheet.getRange(i + 1, 10).setValue(             // J列: 手配番号
        String(data[i][9] || "") || jobNumber
      );
      sheet.getRange(i + 1, 12).setValue(userName);   // L列: 最終出庫者

      // 持ち出しログ：新列順 A=ID,B=材質,C=径,D=長さ,E=公差,F=厚さ,G=本数,H=ロットNo,
      //                     I=端材フラグ,J=手配番号,K=名前,L=出庫日時,M=返却日時,N=区分,O=出庫バッチID
      // ★O列（出庫バッチID）：同じ出庫操作でまとめてチェックした行を、持ち出しログタブで
      //   同一グループとして表示するための識別子（js_out.htmlのrunCheckOut()で1回の操作ごとに発行）
      getTargetSheet("持ち出しログ").appendRow([
        data[i][0],                                   // A: ID
        data[i][1],                                   // B: 材質
        String(data[i][2]).replace("φ", ""),          // C: 径
        data[i][3],                                   // D: 長さ
        data[i][4],                                   // E: 公差（統合）
        data[i][5],                                   // F: 厚さ
        isOffcut ? "" : outCount,                     // G: 本数
        data[i][7],                                   // H: ロットNo
        data[i][8],                                   // I: 端材フラグ
        (String(data[i][9] || "") || jobNumber),      // J: 手配番号
        userName,                                     // K: 名前
        formattedDate,                                // L: 出庫日時
        "",                                           // M: 返却日時
        "",                                           // N: 区分
        batchId || ""                                 // O: 出庫バッチID
      ]);
      return "完了";
    }
  }
}

/**
 * 返却画面の手配番号一覧（ステータス=済）をキャッシュ付きで取得する。
 * TTL・再読み込みボタンの考え方は getInitialData() と同じ（CHECKOUT_RETURN_CACHE_TTL_SECONDS参照）。
 */
function getReturnInitialData() {
  const cache = CacheService.getScriptCache();
  const cacheKey = "returnInitialData";
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const result = getReturnInitialDataUncached_();
  cache.put(cacheKey, JSON.stringify(result), CHECKOUT_RETURN_CACHE_TTL_SECONDS);
  return result;
}

/**
 * 返却画面「再読み込み」ボタン用：キャッシュを無視して強制的に最新データを取得する。
 */
function refreshReturnInitialData() {
  CacheService.getScriptCache().remove("returnInitialData");
  return getReturnInitialData();
}

function getReturnInitialDataUncached_() {
  const data = getTargetSheet("在庫マスタ").getDataRange().getValues();
  data.shift();
  // ステータス row[10]="済" かつ 手配番号 row[9]!="" の行から手配番号一覧を作成
  const completedJobs = [...new Set(
    data.filter(row => String(row[10]) === "済" && String(row[9]) !== "")
        .map(row => String(row[9]))
  )].sort();
  return { jobNumbers: completedJobs };
}

/**
 * 返却画面用：現在出庫中（未返却）の担当者名一覧を取得
 *
 * 持ち出しログの列構成（在庫マスタに合わせ径→長さ→公差→厚さの並び、厚さ列を新設）:
 *   col[0]=ID, col[1]=材質, col[2]=径, col[3]=長さ, col[4]=公差, col[5]=厚さ,
 *   col[6]=本数, col[7]=ロットNo, col[8]=端材フラグ,
 *   col[9]=手配番号, col[10]=担当者, col[11]=出庫日時, col[12]=返却日時, col[13]=区分
 *
 * 返却日時（col[12]）が空 → 未返却 → 担当者名を収集対象とする
 */
/**
 * 返却画面の担当者名一覧をキャッシュ付きで取得する。
 * TTL・再読み込みボタンの考え方は getInitialData() と同じ（CHECKOUT_RETURN_CACHE_TTL_SECONDS参照）。
 */
function getReturnNameList() {
  const cache = CacheService.getScriptCache();
  const cacheKey = "returnNameList";
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const result = getReturnNameListUncached_();
  cache.put(cacheKey, JSON.stringify(result), CHECKOUT_RETURN_CACHE_TTL_SECONDS);
  return result;
}

/**
 * 返却画面「再読み込み」ボタン用：キャッシュを無視して強制的に最新データを取得する。
 */
function refreshReturnNameList() {
  CacheService.getScriptCache().remove("returnNameList");
  return getReturnNameList();
}

function getReturnNameListUncached_() {
  const logSheet = getTargetSheet("持ち出しログ");
  if (!logSheet) return { names: [] };

  const logData = logSheet.getDataRange().getValues();
  if (logData.length <= 1) return { names: [] };
  logData.shift(); // ヘッダー行を除去

  const names = [...new Set(
    logData
      .filter(row =>
        String(row[12] || "") === "" &&  // 返却日時が空（未返却）
        String(row[10] || "") !== ""     // 担当者名が存在する
      )
      .map(row => String(row[10]))
  )].sort();

  return { names };
}

/**
 * 返却画面用：担当者名で出庫中の材料を取得
 *
 * getCompletedStockByJob() の名前版。
 * 持ち出しログから指定担当者の未返却ログを抽出し、
 * 在庫マスタと突合してオブジェクト配列を返す。
 *
 * ※ obj.jobNum に手配番号をセットすることで、
 *    返却カード上に手配番号を表示できる。
 *
 * @param {string} userName - 検索する担当者名
 * @returns {Array} createObj() ベースのオブジェクト配列
 */
function getCompletedStockByName(userName) {
  const masterSheet = getTargetSheet("在庫マスタ");
  const logSheet    = getTargetSheet("持ち出しログ");

  const masterData = masterSheet.getDataRange().getValues();
  const logData    = logSheet.getDataRange().getValues();

  masterData.shift();
  logData.shift();

  // 返却済みID（返却日時が記録されている行のID）
  // appendRow で追加される返却行を元に除外Setを作成する
  const returnedIds = new Set(
    logData
      .filter(row => String(row[12] || "").trim() !== "")
      .map(row => String(row[0]))
  );

  // 指定担当者の未返却ログのみ抽出
  // col[10]=担当者, col[12]=返却日時（空=未返却）かつ returnedIds に含まれないID
  const referenceLogs = logData.filter(l =>
    String(l[10])       === String(userName) &&
    String(l[12] || "") === "" &&
    !returnedIds.has(String(l[0]))
  );
  if (referenceLogs.length === 0) return [];

  return referenceLogs.map(log => {
    const id        = String(log[0]);
    const masterRow = masterData.find(m => String(m[0]) === id);
    if (!masterRow) return null;

    const obj    = createObj(masterRow);
    obj.count    = Number(log[6]) || 0;   // ログの本数（出庫時の数量）
    obj.userName = String(log[10] || ""); // 担当者名
    obj.jobNum   = String(log[9] || "");  // 手配番号（カード表示用）
    return obj;
  }).filter(item => item !== null);
}

/**
 * 担当者名で現在出庫中の手配番号一覧を取得（出庫画面の情報表示用）
 * 持ち出しログのIDを突き合わせ、返却済みを除外して手配番号を返す
 *   col[0]=ID, col[9]=手配番号, col[10]=担当者, col[11]=出庫日, col[12]=返却日
 */
function getCheckedOutJobsByName(name) {
  const logSheet = getTargetSheet("持ち出しログ");
  if (!logSheet) return [];
  const logData = logSheet.getDataRange().getValues();
  logData.shift();

  // 返却済みID（返却日時が記録されている行のID）
  const returnedIds = new Set(
    logData
      .filter(row => String(row[12] || "").trim() !== "")
      .map(row => String(row[0]))
  );

  // 担当者一致・出庫日あり・返却日なし の出庫行から、未返却のものだけ抽出
  const jobs = [...new Set(
    logData
      .filter(row =>
        String(row[10]) === name &&
        String(row[11] || "").trim() !== "" &&
        String(row[12] || "").trim() === "" &&
        !returnedIds.has(String(row[0]))
      )
      .map(row => String(row[9] || "").trim())
      .filter(j => j !== "")
  )];

  return jobs;
}

/**
 * 返却対象データ取得
 */
function getCompletedStockByJob(jobNum) {
  const masterSheet = getTargetSheet("在庫マスタ");
  const logSheet    = getTargetSheet("持ち出しログ");

  const masterData = masterSheet.getDataRange().getValues();
  const logData    = logSheet.getDataRange().getValues();

  masterData.shift();
  logData.shift();

  // 返却済みID（返却日時が記録されている行のID）
  const returnedIds = new Set(
    logData
      .filter(row => String(row[12] || "").trim() !== "")
      .map(row => String(row[0]))
  );

  // 持ち出しログ: col[9]=手配番号, col[12]=返却日時
  const referenceLogs = logData.filter(l =>
    String(l[9]) === String(jobNum) &&
    String(l[12] || "") === "" &&
    !returnedIds.has(String(l[0]))
  );
  if (referenceLogs.length === 0) return [];

  return referenceLogs.map(log => {
    const id        = String(log[0]);
    const masterRow = masterData.find(m => String(m[0]) === id);
    if (!masterRow) return null;

    const obj   = createObj(masterRow);
    obj.count   = Number(log[6]) || 0;    // 本数
    obj.userName = String(log[10] || ""); // 担当者
    return obj;
  }).filter(item => item !== null);
}

/**
 * 返却実行
 */
function execReturnToStock(items, jobNumber, category, batchId) {
  category = category || "";
  const sheet    = getTargetSheet("在庫マスタ");
  const logSheet = getTargetSheet("持ち出しログ");
  const now      = new Date();
  const formattedNow = Utilities.formatDate(now, "JST", "yyyy/MM/dd");

  const grouped = {};
  items.forEach(item => {
    if (!grouped[item.id]) grouped[item.id] = [];
    grouped[item.id].push(item);
  });

  Object.keys(grouped).forEach(id => {
    const group        = grouped[id];
    const offcutItem   = group.find(i => i.isReturnOffcut === true);
    const standardItem = group.find(i => i.isReturnOffcut === false);

    const data = sheet.getDataRange().getValues();
    let targetRowIndex = -1;
    let targetRow      = null;

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        targetRowIndex = i;
        targetRow      = data[i];
        break;
      }
    }
    if (targetRowIndex === -1 || !targetRow) return;

    // 在庫マスタ列インデックス（長さ・公差入替、厚さ列追加後）:
    //   [3]=長さ(D), [4]=公差(E), [5]=厚さ(F), [6]=在庫数(G),
    //   [7]=ロットNo(H), [8]=端材(I), [9]=手配番号(J), [10]=ステータス(K), [11]=担当者(L)
    // 持ち出しログ新列順: A=ID,B=材質,C=径,D=長さ,E=公差,F=厚さ,G=本数,H=ロットNo,
    //                     I=端材フラグ,J=手配番号,K=名前,L=出庫日時,M=返却日時,N=区分

    // --- ケース1：定尺のみ ---
    if (standardItem && !offcutItem) {
      const currentCount = Number(targetRow[6]) || 0;  // 在庫数
      sheet.getRange(targetRowIndex + 1, 7).setValue(currentCount + Number(standardItem.returnCount)); // G: 在庫数
      sheet.getRange(targetRowIndex + 1, 9).setValue("");   // I: 端材フラグクリア
      sheet.getRange(targetRowIndex + 1, 10).setValue("");  // J: 手配番号クリア
      sheet.getRange(targetRowIndex + 1, 11).setValue("未"); // K: ステータス

      logSheet.appendRow([
        targetRow[0], targetRow[1], String(targetRow[2]).replace("φ", ""),
        targetRow[3],                          // D: 長さ
        targetRow[4],                          // E: 公差（統合）
        targetRow[5],                          // F: 厚さ
        standardItem.returnCount,             // G: 本数
        targetRow[7],                          // H: ロットNo
        "",                                    // I: 端材フラグ
        group[0].jobNum || jobNumber,          // J: 手配番号
        targetRow[11] || "不明",               // K: 名前
        "",                                    // L: 出庫日時
        formattedNow,                          // M: 返却日時
        category,                              // N: 区分
        batchId || ""                          // O: 返却バッチID
      ]);

    // --- ケース2：端材のみ ---
    } else if (offcutItem && !standardItem) {
      sheet.getRange(targetRowIndex + 1, 4).setValue(Number(offcutItem.returnLength)); // D: 長さ
      sheet.getRange(targetRowIndex + 1, 7).setValue("");   // G: 在庫数
      sheet.getRange(targetRowIndex + 1, 9).setValue("1");  // I: 端材フラグ
      sheet.getRange(targetRowIndex + 1, 10).setValue("");  // J: 手配番号
      sheet.getRange(targetRowIndex + 1, 11).setValue("未"); // K: ステータス

      logSheet.appendRow([
        targetRow[0], targetRow[1], String(targetRow[2]).replace("φ", ""),
        offcutItem.returnLength,               // D: 長さ
        targetRow[4],                          // E: 公差（統合）
        targetRow[5],                          // F: 厚さ
        "",                                    // G: 本数（端材は空）
        targetRow[7],                          // H: ロットNo
        "1",                                   // I: 端材フラグ
        group[0].jobNum || jobNumber,          // J: 手配番号
        targetRow[11] || "不明",               // K: 名前
        "",                                    // L: 出庫日時
        formattedNow,                          // M: 返却日時
        category,                              // N: 区分
        batchId || ""                          // O: 返却バッチID
      ]);

    // --- ケース3：定尺＋端材 ---
    } else if (standardItem && offcutItem) {
      const currentCount = Number(targetRow[6]) || 0;  // 在庫数
      sheet.getRange(targetRowIndex + 1, 7).setValue(currentCount + Number(standardItem.returnCount)); // G: 在庫数
      sheet.getRange(targetRowIndex + 1, 9).setValue("");   // I: 端材フラグ
      sheet.getRange(targetRowIndex + 1, 10).setValue("");  // J: 手配番号
      sheet.getRange(targetRowIndex + 1, 11).setValue("未"); // K: ステータス

      logSheet.appendRow([
        targetRow[0], targetRow[1], String(targetRow[2]).replace("φ", ""),
        targetRow[3], targetRow[4], targetRow[5], standardItem.returnCount,
        targetRow[7], "", group[0].jobNum || jobNumber, targetRow[11] || "不明", "", formattedNow,
        category,                              // N: 区分
        batchId || ""                          // O: 返却バッチID
      ]);

      // 在庫マスタ（新規行：端材分）。新列順: ID,材質,径,長さ,公差,厚さ,在庫数,ロットNo,端材フラグ,手配番号,ステータス,担当者,元ID
      // ★M列「元ID」：端材化で新しいIDが発行されると、会社別材料マスタの金額登録済み行（元のID）への
      //   紐付けが切れてしまうため、大元のIDをここに残しておく。
      //   元の行が既にM列（元ID）を持っていればそれ（＝さらに大元）を引き継ぎ、
      //   持っていなければ元の行自身のIDを元IDとして記録する。
      const originalId = targetRow[12] || targetRow[0];
      const newId = generateRandomID();
      sheet.appendRow([
        newId,
        targetRow[1],                          // B: 材質
        targetRow[2],                          // C: 径
        Number(offcutItem.returnLength),       // D: 長さ
        targetRow[4],                          // E: 公差（統合）
        targetRow[5],                          // F: 厚さ（元行から引き継ぎ）
        "",                                    // G: 在庫数（端材は空）
        targetRow[7],                          // H: ロットNo
        "1",                                   // I: 端材フラグ
        "",                                    // J: 手配番号
        "未",                                  // K: ステータス
        targetRow[11] || "",                   // L: 担当者
        originalId                             // M: 元ID
      ]);

      logSheet.appendRow([
        newId, targetRow[1], String(targetRow[2]).replace("φ", ""),
        offcutItem.returnLength, targetRow[4], targetRow[5], "",
        targetRow[7], "1", group[0].jobNum || jobNumber, targetRow[11] || "不明", "", formattedNow,
        category,                              // N: 区分
        batchId || ""                          // O: 返却バッチID
      ]);
    }
  });

  return "返却処理が完了しました。";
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
 * 金額登録：会社別の丸めルール（旧Zairyou.gsのsetupFormulas相当）
 * 特殊ルールの会社が増えたら都度ここに追加する。
 * js_price.html側にも同じ内容の対応表があるため、変更時は両方を更新すること。
 */
const VENDOR_ROUNDING_RULES = {
  "日本ｽﾃﾝﾚｽ": "ROUNDDOWN",
  "清水特殊鋼": "ROUNDDOWN_HALFUP"  // 通常は切り捨て、小数部がちょうど.5の場合のみ切り上げ
  // 未定義の会社はデフォルトで四捨五入（ROUND）
};

function applyVendorRounding(value, vendor) {
  const rule = VENDOR_ROUNDING_RULES[vendor] || "ROUND";
  // ★浮動小数点の誤差対策：例えば 5.6 * 1380 は本来7728だが、
  //   JS内部では7727.999999999999のような値になることがあり、
  //   そのままMath.floor()すると7727に切り捨てられてしまう（1円少なくなるバグ）。
  //   丸め処理の前に小数点以下6桁で一度補正し、誤差を吸収してからfloor/ceilする。
  const safeValue = Math.round(value * 1e6) / 1e6;
  if (rule === "ROUNDDOWN") return Math.floor(safeValue);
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
 *   O=(空欄), P=本×単価チェック, Q=備考, R=ミルシート番号, S=完了フラグ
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
 * @param {Object} data - { id, vendor, unitPrice, unitType('本'|'kg'), kg }
 */
function price_updateAmount(data) {
  const sheet = getTargetSheet(data.vendor);
  if (!sheet) return { success: false, msg: "対象の会社シートが見つかりません。" };

  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(data.id)) {
      const material = String(values[i][3] || "");  // D列: 材質
      const count    = Number(values[i][8]) || 0;    // I列: 受入数

      const kgRaw     = (data.kg !== undefined && data.kg !== "" && data.kg !== null) ? Number(data.kg) : "";
      const kg        = kgRaw === "" ? "" : roundToDecimalPlaces(kgRaw, 2); // J列: 小数点2桁まで
      const unitPrice = roundToDecimalPlaces(Number(data.unitPrice) || 0, 2); // K列: 小数点2桁まで
      const unitType  = data.unitType; // '本' or 'kg'

      let rawAmount, finalAmount, refUnitPrice;
      if (isMiscCostRow(material)) {
        rawAmount    = unitPrice;
        finalAmount  = unitPrice;
        refUnitPrice = applyUnitPriceRounding(unitPrice, data.vendor);
      } else if (unitType === '本') {
        rawAmount    = unitPrice * count;
        finalAmount  = applyVendorRounding(rawAmount, data.vendor);
        refUnitPrice = applyUnitPriceRounding(unitPrice, data.vendor);
      } else {
        rawAmount    = unitPrice * (Number(kg) || 0);
        finalAmount  = applyVendorRounding(rawAmount, data.vendor);
        refUnitPrice = count ? applyUnitPriceRounding(finalAmount / count, data.vendor) : "";
      }
      rawAmount = roundToDecimalPlaces(rawAmount, 1); // M列: 小数点1桁まで

      const rowNum = i + 1;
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
      return { success: true, msg: "金額を登録し、完了しました。" };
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

  // 直後の行がすでに同じラベルの月計なら、二重挿入を避けるため確認を促す
  // （forceUpdate指定時は、新規挿入せずこの既存行を上書き更新する）
  if (lastMatchRow < sheet.getLastRow()) {
    const nextRow = sheet.getRange(lastMatchRow + 1, 1, 1, 19).getValues()[0];
    if (String(nextRow[18]).trim() === "月計" && String(nextRow[12]).trim() === label) {
      if (!forceUpdate) {
        return { success: false, msg: `既に「${label}」が挿入されています。`, duplicate: true };
      }
      sheet.getRange(lastMatchRow + 1, 14).setValue(total).setNumberFormat("#,##0"); // N: 総額(最終)を上書き
      return { success: true, msg: `${label}（合計: ${total.toLocaleString()}円）を更新しました。` };
    }
  }

  sheet.insertRowAfter(lastMatchRow);
  const newRow = lastMatchRow + 1;
  sheet.getRange(newRow, 2).setValue(vendor);   // B: 受入業者
  sheet.getRange(newRow, 13).setValue(label);   // M: 金額(生)列にラベルを表示
  sheet.getRange(newRow, 14).setValue(total).setNumberFormat("#,##0"); // N: 総額(最終)列に合計金額
  sheet.getRange(newRow, 19).setValue("月計");   // S: 完了フラグ→専用マーカー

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
  const amount       = roundToDecimalPlaces(Number(params.amount) || 0, 2); // K列: 小数点2桁まで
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
 */
function buildIdToLotMap(ss) {
  const map = {};
  const stockSheet = ss.getSheetByName("在庫マスタ");
  if (!stockSheet) return map;
  const lastRow = stockSheet.getLastRow();
  if (lastRow < 2) return map;

  stockSheet.getRange(2, 1, lastRow - 1, 8).getValues().forEach(row => { // A〜H列
    const id = String(row[0] || "").trim();
    if (!id) return;
    map[id] = String(row[7] || "").trim(); // H列: ロットNo
  });
  return map;
}

/**
 * ミルシート登録：指定したロットNoに該当する材料を、会社を問わず全社横断で抽出する。
 * 会社別材料マスタにはロットNo列が無いため、まず在庫マスタ（H列: ロットNo）から
 * 該当するID（A列）の集合を求め、そのIDを各社材料マスタと突合して行データを取得する
 * （在庫マスタ・会社別材料マスタのIDはexecInbound()実行時に同じ値が発行されているため、
 *   ID突合で確実に紐付けられる）。
 *
 * @param {string} lotNo - 抽出対象のロットNo（例: "260001"）
 * @returns {Array} createMillSheetObj() ベースのオブジェクト配列（会社名を含む）
 */
function millsheet_getByLot(lotNo) {
  if (!lotNo) return [];
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  const idToLot = buildIdToLotMap(ss);
  const targetLot = String(lotNo).trim();
  const targetIds = new Set(Object.keys(idToLot).filter(id => idToLot[id] === targetLot));
  if (targetIds.size === 0) return [];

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

    const values = sheet.getRange(3, 1, lastRow - 2, 19).getValues(); // A〜S列
    values.forEach(row => {
      const id = String(row[0] || "").trim();
      if (!targetIds.has(id)) return;

      const material = String(row[3] || "").trim();
      if (!material) return;              // 月計行・空行はスキップ
      if (isMiscCostRow(material)) return; // 諸経費行はミルシート対象外

      results.push(createMillSheetObj(row, vendorName, idToLot));
    });
  });

  return results;
}

/**
 * ミルシート登録画面への表示用オブジェクト作成（会社別材料マスタシート用）
 * @param {Object} [idToLot] - buildIdToLotMap()の結果。渡された場合はロットNoも含める。
 */
function createMillSheetObj(row, vendor, idToLot) {
  const s = (v) => (v === 0 || v) ? String(v) : "";
  const id = s(row[0]);
  return {
    id:        id,
    vendor:    vendor,
    material:  s(row[3]),
    diameter:  s(row[4]),
    length:    s(row[5]),
    tolerance: s(row[6]),
    thickness: s(row[7]),
    count:     s(row[8]),
    lot:       (idToLot && idToLot[id]) || "",
    millSheet: s(row[17]) // R列: ミルシート番号
  };
}

/**
 * ミルシート登録：1行分のミルシート番号を保存する。
 * @param {Object} data - { id, vendor, millSheet }
 */
function millsheet_updateMillSheet(data) {
  const sheet = getTargetSheet(data.vendor);
  if (!sheet) return { success: false, msg: "対象の会社シートが見つかりません。" };

  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(data.id)) {
      sheet.getRange(i + 1, 18).setValue(String(data.millSheet || "").trim()); // R列（18列目）
      return { success: true, msg: "ミルシート番号を登録しました。" };
    }
  }
  return { success: false, msg: "対象データが見つかりません。" };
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
      const specKey = [material, diameter, length, tolerance, thickness].join("|");

      if (!groups[specKey]) {
        groups[specKey] = {
          material: material, diameter: diameter, length: length, tolerance: tolerance, thickness: thickness,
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
// execDirectCheckOut
// =========================================================

/**
 * 直接出庫（手配番号なし）：フリー在庫から手配番号を付与せずに出庫する。
 * 残数0になった場合（または端材）は行を削除する。
 * 持ち出しログに記録する（手配番号・担当者は空欄）。
 */
/**
 * 直接出庫（客先送付）
 *
 * 【修正履歴】
 *   - 今回修正：①在庫が尽きても行を削除せず、ステータスを「客先送付済」にして残す方式に変更
 *               （棚卸し・履歴追跡のため。長さ・在庫数は0にして直接見ても分かるようにする）
 *               ②「切り出し」機能を追加：定尺・端材から一部の長さだけを客先送付し、
 *               残りは端材として在庫マスタに残す（params.cutLengthを指定した場合のみ）
 *
 * @param {Object} params - { id, outCount, cutLength }
 *   cutLength未指定時: 従来通り（定尺は本数指定、端材は丸ごと）
 *   cutLength指定時  : 対象1本／1端材から指定長さだけ切り出して客先送付
 */
function execDirectCheckOut(params) {
  const { id, outCount, cutLength } = params;
  const sheet    = getTargetSheet("在庫マスタ");
  const logSheet = getTargetSheet("持ち出しログ");
  if (!sheet)    throw new Error("在庫マスタシートが見つかりません。");
  if (!logSheet) throw new Error("持ち出しログシートが見つかりません。");

  const data     = sheet.getDataRange().getValues();
  const rowIndex = data.findIndex(row => String(row[0]) === String(id));
  if (rowIndex === -1) throw new Error("対象の在庫が見つかりません。");

  const row      = data[rowIndex];
  const isOffcut = String(row[8]) === "1";  // 端材フラグ
  const now      = Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd");

  // ── 切り出しモード ──────────────────────────────────────
  if (cutLength) {
    const currentLength = Number(row[3]) || 0;  // D列: 長さ
    const cut = Number(cutLength);
    if (!(cut > 0) || cut >= currentLength) {
      throw new Error(`切り出す長さが不正です（現在の長さ:${currentLength}mm、指定:${cut}mm）`);
    }
    const remaining = currentLength - cut;

    // 持ち出しログ：切り出した長さ分を客先送付として記録
    logSheet.appendRow([
      generateRandomID(),
      row[1],                          // B: 材質
      String(row[2]).replace("φ", ""), // C: 径
      cut,                              // D: 長さ（切り出した長さ）
      row[4],                          // E: 公差
      row[5],                          // F: 厚さ
      "",                              // G: 本数（切り出しのため空）
      row[7],                          // H: ロットNo
      "1",                             // I: 端材フラグ（切り出しは常に端材扱い）
      "", "",                          // J,K: 手配番号・担当者（なし）
      now,                             // L: 出庫日時
      "", "客先送付"                    // M,N: 返却日時・区分
    ]);

    if (isOffcut) {
      // 既存端材から切り出し：長さを更新するだけ
      sheet.getRange(rowIndex + 1, 4).setValue(remaining);  // D列: 長さ
    } else {
      const currentStock = Number(row[6]) || 0;  // G列: 在庫数
      if (currentStock <= 1) {
        // 在庫1本のみ：この行自体を端材に転換
        sheet.getRange(rowIndex + 1, 4).setValue(remaining); // D列: 長さ→残り
        sheet.getRange(rowIndex + 1, 7).setValue("");        // G列: 在庫数→空白
        sheet.getRange(rowIndex + 1, 9).setValue("1");       // I列: 端材フラグ→1
        // ステータス（K列）は「未」のまま変更しない
      } else {
        // 複数本：在庫数を1減らし、残り長さで新しい端材行を追加
        // ★M列「元ID」：execReturnToStockケース3と同じ理由で大元のIDを記録する（Main.gs該当箇所参照）
        sheet.getRange(rowIndex + 1, 7).setValue(currentStock - 1);
        const originalIdForCut = row[12] || row[0];
        sheet.appendRow([
          generateRandomID(),
          row[1], row[2],
          remaining,          // D: 長さ（切り出し後の残り）
          row[4],             // E: 公差
          row[5],             // F: 厚さ
          "",                 // G: 在庫数（端材のため空）
          row[7],             // H: ロットNo
          "1",                // I: 端材フラグ
          "", "未", "",       // J,K,L: 手配番号・ステータス・担当者
          originalIdForCut    // M: 元ID
        ]);
      }
    }

    return {
      success: true,
      msg: `切り出し客先送付完了: ${row[1]} φ${String(row[2]).replace("φ","")} ${cut}mmを送りました。`
    };
  }

  // ── 通常モード（従来通り：定尺は本数指定、端材は丸ごと） ──────────
  const count = isOffcut ? 1 : Number(outCount);

  if (!isOffcut) {
    const currentStock = Number(row[6]) || 0;  // 在庫数
    if (count < 1 || count > currentStock) {
      throw new Error(`数量が不正です（在庫:${currentStock}本、指定:${count}本）`);
    }
  }

  // 持ち出しログに記録：新列順 A=ID,B=材質,C=径,D=長さ,E=公差,F=厚さ,G=本数,H=ロットNo,
  //                          I=端材フラグ,J=手配番号,K=担当者,L=出庫日時,M=返却日時,N=区分
  logSheet.appendRow([
    generateRandomID(),
    row[1],                          // B: 材質
    String(row[2]).replace("φ", ""), // C: 径
    row[3],                          // D: 長さ
    row[4],                          // E: 公差（統合）
    row[5],                          // F: 厚さ
    isOffcut ? "" : count,           // G: 本数
    row[7],                          // H: ロットNo
    row[8],                          // I: 端材フラグ
    "",                              // J: 手配番号（なし）
    "",                              // K: 担当者（なし）
    now,                             // L: 出庫日時
    "",                              // M: 返却日時
    "客先送付"                        // N: 区分
  ]);

  // 在庫マスタ更新：端材 or 残数0 → 削除せずステータス「客先送付済」に、残数あり → 在庫数更新
  // （行を削除すると棚卸し・ロットNo履歴が追えなくなるため、ステータスで管理する）
  // ※端材の長さは0にせず元の値のまま残す（何が客先送付されたか後から分かるようにするため）
  if (isOffcut) {
    sheet.getRange(rowIndex + 1, 11).setValue("客先送付済");   // K列: ステータス
  } else {
    const remaining = (Number(row[6]) || 0) - count;
    if (remaining <= 0) {
      sheet.getRange(rowIndex + 1, 7).setValue(0);             // G列: 在庫数0
      sheet.getRange(rowIndex + 1, 11).setValue("客先送付済");  // K列: ステータス
    } else {
      sheet.getRange(rowIndex + 1, 7).setValue(remaining);     // G列: 在庫数
    }
  }

  return {
    success: true,
    msg: `直接出庫完了: ${row[1]} φ${String(row[2]).replace("φ","")} ${isOffcut ? "端材" : count + "本"}を出庫しました。`
  };
}

// 材料整理（客先送付済の確認・削除）
// =========================================================

/**
 * 材料整理タブ用：ステータスが「客先送付済」の在庫マスタ行を一覧取得
 */
/**
 * 材料整理タブ用：整理対象の在庫マスタ行を一覧取得
 *
 * 【修正履歴】
 *   - 今回修正：抽出条件を「ステータスが客先送付済」のみから、
 *               「在庫数(G列)が0の定尺行」または「ステータスが客先送付済」のOR条件に変更。
 *               通常出庫（execCheckOut）・寸法出し（execDimensionCheckOut）は
 *               在庫が0になってもステータスを変更しないため、従来の条件では
 *               それらの使い切り済み行が一覧に出てこなかった（在庫マスタに埋もれたまま）。
 *               端材行は在庫数が仕組み上常に空欄（G列を使わない）のため、
 *               客先送付済の端材を取りこぼさないよう「客先送付済」条件は引き続き残す。
 */
function getExhaustedStockList() {
  const sheet = getTargetSheet("在庫マスタ");
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  data.shift();

  // ID → 最新の出庫日（持ち出しログ側にしか記録が無いため、突合して補う）
  const idToCheckoutDate = buildIdToLastCheckoutDate();

  return data
    .filter(row => {
      const isOffcut = String(row[8]) === "1";        // I列: 端材フラグ
      const status    = String(row[10] || "").trim();  // K列: ステータス
      const isZeroStock = !isOffcut && (Number(row[6]) || 0) === 0 && row[6] !== ""; // G列: 在庫数
      return isZeroStock || status === "客先送付済";
    })
    .map(row => {
      const obj = createObj(row);
      obj.checkoutDate = idToCheckoutDate[obj.id] || "";
      return obj;
    });
}

/**
 * 持ち出しログ：ID(A列) → 最新の出庫日(L列、"yyyy/MM/dd"形式) の対応表を作る。
 * 在庫マスタには出庫日が記録されていないため、材料整理タブの一覧で表示する際に
 * 持ち出しログ側からID突合で補う。同一IDで複数回出庫されている場合は、
 * 最新（最も遅い）出庫日を採用する。
 */
function buildIdToLastCheckoutDate() {
  const map = {};
  const logSheet = getTargetSheet("持ち出しログ");
  if (!logSheet) return map;
  const lastRow = logSheet.getLastRow();
  if (lastRow < 2) return map;

  logSheet.getRange(2, 1, lastRow - 1, 12).getValues().forEach(row => { // A〜L列
    const id = String(row[0] || "").trim();
    if (!id) return;

    const cellValue = row[11]; // L列: 出庫日時
    if (!cellValue) return;

    let dateStr = "";
    if (cellValue instanceof Date) {
      dateStr = Utilities.formatDate(cellValue, "JST", "yyyy/MM/dd");
    } else {
      dateStr = String(cellValue).substring(0, 10).replace(/-/g, '/');
    }
    if (!dateStr) return;

    // "yyyy/MM/dd" は文字列比較でそのまま日付の新旧を判定できる
    if (!map[id] || dateStr > map[id]) {
      map[id] = dateStr;
    }
  });
  return map;
}

/**
 * 材料整理タブ用：現在の在庫マスタ内で最も新しいロットNoを取得
 * （削除しようとしている行が最新ロットの場合に警告表示するため）
 */
function getLatestLotNo() {
  const sheet = getTargetSheet("在庫マスタ");
  if (!sheet) return "";
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return "";
  const lots = sheet.getRange(2, 8, lastRow - 1, 1).getValues().flat()  // H列: ロットNo
    .map(l => String(l || "").trim())
    .filter(l => l !== "");
  if (lots.length === 0) return "";
  // ロットNoは "260001" のような固定桁数の文字列のため、文字列比較で最大値が取れる
  return lots.reduce((max, l) => (l > max ? l : max), lots[0]);
}

/**
 * 材料整理タブ用：選択された行を在庫マスタから物理削除する
 * @param {Array<string>} ids - 削除対象の在庫マスタID一覧
 */
function execDeleteExhaustedStock(ids) {
  const sheet = getTargetSheet("在庫マスタ");
  if (!sheet) throw new Error("在庫マスタシートが見つかりません。");
  const logSheet = getTargetSheet("持ち出しログ");

  const idSet = new Set((ids || []).map(String));
  const data  = sheet.getDataRange().getValues();

  // ★削除前に「在庫0(G列)かつ手配番号(J列)あり」の行を判定しておく。
  //   これは手配して出庫→使い切ったことでステータス「済」のまま在庫0になった定尺行で、
  //   客先送付済（手配番号なし）とは区別する。返却操作の「使い切り」（execConsumed）と
  //   同じ動きにするため、対象IDの持ち出しログにも「使い切り」をスタンプする。
  const idsToStampConsumed = [];
  data.forEach(row => {
    const id = String(row[0] || "").trim();
    if (!idSet.has(id)) return;
    const isOffcut = String(row[8]) === "1";        // I列: 端材フラグ
    const count    = Number(row[6]) || 0;            // G列: 在庫数
    const jobNum   = String(row[9] || "").trim();    // J列: 手配番号
    if (!isOffcut && count === 0 && jobNum !== "") {
      idsToStampConsumed.push(id);
    }
  });

  let count = 0;
  // 行番号がずれるため、下（末尾）から削除する
  for (let i = data.length - 1; i >= 1; i--) {
    if (idSet.has(String(data[i][0]))) {
      sheet.deleteRow(i + 1);
      count++;
    }
  }

  // 持ち出しログ：対象IDの、返却日時が空の最新行に「使い切り」を記録（execConsumedと同じロジック）
  if (logSheet && idsToStampConsumed.length > 0) {
    idsToStampConsumed.forEach(id => {
      const logData = logSheet.getDataRange().getValues();
      for (let i = logData.length - 1; i >= 0; i--) {
        if (String(logData[i][0]) === id && !logData[i][12]) {
          logSheet.getRange(i + 1, 13).setValue("使い切り"); // M列: 返却日時
          break;
        }
      }
    });
  }

  return { success: true, msg: `${count}件を削除しました。` };
}

// execDimensionCheckOut / getDimensionCheckOutsByName / getDimensionCheckOutNames / execDimensionConsumed
// =========================================================

/**
 * 寸法出し：在庫数を減らしK列に担当者スタンプ。残数0でも行を削除しない。
 */
function execDimensionCheckOut(params) {
  const { id, userName, outCount } = params;
  const sheet    = getTargetSheet("在庫マスタ");
  const logSheet = getTargetSheet("持ち出しログ");
  if (!sheet)    throw new Error("在庫マスタシートが見つかりません。");
  if (!logSheet) throw new Error("持ち出しログシートが見つかりません。");

  const data     = sheet.getDataRange().getValues();
  const rowIndex = data.findIndex(row => String(row[0]) === String(id));
  if (rowIndex === -1) throw new Error("対象の在庫が見つかりません。");

  const row      = data[rowIndex];
  const isOffcut = String(row[8]) === "1";  // 端材フラグ
  const count    = isOffcut ? 1 : Number(outCount);

  if (!isOffcut) {
    const currentStock = Number(row[6]) || 0;  // 在庫数
    if (count < 1 || count > currentStock) {
      throw new Error(`数量が不正です（在庫:${currentStock}本、指定:${count}本）`);
    }
    const remaining = currentStock - count;
    sheet.getRange(rowIndex + 1, 7).setValue(remaining);  // G列: 在庫数更新（0でも行を残す）
  } else {
    sheet.getRange(rowIndex + 1, 7).setValue("");          // G列: 在庫数
  }
  sheet.getRange(rowIndex + 1, 12).setValue(userName);    // L列: 最終出庫者スタンプ

  // 新列順 A=ID,B=材質,C=径,D=長さ,E=公差,F=厚さ,G=本数,H=ロットNo,
  //       I=端材フラグ,J=手配番号,K=担当者,L=出庫日時,M=返却日時,N=区分
  logSheet.appendRow([
    row[0],                                              // A: ID（在庫マスタのIDと同一）
    row[1],                                              // B: 材質
    String(row[2]).replace("φ", ""),                    // C: 径
    row[3],                                              // D: 長さ
    row[4],                                              // E: 公差
    row[5],                                              // F: 厚さ
    isOffcut ? "" : count,                              // G: 本数
    row[7],                                              // H: ロットNo
    row[8],                                              // I: 端材フラグ
    "",                                                  // J: 手配番号（なし）
    userName,                                            // K: 担当者
    Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd"), // L: 出庫日
    "",                                                  // M: 返却日
    "寸法出し"                                           // N: 区分
  ]);

  return {
    success: true,
    msg: `寸法出し完了: ${row[1]} φ${String(row[2]).replace("φ","")} ${isOffcut ? "端材" : count + "本"}を出庫しました。`
  };
}

/**
 * 寸法出し中の担当者名一覧を返す（返却画面のドロップダウン用）
 */
function getDimensionCheckOutNames() {
  const logSheet = getTargetSheet("持ち出しログ");
  if (!logSheet) return [];
  const logData = logSheet.getDataRange().getValues();
  logData.shift();

  const returnedIds = new Set(
    logData.filter(row => String(row[12] || "").trim() !== "").map(row => String(row[0]))
  );

  return [...new Set(
    logData
      .filter(row =>
        String(row[13] || "").trim() === "寸法出し" &&
        String(row[11] || "").trim() !== "" &&
        String(row[12] || "").trim() === "" &&
        !returnedIds.has(String(row[0]))
      )
      .map(row => String(row[10] || "").trim())
      .filter(n => n !== "")
  )];
}

/**
 * 担当者名で寸法出し中の材料を返す（返却カード描画用）
 */
function getDimensionCheckOutsByName(name) {
  const sheet    = getTargetSheet("在庫マスタ");
  const logSheet = getTargetSheet("持ち出しログ");
  if (!sheet || !logSheet) return [];

  const masterData = sheet.getDataRange().getValues();
  const logData    = logSheet.getDataRange().getValues();
  masterData.shift();
  logData.shift();

  const returnedIds = new Set(
    logData.filter(row => String(row[12] || "").trim() !== "").map(row => String(row[0]))
  );

  const checkoutRows = logData.filter(row =>
    String(row[13] || "").trim() === "寸法出し" &&
    String(row[10] || "").trim() === name &&
    String(row[11] || "").trim() !== "" &&
    String(row[12] || "").trim() === "" &&
    !returnedIds.has(String(row[0]))
  );

  return checkoutRows.map(log => {
    const id        = String(log[0]);
    const masterRow = masterData.find(m => String(m[0]) === id);
    if (!masterRow) return null;
    const obj      = createObj(masterRow);
    obj.count      = Number(log[6]) || 1;  // 本数
    obj.userName   = name;
    obj.jobNum     = "";
    return obj;
  }).filter(Boolean);
}

/**
 * 寸法出し返却専用
 *
 * execReturnToStock とは異なり、既存行（元の定尺束）は一切変更しない。
 * - 定尺返却: 既存行の在庫数に returnCount を加算してログ記録（在庫が戻った）
 * - 端材返却: 既存行を変更せず、新規IDで端材行を追加してログ記録
 *
 * ※ 通常手配の端材返却（execReturnToStock ケース2）は「取り出した1本がそのまま
 *    端材になって戻ってきた＝同一ID」なので既存行を書き換えるが、
 *    寸法出しは出庫時に在庫数を既に減らしているため既存行は触らない。
 */
function execDimensionReturn(items) {
  const sheet    = getTargetSheet("在庫マスタ");
  const logSheet = getTargetSheet("持ち出しログ");
  if (!sheet)    throw new Error("在庫マスタシートが見つかりません。");
  if (!logSheet) throw new Error("持ち出しログシートが見つかりません。");

  const formattedNow = Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd");
  const category     = "寸法出し";

  // 同一IDを1グループにまとめる（定尺と端材が同時チェックされるケースに対応）
  const grouped = {};
  items.forEach(item => {
    if (!grouped[item.id]) grouped[item.id] = [];
    grouped[item.id].push(item);
  });

  Object.keys(grouped).forEach(id => {
    const group        = grouped[id];
    const offcutItem   = group.find(i => i.isReturnOffcut === true);
    const standardItem = group.find(i => i.isReturnOffcut === false);

    const data = sheet.getDataRange().getValues();
    let targetRowIndex = -1;
    let targetRow      = null;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        targetRowIndex = i;
        targetRow      = data[i];
        break;
      }
    }
    if (targetRowIndex === -1 || !targetRow) return;

    // ── 定尺返却: 元の行に本数を戻してログ ──
    // 在庫マスタ新列: [3]長さ [4]公差 [5]厚さ [6]在庫数 [7]ロットNo [11]担当者
    // 持ち出しログ新列順: A=ID,B=材質,C=径,D=長さ,E=公差,F=厚さ,G=本数,H=ロットNo,
    //                     I=端材フラグ,J=手配番号,K=担当者,L=出庫日時,M=返却日時,N=区分
    if (standardItem) {
      const currentCount = Number(targetRow[6]) || 0;  // 在庫数
      sheet.getRange(targetRowIndex + 1, 7).setValue(currentCount + Number(standardItem.returnCount)); // G列: 在庫数

      logSheet.appendRow([
        targetRow[0],                                  // A: ID（元のID）
        targetRow[1],                                  // B: 材質
        String(targetRow[2]).replace("φ", ""),        // C: 径
        targetRow[3],                                  // D: 長さ
        targetRow[4],                                  // E: 公差
        targetRow[5],                                  // F: 厚さ
        standardItem.returnCount,                     // G: 本数
        targetRow[7],                                  // H: ロットNo
        "",                                            // I: 端材フラグ
        "",                                            // J: 手配番号（なし）
        targetRow[11] || "不明",                       // K: 担当者
        "",                                            // L: 出庫日時
        formattedNow,                                  // M: 返却日時
        category                                       // N: 区分
      ]);
    }

    // ── 端材返却: 新規IDで在庫マスタに追加・ログは元IDで記録 ──
    // 新列順: ID,材質,径,長さ,公差,厚さ,在庫数,ロットNo,端材フラグ,手配番号,ステータス,担当者,元ID
    // ★M列「元ID」：execReturnToStockケース3と同じ理由で大元のIDを記録する（Main.gs該当箇所参照）
    if (offcutItem) {
      const originalId = targetRow[12] || targetRow[0];
      const newId = generateRandomID();
      sheet.appendRow([
        newId,
        targetRow[1],                          // B: 材質
        targetRow[2],                          // C: 径
        Number(offcutItem.returnLength),       // D: 長さ
        targetRow[4],                          // E: 公差
        targetRow[5],                          // F: 厚さ（元行から引き継ぎ）
        "",                                    // G: 在庫数（端材は空）
        targetRow[7],                          // H: ロットNo
        "1",                                   // I: 端材フラグ
        "",                                    // J: 手配番号
        "未",                                  // K: ステータス
        targetRow[11] || "",                   // L: 担当者
        originalId                             // M: 元ID
      ]);

      // ログIDは元のID（targetRow[0]）を使う。
      // こうすることで出庫ログと同じグループに表示され、
      // getDimensionCheckOutsByName の returnedIds 判定も正しく機能する。
      logSheet.appendRow([
        targetRow[0],                          // A: 元のID（グルーピング・返却済み判定用）
        targetRow[1],                          // B: 材質
        String(targetRow[2]).replace("φ", ""),// C: 径
        offcutItem.returnLength,               // D: 長さ
        targetRow[4],                          // E: 公差
        targetRow[5],                          // F: 厚さ
        "",                                    // G: 本数（端材は空）
        targetRow[7],                          // H: ロットNo
        "1",                                   // I: 端材フラグ
        "",                                    // J: 手配番号
        targetRow[11] || "不明",               // K: 担当者
        "",                                    // L: 出庫日時
        formattedNow,                          // M: 返却日時
        category                               // N: 区分
      ]);
    }
  });

  return "寸法出し返却処理が完了しました。";
}

/**
 * 寸法出し使い切り：在庫マスタは変更せず、ログに「使い切り」をスタンプ
 */
function execDimensionConsumed(items) {
  const logSheet = getTargetSheet("持ち出しログ");
  if (!logSheet) throw new Error("持ち出しログシートが見つかりません。");

  items.forEach(item => {
    const id      = String(item.id);
    const logData = logSheet.getDataRange().getValues();
    for (let i = logData.length - 1; i >= 0; i--) {
      if (String(logData[i][0]) === id &&
          String(logData[i][13] || "").trim() === "寸法出し" &&  // N列: 区分
          !logData[i][12]) {                                     // M列: 返却日時が空
        logSheet.getRange(i + 1, 13).setValue("使い切り");        // M列: 返却日時
        break;
      }
    }
  });
  return { success: true };
}

// execConsumed
// =========================================================

/**
 * 使い切り処理：材料を全て消費した場合に呼び出す。
 * 在庫マスタから該当行を削除し、持ち出しログの返却日時に「使い切り」を記録する。
 */
function execConsumed(items, jobNumber) {
  const sheet    = getTargetSheet("在庫マスタ");
  const logSheet = getTargetSheet("持ち出しログ");
  if (!sheet)    throw new Error("在庫マスタシートが見つかりません。");
  if (!logSheet) throw new Error("持ち出しログシートが見つかりません。");

  items.forEach(item => {
    const id = String(item.id);

    // 在庫マスタから削除（削除するたびに行番号が変わるため毎回取得）
    const masterData = sheet.getDataRange().getValues();
    const rowIndex   = masterData.findIndex(row => String(row[0]) === id);
    if (rowIndex !== -1) {
      sheet.deleteRow(rowIndex + 1);
    }

    // 持ち出しログ：IDが一致かつ返却日時（M列）が空の最新行に「使い切り」を記録
    const logData = logSheet.getDataRange().getValues();
    for (let i = logData.length - 1; i >= 0; i--) {
      if (String(logData[i][0]) === id && !logData[i][12]) {
        logSheet.getRange(i + 1, 13).setValue("使い切り");  // M列: 返却日時
        break;
      }
    }
  });

  return { success: true };
}

// allocateExistingStock / allocateBulkStock
// =========================================================

/**
 * 単体手配：フリー在庫1行に手配番号を付与
 */
function allocateExistingStock(params) {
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

  const remaining = currentStock - count;
  sheet.getRange(rowIndex + 1, 7).setValue(remaining);  // G列: 在庫数（0になっても削除しない。返却の可能性があるため）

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
    ""        // L: 担当者
  ]);

  resolveShortageOnInbound(jobNum, count);

  return {
    success: true,
    msg: `手配完了: ${row[1]} φ${String(row[2]).replace("φ","")}\n${count}本を [${jobNum}] に割り当てました。`
  };
}

/**
 * 一括手配：複数行（定尺・端材混在可）に同一手配番号を付与
 */
function allocateBulkStock(params) {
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

    const remaining = currentStock - count;
    sheet.getRange(rowIndex + 1, 7).setValue(remaining);  // G列: 在庫数（0になっても削除しない。返却の可能性があるため）

    // 新列順: ID,材質,径,長さ,公差,厚さ,在庫数(手配数量),ロットNo,端材フラグ,手配番号,ステータス,担当者
    const newId = "AL" + Math.random().toString(36).substring(2, 11).toUpperCase();
    sheet.appendRow([
      newId, row[1], row[2], row[3], row[4], row[5],
      count, row[7], "", jobNum, "未", ""
    ]);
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

  const sourceId = row[12] || row[0]; // M列: 元ID（無ければ自身のID）

  const vendorSheet = getTargetSheet(vendorName);
  if (!vendorSheet) return { material: "", diameter: "" };
  const lastRow = vendorSheet.getLastRow();
  if (lastRow < 3) return { material: "", diameter: "" };

  const values = vendorSheet.getRange(3, 1, lastRow - 2, 5).getValues(); // A:ID 〜 E:径
  const match = values.find(v => String(v[0] || "").trim() === String(sourceId).trim());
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
  sheet.getRange(rowIndex + 1, 7).setValue(remaining); // G列: 在庫数
  if (clearOriginalJobNum) {
    sheet.getRange(rowIndex + 1, 10).setValue(""); // J列: 手配番号を外してフリー在庫化
  }

  // 抜き出した本数分を、新しい手配番号を持つ別行として追加（allocateExistingStockと同じ列構成）
  const newId = "AL" + Math.random().toString(36).substring(2, 11).toUpperCase();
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
    ""             // L: 担当者
  ]);

  // 手配不足シートに記録を追加（元の手配番号側の不足として）
  // clearOriginalJobNumがtrueの場合は、元の手配番号を在庫から完全に外すため、
  // 元の割当本数(currentStock)全部が再手配の対象になる（抜き出した本数だけではない）
  const shortCount = clearOriginalJobNum ? currentStock : extractCount;
  const kind        = clearOriginalJobNum ? "解除" : "不足";
  const now = Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd");
  const shortageSheet = getOrCreateShortageSheet();
  shortageSheet.appendRow([
    generateRandomID(), currentJobNum, row[1], String(row[2]).replace("φ", ""),
    row[3], row[4], row[5], shortCount, now, kind
  ]);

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