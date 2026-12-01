/**
 * 使い切り専用アプリ（各担当者がホーム画面に追加して使う、ログイン画面→材料一覧→
 * 使い切り操作のPWA的な別アプリ）のサーバー側（GAS）。
 *
 * ★画面（HTML/JS）はこのGASプロジェクトの外（GitHub Pages等）に置く。
 *   GASのHtmlServiceはiframeの中で動くため、Googleの自動ログイン部品（Google Identity
 *   Services）やページ遷移がうまく動かないことがあるため。このファイルは画面からの
 *   fetch(POST)リクエストを受け取り、データを返すだけに専念する。
 * ★ログイン確認はSession.getActiveUser()を使わず、画面から送られてくるIDトークンを
 *   Google自身（tokeninfo）に問い合わせて確認する方式（QMSポータル等、社内の他アプリと
 *   同じ仕組み）。これにより、実行ユーザー設定（USER_DEPLOYING/DOMAIN）を変えずに、
 *   doPost側だけで「本当に誰がリクエストしたか」を検証できる。
 *
 * 【未設定・要作業（このファイルを貼った後に必要な手作業）】
 *   1. Google Cloudコンソールで、このアプリ専用のOAuthクライアントID（種類:ウェブ
 *      アプリケーション）を新規作成し、下のCONSUME_APP_CLIENT_IDに設定する。
 *      「承認済みのJavaScript生成元」には、画面を置いた先のURL（例: GitHub Pagesの
 *      https://（アカウント名）.github.io）を登録すること。
 *   2. 「名前マスタ」シートのB列（旧：Chat通知用WebhookURL。Chat通知機能は廃止したため
 *      メールアドレス列に転用）に、各担当者のA列（名前）に対応する@nishikaru.co.jpの
 *      メールアドレスを入力する（ログインしたGoogleアカウントのメールアドレスから、
 *      どの担当者かを特定するための対応表）。
 *   3. 画面側（別途ホストするHTML/JS）のGAS_URL・CLIENT_IDを、実際のデプロイURL・
 *      上記クライアントIDに合わせて設定する。
 */

const CONSUME_APP_CLIENT_ID = 'ここにこのアプリ専用のOAuthクライアントIDを入れる';
const CONSUME_APP_DOMAIN    = 'nishikaru.co.jp';

// doPost内でのみ設定される、検証済みのログインメールアドレス。
// 業務関数（getConsumeAppBootstrap等）はこの変数を通してだけ「誰からの要求か」を知る
// （クライアントが自由に送れるargsの中にメールアドレスを含めさせない＝なりすまし防止）。
var CONSUME_APP_EMAIL_ = '';

/**
 * 画面から呼べる関数の一覧（これ以外はdoPostから呼べない）。
 */
const CONSUME_APP_API_FUNCTIONS_ = ['getConsumeAppBootstrap', 'execConsumeFromApp'];

/**
 * IDトークンをGoogleのtokeninfoエンドポイントに問い合わせて検証する。
 * 確認するのは「本物か」「このアプリ宛てか（aud）」「会社のアカウントか（hd）」の3点。
 * 成功した結果だけ10分キャッシュし、同じトークンで何度もGoogleに問い合わせない。
 */
function verifyGoogleToken_(token) {
  if (!token) return { success: false, error: 'トークン無効：ログインしていません' };

  const key = 'consumeAppAuthTok:' + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, token));
  const cache = CacheService.getScriptCache();
  const hit = cache.get(key);
  if (hit !== null) return JSON.parse(hit);

  const res = UrlFetchApp.fetch(
    'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token),
    { muteHttpExceptions: true });
  const data = JSON.parse(res.getContentText());

  let result;
  if (data.error) {
    result = { success: false, error: 'トークン無効：' + data.error };
  } else if (data.aud !== CONSUME_APP_CLIENT_ID) {
    result = { success: false, error: 'クライアントIDが一致しません' };
  } else if (data.hd !== CONSUME_APP_DOMAIN) {
    result = { success: false, error: '会社のアカウントでログインしてください' };
  } else {
    result = { success: true, email: String(data.email || '').toLowerCase() };
  }
  if (result.success) cache.put(key, JSON.stringify(result), 600);
  return result;
}

/**
 * 「名前マスタ」のB列（メールアドレス。Chat通知機能の廃止に伴い、旧WebhookURL列を転用）
 * から、A列（名前）を引く。持ち出しログ・在庫マスタの「名前」「最終出庫者」はすべて
 * このA列の表記と一致している前提のため、B列にはそれと完全に同じ表記のメールアドレスを
 * 登録しておく必要がある。
 */
function getNameByEmail_(email) {
  const sheet = getTargetSheet("名前マスタ");
  if (!sheet) return "";
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return "";

  const data = sheet.getRange(1, 1, lastRow, 2).getValues(); // A:名前, B:メールアドレス
  const target = String(email || "").trim().toLowerCase();
  const row = data.find(r => String(r[1] || "").trim().toLowerCase() === target);
  return row ? String(row[0] || "").trim() : "";
}

/**
 * 使い切り専用アプリの入口。画面側のfetch(POST)をすべてここで受け、
 * トークン検証→許可された関数だけを実行→JSONで返す。
 * ★このGASプロジェクトには既にdoGet（メインアプリ＋使い切りリンク機能）があるが、
 *   doPostはこのアプリ専用として新設しており、互いに干渉しない。
 */
function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return consumeAppJson_({ ok: false, error: "リクエストの形式が不正です" });
  }

  if (CONSUME_APP_API_FUNCTIONS_.indexOf(body.fn) < 0) {
    return consumeAppJson_({ ok: false, error: "未対応の呼び出しです" });
  }

  const auth = verifyGoogleToken_(body.token);
  if (!auth.success) {
    return consumeAppJson_({ ok: false, error: auth.error });
  }

  CONSUME_APP_EMAIL_ = auth.email;
  try {
    const result = globalThis[body.fn].apply(null, body.args || []);
    return consumeAppJson_({ ok: true, result: result });
  } catch (err) {
    return consumeAppJson_({ ok: false, error: err.message });
  } finally {
    CONSUME_APP_EMAIL_ = '';
  }
}

function consumeAppJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * ログイン中の担当者について、
 *   ①現在出庫中の材料一覧（在庫マスタ：ステータス「済」かつ最終出庫者＝本人、手配番号ごとにグループ化）
 *   ②本人のみの持ち出しログ（既存の持ち出しログタブと同じ列をそのまま使う。年はL列/M列の日付から判定）
 * をまとめて返す。
 */
function getConsumeAppBootstrap() {
  const name = getNameByEmail_(CONSUME_APP_EMAIL_);
  if (!name) {
    throw new Error('名前マスタにこのメールアドレス（' + CONSUME_APP_EMAIL_ + '）が登録されていません。管理者に設定を依頼してください。');
  }

  // ①現在出庫中（在庫マスタ：ステータス(K列)「済」かつ最終出庫者(L列)＝本人）
  const stockSheet = getTargetSheet("在庫マスタ");
  const stockData  = stockSheet ? stockSheet.getDataRange().getValues() : [];
  const outItems = stockData.slice(1)
    .filter(row => String(row[10]) === "済" && String(row[11] || "").trim() === name)
    .map(row => ({
      id:     String(row[0]),
      jobNum: String(row[9] || "").trim() || "（フリー出庫）",
      spec:   buildConsumeSpecLineSlash_(row[1], row[2], row[4], row[3], row[5], row[7]),
      lot:    String(row[7] || "")
    }));

  // ②本人のみの持ち出しログ（K列=名前が本人のものだけ）
  const logSheet = getTargetSheet("持ち出しログ");
  const logData  = logSheet ? logSheet.getDataRange().getValues() : [];
  const logs = logData.slice(1)
    .filter(row => String(row[10] || "").trim() === name)
    .map(row => {
      const outDate    = row[11] instanceof Date ? Utilities.formatDate(row[11], "JST", "yyyy/MM/dd") : String(row[11] || "");
      const returnDate = row[12] instanceof Date ? Utilities.formatDate(row[12], "JST", "yyyy/MM/dd") : String(row[12] || "");
      const yearSource = outDate || returnDate || "";
      const year = parseInt(yearSource.substring(0, 4), 10) || new Date().getFullYear();
      return {
        year:       year,
        spec:       buildConsumeSpecLineSlash_(row[1], row[2], row[4], row[3], row[5], row[7]),
        jobNum:     String(row[9] || "").trim() || "（フリー出庫）",
        outDate:    outDate,
        returnDate: returnDate
      };
    })
    .sort((a, b) => (b.outDate || b.returnDate || "").localeCompare(a.outDate || a.returnDate || ""));

  return { name: name, outItems: outItems, logs: logs };
}

/**
 * 使い切り専用アプリからの使い切り実行。
 * ★既存のChat通知リンク（execConsumedByLink_）と完全に同じ処理を使う
 *   （在庫マスタから該当行を削除し、持ち出しログの返却日時に「使い切り」を記録）。
 *   このアプリ独自の点は、呼び出し前に「対象の材料の最終出庫者＝ログイン中の本人」で
 *   あることを確認すること（他人の出庫分を誤って・不正に使い切り処理できないようにする）。
 */
function execConsumeFromApp(stockId) {
  const name = getNameByEmail_(CONSUME_APP_EMAIL_);
  if (!name) {
    throw new Error('名前マスタにこのメールアドレス（' + CONSUME_APP_EMAIL_ + '）が登録されていません。');
  }

  const sheet = getTargetSheet("在庫マスタ");
  if (!sheet) throw new Error("在庫マスタシートが見つかりません。");
  const row = sheet.getDataRange().getValues().find(r => String(r[0]) === String(stockId));
  if (!row) throw new Error("対象の材料が見つかりません。既に処理済みの可能性があります。");
  if (String(row[11] || "").trim() !== name) {
    throw new Error("この材料はご本人が出庫したものではないため、ここからは使い切り処理できません。");
  }

  const result = execConsumedByLink_(stockId);
  if (!result.success) throw new Error(result.msg || "使い切り処理に失敗しました。");
  return result;
}
