/* ============================================================
 * ログイン雛形（GAS側）
 *
 *  画面（index.html）から fetch で POST されたリクエストを受け取り、
 *   1) GoogleのIDトークンを検証（本物か・期限内か・このアプリ宛てか・会社ドメインか）
 *   2) ユーザーマスタで登録・有効を確認（任意）
 *   3) 許可リスト（API）にある関数だけを実行して結果を返す
 *
 *  ★ アプリごとに触るのは「AUTH_CONFIG」と「API」の2か所だけ
 * ========================================================== */

/* ============================================================
 * 設定
 * ========================================================== */
var AUTH_CONFIG = {
  // OAuthクライアントID。index.html の CONFIG.CLIENT_ID と同じ値にする
  // （トークンの宛先 aud がこれと一致しないものは、他アプリ用のトークンとみなして拒否する）
  CLIENT_ID: '824468000236-f8m8ove7h69btvtaho1ufrin4pni2kmk.apps.googleusercontent.com',

  // ログインを許可するドメイン
  ALLOWED_DOMAIN: 'nishikaru.co.jp',

  // true：Google Workspace の組織アカウント（トークンに hd が入る）だけ許可する
  // 会社メールを個人Googleアカウントに登録して使っている人がいる場合は false にする
  REQUIRE_HD: true,

  // ユーザーマスタのシート名。'' にするとマスタ確認をせず、ドメインが合えば誰でも入れる
  USER_SHEET_NAME: 'ユーザーマスタ',

  // アクセスログのシート名。'' にするとログを残さない（ISOの記録として残すなら使う）
  LOG_SHEET_NAME: 'アクセスログ',

  // 対象スプレッドシートのID。'' ならこのスクリプトが紐付いているスプレッドシートを使う
  SPREADSHEET_ID: '',

  // トークン検証結果をキャッシュする秒数（毎回Googleに問い合わせると遅いため）
  TOKEN_CACHE_SECONDS: 600,

  // ユーザーマスタの読み込み結果をキャッシュする秒数（マスタ更新後すぐ反映したいときは clearUserCache() を実行）
  USER_CACHE_SECONDS: 300,

  // true：ユーザーマスタの氏名（B列）が空欄の人はログインさせない
  // （材料システムは「最終出庫者」と氏名の完全一致で本人の出庫分を探すため、Googleの表示名で代用すると一覧が空になる）
  REQUIRE_NAME: true
};

// 材料入出庫システム（gas/Main.gs の SPREADSHEET_ID と同じ）
var ZAIRYO_SPREADSHEET_ID = '1GEvRhWk19BSmoyK4YSCW-oNwgR7VVPKdfc8s0F86-uc';

/* ============================================================
 * ★ 画面から呼べる関数の一覧（許可リスト）
 *   ・ここに書いた関数だけが callGas('名前', [...]) で呼べる
 *   ・第1引数 user には「サーバーで確認済みのユーザー情報」が自動で入る
 *     { email, name, role, picture }
 *     → 「誰が操作したか」は必ずこの user を使う（画面から送られた名前やメールは信用しない）
 *   ・第2引数以降は、画面の callGas の args がそのまま入る
 * ========================================================== */
var API = {

  // ログイン直後（と画面の「再読み込み」）で呼ばれる。ユーザー情報＋本人の出庫中一覧＋本人の持ち出しログを返す
  getBootstrap: function (user) {
    return {
      user: user,
      outItems: getOutItemsFor_(user.name),
      logs: getCheckoutLogsFor_(user.name)
    };
  },

  // 使い切り：本人が出庫した材料だけ処理できる
  consumeItem: function (user, stockId) {
    return withLock_(function () {
      return consumeStockItem_(user.name, stockId);
    });
  },

  // 疎通テスト用（雛形のデモボタンから呼ばれる）
  ping: function (user) {
    return {
      message: user.name + 'さん、接続OKです（clasp経由）',
      serverTime: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss')
    };
  }

  // 書き込み系の例：同時に押されてもデータが壊れないよう withLock_ で囲む
  // , saveSomething: function (user, id, value) {
  //     return withLock_(function () {
  //       // ...シートに書き込む処理...
  //       return { saved: true };
  //     });
  //   }

  // 管理者だけ使える関数の例
  // , adminOnly: function (user) {
  //     requireRole_(user, '管理者');
  //     return { ok: true };
  //   }
};

/* ============================================================
 * 入口：画面からのPOST
 * ========================================================== */
function doPost(e) {
  var req = null, user = null, fnName = '';

  // --- リクエストの読み取り ---
  try {
    req = JSON.parse(e.postData.contents);
    fnName = String(req.fn || '');
  } catch (err) {
    return jsonOut_({ ok: false, code: 'BAD_REQUEST', error: 'リクエストの形式が正しくありません。' });
  }

  // --- 認証（トークン検証＋ユーザーマスタ確認） ---
  try {
    user = authenticate_(req.token);
  } catch (err) {
    writeAccessLog_(null, fnName, '拒否：' + err.message);
    return jsonOut_({ ok: false, code: err.code || 'AUTH', error: err.message });
  }

  // --- 許可リストにある関数かどうか ---
  // hasOwnProperty で確認し、toString 等の組み込みプロパティを呼ばれないようにする
  if (!Object.prototype.hasOwnProperty.call(API, fnName) || typeof API[fnName] !== 'function') {
    writeAccessLog_(user, fnName, '拒否：未登録の関数');
    return jsonOut_({ ok: false, code: 'NOT_FOUND', error: 'この操作は利用できません（' + fnName + '）。' });
  }

  // --- 実行 ---
  try {
    var args = Array.isArray(req.args) ? req.args : [];
    var result = API[fnName].apply(null, [user].concat(args));
    writeAccessLog_(user, fnName, 'OK');
    return jsonOut_({ ok: true, result: result });
  } catch (err) {
    console.error('[' + fnName + '] ' + user.email + ' : ' + (err && err.stack || err)); // Cloud Logging で確認できる
    writeAccessLog_(user, fnName, 'エラー：' + err.message);
    return jsonOut_({ ok: false, code: err.code || 'ERROR', error: err.message || '処理中にエラーが発生しました。' });
  }
}

// ブラウザでURLを直接開いたとき用。デプロイが生きているかの確認に使える
function doGet() {
  return ContentService.createTextOutput('このURLはAPI用です（POSTで利用します）。');
}

/* ============================================================
 * 認証
 * ========================================================== */
// トークン検証 → ユーザーマスタ確認 → 確認済みユーザー情報を返す
function authenticate_(idToken) {
  var claims = verifyIdToken_(idToken);

  // ユーザーマスタを使わない設定なら、トークンの情報だけで通す
  if (!AUTH_CONFIG.USER_SHEET_NAME) {
    return { email: claims.email, name: claims.name || claims.email, role: '', picture: claims.picture };
  }

  var u = getUserMap_()[claims.email];
  if (!u) {
    // AUTH ではなく FORBIDDEN を返す（画面側がトークン更新→再試行を無駄に繰り返さないように）
    throw appError_('FORBIDDEN', 'このアカウント（' + claims.email + '）は利用者として登録されていません。管理者に連絡してください。');
  }
  if (!u.active) {
    throw appError_('FORBIDDEN', 'このアカウントは現在利用停止中です。管理者に連絡してください。');
  }
  if (AUTH_CONFIG.REQUIRE_NAME && !u.name) {
    throw appError_('FORBIDDEN', 'ユーザーマスタに氏名が登録されていません（' + claims.email + '）。管理者に連絡してください。');
  }
  return { email: claims.email, name: u.name || claims.name || claims.email, role: u.role, picture: claims.picture };
}

// GoogleのIDトークンを検証する
// ※エラーメッセージに「トークン無効」を含めているのは、既存アプリ（使い切りアプリ等）の再試行判定と互換にするため
function verifyIdToken_(idToken) {
  if (!idToken || typeof idToken !== 'string') {
    throw appError_('AUTH', 'トークン無効：ログイン情報がありません。');
  }

  // --- キャッシュ確認（同じトークンなら一定時間は再検証しない） ---
  var cache = CacheService.getScriptCache();
  var cacheKey = 'idt_' + sha256Hex_(idToken); // トークンそのものはキーにしない（長すぎる＆生で残さない）
  var cached = cache.get(cacheKey);
  if (cached) {
    var c = JSON.parse(cached);
    if (c.exp * 1000 > Date.now()) return c;
  }

  // --- Googleに問い合わせて検証（署名の正しさはGoogle側で確認される） ---
  var res = UrlFetchApp.fetch(
    'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
    { muteHttpExceptions: true }
  );
  if (res.getResponseCode() !== 200) {
    throw appError_('AUTH', 'トークン無効：期限切れか、正しくないログイン情報です。');
  }
  var p = JSON.parse(res.getContentText());
  var nowSec = Math.floor(Date.now() / 1000);

  // このアプリ宛てのトークンか（他サービス用のトークンの流用を防ぐ）
  if (p.aud !== AUTH_CONFIG.CLIENT_ID) {
    throw appError_('AUTH', 'トークン無効：このアプリ用のログイン情報ではありません。');
  }
  // 発行元がGoogleか
  if (p.iss !== 'accounts.google.com' && p.iss !== 'https://accounts.google.com') {
    throw appError_('AUTH', 'トークン無効：発行元が正しくありません。');
  }
  // 期限内か
  if (!(Number(p.exp) > nowSec)) {
    throw appError_('AUTH', 'トークン無効：有効期限が切れています。');
  }
  // メールアドレスがGoogleで確認済みか（tokeninfo は文字列 "true" で返す）
  if (String(p.email_verified) !== 'true') {
    throw appError_('FORBIDDEN', 'メールアドレスが確認されていないアカウントは利用できません。');
  }

  // 会社ドメインか（メールの末尾＋組織アカウントの hd の両方で確認）
  var email = String(p.email || '').toLowerCase();
  var domain = AUTH_CONFIG.ALLOWED_DOMAIN.toLowerCase();
  if (!email.endsWith('@' + domain)) {
    throw appError_('FORBIDDEN', '会社のGoogleアカウント（@' + domain + '）でログインしてください。');
  }
  if (AUTH_CONFIG.REQUIRE_HD && String(p.hd || '').toLowerCase() !== domain) {
    throw appError_('FORBIDDEN', '会社の組織アカウントでログインしてください（個人のGoogleアカウントは利用できません）。');
  }

  var claims = {
    email: email,
    name: p.name || '',
    picture: p.picture || '',
    exp: Number(p.exp)
  };

  // --- キャッシュ保存（トークンの残り時間を超えない範囲で） ---
  var ttl = Math.min(AUTH_CONFIG.TOKEN_CACHE_SECONDS, claims.exp - nowSec);
  if (ttl > 0) cache.put(cacheKey, JSON.stringify(claims), ttl);

  return claims;
}

/* ============================================================
 * ユーザーマスタ
 *   列構成：A メールアドレス / B 氏名 / C 権限 / D 有効（TRUE/FALSE、空欄は有効扱い）
 *   1行目は見出し。setupSheets() を実行すると自動で作られる
 * ========================================================== */
function getUserMap_() {
  var cache = CacheService.getScriptCache();
  var cached = cache.get('user_map');
  if (cached) return JSON.parse(cached);

  var sh = getSs_().getSheetByName(AUTH_CONFIG.USER_SHEET_NAME);
  if (!sh) throw appError_('ERROR', 'ユーザーマスタ（' + AUTH_CONFIG.USER_SHEET_NAME + '）シートが見つかりません。');

  var map = {};
  var last = sh.getLastRow();
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 4).getValues().forEach(function (r) {
      var email = String(r[0] || '').trim().toLowerCase();
      if (!email) return; // 空行は飛ばす
      var activeCell = r[3];
      map[email] = {
        name: String(r[1] || '').trim(),
        role: String(r[2] || '').trim(),
        // 空欄は「有効」。FALSE／'無効'／'停止' のときだけ止める
        active: !(activeCell === false || /^(false|無効|停止)$/i.test(String(activeCell).trim()))
      };
    });
  }

  // CacheService は1件100KBまで。超える場合はキャッシュせずに返す（数千人規模でなければ問題なし）
  try { cache.put('user_map', JSON.stringify(map), AUTH_CONFIG.USER_CACHE_SECONDS); } catch (e) {}
  return map;
}

// ユーザーマスタを更新した直後に反映させたいときに、エディタから手動で実行する
function clearUserCache() {
  CacheService.getScriptCache().remove('user_map');
}

// 権限チェック（例：requireRole_(user, '管理者')）。複数可：requireRole_(user, ['管理者', '品質'])
function requireRole_(user, roles) {
  var list = Array.isArray(roles) ? roles : [roles];
  if (list.indexOf(user.role) === -1) {
    throw appError_('FORBIDDEN', 'この操作を行う権限がありません。');
  }
}

/* ============================================================
 * アクセスログ（誰が・いつ・何をしたか）
 *   列構成：A 日時 / B メールアドレス / C 氏名 / D 操作（関数名） / E 結果
 * ========================================================== */
function writeAccessLog_(user, fnName, result) {
  if (!AUTH_CONFIG.LOG_SHEET_NAME) return;
  try {
    var sh = getSs_().getSheetByName(AUTH_CONFIG.LOG_SHEET_NAME);
    if (!sh) return;
    sh.appendRow([
      new Date(),
      user ? user.email : '（未認証）',
      user ? user.name : '',
      fnName,
      result
    ]);
  } catch (e) {
    // ログの書き込みに失敗しても、本来の処理は止めない
    console.warn('アクセスログ書き込み失敗：' + e);
  }
}

/* ============================================================
 * 初期設定：エディタから1回だけ実行する
 *   ユーザーマスタ・アクセスログのシートを見出し付きで作る（既にあれば何もしない）
 * ========================================================== */
function setupSheets() {
  var ss = getSs_();
  if (AUTH_CONFIG.USER_SHEET_NAME && !ss.getSheetByName(AUTH_CONFIG.USER_SHEET_NAME)) {
    var u = ss.insertSheet(AUTH_CONFIG.USER_SHEET_NAME);
    u.getRange(1, 1, 1, 4).setValues([['メールアドレス', '氏名', '権限', '有効']]).setFontWeight('bold');
    u.setFrozenRows(1);
    // 実行した本人を最初の利用者として登録しておく（ロックアウト防止）
    var me = Session.getActiveUser().getEmail();
    if (me) u.appendRow([me, '', '管理者', true]);
  }
  if (AUTH_CONFIG.LOG_SHEET_NAME && !ss.getSheetByName(AUTH_CONFIG.LOG_SHEET_NAME)) {
    var l = ss.insertSheet(AUTH_CONFIG.LOG_SHEET_NAME);
    l.getRange(1, 1, 1, 5).setValues([['日時', 'メールアドレス', '氏名', '操作', '結果']]).setFontWeight('bold');
    l.setFrozenRows(1);
  }
}

/* ============================================================
 * 共通部品
 * ========================================================== */
function getSs_() {
  return AUTH_CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(AUTH_CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
}

// 書き込み処理を排他制御する（2人が同時に押しても行がずれたり二重登録されたりしない）
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    throw appError_('BUSY', 'ただいま混み合っています。少し待ってからもう一度お試しください。');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// code 付きのエラーを作る（画面側は code を見て処理を分ける：AUTH=トークン更新して再試行、それ以外=表示のみ）
function appError_(code, message) {
  var e = new Error(message);
  e.code = code;
  return e;
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 文字列のSHA-256（16進）。GASのバイト列は -128〜127 なので補正してから16進にする
function sha256Hex_(s) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

/* ============================================================
 * 材料入出庫システム：出庫中一覧・持ち出しログ・使い切り
 *   材料入出庫システム（gas/Main.gs）の使い切り処理（execConsumed）と同じ考え方で、このプロジェクト用に書いたもの。
 *   材料システム側の列構成を変えた場合は、こちらも合わせて直すこと。
 *
 *   在庫マスタ  ：A ID / B 材質 / C 径 / D 長さ / E 公差 / F 厚さ / H ロットNo / J 手配番号 / K ステータス / L 最終出庫者
 *   持ち出しログ：A ID / B 材質 / C 径 / D 長さ / E 公差 / F 厚さ / G 本数 / H ロットNo / I 端材フラグ / J 手配番号 /
 *                 K 名前 / L 出庫日時 / M 返却日時 / N 区分 / O バッチID
 *   中断保管    ：B 在庫ID
 * ========================================================== */
function getZairyoSheet_(name) {
  var sh = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID).getSheetByName(name);
  if (!sh) throw appError_('ERROR', name + 'シートが見つかりません。');
  return sh;
}

// 本人が現在出庫中の材料
//   ① 在庫マスタ：ステータス「済」かつ最終出庫者＝本人
//   ② 持ち出しログ：本人の出庫で、まだ返却も使い切りもされていないもの（過去分すべて）
//   の両方を合わせ、同じIDは1件にまとめる
function getOutItemsFor_(name) {
  var master = getZairyoSheet_('在庫マスタ').getDataRange().getValues();
  var history = buildCheckoutHistory_();
  var items = [], seen = {};

  // 出庫した本数は在庫マスタには残らない（出庫中の行は在庫数0）ので、持ち出しログの未返却の出庫から引く
  var pendingById = {};
  history.forEach(function (h) {
    if (h.name === name && !h.returnDate) pendingById[h.id] = h;
  });

  master.slice(1).forEach(function (row) {
    var id = String(row[0] || '');
    if (!id || String(row[10]) !== '済' || String(row[11] || '').trim() !== name) return;
    seen[id] = true;
    var p = pendingById[id];
    items.push({
      id: id,
      jobNum: String(row[9] || '').trim() || '（フリー出庫）',
      spec: buildSpecLine_(row[1], row[2], row[4], row[3], row[5], row[7]),
      lot: String(row[7] || ''),
      material: String(row[1] || ''),
      diameter: String(row[2] || '').replace('φ', ''),
      length: String(row[3] === '' || row[3] == null ? '' : row[3]),
      isOffcut: String(row[8]) === '1',
      count: p ? p.count : 0 // 0＝不明（画面では本数を出さない）
    });
  });

  history.forEach(function (h) {
    if (h.name !== name || h.returnDate || seen[h.id]) return;
    seen[h.id] = true;
    items.push({
      id: h.id, jobNum: h.jobNum, spec: h.spec, lot: h.lot,
      material: h.material, diameter: h.diameter, length: h.length, isOffcut: h.isOffcut, count: h.count
    });
  });

  return items;
}

// 本人の持ち出しログ（新しい順）。返却・中断保管の行は、元の出庫の行にまとめる
//   status：out＝出庫中 / used＝使い切り / ret＝返却 / sus＝中断保管
//   returned：返却・中断保管で戻したもの（定尺の本数、端材の長さとロットNo）
function getCheckoutLogsFor_(name) {
  var keyCount = {};
  return buildCheckoutHistory_()
    .filter(function (h) { return h.name === name; })
    .map(function (h) {
      // 同じIDを同じ日に2回出庫しても開閉の目印がぶつからないよう、出てきた順の番号を付ける
      var baseKey = h.id + '|' + h.outDate;
      keyCount[baseKey] = (keyCount[baseKey] || 0) + 1;
      var status = !h.returnDate ? 'out'
                 : h.returnDate === '使い切り' ? 'used'
                 : h.returnCategory === '中断保管' ? 'sus'
                 : 'ret';
      return {
        key: baseKey + '|' + keyCount[baseKey], // 画面で開閉状態を覚えるための目印
        seq: h.seq,
        year: parseInt(h.outDate.substring(0, 4), 10) || new Date().getFullYear(),
        material: h.material,
        diameter: h.diameter,
        length: h.length,
        count: h.count,
        isOffcut: h.isOffcut,
        tolerance: fmtTolerance_(h.tolerance),
        thickness: h.thickness,
        lot: h.lot,
        jobNum: h.freeOut ? '' : h.jobNum, // 空＝フリー出庫
        outDate: h.outDate,
        status: status,
        statusDate: (status === 'ret' || status === 'sus') ? h.returnDate : '',
        returned: h.returned
      };
    })
    // 新しい順。同じ日の中では、後から出庫したもの（シートで下の行）を上にする
    .sort(function (a, b) { return b.outDate.localeCompare(a.outDate) || b.seq - a.seq; })
    .map(function (l) { delete l.seq; return l; });
}

/*
 * 持ち出しログを「出庫1回＝1件」の履歴にまとめる（全員分・古い順）
 *   列：A ID / B 材質 / C 径 / D 長さ / E 公差 / F 厚さ / G 本数 / H ロットNo / I 端材フラグ /
 *       J 手配番号 / K 名前 / L 出庫日時 / M 返却日時 / N 区分 / O バッチID
 *   持ち出しログの書き方（gas/Main.gs）：
 *   ・出庫      → 出庫の行を追加（L列＝出庫日、M列＝空）
 *   ・使い切り  → その出庫の行のM列に「使い切り」を書く
 *   ・返却／中断保管 → 出庫の行はそのままで、返却の行を別に追加（L列＝空、M列＝返却日、N列＝区分）
 *     定尺は G列＝本数、端材は I列＝1・D列＝端材の長さ
 *   そのため、返却の行は「同じIDで、まだ返却されていない一番新しい出庫の行」に結び付ける。
 *   定尺＋端材の返却では、端材は新しいIDの行として定尺の行の直後に書かれるので、
 *   直前に結び付けた出庫に（同じ日・同じ人・同じロット・同じバッチなら）一緒にまとめる。
 */
// 1回のリクエストの中では結果を使い回す（getBootstrap で出庫中一覧と持ち出しログの両方が使うため、
// シートの読み込みを1回で済ませる）。GASはリクエストごとに変数が初期化されるので、古いデータは残らない
var checkoutHistoryMemo_ = null;

function buildCheckoutHistory_() {
  if (checkoutHistoryMemo_) return checkoutHistoryMemo_;
  var data = getZairyoSheet_('持ち出しログ').getDataRange().getValues();
  var history = [], openById = {};
  var last = null; // 直前に結び付けた返却の行 { h, row }

  data.slice(1).forEach(function (row, idx) {
    var id = String(row[0] || '').trim();
    if (!id) { last = null; return; }
    var outDate = fmtDate_(row[11]);
    var returnDate = fmtDate_(row[12]);

    if (outDate) {
      var jobNum = String(row[9] || '').trim();
      var h = {
        seq: idx,
        id: id,
        name: String(row[10] || '').trim(),
        material: String(row[1] || ''),
        diameter: String(row[2] || '').replace('φ', ''),
        length: String(row[3] === '' || row[3] == null ? '' : row[3]),
        tolerance: String(row[4] || ''),
        thickness: String(row[5] || ''),
        count: Number(row[6]) || 0,
        isOffcut: String(row[8]) === '1',
        lot: String(row[7] || ''),
        spec: buildSpecLine_(row[1], row[2], row[4], row[3], row[5], row[7]),
        jobNum: jobNum || '（フリー出庫）',
        freeOut: !jobNum,
        outDate: outDate,
        returnDate: returnDate,
        returnCategory: '',
        returned: []
      };
      history.push(h);
      if (!returnDate) openById[id] = h; else delete openById[id];
      last = null;
    } else if (returnDate) {
      var target = openById[id] || null;
      if (target) {
        target.returnDate = returnDate;
        target.returnCategory = String(row[13] || '').trim();
        delete openById[id];
      } else if (last && isSameReturn_(last.row, row) && String(row[8]) === '1') {
        target = last.h; // 定尺＋端材の返却で、新しいIDになった端材
      }
      if (target) {
        target.returned.push(String(row[8]) === '1'
          ? { offcut: true, length: String(row[3] || ''), lot: String(row[7] || '') }
          : { offcut: false, length: String(row[3] || ''), count: Number(row[6]) || 0 });
        last = { h: target, row: row };
      } else {
        last = null; // 結び付け先がない返却の行は、出庫履歴ではないので含めない
      }
    } else {
      last = null;
    }
  });

  checkoutHistoryMemo_ = history;
  return history;
}

// 同じ返却操作で書かれた行か（返却日・名前・材質・ロット・手配番号・区分・バッチIDが同じ）
function isSameReturn_(a, b) {
  return [12, 10, 1, 7, 9, 13, 14].every(function (c) {
    return fmtDate_(a[c]) === fmtDate_(b[c]);
  });
}

// 公差の表記をそろえる（材料入出庫システム側 js_tolerance.html / Main.gs と同じ規則）
//   左右の値を符号付きのまま並べる（左の0は「0」、右の0は「-0」）
//   0と-0.03→「0-0.03」、-0.03と0→「-0.03-0」、-15と-30→「-15-30」、0と+0.03→「0+0.03」、-0.01と+0.02→「-0.01+0.02」
//   公差なしは「」
function fmtTolerance_(tolerance) {
  var s = String(tolerance == null ? '' : tolerance)
    .replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
    .replace(/[．]/g, '.').replace(/[＋]/g, '+')
    .replace(/[－ー―−‐‑‒–—]/g, '-').replace(/\s+/g, '');
  if (!s) return '';
  var isZero = function (a) { return a === '' || Number(a) === 0; };
  var idx = -1;
  for (var i = s.length - 1; i > 0; i--) {
    if ((s[i] === '+' || s[i] === '-') && /[\d.]/.test(s[i - 1])) { idx = i; break; }
  }
  var lSign, lAbs, rSign, rAbs;
  if (idx < 0) {
    if (s[0] === '-') { lSign = '-'; lAbs = '0'; rSign = '-'; rAbs = s.slice(1); }
    else if (s[0] === '+') { lSign = '+'; lAbs = s.slice(1); rSign = '-'; rAbs = '0'; }
    else { lSign = '-'; lAbs = s; rSign = '-'; rAbs = '0'; }
  } else {
    var left = s.slice(0, idx), right = s.slice(idx);
    var hasSign = left[0] === '+' || left[0] === '-';
    lSign = hasSign ? left[0] : '-';  // 符号なしの左はマイナス扱い
    lAbs = hasSign ? left.slice(1) : left;
    rSign = right[0]; rAbs = right.slice(1);
  }
  return (isZero(lAbs) ? '0' : lSign + lAbs) + (isZero(rAbs) ? '-0' : rSign + rAbs);
}

// 在庫マスタの行を削除する前に、その行（A〜O列）を「使い切り」シートへそのままコピーし、
// P列に使い切り日、Q列に使い切り処理（どこで処理したか）を書く。誤操作で消したときの保険。
// gas/Main.gs の archiveStockRowToConsumed_ と同じ処理。列構成を変えたら両方直すこと。
function archiveStockRowToConsumed_(stockSheet, rowNumber, how) {
  var COPY_COLS = 15; // A〜O（ID〜ミルシート番号）
  var ss = stockSheet.getParent();
  var dest = ss.getSheetByName('使い切り');
  if (!dest) {
    dest = ss.insertSheet('使い切り');
    stockSheet.getRange(1, 1, 1, COPY_COLS).copyTo(dest.getRange(1, 1));
  }
  var head = dest.getRange(1, COPY_COLS + 1, 1, 2);
  var hv = head.getValues()[0];
  if (String(hv[0]).trim() !== '使い切り日' || String(hv[1]).trim() !== '使い切り処理') {
    head.setValues([['使い切り日', '使い切り処理']]);
  }

  // 書き込む行を確保：appendRow は同時に呼ばれても別の行になるので、目印を書いてからその行を探す
  var token = '__consume_' + Utilities.getUuid();
  dest.appendRow([token]);
  var found = dest.getRange(1, 1, dest.getLastRow(), 1)
    .createTextFinder(token).matchEntireCell(true).findNext();
  if (!found) throw appError_('ERROR', '使い切りシートへのコピーに失敗しました。');
  var destRow = found.getRow();

  try {
    stockSheet.getRange(rowNumber, 1, 1, COPY_COLS).copyTo(dest.getRange(destRow, 1, 1, COPY_COLS));
    dest.getRange(destRow, COPY_COLS + 1, 1, 2)
      .setValues([[Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'), how]]);
    if (String(dest.getRange(destRow, 1).getValue()) !== String(stockSheet.getRange(rowNumber, 1).getValue())) {
      throw appError_('ERROR', '使い切りシートへのコピーに失敗しました。');
    }
  } catch (err) {
    dest.getRange(destRow, 1, 1, COPY_COLS + 2).clearContent(); // 目印や書きかけを残さない
    throw err;
  }
}

// 使い切り：在庫マスタから行を削除し、中断保管の記録を消し、持ち出しログの返却日時に「使い切り」を記録する
function consumeStockItem_(name, stockId) {
  var id = String(stockId || '');
  if (!id) throw appError_('ERROR', '対象の材料が指定されていません。');

  var sheet = getZairyoSheet_('在庫マスタ');
  var logSheet = getZairyoSheet_('持ち出しログ');

  var data = sheet.getDataRange().getValues();
  var rowIndex = -1;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === id) { rowIndex = i; break; }
  }
  var row = rowIndex === -1 ? null : data[rowIndex];
  var isMasterOut = row && String(row[10]) === '済' && String(row[11] || '').trim() === name;

  if (!isMasterOut) {
    // 在庫マスタで本人の出庫中になっていない場合は、持ち出しログで本人の未返却の出庫があるときだけ許可する
    var pending = buildCheckoutHistory_().filter(function (h) {
      return h.id === id && h.name === name && !h.returnDate;
    });
    if (pending.length === 0) {
      throw appError_('FORBIDDEN', 'この材料はご本人が出庫中のものではないため、使い切り処理できません。');
    }
    if (row) {
      // 在庫マスタに在庫として戻っている行は、削除すると実在庫が消えるため止める
      throw appError_('ERROR', 'この材料は在庫マスタでは出庫中になっていません（持ち出しログと食い違いがあります）。管理者に確認してください。');
    }
    // 在庫マスタに行が無い（既に削除済み）：持ち出しログに「使い切り」を記録するだけにする
  }

  if (row) {
    // 材料システム側の操作とはロックが別なので、読み込んでから今までに行がずれていないか、削除の直前にIDを確かめる
    if (String(sheet.getRange(rowIndex + 1, 1).getValue()) !== id) {
      throw appError_('BUSY', '在庫マスタが他の操作で更新されたため中止しました。「最新にする」を押してから、もう一度お試しください。');
    }
    archiveStockRowToConsumed_(sheet, rowIndex + 1, '材料管理アプリ'); // 失敗したら例外になり、削除しない
    sheet.deleteRow(rowIndex + 1);
  }
  removeSuspendEntry_(id);

  var logData = logSheet.getDataRange().getValues();
  for (var j = logData.length - 1; j >= 1; j--) {
    if (String(logData[j][0]) === id && logData[j][11] && !logData[j][12]) { // 出庫の行（L列あり）で未返却のもの
      logSheet.getRange(j + 1, 13).setValue('使い切り'); // M列：返却日時
      break;
    }
  }

  return { success: true };
}

// 中断保管シートから、この在庫IDの記録を消す（お知らせ欄に「中断中」が残らないように）
function removeSuspendEntry_(stockId) {
  var sh = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID).getSheetByName('中断保管');
  if (!sh) return;
  var last = sh.getLastRow();
  if (last < 2) return;
  var ids = sh.getRange(2, 2, last - 1, 1).getValues(); // B列＝在庫ID
  for (var i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(stockId)) sh.deleteRow(i + 2);
  }
}

// 1行表記（材質 / φ径 / 公差 / 長さ / 厚さ / ロット）
function buildSpecLine_(material, diameter, tolerance, length, thickness, lotNo) {
  var parts = [String(material || ''), 'φ' + String(diameter || '').replace('φ', '')];
  var tol = fmtTolerance_(tolerance);
  if (tol) parts.push(tol);
  parts.push(length + 'mm');
  if (thickness) parts.push(thickness + 'mm');
  parts.push(lotNo || '---');
  return parts.join(' / ');
}

function fmtDate_(v) {
  return v instanceof Date ? Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy/MM/dd') : String(v || '');
}
