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
      logs: getCheckoutLogsFor_(user.name),
      systemLock: readSystemLock_() // 材料入出庫システムでロック中なら、画面に「システムロック中」を出す
    };
  },

  // システムロック中かどうか（画面の「最新の状態を確認」から呼ばれる）
  getSystemLock: function (user) {
    return readSystemLock_();
  },

  // 使い切り：本人が出庫した材料だけ処理できる
  consumeItem: function (user, stockId) {
    return withLock_(function () {
      assertSystemUnlocked_(); // システムロック中は使い切りもできない
      return consumeStockItem_(user.name, stockId);
    });
  },

  // ---- 棚卸し（tana.html から呼ばれる。中身は下の「棚卸し」の章） ----
  tanaStatus: function (user) { var st = tanaStatus_(user); st.user = { name: user.name }; return st; },
  tanaStart: function (user, password, deviceLabel) { return tanaStart_(user, password, deviceLabel); },
  tanaCandidates: function (user) { tanaRequireActive_(); return tanaCandidates_(); },
  tanaClaim: function (user, deviceId, deviceLabel, key) { return tanaClaim_(user, deviceId, deviceLabel, key); },
  tanaDupCheck: function (user, deviceId, deviceLabel, item) { return tanaDupCheck_(deviceId, deviceLabel, item); },
  tanaRelease: function (user, deviceId, keys) { return tanaRelease_(deviceId, keys); },
  tanaSave: function (user, deviceId, deviceLabel, items) { return tanaSave_(user, deviceId, deviceLabel, items); },
  tanaSummary: function (user, deviceId) { tanaRequireActive_(); return tanaSummary_(deviceId); },
  tanaDeleteLines: function (user, items) { return tanaDeleteLines_(items); },
  tanaConfirm: function (user, deviceId) { return tanaConfirm_(user, deviceId); },
  tanaReopen: function (user, password, deviceLabel) { return tanaReopen_(user, password, deviceLabel); },
  tanaReport: function (user, deviceId, deviceLabel, n) { return tanaReport_(user, deviceId, deviceLabel, n); },
  tanaEnsureFiles: function (user) { var r = tanaEnsureFiles_(); r.status = tanaStatus_(user); r.status.user = { name: user.name }; return r; },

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

// 成功時はアクセスログに残さない関数（棚卸し中に1分ごとなど頻繁に呼ばれるため）
var QUIET_FNS_ = { tanaStatus: true, tanaClaim: true, tanaRelease: true, tanaSummary: true, tanaReport: true, getSystemLock: true };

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
    if (!QUIET_FNS_[fnName]) writeAccessLog_(user, fnName, 'OK');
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

// 本人が現在出庫中の材料：「出庫中」シートで出庫者（L列）＝本人の行（2026-12 出庫中シート方式）
//   出庫中：A 出庫ID / B 材質 / C 径 / D 長さ / E 公差 / F 厚さ / G 持ち出し本数 / H ロットNo / I 端材 / J 手配番号 /
//           K 出庫区分 / L 出庫者 / M 受入ID / N 受入名称 / O ミルシート番号 / P 出庫日時 / Q 在庫ID / R バッチID
function getOutItemsFor_(name) {
  var data = getZairyoSheet_('出庫中').getDataRange().getValues();
  var items = [];
  data.slice(1).forEach(function (row) {
    var id = String(row[0] || '');
    if (!id || String(row[11] || '').trim() !== name) return;
    var isOffcut = String(row[8]) === '1';
    items.push({
      id: id,
      jobNum: String(row[9] || '').trim() || '（手配番号なし）',
      spec: buildSpecLine_(row[1], row[2], row[4], row[3], row[5], row[7]),
      lot: String(row[7] || ''),
      material: String(row[1] || ''),
      diameter: String(row[2] || '').replace('φ', ''),
      length: String(row[3] === '' || row[3] == null ? '' : row[3]),
      isOffcut: isOffcut,
      count: isOffcut ? 0 : (Number(row[6]) || 0)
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
        jobNum: jobNum || '（手配番号なし）',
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

// 使い切り：本人が出庫中の「出庫中」シートの行を「使い切り」シートへ移し（K=出庫中、Q=材料管理アプリ）、
// 持ち出しログの出庫の行の返却日時に「使い切り」を記録して、出庫中シートから消す。
// gas/Outgoing.gs の consumeOutgoing_ と同じ処理。列構成を変えたら両方直すこと。
function consumeStockItem_(name, outId) {
  var id = String(outId || '');
  if (!id) throw appError_('ERROR', '対象の材料が指定されていません。');

  var outSheet = getZairyoSheet_('出庫中');
  var logSheet = getZairyoSheet_('持ち出しログ');
  var data = outSheet.getDataRange().getValues();
  var rowIndex = -1;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === id) { rowIndex = i; break; }
  }
  if (rowIndex === -1) {
    throw appError_('ERROR', 'この材料は出庫中ではありません（既に返却・使い切りされた可能性があります）。「最新にする」を押してください。');
  }
  var o = data[rowIndex];
  if (String(o[11] || '').trim() !== name) {
    throw appError_('FORBIDDEN', 'この材料はご本人が出庫中のものではないため、使い切り処理できません。');
  }

  // 使い切りシートへ（A〜Q）
  var isOffcut = String(o[8]) === '1';
  var dest = getZairyoSheet_('使い切り');
  var head = dest.getRange(1, 16, 1, 2);
  var hv = head.getValues()[0];
  if (String(hv[0]).trim() !== '使い切り日' || String(hv[1]).trim() !== '使い切り処理') head.setValues([['使い切り日', '使い切り処理']]);
  // ★材料入出庫システム（別のGAS・ロックも別）も同じシートに書くため、appendRow で目印を書いて
  //   行を確保してから中身を書く（同時に書いても同じ行に重ならないように）
  var token = '__RESERVE__' + Utilities.getUuid();
  dest.appendRow([token]);
  var hit = dest.getRange(1, 1, dest.getLastRow(), 1).createTextFinder(token).matchEntireCell(true).findNext();
  if (!hit) throw appError_('ERROR', '使い切りシートへの書き込み位置が見つかりませんでした。もう一度お試しください。');
  var destRow = hit.getRow();
  [1, 2, 5, 6, 8, 10, 13, 16].forEach(function (c) { dest.getRange(destRow, c).setNumberFormat('@'); });
  dest.getRange(destRow, 1, 1, 17).setValues([[
    o[0], o[1], o[2], o[3], o[4], o[5], isOffcut ? '' : (Number(o[6]) || 0), o[7], o[8], o[9],
    '出庫中', o[11], o[12], o[13], o[14],
    Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd'), '材料管理アプリ'
  ]]);
  if (String(dest.getRange(destRow, 1).getValue()) !== id) throw appError_('ERROR', '使い切りシートへのコピーに失敗しました。');
  zLengthFormat_(dest, 4); // 長さはカンマ付き（2,000）

  // 材料システム側の操作とはロックが別なので、消す直前に行がずれていないか確かめる
  var cur = outSheet.getRange(rowIndex + 1, 1).getValue();
  if (String(cur) !== id) {
    var again = outSheet.getDataRange().getValues();
    rowIndex = -1;
    for (var k = 1; k < again.length; k++) { if (String(again[k][0]) === id) { rowIndex = k; break; } }
  }
  if (rowIndex !== -1) outSheet.deleteRow(rowIndex + 1);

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

/* ============================================================
 * システムロック（材料入出庫システムの左下のボタンで切り替える）
 *   印は材料入出庫システムのスプレッドシートの「デベロッパー メタデータ」（シートには出ない隠しメモ）。
 *   キーは gas/Main.gs の SYSTEM_LOCK_KEY と同じ。このアプリはロック／解除はせず、読むだけ。
 * ========================================================== */
var SYSTEM_LOCK_KEY = 'zairyo_system_lock';

function readSystemLock_() {
  var ss = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID);
  var found = ss.createDeveloperMetadataFinder().withKey(SYSTEM_LOCK_KEY).find();
  if (!found.length) return { locked: false, since: '' };
  var since = '';
  try { since = String(JSON.parse(found[0].getValue() || '{}').since || ''); } catch (e) {}
  return { locked: true, since: since };
}

function assertSystemUnlocked_() {
  if (readSystemLock_().locked) {
    throw appError_('LOCKED', '現在システムロック中です（棚卸しのため、入出庫などの操作を止めています）。');
  }
}

/* ============================================================
 * 棚卸し（初年度用）
 *  ・開始：パスワード（スクリプトプロパティ TANA_PASSWORD）＋システムロック中であること。
 *          最初の1人が開始したときだけ、保管ファイル（下の「保管」）に在庫マスタのコピー（在庫マスタ自体は名前も中身もそのまま）と
 *          「棚卸し入力」シートを作り、棚卸し中の状態にする。後の人は、そのまま入力に参加するだけ。
 *  ・入力：各タブレットは手元に保存し、数件ごとに裏で tanaSave_ で「棚卸し入力」シートへ送る。
 *  ・同時入力：規格の排他はしない（2026-12-22 やめた）。保存の前に tanaDupCheck_ で、ほかの端末に同じ規格・ロットNo・手配番号の入力があれば画面でポップアップを出す（追加すると確定のとき1行に合算）。
 *  ・確定：tanaConfirm_ で「棚卸し入力」から在庫マスタ（シート名はそのまま）の中身を作り直す。ロックは外さない（材料入出庫システムで手動解除）。
 *  ・保管：コピー・入力シートは材料入出庫システムではなく、保管フォルダ（スクリプトプロパティ TANA_FOLDER）に作る保管ファイル「棚卸し_yyyyMMdd」に入れる。
 *          中身：在庫マスタ_yyyyMMdd（開始時のコピー）／棚卸し入力_yyyyMMdd（開始時に作る）／在庫マスタ_yyyyMMdd_確定後（確定時のコピー）
 * ========================================================== */
var TANA = {
  INPUT_SHEET: '棚卸し入力',
  SESSION_PROP: 'TANA_SESSION',
  PASSWORD_PROP: 'TANA_PASSWORD',
  PEND_PROP: 'TANA_PEND', // 端末ごとの未送信の件数（確定の前に、ほかの端末に未送信が残っていないかを見る）
  // 棚卸しの保管ファイル（棚卸し_yyyyMMdd）を作るフォルダ。材料入出庫システムのスプレッドシートを増やさないため。
  // スクリプトプロパティ TANA_FOLDER にフォルダのURL（またはID）を入れると、そちらを使う。無ければ FOLDER_ID
  FOLDER_PROP: 'TANA_FOLDER',
  FOLDER_ID: '1NJdabt1L5jI2z_TIObn9Ag_eFAXariB_',
  CLAIM_TTL: 180,
  HEAD: ['入力ID', '行', '種別', 'キー', '材質', '径', '長さ', '公差', '厚さ', '本数', '手配番号', 'ロットNo', '入力者', '端末', '更新日時', '付随手配番号']
};
var TANA_COL = { id: 0, line: 1, kind: 2, key: 3, mat: 4, dia: 5, len: 6, tol: 7, thk: 8, count: 9, job: 10, lot: 11, name: 12, device: 13, at: 14, subs: 15 };

/*
 * 付随の手配番号（共用手配）：1本の材料から図面が数枚分とれるとき、代表の手配番号（例 12.1-1）に付随番号（12.1-2、12.1-3）を付ける。
 * 入力シートの「付随手配番号」列にカンマ区切りで持ち、棚卸しを確定するときに「共用手配」シート（A=代表 B=付随 C=登録日 D=登録者）へ書く。
 * 材料入出庫システム側（JobGroup.gs）と同じシート・同じ決まり：付随番号は、ほかの番号とぶつかっても登録できる（確認は出さない）。
 * 同じ代表に同じ付随番号は2つ入らない。
 */
var TANA_JOB_RE_ = /^(\d{1,2})\.(\d{1,2})-(\d+)$/;
var TANA_GROUP_SHEET_ = '共用手配';

/** 付随番号の入力（数字だけ、またはフル表記）を、代表番号をもとにフル表記にそろえる。形式が合わないものは捨てる */
function tanaSubsClean_(rep, subs) {
  var r = tanaHalf_(rep), out = [];
  if (!TANA_JOB_RE_.test(r)) return out;
  var m = TANA_JOB_RE_.exec(r);
  (subs || []).forEach(function (x) {
    var v = tanaHalf_(x).replace(/\s/g, '');
    if (/^\d+$/.test(v)) v = m[1] + '.' + m[2] + '-' + Number(v);
    if (!TANA_JOB_RE_.test(v) || v === r || out.indexOf(v) >= 0) return;
    out.push(v);
  });
  return out;
}

/** 在庫マスタ・出庫中にいま手配番号（J列）として載っているものの集合 */
function tanaGroupLive_(ss) {
  var live = {};
  ['在庫マスタ', '出庫中'].forEach(function (n) {
    try {
      var sh = ss.getSheetByName(n);
      if (!sh || sh.getLastRow() < 2) return;
      sh.getRange(2, 10, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { var j = tanaHalf_(r[0]); if (j) live[j] = true; });
    } catch (e) {}
  });
  return live;
}

/** 共用手配シートの全行（無ければ作らずに空）。[{row, rep, sub}] */
function tanaGroupRows_(ss) {
  var sh = ss.getSheetByName(TANA_GROUP_SHEET_);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().map(function (r, i) { return { row: i + 2, rep: tanaHalf_(r[0]), sub: tanaHalf_(r[1]) }; })
    .filter(function (x) { return x.rep && x.sub; });
}

function tanaNow_() { return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'); }

function tanaSession_() {
  var v = PropertiesService.getScriptProperties().getProperty(TANA.SESSION_PROP);
  try { return v ? JSON.parse(v) : null; } catch (e) { return null; }
}

// user を渡すと、その人が今回の棚卸しで最初に付けた端末名（me.label）も返す。参加者の一覧（メールアドレス）は返さない
function tanaStatus_(user) {
  var lock = readSystemLock_();
  var s = tanaSession_();
  var pub = null, me = null;
  if (s && s.active) {
    pub = {};
    Object.keys(s).forEach(function (k) { if (k !== 'members') pub[k] = s[k]; });
    var m = user && s.members && s.members[String(user.email || '').toLowerCase()];
    if (m) me = { label: m.label };
  }
  var last = null;
  if (s && !s.active) { last = {}; Object.keys(s).forEach(function (k) { if (k !== 'members') last[k] = s[k]; }); }
  return { systemLocked: lock.locked, lockSince: lock.since, session: pub, last: last, me: me };
}

function tanaRequireActive_() {
  var st = tanaStatus_();
  if (!st.systemLocked) throw appError_('ERROR', 'システムロックが解除されています。材料入出庫システムでロックしてから続けてください。');
  if (!st.session) throw appError_('ERROR', '棚卸しが開始されていません。');
  return st;
}

// 全角英数字→半角、空白を除く（受入登録の材質名の扱いと同じ）
function tanaNormMat_(v) {
  return String(v == null ? '' : v)
    .replace(/[Ａ-Ｚａ-ｚ０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
    .replace(/[\s　]/g, '');
}
/**
 * 長さの列をカンマ付き（2,000）の表示にする。会社別シートと同じ書式（#,##0）。値は数値のまま（表示だけ）。
 * 材料入出庫システムの ensureLengthFormat_ と同じ。列全体（2行目〜最後）に当てる
 */
function zLengthFormat_(sheet, col) {
  var n = sheet.getMaxRows() - 1;
  if (n > 0) sheet.getRange(2, col, n, 1).setNumberFormat('#,##0');
}

function tanaHalf_(v) {
  return String(v == null ? '' : v)
    .replace(/[Ａ-Ｚａ-ｚ０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
    .replace(/[．]/g, '.').replace(/[－ー―‐]/g, '-').trim();
}

function tanaStart_(user, password, deviceLabel) {
  var expected = PropertiesService.getScriptProperties().getProperty(TANA.PASSWORD_PROP);
  if (!expected) throw appError_('ERROR', '棚卸しのパスワードがまだ設定されていません（ログイン用GASのスクリプトプロパティ TANA_PASSWORD）。');
  if (String(password || '') !== expected) throw appError_('ERROR', 'パスワードが違います。');
  if (!readSystemLock_().locked) throw appError_('ERROR', '先に材料入出庫システムでシステムロックしてから、棚卸しを開始してください。');

  withLock_(function () {
    var s = tanaSession_();
    // 参加者ごとの端末名：同じメールアドレスで入り直したときは、最初に付けた名前のまま参加する
    var email = String(user.email || '').toLowerCase();
    var known = s && s.active && s.members && s.members[email];
    var label = String(deviceLabel || '').trim();
    if (!known && !label) throw appError_('ERROR', 'この端末の名前を入れてください（例：タブレット1）。');
    if (!s || !s.active) { s = tanaCreateSession_(user); tanaPendReset_(); } // 最初の1人：コピーと入力シートを作る（後の人は参加するだけ）
    s.members = s.members || {};
    if (!known) s.members[email] = { name: user.name, label: label, at: tanaNow_() };
    PropertiesService.getScriptProperties().setProperty(TANA.SESSION_PROP, JSON.stringify(s));
  });
  return tanaStatus_(user);
}

// 最初の1人が開始したとき：保管フォルダに「棚卸し_yyyyMMdd」を作り、在庫マスタのコピーと入力シートを入れる
function tanaCreateSession_(user) {
  var ss = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID);
  var stock = ss.getSheetByName('在庫マスタ');
  if (!stock) throw appError_('ERROR', '在庫マスタシートが見つかりません。');
  var ymd = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
  var folder = tanaFolder_();
  var base = '棚卸し_' + ymd, name = base, i = 2;
  while (folder.getFilesByName(name).hasNext()) name = base + '_' + (i++); // 同じ日にもう一度開始したとき
  var book = SpreadsheetApp.create(name);
  try {
    DriveApp.getFileById(book.getId()).moveTo(folder);
    var blank = book.getSheets()[0];
    var copyName = '在庫マスタ_' + ymd;
    stock.copyTo(book).setName(copyName); // 在庫マスタ自体はそのまま。開始時点の中身を残すだけ
    var inputName = TANA.INPUT_SHEET + '_' + ymd; // 開始した時点で日付付き（在庫マスタのコピーとそろえる）
    tanaInputSheet_(book, inputName);
    book.deleteSheet(blank); // 新しいファイルに最初からある空のシート
  } catch (e) {
    try { DriveApp.getFileById(book.getId()).setTrashed(true); } catch (e2) {} // 作りかけは残さない
    throw e;
  }
  return {
    active: true, startedAt: tanaNow_(), startedBy: user.name, ymd: ymd, copyName: copyName, inputName: inputName,
    archiveId: book.getId(), archiveName: name, archiveUrl: book.getUrl(), members: {}
  };
}

// 今回の棚卸しの入力シート（create=true なら無ければ作る）。日付付きの名前より前に始めた棚卸しは「棚卸し入力」
function tanaInputOf_(session, create) {
  var s = session || tanaSession_();
  var book = tanaBook_(s);
  var name = (s && s.inputName) || TANA.INPUT_SHEET;
  return create ? tanaInputSheet_(book, name) : book.getSheetByName(name);
}

/**
 * 棚卸しアプリにログインしたときに呼ぶ：棚卸し中なら、保管ファイルとその中のシートがあるかを確かめ、無ければ作り直す。
 *  ・保管ファイル：記録しているIDで開けない（削除・ゴミ箱）ときは、保管フォルダで同じ日付の名前（棚卸し_yyyyMMdd）を探し、
 *                  それも無ければ同じ名前で新しく作る
 *  ・在庫マスタ_yyyyMMdd：無ければ今の在庫マスタからコピーする（棚卸し中はロックで在庫マスタは動かないので、開始時と同じ中身）
 *  ・棚卸し入力_yyyyMMdd：無ければ空で作り、rebuiltAt を更新する（各タブレットが手元の入力を全部送り直す合図）
 * 戻り値：{ fixed: ['file' | 'found' | 'copy' | 'input', ...] }（何もしなければ空）
 */
function tanaEnsureFiles_() {
  var s0 = tanaSession_();
  if (!s0 || !s0.active || !s0.archiveName) return { fixed: [] }; // 棚卸し中でない／保管ファイルを使う前に始めた棚卸し
  return withLock_(function () {
    var s = tanaSession_();
    if (!s || !s.active) return { fixed: [] };
    var fixed = [], book = null, blank = null;
    try { if (!DriveApp.getFileById(s.archiveId).isTrashed()) book = SpreadsheetApp.openById(s.archiveId); } catch (e) {}
    if (!book) {
      var folder = tanaFolder_();
      var it = folder.getFilesByName(s.archiveName); // 日付の名前で探す
      while (!book && it.hasNext()) {
        var f = it.next();
        if (!f.isTrashed()) { book = SpreadsheetApp.openById(f.getId()); fixed.push('found'); }
      }
      if (!book) {
        book = SpreadsheetApp.create(s.archiveName);
        DriveApp.getFileById(book.getId()).moveTo(folder);
        blank = book.getSheets()[0];
        fixed.push('file');
      }
      s.archiveId = book.getId(); s.archiveUrl = book.getUrl();
    }
    if (s.mode !== 'add' && !book.getSheetByName(s.copyName)) { // 追加入力のときは確定後の在庫マスタなので、開始時のコピーは作り直さない
      var stock = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID).getSheetByName('在庫マスタ');
      if (!stock) throw appError_('ERROR', '在庫マスタシートが見つかりません。');
      stock.copyTo(book).setName(s.copyName);
      fixed.push('copy');
    }
    var inputName = s.inputName || TANA.INPUT_SHEET;
    if (!book.getSheetByName(inputName)) {
      tanaInputSheet_(book, inputName);
      s.rebuiltAt = tanaNow_() + ' ' + Utilities.getUuid().slice(0, 8); // タブレットに送り直してもらう合図
      fixed.push('input');
    }
    if (blank) book.deleteSheet(blank);
    if (fixed.length) PropertiesService.getScriptProperties().setProperty(TANA.SESSION_PROP, JSON.stringify(s));
    return { fixed: fixed };
  });
}

// 保管フォルダ（スクリプトプロパティ TANA_FOLDER のURL／ID。無ければ TANA.FOLDER_ID）
function tanaFolder_() {
  var v = String(PropertiesService.getScriptProperties().getProperty(TANA.FOLDER_PROP) || '').trim();
  var m = v.match(/folders\/([A-Za-z0-9_-]+)/); // URL ならIDだけ取り出す
  var id = m ? m[1] : (v || TANA.FOLDER_ID);
  try {
    return DriveApp.getFolderById(id);
  } catch (e) {
    throw appError_('ERROR', '棚卸しの保管フォルダを開けません（スクリプトプロパティ ' + TANA.FOLDER_PROP + ' のURLと、フォルダの編集権限を確認してください）。');
  }
}

// 入力シートがあるスプレッドシート（保管ファイル。保管ファイルを作る前に始めた棚卸しなら材料入出庫システム）
function tanaBook_(session) {
  var s = session || tanaSession_();
  return SpreadsheetApp.openById(s && s.archiveId ? s.archiveId : ZAIRYO_SPREADSHEET_ID);
}

/** GASエディタで1回だけ実行して、ドライブ（保管フォルダ）を使う権限を許可する。フォルダ名が出れば OK */
function tanaAuthorizeDrive() {
  var f = tanaFolder_();
  Logger.log('保管フォルダ：' + f.getName() + '（' + f.getUrl() + '）');
}

// 同じ名前のシートがあれば _2, _3… を付ける（同じ日に開始し直したときなど）
function tanaUniqueName_(ss, base) {
  var name = base, i = 2;
  while (ss.getSheetByName(name)) name = base + '_' + (i++);
  return name;
}

function tanaInputSheet_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, TANA.HEAD.length).setValues([TANA.HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function tanaReadRows_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  // 前の形の入力シート（15列）にも対応：足りない列は空欄にそろえる
  var w = Math.min(TANA.HEAD.length, sh.getMaxColumns());
  var vals = sh.getRange(2, 1, last - 1, w).getDisplayValues();
  if (w < TANA.HEAD.length) vals.forEach(function (r) { while (r.length < TANA.HEAD.length) r.push(''); });
  return vals;
}

/**
 * 材質・径の候補と、過去の入庫（会社別シート）からの長さ・公差・厚さの候補。
 * 戻り値：{ 材質（通称名）: { 径（無ければ"0"）: [[長さ, 公差, 厚さ], ...よく入った順] } }
 * 長さはカンマを外してそろえる（会社別シートの「2,000」と「2000」は同じ候補）。公差の空欄は一般公差。回数は並べ替えにだけ使い、画面には出さない
 */
var TANA_CAND_CACHE_KEY = 'tana_cand2'; // 中身の形を変えたら名前を変える（古い形が10分残らないように）
function tanaCandidates_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get(TANA_CAND_CACHE_KEY);
  if (hit) return JSON.parse(hit);

  var ss = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID);
  var alias = {}, names = [], nameSeen = {};
  var as = ss.getSheetByName('材料通称名');
  if (as && as.getLastRow() >= 2) {
    as.getRange(2, 1, as.getLastRow() - 1, 2).getValues().forEach(function (r) {
      var a = tanaNormMat_(r[0]), b = String(r[1] || '').trim();
      if (a && b) alias[a] = b;
      if (b && !nameSeen[b]) { nameSeen[b] = true; names.push(b); } // 材質の候補は「材料通称名」のB列（通称名）から取る
    });
  }
  var vendors = [];
  var vs = ss.getSheetByName('業者マスタ');
  if (vs && vs.getLastRow() >= 2) {
    vendors = vs.getRange(2, 1, vs.getLastRow() - 1, 1).getValues()
      .map(function (r) { return String(r[0] || '').trim(); }).filter(function (v) { return v; });
  }
  var map = {};
  vendors.forEach(function (v) {
    var sh = ss.getSheetByName(v);
    if (!sh || sh.getLastRow() < 3) return;
    sh.getRange(3, 4, sh.getLastRow() - 2, 5).getDisplayValues().forEach(function (r) { // D:材質 E:径 F:長さ G:公差 H:厚さ
      var raw = tanaNormMat_(r[0]);
      if (!raw) return;
      var mat = alias[raw] || raw;
      var dia = tanaHalf_(r[1]).replace('φ', '') || '0';
      var len = tanaHalf_(r[2]).replace(/,/g, ''); // 2,000 → 2000
      var tol = tanaTolFromHistory_(r[3]);
      var thk = tanaHalf_(r[4]).replace(/[^0-9A-Za-z.]/g, '');
      var k = len + '|' + tol + '|' + thk;
      map[mat] = map[mat] || {};
      map[mat][dia] = map[mat][dia] || {};
      map[mat][dia][k] = (map[mat][dia][k] || 0) + 1;
    });
  });
  var out = {};
  // 材質の一覧は、材料通称名のB列にある通称名すべて。会社別シートに受入の履歴がない材質は、径などの候補が空（{}）になる
  names.forEach(function (n) { out[n] = {}; });
  Object.keys(map).forEach(function (mat) {
    if (!nameSeen[mat]) return; // 通称名にない材質（履歴だけにある名前）は一覧に出さない
    out[mat] = {};
    Object.keys(map[mat]).forEach(function (dia) {
      out[mat][dia] = Object.keys(map[mat][dia]).map(function (k) {
        var p = k.split('|');
        return [p[0], p[1], p[2], map[mat][dia][k]];
      }).sort(function (a, b) { return b[3] - a[3]; })
        .map(function (x) { return x.slice(0, 3); }); // 回数は並べ替えだけに使う
    });
  });
  var json = JSON.stringify(out);
  if (json.length < 95000) cache.put(TANA_CAND_CACHE_KEY, json, 600);
  return out;
}

// 会社別シートの公差を候補用に整える。昔の記録には「0」「1」「2」のような数字1つだけの値があり、
// そのまま整えると「-1-0」などになってしまうので、上下2つの値がそろっているものだけ使う。「0-0」も公差なし扱い
function tanaTolFromHistory_(v) {
  var s = String(v == null ? '' : v)
    .replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
    .replace(/[．]/g, '.').replace(/[＋]/g, '+').replace(/[－ー―−‐‑‒–—]/g, '-').replace(/\s+/g, '')
    .replace(/[\/／]/g, ''); // 「-12/-30」のようにスラッシュで区切ってある記録は、「-12-30」と同じ（上下の値の区切りとして読む）
  if (!/[\d.][+\-]/.test(s)) return ''; // 数字1つだけ（区切りの＋－が無い）
  var t = fmtTolerance_(s);
  return t === '0-0' ? '' : t;
}

/**
 * 確認用（読み取りだけ・何も書き換えない）：会社別シートの材質のうち、材料通称名のA列に載っていないものと、
 * 材料通称名のB列（通称名）のうち会社別シートに履歴が一つもないものを数える。GASのエディタから実行して、ログ（または戻り値）で見る。
 */
function diagMaterialNames() {
  var ss = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID);
  var alias = {}, bNames = {};
  var as = ss.getSheetByName('材料通称名');
  as.getRange(2, 1, as.getLastRow() - 1, 2).getValues().forEach(function (r) {
    var a = tanaNormMat_(r[0]), b = String(r[1] || '').trim();
    if (a && b) { alias[a] = b; bNames[b] = 0; }
  });
  var unmapped = {}, rows = 0, mappedRows = 0, skipped = 0;
  // 諸経費の行（運賃・立替運賃・送料・梱包、諸経費種別マスタに登録された名目）と月計の行は材質ではないので数えない
  var miscWords = ['立替運賃', '運賃', '送料', '梱包', '月計'];
  var ms = ss.getSheetByName('諸経費種別マスタ');
  if (ms && ms.getLastRow() >= 2) ms.getRange(2, 1, ms.getLastRow() - 1, 1).getValues().forEach(function (r) { var t = String(r[0] || '').trim(); if (t) miscWords.push(t); });
  var vs = ss.getSheetByName('業者マスタ');
  var vendors = vs.getRange(2, 1, vs.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0] || '').trim(); }).filter(function (v) { return v; });
  vendors.forEach(function (v) {
    var sh = ss.getSheetByName(v);
    if (!sh || sh.getLastRow() < 3) return;
    sh.getRange(3, 4, sh.getLastRow() - 2, 1).getDisplayValues().forEach(function (r) {
      var raw = tanaNormMat_(r[0]);
      if (!raw) return;
      if (miscWords.some(function (w) { return raw.indexOf(w) !== -1; })) { skipped++; return; }
      rows++;
      if (alias[raw]) { mappedRows++; bNames[alias[raw]]++; }
      else unmapped[raw] = (unmapped[raw] || 0) + 1;
    });
  });
  var um = Object.keys(unmapped).sort(function (a, b) { return unmapped[b] - unmapped[a]; }).map(function (k) { return k + ' ×' + unmapped[k]; });
  var noHist = Object.keys(bNames).filter(function (n) { return bNames[n] === 0; });
  var out = { 除外した諸経費と月計の行: skipped, 会社別シートの材質の行数: rows, 通称名に変換できた行: mappedRows, 通称名に載っていない材質の種類: um.length, 通称名に載っていない材質: um,
    通称名の種類: Object.keys(bNames).length, 履歴のない通称名の数: noHist.length, 履歴のない通称名: noHist };
  Logger.log(JSON.stringify(out, null, 1));
  return out;
}

function tanaClaimCacheKey_(key) {
  return 'tana_claim_' + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(key), Utilities.Charset.UTF_8));
}

/**
 * 昔の排他（入力中の規格を押さえる）。今は排他しない：いつも ok を返すだけ（古い画面が呼んでも止めないため）。
 * 代わりに、保存の前に tanaDupCheck_ で、ほかの端末の同じ入力を知らせる
 */
function tanaClaim_(user, deviceId, deviceLabel, key) {
  tanaRequireActive_();
  return { ok: true, others: [] };
}

/**
 * 保存の前の重複チェック：ほかの端末の入力に、「同じ規格・ロットNo・手配番号」（端材は同じ規格・長さ・ロットNo・手配番号）があるかを返す。
 * item: { id, kind:'std'|'new'|'off', key, lines:[{job,count,lot}] | rows:[{len,lot,job}] }
 * 戻り値：{ matches: [{ name, label, at, lot, job, count, len }] }（自分の端末の入力は数えない。同じ端末は上書きなので）
 */
function tanaDupCheck_(deviceId, deviceLabel, item) {
  tanaRequireActive_();
  var sh = tanaInputOf_();
  var matches = [];
  if (!sh || !item || !item.key) return { matches: matches };
  var rows = tanaReadRows_(sh).filter(function (r) { return r[TANA_COL.key] === String(item.key) && r[TANA_COL.device] !== (deviceLabel || deviceId) && r[TANA_COL.id] !== item.id; });
  // 入力シートの「端末」列には、端末名（無ければ端末ID）が入っている。同じ端末の入力は重複としない
  if (item.kind === 'off') {
    var seen = {};
    (item.rows || []).forEach(function (m) {
      var len = tanaHalf_(m.len), lot = tanaHalf_(m.lot), job = tanaHalf_(m.job);
      rows.forEach(function (r) {
        if (r[TANA_COL.kind] !== '端材' || r[TANA_COL.len] !== len || r[TANA_COL.lot] !== lot || r[TANA_COL.job] !== job) return;
        var k = r[TANA_COL.id] + '|' + r[TANA_COL.line];
        if (seen[k]) return; seen[k] = true;
        matches.push({ name: r[TANA_COL.name], label: r[TANA_COL.device], at: r[TANA_COL.at], lot: lot, job: job, count: 1, len: len });
      });
    });
    return { matches: matches };
  }
  (item.lines || []).forEach(function (l) {
    var lot = tanaHalf_(l.lot != null ? l.lot : item.lot), job = tanaHalf_(l.job);
    var byDev = {};
    rows.forEach(function (r) {
      if (r[TANA_COL.kind] === '端材' || r[TANA_COL.lot] !== lot || r[TANA_COL.job] !== job) return;
      var o = byDev[r[TANA_COL.device]] = byDev[r[TANA_COL.device]] || { name: r[TANA_COL.name], label: r[TANA_COL.device], at: r[TANA_COL.at], lot: lot, job: job, count: 0 };
      o.count += Number(r[TANA_COL.count]) || 0;
      if (r[TANA_COL.at] > o.at) o.at = r[TANA_COL.at];
    });
    Object.keys(byDev).forEach(function (d) { matches.push(byDev[d]); });
  });
  return { matches: matches };
}

function tanaRelease_(deviceId, keys) {
  var cache = CacheService.getScriptCache();
  (keys || []).forEach(function (key) {
    var ck = tanaClaimCacheKey_(key);
    var cur = cache.get(ck);
    if (cur && JSON.parse(cur).device === deviceId) cache.remove(ck);
  });
  return { ok: true };
}

var TANA_KIND_LABEL = { std: '定尺', 'new': '新規', off: '端材' };

/*
 * 新規タブで初めて出てきた材質を、材料通称名シートのB列（通称名）に足す（A列＝受入名称は空欄。記録なし返却と同じ形）。
 * 確定のときに呼ぶ（入力の途中で消した材質まで登録しないように）。
 * 材料入出庫システムの上部のお知らせ「受入名称が未登録の通称名」に「棚卸し 日付」と出すため、足した名前と日付を
 * スプレッドシートの開発者用メタデータ（TANA_NEW_ALIAS_KEY）に残す。★材料入出庫システム（gas/Outgoing.gs）も同じキーを読む。
 */
var TANA_NEW_ALIAS_KEY = 'zairyo_tana_new_alias';
function tanaRegisterNewMats_(inputRows) {
  var sh = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID).getSheetByName('材料通称名');
  if (!sh) return [];
  var known = {};
  var last = sh.getLastRow(), lastFilled = 1;
  if (last >= 2) sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (r, i) {
    var a = String(r[0] || '').trim(), b = String(r[1] || '').trim();
    if (a) known[tanaMatKey_(a)] = true;
    if (b) known[tanaMatKey_(b)] = true;
    if (a || b) lastFilled = i + 2;
  });
  var added = [];
  inputRows.forEach(function (r) {
    if (r[TANA_COL.kind] !== TANA_KIND_LABEL['new']) return;
    var m = String(r[TANA_COL.mat] || '').trim(), k = tanaMatKey_(m);
    if (!m || known[k]) return;
    known[k] = true; added.push(m);
  });
  if (!added.length) return [];
  // A列・B列で最後に名前が入っている行のすぐ下から書く（材料入出庫システムの appendAliasRow_ と同じ考え方）
  var start = lastFilled + 1, n = added.length;
  if (start + n - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), start + n - 1 - sh.getMaxRows());
  var rg = sh.getRange(start, 1, n, 2);
  rg.setNumberFormat('@');
  rg.setValues(added.map(function (m) { return ['', m]; }));
  rg.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  // お知らせ用の記録（名前と日付）
  var ss = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID);
  var found = ss.createDeveloperMetadataFinder().withKey(TANA_NEW_ALIAS_KEY).find();
  var list = [];
  try { list = found.length ? JSON.parse(found[0].getValue() || '[]') : []; } catch (e) { list = []; }
  var day = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  added.forEach(function (m) { if (!list.some(function (x) { return x.name === m; })) list.push({ name: m, date: day }); });
  if (found.length) found[0].setValue(JSON.stringify(list));
  else ss.addDeveloperMetadata(TANA_NEW_ALIAS_KEY, JSON.stringify(list), SpreadsheetApp.DeveloperMetadataVisibility.DOCUMENT);
  return added;
}

/**
 * タブレットから届いた入力をまとめて「棚卸し入力」シートに反映する（入力IDごとに置き換え。deleted なら消す）。
 * items: [{ id, kind:'std'|'new'|'off', key, mat, dia, len, tol, thk, lot, lines:[{job,count}], rows:[{len,lot,job}], deleted }]
 * 戻り値：{ saved: [id...], rejected: [{id, msg}] }
 */
function tanaSave_(user, deviceId, deviceLabel, items) {
  tanaRequireActive_();
  var cache = CacheService.getScriptCache();
  return withLock_(function () {
    var sh = tanaInputOf_(null, true);
    var rows = tanaReadRows_(sh);
    var saved = [], rejected = [], touched = {}, add = [];
    var aliasIdx = tanaAliasIndex_();
    var at = tanaNow_();

    (items || []).forEach(function (it) {
      var id = String(it.id || '');
      if (!id) return;
      touched[id] = true;
      saved.push(id);
      if (it.deleted) return;
      var kind = TANA_KIND_LABEL[it.kind] || '定尺';
      var matName = tanaMatName_(it.mat, aliasIdx);
      var base = function (n, len, count, job, lot, subs) {
        return [id, String(n), kind, String(it.key || ''), matName, tanaHalf_(it.dia), tanaHalf_(len),
          fmtTolerance_(it.tol), tanaHalf_(it.thk), count === '' ? '' : String(count), tanaHalf_(job), tanaHalf_(lot),
          user.name, deviceLabel || deviceId, at, tanaHalf_(job) ? tanaSubsClean_(job, subs).join(',') : ''];
      };
      if (it.kind === 'off') {
        (it.rows || []).forEach(function (r, i) { if (tanaHalf_(r.len)) add.push(base(i + 1, r.len, '', r.job, r.lot, r.subs)); });
      } else {
        (it.lines || []).forEach(function (l, i) {
          var n = Math.floor(Number(l.count) || 0);
          if (n > 0) add.push(base(i + 1, it.len, n, l.job, l.lot != null ? l.lot : it.lot, l.subs)); // ロットNoは内訳の行ごと（前の形の入力は規格ごとの it.lot）
        });
      }
    });

    var keep = rows.filter(function (r) { return !touched[r[TANA_COL.id]]; });
    var all = keep.concat(add);
    // 前の形の入力シート（15列）は、列と見出しを足す（付随手配番号）
    if (sh.getMaxColumns() < TANA.HEAD.length) sh.insertColumnsAfter(sh.getMaxColumns(), TANA.HEAD.length - sh.getMaxColumns());
    if (!sh.getRange(1, TANA.HEAD.length).getValue()) sh.getRange(1, TANA.HEAD.length).setValue(TANA.HEAD[TANA.HEAD.length - 1]).setFontWeight('bold');
    var last = sh.getLastRow();
    if (last >= 2) sh.getRange(2, 1, last - 1, TANA.HEAD.length).clearContent();
    if (all.length) {
      sh.getRange(2, 1, all.length, TANA.HEAD.length).setNumberFormat('@').setValues(all);
    }
    // 保存した規格は、ほかの台でも開けるようにする
    tanaRelease_(deviceId, (items || []).map(function (it) { return it.key; }));
    return { saved: saved, rejected: rejected };
  });
}


/**
 * 棚卸しの確定：付随番号を「共用手配」シートに書く（シートが無ければ作る）。
 * b：tanaBuildStockRows_ の結果（定尺・端材。それぞれ job と subs を持つ）。
 * 戻り値：{ added: 足した件数, skipped: [ぶつかって書けなかった付随番号の説明] }。失敗しても棚卸しの確定は止めない。
 */
function tanaGroupRegister_(ss, b, userName) {
  var res = { added: 0, skipped: [] };
  try {
    var pairs = [], jobs = {};
    b.std.concat(b.off).forEach(function (x) {
      if (!x.job) return;
      jobs[x.job] = true;
      (x.subs || []).forEach(function (sub) { if (!pairs.some(function (p) { return p[0] === x.job && p[1] === sub; })) pairs.push([x.job, sub]); });
    });
    if (!pairs.length) return res;
    var sh = ss.getSheetByName(TANA_GROUP_SHEET_);
    if (!sh) {
      sh = ss.insertSheet(TANA_GROUP_SHEET_);
      sh.getRange(1, 1, 1, 4).setValues([['代表手配番号', '付随手配番号', '登録日', '登録者']]).setFontWeight('bold');
      sh.getRange(1, 1, sh.getMaxRows(), 3).setNumberFormat('@');
      sh.setFrozenRows(1);
    }
    var rows = tanaGroupRows_(ss);
    var today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
    var append = [];
    // 付随番号は、ほかの手配番号・ほかの代表の付随と同じ番号でも登録する。同じ代表・同じ付随の組が、もう書いてあれば足さない
    pairs.forEach(function (p) {
      if (rows.some(function (x) { return x.rep === p[0] && x.sub === p[1]; })) return;
      append.push([p[0], p[1], today, userName || '']);
    });
    if (append.length) {
      sh.getRange(sh.getLastRow() + 1, 1, append.length, 4).setNumberFormat('@').setValues(append);
      res.added = append.length;
    }
    CacheService.getScriptCache().remove('checkoutInitialData');
  } catch (e) {
    res.skipped.push('共用手配への記録に失敗しました：' + e);
  }
  return res;
}

/** 「棚卸し入力」から、在庫マスタに入る行を作る（定尺は同じ規格・手配番号・ロットNoをまとめる） */
function tanaBuildStockRows_(rows) {
  var std = {}, order = [], off = [];
  // src：この行のもとになった入力（「確定」タブから消すときの目印。ID・行番号・入力した人・端末・本数）
  var srcOf = function (r) { return { id: r[TANA_COL.id], line: r[TANA_COL.line], count: Number(r[TANA_COL.count]) || 0, name: r[TANA_COL.name], device: r[TANA_COL.device] }; };
  var subsOf = function (r) { return String(r[TANA_COL.subs] || '').split(',').map(function (x) { return tanaHalf_(x); }).filter(function (x) { return x; }); };
  rows.forEach(function (r) {
    if (r[TANA_COL.kind] === '端材') {
      off.push({ mat: r[TANA_COL.mat], dia: r[TANA_COL.dia], len: r[TANA_COL.len], tol: r[TANA_COL.tol], thk: r[TANA_COL.thk], job: r[TANA_COL.job], lot: r[TANA_COL.lot], subs: subsOf(r), src: [srcOf(r)] });
      return;
    }
    var k = [r[TANA_COL.mat], r[TANA_COL.dia], r[TANA_COL.len], r[TANA_COL.tol], r[TANA_COL.thk], r[TANA_COL.job], r[TANA_COL.lot]].join('|');
    if (!std[k]) {
      std[k] = { mat: r[TANA_COL.mat], dia: r[TANA_COL.dia], len: r[TANA_COL.len], tol: r[TANA_COL.tol], thk: r[TANA_COL.thk],
        job: r[TANA_COL.job], lot: r[TANA_COL.lot], count: 0, subs: [], src: [] };
      order.push(k);
    }
    subsOf(r).forEach(function (x) { if (std[k].subs.indexOf(x) < 0) std[k].subs.push(x); });
    std[k].src.push(srcOf(r));
    std[k].count += Number(r[TANA_COL.count]) || 0;
  });
  return { std: order.map(function (k) { return std[k]; }), off: off };
}

function tanaSummary_(deviceId) {
  var sh = tanaInputOf_();
  var rows = sh ? tanaReadRows_(sh) : [];
  var b = tanaBuildStockRows_(rows);
  var people = {};
  rows.forEach(function (r) {
    var p = people[r[TANA_COL.device]] = people[r[TANA_COL.device]] || { name: r[TANA_COL.name], device: r[TANA_COL.device], ids: {}, count: 0, off: 0 };
    p.ids[r[TANA_COL.id]] = true;
    if (r[TANA_COL.kind] === '端材') p.off++; else p.count += Number(r[TANA_COL.count]) || 0;
  });
  return {
    std: b.std, off: b.off,
    pendingOthers: tanaPendingOthers_(deviceId), // ほかの端末の未送信（最後に知らせてきた件数）
    stockRows: b.std.length + b.off.length,
    total: b.std.reduce(function (s, x) { return s + x.count; }, 0),
    people: Object.keys(people).map(function (d) {
      var p = people[d];
      return { name: p.name, device: p.device, entries: Object.keys(p.ids).length, count: p.count, off: p.off };
    })
  };
}

/** 「確定」タブから、入力の行を消す（どの端末の入力でも消せる）。items：[{id, line}]（棚卸し入力の ID と 連番） */
function tanaDeleteLines_(items) {
  tanaRequireActive_();
  return withLock_(function () {
    var sh = tanaInputOf_();
    if (!sh) return { deleted: 0 };
    var want = {};
    (items || []).forEach(function (it) { want[String(it.id) + '|' + String(it.line)] = true; });
    var rows = tanaReadRows_(sh);
    var keep = rows.filter(function (r) { return !want[r[TANA_COL.id] + '|' + r[TANA_COL.line]]; });
    var n = rows.length - keep.length;
    if (n) {
      sh.getRange(2, 1, rows.length, TANA.HEAD.length).clearContent();
      if (keep.length) sh.getRange(2, 1, keep.length, TANA.HEAD.length).setNumberFormat('@').setValues(keep);
    }
    return { deleted: n };
  });
}

function tanaNewId_(used) {
  var cs = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
  var id;
  do {
    id = '';
    for (var i = 0; i < 12; i++) id += cs.charAt(Math.floor(Math.random() * cs.length));
  } while (used[id]);
  used[id] = true;
  return id;
}

/**
 * 受入IDを引き継ぐ目印：ロットNo・材質（通称名）・径・公差。長さは見ない（端材や半切で長さが元と違っても引けるように）。
 * 表記ゆれ（全角数字・φ・「0」の径・公差なしの書き方）をそろえる
 */
function tanaReceiptKey_(lot, mat, dia, tol) {
  var n = function (v) {
    return String(v == null ? '' : v).replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
      .replace(/φ/g, '').trim();
  };
  var d = n(dia); d = d !== '' && !isNaN(Number(d)) ? String(Number(d)) : d;
  if (d === '0') d = ''; // 径なし（新規タブ）は 0 で入るが、在庫マスタでは空欄
  return [n(lot), tanaMatKey_(mat), d, tanaTolFromHistory_(tol)].join('|');
}

/**
 * 受入IDを引き継ぐための表：「目印 → [受入ID, 受入名称, ミルシート番号]」。ロットNoが空の行は入れない。
 * 先に会社別シート（A=受入ID、D=受入名称、E=径、G=公差、ロットNo・ミルシート番号は1行目の見出しで列を調べる）から、足りない分を開始時コピーの在庫マスタから作る。
 * 同じ目印が複数あれば、先に見つかったもの（会社別シート優先）
 */
function tanaReceiptMap_(copySheet) {
  var map = {};
  var add = function (lot, mat, dia, tol, rid, name, mill) {
    rid = String(rid || '').trim();
    if (!rid || !String(lot || '').trim()) return;
    var key = tanaReceiptKey_(lot, mat, dia, tol);
    if (!map[key]) map[key] = [rid, String(name || ''), String(mill || '')];
  };
  var ss = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID);
  var idx = tanaAliasIndex_();
  var vs = ss.getSheetByName('業者マスタ');
  if (vs && vs.getLastRow() >= 2) {
    vs.getRange(2, 1, vs.getLastRow() - 1, 1).getValues().forEach(function (v) {
      var sh = ss.getSheetByName(String(v[0] || '').trim());
      if (!sh || sh.getLastRow() < 3) return;
      // ロットNo・ミルシート番号の列は、会社別シートの1行目の見出しで調べる（列の入れ替え前でも後でも読める）
      var lotCol = 20, millCol = 18;
      var head = sh.getRange(1, 1, 1, Math.min(Math.max(sh.getLastColumn(), 1), sh.getMaxColumns())).getValues()[0]
        .map(function (h) { return String(h == null ? '' : h).replace(/\s/g, ''); });
      var iL = head.indexOf('ロットNo'), iM = head.indexOf('ミルシート番号');
      if (iL >= 0 && iM >= 0) { lotCol = iL + 1; millCol = iM + 1; }
      var w = Math.min(Math.max(lotCol, millCol, 20), sh.getMaxColumns());
      sh.getRange(3, 1, sh.getLastRow() - 2, w).getValues().forEach(function (r) {
        if (!String(r[3] || '').trim()) return;
        add(r[lotCol - 1], tanaMatName_(r[3], idx), r[4], r[6], r[0], r[3], r[millCol - 1]);
      });
    });
  }
  if (copySheet && copySheet.getLastRow() >= 2) {
    copySheet.getRange(2, 1, copySheet.getLastRow() - 1, 15).getValues().forEach(function (r) {
      add(r[7], r[1], r[2], r[4], r[12], r[13], r[14]);
    });
  }
  return map;
}


/* ---------- 棚卸し：在庫マスタの行・未送信の確認・追加入力（2026-12-15） ---------- */

/** 入力をまとめたもの（tanaBuildStockRows_ の結果）から、在庫マスタの行（A〜O）を作る。受入ID・受入名称・ミルシート番号は開始時のコピーから引き継ぐ */
function tanaStockValues_(b, copySheet) {
  var used = {};
  var num = function (v) { return v !== '' && /^\d+(\.\d+)?$/.test(v) ? Number(v) : v; };
  var dia = function (v) { return v === '0' ? '' : num(v); };
  // 受入IDの引き継ぎ：会社別シートと開始時のコピー（在庫マスタ_日付）から、ロットNo・材質・径・公差が同じ行を探す
  var recv = tanaReceiptMap_(copySheet);
  // 定尺も端材も、ロットNo・材質・径・公差が同じ行の受入ID・受入名称・ミルシート番号にする（長さは見ない。ロットNoが空なら引き継がない）
  var rcv = function (x) { return recv[tanaReceiptKey_(x.lot, x.mat, x.dia, x.tol)] || ['', '', '']; };
  return b.std.map(function (x) {
    var r = rcv(x);
    return [tanaNewId_(used), x.mat, dia(x.dia), num(x.len), x.tol, x.thk, x.count, x.lot, '', x.job, '未', '', r[0], r[1], r[2]];
  }).concat(b.off.map(function (x) {
    var r = rcv(x);
    return [tanaNewId_(used), x.mat, dia(x.dia), num(x.len), x.tol, x.thk, '', x.lot, '1', x.job || '', '未', '', r[0], r[1], r[2]];
  }));
}

/** 在庫マスタ（またはその写し）の最後に行を足す。材質・公差・厚さ・ロットNo・手配番号・受入IDは文字のまま、長さはカンマ付き */
function tanaAppendStock_(sheet, values) {
  if (!values.length) return;
  var start = sheet.getLastRow() + 1, n = values.length;
  if (start + n - 1 > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), start + n - 1 - sheet.getMaxRows());
  [2, 5, 6, 8, 10, 13].forEach(function (c) { sheet.getRange(start, c, n, 1).setNumberFormat('@'); });
  sheet.getRange(start, 1, n, 15).setValues(values);
  zLengthFormat_(sheet, 4);
}

// 端末ごとの未送信の件数：{ 端末ID: { name, label, n, at } }
function tanaPendMap_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(TANA.PEND_PROP) || '{}') || {}; } catch (e) { return {}; }
}
function tanaPendReset_() { PropertiesService.getScriptProperties().setProperty(TANA.PEND_PROP, '{}'); }

/** 端末から「今の未送信は n 件」を知らせてもらう（1分ごと・送信のあと・確定の前） */
function tanaReport_(user, deviceId, deviceLabel, n) {
  var s = tanaSession_();
  if (!s || !s.active || !deviceId) return { ok: false };
  return withLock_(function () {
    var m = tanaPendMap_();
    m[deviceId] = { name: user.name, label: String(deviceLabel || ''), n: Math.max(0, Math.floor(Number(n) || 0)), at: tanaNow_() };
    PropertiesService.getScriptProperties().setProperty(TANA.PEND_PROP, JSON.stringify(m));
    return { ok: true };
  });
}

/** ほかの端末で、未送信が残っていると知らせてきているもの（自分の端末は除く） */
function tanaPendingOthers_(deviceId) {
  var m = tanaPendMap_();
  return Object.keys(m).filter(function (d) { return d !== deviceId && m[d].n > 0; })
    .map(function (d) { return { name: m[d].name, label: m[d].label, n: m[d].n, at: m[d].at }; });
}

/** 確定の前：ほかの端末に未送信が残っていたら止める */
function tanaAssertNoPending_(deviceId) {
  var others = tanaPendingOthers_(deviceId);
  if (!others.length) return;
  throw appError_('ERROR', 'ほかの端末に、まだ送信していない入力があります。その端末で送信してから確定してください。\n'
    + others.map(function (o) { return '・' + o.label + '（' + o.name + 'さん）未送信 ' + o.n + '件（' + o.at + ' 時点）'; }).join('\n'));
}

/**
 * 確定したあとに、追加で入力を始める。前回の棚卸しの保管ファイルに「棚卸し入力_日付_追加N」を作って入力する。
 * 在庫マスタのコピーは取り直さない（開始時のコピーが既にある）。追加分の確定は tanaConfirmAdd_ で、
 * 在庫マスタと「在庫マスタ_日付_確定後」の最後に足す（作り直さない）。
 */
function tanaReopen_(user, password, deviceLabel) {
  var expected = PropertiesService.getScriptProperties().getProperty(TANA.PASSWORD_PROP);
  if (!expected) throw appError_('ERROR', '棚卸しのパスワードがまだ設定されていません（ログイン用GASのスクリプトプロパティ TANA_PASSWORD）。');
  if (String(password || '') !== expected) throw appError_('ERROR', 'パスワードが違います。');
  if (!readSystemLock_().locked) throw appError_('ERROR', 'システムロックが解除されています。追加で入力するときも、材料入出庫システムでロックしてから始めてください。');
  withLock_(function () {
    var s = tanaSession_();
    if (s && s.active) return; // ほかの人が先に追加入力を始めた：そのまま参加する（下で端末名を登録）
    if (!s || !s.confirmedAt || !s.archiveId) throw appError_('ERROR', '追加できる棚卸しがありません（確定した棚卸しが見つかりません）。');
    var book = tanaBook_(s);
    var ymd = s.ymd || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
    var round = (Number(s.round) || 0) + 1;
    var inputName = tanaUniqueName_(book, TANA.INPUT_SHEET + '_' + ymd + '_追加' + round);
    tanaInputSheet_(book, inputName);
    var next = {
      active: true, mode: 'add', round: round, key: s.startedAt + '#追加' + round,
      startedAt: s.startedAt, startedBy: s.startedBy, ymd: ymd, copyName: s.copyName, afterName: s.afterName || '',
      inputName: inputName, archiveId: s.archiveId, archiveName: s.archiveName || '', archiveUrl: s.archiveUrl || '',
      members: s.members || {}, rounds: s.rounds || [],
      firstConfirmedAt: s.firstConfirmedAt || s.confirmedAt, firstConfirmedBy: s.firstConfirmedBy || s.confirmedBy,
      reopenedAt: tanaNow_(), reopenedBy: user.name
    };
    PropertiesService.getScriptProperties().setProperty(TANA.SESSION_PROP, JSON.stringify(next));
    tanaPendReset_();
  });
  return tanaStart_(user, password, deviceLabel); // 端末名の登録（参加）は開始と同じ
}

/** 追加入力の確定：追加分だけを、在庫マスタと「確定後」の写しの最後に足す。ロックは外さない */
function tanaConfirmAdd_(user) {
  return withLock_(function () {
    var st = tanaRequireActive_();
    var s = tanaSession_();
    var book = tanaBook_(s);
    var stock = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID).getSheetByName('在庫マスタ');
    if (!stock) throw appError_('ERROR', '在庫マスタシートが見つかりません。');
    var input = tanaInputOf_(s);
    var rows = input ? tanaReadRows_(input) : [];
    if (!rows.length) throw appError_('ERROR', 'まだ何も入力されていません。');
    var b = tanaBuildStockRows_(rows);
    var values = tanaStockValues_(b, s.copyName ? book.getSheetByName(s.copyName) : null);
    tanaAppendStock_(stock, values);
    var after = s.afterName ? book.getSheetByName(s.afterName) : null;
    if (after) tanaAppendStock_(after, values);
    var newMats = tanaRegisterNewMats_(rows); // 新規タブの新しい材質 → 通称名シートB列
    var groups = tanaGroupRegister_(SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID), b, user.name); // 付随の手配番号 → 共用手配シート
    var total = b.std.reduce(function (a, x) { return a + x.count; }, 0);
    var rounds = (s.rounds || []).concat([{ round: s.round, at: tanaNow_(), by: user.name, rows: values.length, total: total, off: b.off.length, inputSheet: input.getName() }]);
    var done = {
      active: false, mode: 'add', round: s.round, rounds: rounds, startedAt: s.startedAt, startedBy: s.startedBy, ymd: s.ymd,
      copyName: s.copyName, afterName: s.afterName || '', afterMissing: !after,
      archiveId: s.archiveId, archiveName: s.archiveName || '', archiveUrl: s.archiveUrl || '',
      firstConfirmedAt: s.firstConfirmedAt, firstConfirmedBy: s.firstConfirmedBy,
      confirmedAt: tanaNow_(), confirmedBy: user.name, inputSheet: input.getName(),
      rows: values.length, total: total, off: b.off.length, members: s.members || {}, newMats: newMats, groups: groups
    };
    PropertiesService.getScriptProperties().setProperty(TANA.SESSION_PROP, JSON.stringify(done));
    tanaPendReset_();
    CacheService.getScriptCache().remove(TANA_CAND_CACHE_KEY);
    return done;
  });
}

/*
 * 材質名の決まり（受入名称と同じ）：全角の英数字・記号は半角に、全角スペースも半角に。
 * ハイフンのような文字は、英数字の隣なら「-」、そうでなければ長音「ー」（例：TB340−G → TB340-G、ハイサルファ- → ハイサルファー）。
 * 通称名は空白なしなので、空白は消す（在庫マスタの材質＝通称名にそろえる）。大文字・小文字は入れたまま（SUS303Cu など）。
 */
var TANA_HYPHENS_ = '-－ー―−‐‑‒–—';
function tanaMatClean_(v) {
  var s = String(v == null ? '' : v)
    .replace(/[！-～]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
    .replace(/[\s　]+/g, ''); // 空白は先に消す（「TB340 ー G」のように空白をはさんでも英数字の隣とみなす）
  var alnum = function (c) { return !!c && /[A-Za-z0-9]/.test(c); };
  var out = '';
  for (var i = 0; i < s.length; i++) {
    var c = s.charAt(i);
    if (TANA_HYPHENS_.indexOf(c) >= 0) out += (alnum(s.charAt(i - 1)) || alnum(s.charAt(i + 1))) ? '-' : 'ー';
    else out += c;
  }
  return out.replace(/\s+/g, '');
}
// 同じ材質かどうかの目印（大文字・小文字、全角・半角、空白の違いは同じとみなす。材料入出庫システムの aliasKey_ と同じ考え方）
function tanaMatKey_(v) { return tanaMatClean_(v).toLowerCase(); }
/** 通称名シートの目印 → 通称名（A列の受入名称・B列の通称名のどちらで入れても、その通称名にする） */
function tanaAliasIndex_() {
  var idx = {};
  var sh = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID).getSheetByName('材料通称名');
  if (!sh || sh.getLastRow() < 2) return idx;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    var b = String(r[1] || '').trim();
    if (!b) return;
    var ka = tanaMatKey_(r[0]), kb = tanaMatKey_(b);
    if (kb && !idx[kb]) idx[kb] = b;
    if (ka && !idx[ka]) idx[ka] = b;
  });
  return idx;
}
/** 入力された材質名 → 在庫マスタに入れる材質名（通称名シートにあればその通称名、無ければ決まりでそろえた名前） */
function tanaMatName_(v, idx) {
  var clean = tanaMatClean_(v);
  return (idx && idx[clean.toLowerCase()]) || clean;
}

/** 棚卸し確定：「棚卸し入力」の内容で在庫マスタを作り直す。ロックは外さない */
function tanaConfirm_(user, deviceId) {
  var st = tanaRequireActive_();
  tanaAssertNoPending_(deviceId);
  if (st.session.mode === 'add') return tanaConfirmAdd_(user);
  return withLock_(function () {
    var ss = SpreadsheetApp.openById(ZAIRYO_SPREADSHEET_ID);
    var book = tanaBook_(st.session); // 保管ファイル（コピー・入力シートの置き場所）
    var ymd = st.session.ymd || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
    var stock = ss.getSheetByName('在庫マスタ');
    var input = tanaInputOf_(st.session);
    if (!stock) throw appError_('ERROR', '在庫マスタシートが見つかりません。');
    var rows = input ? tanaReadRows_(input) : [];
    if (!rows.length) throw appError_('ERROR', 'まだ何も入力されていません。');

    // 念のため：開始時のコピーが無ければ、書き換える前にここで作る
    var copyName = st.session.copyName;
    if (!copyName || !book.getSheetByName(copyName)) {
      copyName = tanaUniqueName_(book, '在庫マスタ_' + ymd);
      stock.copyTo(book).setName(copyName);
    }

    var b = tanaBuildStockRows_(rows);
    var values = tanaStockValues_(b, book.getSheetByName(copyName));

    var lastRow = stock.getLastRow();
    var lastCol = Math.max(stock.getLastColumn(), 15);
    if (lastRow >= 2) stock.getRange(2, 1, lastRow - 1, lastCol).clearContent();
    var n = values.length;
    // 材質・公差・厚さ・ロットNo・手配番号は文字のまま（"2.0" が 2、"+0.03-0" が数式にならないように）
    [2, 5, 6, 8, 10, 13].forEach(function (c) { stock.getRange(2, c, n, 1).setNumberFormat('@'); });
    stock.getRange(2, 1, n, 15).setValues(values);
    zLengthFormat_(stock, 4); // D列：長さはカンマ付き（2,000）
    var newMats = tanaRegisterNewMats_(rows); // 新規タブの新しい材質 → 通称名シートB列
    var groups = tanaGroupRegister_(ss, b, user.name); // 付随の手配番号 → 共用手配シート
    if (lastRow > n + 1) stock.deleteRows(n + 2, lastRow - (n + 1)); // 前のデータの余った行を消す

    // 確定後の在庫マスタも保管ファイルにコピーしておく
    SpreadsheetApp.flush();
    var afterName = tanaUniqueName_(book, '在庫マスタ_' + ymd + '_確定後');
    stock.copyTo(book).setName(afterName);

    // 入力の記録はそのまま残す（開始時から日付付き。日付の無い名前で始めた棚卸しだけ、ここで日付を付ける）
    var name = input.getName();
    if (!st.session.inputName) { name = tanaUniqueName_(book, TANA.INPUT_SHEET + '_' + ymd); input.setName(name); }

    var done = {
      active: false, startedAt: st.session.startedAt, startedBy: st.session.startedBy, copyName: copyName, afterName: afterName,
      archiveId: st.session.archiveId || '', archiveName: st.session.archiveName || '', archiveUrl: st.session.archiveUrl || '',
      confirmedAt: tanaNow_(), confirmedBy: user.name, inputSheet: name, rows: n,
      total: b.std.reduce(function (s, x) { return s + x.count; }, 0), off: b.off.length,
      newMats: newMats, groups: groups,
      ymd: ymd, members: (tanaSession_() || {}).members || {}, round: 0, rounds: [] // 追加入力（tanaReopen_）で使う
    };
    PropertiesService.getScriptProperties().setProperty(TANA.SESSION_PROP, JSON.stringify(done));
    CacheService.getScriptCache().remove(TANA_CAND_CACHE_KEY);
    return done;
  });
}
