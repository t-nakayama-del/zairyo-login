/**
 * 請求書の突き合わせ（月計計算の画面から使う）
 *
 * 流れ：月計計算 → 「請求書を読み込む」→ 指定フォルダのPDFを選ぶ → Gemini で明細を読む →
 *       会社別シートの「完了」行と1行ずつ組にする → 行の順番がずれていれば並べ替え → 全項目を突き合わせ →
 *       違う項目を直す → 月計を挿入。
 *
 * 基準は常に請求書。ミルシート番号は突き合わせない。
 *
 * ★書き込みを行う関数は2つだけ（どちらも画面で確認を取ってから呼ばれる）：
 *     inv_applyFixes   … 指定した行（A列のID）の指定した項目を書き換える
 *     inv_applyReorder … 期間内の「完了」行の並びを入れ替える（行の中身ごと、同じ行の枠の中で入れ替えるだけ。
 *                         他の月の行・月計行・ID・ロットNoは動かさない）
 *   それ以外（フォルダ一覧・読み取り・突き合わせ）は、シートに一切書き込まない。
 *
 * 赤（修正必須）＝入庫日・本数・重量・単価・総額。黄（注意）＝材質・径・長さ・員数✓・備考。
 */

/** 請求書のPDFを置いてある「指定のフォルダ」（この下の 請求書 ＞ 年度 ＞ 月 をたどる） */
const INVOICE_ROOT_FOLDER_ID = '1QnGXNesnvDDbALHFWy1BkWiTlN2Gbvcq';

/** 修正必須（赤）の項目 */
const INV_REQUIRED_FIELDS = ['d', 'q', 'kg', 'up', 'amt']; // 入庫日・本数も修正必須（2026-12-21）
/** 突き合わせる全項目（表示順）。ミルシート番号は含めない */
const INV_FIELDS = ['d', 'm', 'dia', 'len', 'q', 'kg', 'up', 'amt', 'fl', 'rem'];
/** 諸経費の行を見分ける言葉 */
const INV_FEE_WORDS = ['立替運賃', '運賃', '送料', '梱包'];

/* =====================================================================
 * ここから「純粋な計算」（シートやドライブに触れない。単体で試験できる）
 * ===================================================================== */

/** 数値にする（カンマ・全角を許す）。空や数値でないものは null */
function invNum_(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return isNaN(v) ? null : v;
  const s = String(v).normalize('NFKC').replace(/[,\s円]/g, '');
  if (s === '') return null;
  const n = Number(s);
  return isNaN(n) ? null : n;
}

/** 日付文字列から「月/日」（ゼロなし）を取り出す。例: "2026/10/01" "10/01" "R8.10.01" → "10/1" */
function invMonthDay_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date) return (v.getMonth() + 1) + '/' + v.getDate();
  const nums = String(v).normalize('NFKC').match(/\d+/g);
  if (!nums || nums.length < 2) return '';
  return Number(nums[nums.length - 2]) + '/' + Number(nums[nums.length - 1]);
}

/** 「月/日」を 10/01 の形に（画面表示用） */
function invMdDisp_(md) {
  const p = String(md || '').split('/');
  if (p.length !== 2) return '';
  return ('0' + p[0]).slice(-2) + '/' + ('0' + p[1]).slice(-2);
}

/** 材質名をそろえる（全角半角・大文字小文字・空白・括弧の違いを無視） */
function invMatKey_(s) {
  return String(s == null ? '' : s).normalize('NFKC').toUpperCase().replace(/[\s　]/g, '');
}

/** 材質名が同じか。「センターレス SUS303」と「SUS303センターレス」のように、語の順番が逆でも同じとみなす */
function invMatEq_(a, b) {
  const ka = invMatKey_(a), kb = invMatKey_(b);
  if (ka === kb) return true;
  const toks = String(a == null ? '' : a).normalize('NFKC').toUpperCase().split(/[\s　]+/).filter(Boolean);
  if (toks.length < 2 || toks.length > 4) return false;
  // 語の並べ替え（4語まで）を全部試す
  const used = [];
  let hit = false;
  (function perm(cur) {
    if (hit) return;
    if (cur.length === toks.length) { if (cur.join('') === kb) hit = true; return; }
    for (let i = 0; i < toks.length; i++) {
      if (used[i]) continue;
      used[i] = true; cur.push(toks[i]);
      perm(cur);
      cur.pop(); used[i] = false;
    }
  })([]);
  return hit;
}

/** 突き合わせの「候補探し」用の、ゆるい材質キー（黒皮・ハイサルファーなどの付け足しを無視） */
function invMatLoose_(s) {
  return invMatKey_(s).replace(/黒皮|ﾊｲｻﾙﾌｧｰ|ハイサルファー|\(マル\)|\(丸\)|H9公差|切断側着色無し/g, '');
}

/** 備考の比較用（全角半角・空白を無視） */
function invRemKey_(s) {
  return String(s == null ? '' : s).normalize('NFKC').replace(/[\s　,、，。]/g, '');
}

/** 備考から、ミルシート関係の書き込みを取り除く（ミルシートは突き合わせない）。「[員数単価]」は員数✓の印なので、備考からは外す */
function invCleanRemark_(rem) {
  let s = String(rem == null ? '' : rem).normalize('NFKC');
  s = s.replace(/ミルシート(付|有|添付)?/g, ' ');
  s = s.replace(/\[?員数単価\]?/g, ' ');
  // 「5/10本」「14/16本」＝ミルシート1通（10本分・16本分）のうち、今回の納品が5本分・14本分、という分納の書き方
  s = s.replace(/\d+\s*\/\s*\d+\s*本/g, ' ');
  // 「9P 226091103 5P」のような、ミルシートの内訳（本数とロット番号）
  if (/^\s*\d+P\s+\S+(\s+\d+P)?\s*$/.test(s)) s = '';
  // 「9.14-(4.17)」「10.22-1」のような、ミルシートの控え番号
  s = s.replace(/(^|\s)\d{1,2}\.\d{1,2}-[\(\)\d\.]+(?=\s|$)/g, ' ');
  return s.replace(/\s+/g, ' ').trim();
}

/** 請求書の品名から、材質の部分だけを取り出す（先頭の品番、末尾のサイズ・φ以降、「諸品」を除く） */
function invCleanProduct_(product, hasSize) {
  let s = String(product == null ? '' : product).normalize('NFKC');
  s = s.replace(/^\s*\d{4,6}\s+/, '');
  s = s.split(/[φΦØ]/)[0];
  s = s.replace(/(^|\s)諸品(?=\s|$)/g, ' ');
  s = s.replace(/\s*\d+(?:\.\d+)?\s*[xX×]\s*\d+(?:\.\d+)?\s*L?\s*\/?\s*$/, '');
  if (hasSize) s = s.replace(/\s+\d+(?:\.\d+)?\s*$/, '');
  return s.replace(/\/\s*$/, '').replace(/\s+/g, ' ').trim();
}

/** Gemini の読み取り結果を、突き合わせ用の行に整える */
function invNormalizeInvoice_(data) {
  const out = [];
  ((data && data.rows) || []).forEach(function (r, idx) {
    const product = String(r.product == null ? '' : r.product);
    // 振込先の案内（例：「振込（八十二）」＝八十二銀行への振込の案内）は明細ではないので、突き合わせに入れない
    if (/^[\s　]*振込|振込先|銀行|口座/.test(product.normalize('NFKC'))) return;
    const remarkRaw = r.remark == null ? '' : String(r.remark);
    const remark = invCleanRemark_(remarkRaw);
    const feeHay = product + ' ' + remarkRaw;
    let fee = '';
    for (let i = 0; i < INV_FEE_WORDS.length; i++) {
      if (feeHay.indexOf(INV_FEE_WORDS[i]) >= 0) { fee = INV_FEE_WORDS[i]; break; }
    }
    const wu = String(r.weightUnit == null ? '' : r.weightUnit).replace(/[\s　]/g, '').toUpperCase();
    const cu = String(r.countUnit == null ? '' : r.countUnit).replace(/[\s　]/g, '').toUpperCase();
    let dia = invNum_(r.diameter), len = invNum_(r.length);
    // 径・長さが読めていないとき：品名の「18X4000」のような部分から取る
    const sz = String(product).normalize('NFKC').match(/(\d+(?:\.\d+)?)\s*[xX×]\s*(\d+(?:\.\d+)?)\s*L?\s*\/?\s*$/);
    if (sz && (dia === null || len === null)) { if (dia === null) dia = Number(sz[1]); if (len === null) len = Number(sz[2]); }
    // 長さが径の欄に入ってしまっているとき（径が100以上で、長さが空）：品名の最後の数字を径とする
    let swapped = false;
    if (len === null && dia !== null && dia >= 100) {
      const tail = String(product).normalize('NFKC').match(/(\d+(?:\.\d+)?)\s*$/);
      if (tail) { len = dia; dia = Number(tail[1]); swapped = true; }
    }
    const kg = invNum_(r.weight);
    // 員数単価（本数×単価）の行の印：単位がP・個、備考に員数単価、重量なし（諸経費は除く）
    const perPiece = wu === 'P' || wu === '個' || cu === 'P' || /員数単価/.test(remarkRaw) || (!fee && (kg === null || kg === 0));
    out.push({
      i: idx,
      d: invMonthDay_(r.date),
      m: fee ? (product.indexOf(fee) >= 0 ? invCleanProduct_(product, false) || fee : fee) : invCleanProduct_(product, swapped),
      fee: fee,
      dia: dia,
      len: len,
      tol: r.tolerance == null ? '' : String(r.tolerance),
      q: invNum_(r.count),
      kg: kg,
      up: invNum_(r.unitPrice),
      amt: invNum_(r.amount),
      fl: perPiece ? '✓' : '',
      rem: remark,
      mill: r.mill == null ? '' : String(r.mill)
    });
  });
  return out;
}

/** 請求書の1行とシートの1行が「同じ行らしい」度合い（高いほど似ている） */
function invScore_(a, b) {
  let sc = 0;
  if (a.fee) {
    if (invMatKey_(b.m).indexOf(invMatKey_(a.fee)) >= 0 || (a.fee === '運賃' && invMatKey_(b.m).indexOf('運賃') >= 0)) sc += 4;
  } else if (invMatEq_(a.m, b.m)) sc += 4;
  else if (invMatLoose_(a.m) === invMatLoose_(b.m) && invMatLoose_(a.m) !== '') sc += 3.5;
  else if (invMatLoose_(a.m).length >= 4 && invMatLoose_(b.m).length >= 4 &&
           (invMatLoose_(a.m).indexOf(invMatLoose_(b.m)) >= 0 || invMatLoose_(b.m).indexOf(invMatLoose_(a.m)) >= 0)) sc += 3;
  if (a.dia !== null && b.dia !== null && Math.abs(a.dia - b.dia) < 0.0001) sc += 2;
  if (a.len !== null && b.len !== null && Math.abs(a.len - b.len) < 0.0001) sc += 1;
  if (a.d && a.d === b.md) sc += 2;
  if (a.q !== null && b.q !== null && a.q === b.q) sc += 1;
  if (a.amt !== null && b.amt !== null && Math.abs(a.amt - b.amt) < 0.5) sc += 2;
  return sc;
}

/**
 * 請求書の行（請求書の順）に、シートの行を1つずつ組にする。
 * @return {{pairs: Array<{inv:number, sh:number}>, extraSheet: number[], missingInv: number[]}}
 *   pairs=組（請求書の行番号・シートの行の配列位置）／extraSheet=請求書にないシートの行／missingInv=一覧にない請求書の行
 */
function invMatch_(invRows, sheetRows) {
  const used = {};
  const pairs = [];
  const missing = [];
  let last = -1;
  invRows.forEach(function (a, k) {
    let best = -1, bs = -1;
    sheetRows.forEach(function (b, j) {
      if (used[j]) return;
      const sc = invScore_(a, b) - Math.abs(j - (last + 1)) * 0.001;
      if (sc > bs) { bs = sc; best = j; }
    });
    if (best < 0 || bs < 5) { missing.push(k); return; }
    used[best] = true;
    last = best;
    pairs.push({ inv: k, sh: best });
  });
  const extra = [];
  sheetRows.forEach(function (b, j) { if (!used[j]) extra.push(j); });
  return { pairs: pairs, extraSheet: extra, missingInv: missing };
}

/** 行の順番を直す必要がある行（最小の移動）。シートの並び順での、請求書の行番号の列から、増加が続く最長部分列以外を返す */
function invMoveSet_(pairsInSheetOrder) {
  const n = pairsInSheetOrder.length;
  if (n === 0) return [];
  const seq = pairsInSheetOrder.map(function (p) { return p.inv; });
  const len = [], prev = [];
  let bestEnd = 0;
  for (let i = 0; i < n; i++) {
    len[i] = 1; prev[i] = -1;
    for (let j = 0; j < i; j++) {
      if (seq[j] < seq[i] && len[j] + 1 > len[i]) { len[i] = len[j] + 1; prev[i] = j; }
    }
    if (len[i] > len[bestEnd]) bestEnd = i;
  }
  const keep = {};
  for (let i = bestEnd; i >= 0; i = prev[i]) keep[i] = true;
  const moves = [];
  for (let i = 0; i < n; i++) if (!keep[i]) moves.push(pairsInSheetOrder[i].sh);
  return moves;
}

/** 1組の違い。違う項目の名前の配列を返す */
function invDiffFields_(a, b) {
  const d = [];
  if (a.d && a.d !== b.md) d.push('d');
  let mOk = invMatEq_(a.m, b.m);
  // 諸経費は「立替運賃」などの言葉が含まれていれば同じとみなす
  if (!mOk && a.fee) mOk = invMatKey_(b.m).indexOf(invMatKey_(a.fee)) >= 0;
  if (!mOk) d.push('m');
  if (a.dia !== null || b.dia !== null) {
    if (!((a.dia || 0) === (b.dia || 0))) d.push('dia');
  }
  if (a.len !== null || b.len !== null) {
    if (!((a.len || 0) === (b.len || 0))) d.push('len');
  }
  if ((a.q || 0) !== (b.q || 0)) d.push('q');
  if (Math.abs((a.kg || 0) - (b.kg || 0)) >= 0.005) d.push('kg');
  if (Math.abs((a.up || 0) - (b.up || 0)) >= 0.005) d.push('up');
  if (Math.abs((a.amt || 0) - (b.amt || 0)) >= 0.5) d.push('amt');
  if ((a.fl || '') !== (b.fl || '')) d.push('fl');
  const ra = invRemKey_(a.rem), rb = invRemKey_(b.rem);
  if (ra !== rb && !(ra && rb && (ra.indexOf(rb) >= 0 || rb.indexOf(ra) >= 0))) d.push('rem');
  return d;
}

/** 違いの重さ：赤(ng)＝入庫日・本数・重量・単価・総額のどれかが違う／黄(warn)＝それ以外だけ／一致(ok) */
function invSeverity_(diffs) {
  if (!diffs.length) return 'ok';
  for (let i = 0; i < diffs.length; i++) if (INV_REQUIRED_FIELDS.indexOf(diffs[i]) >= 0) return 'ng';
  return 'warn';
}

/**
 * 突き合わせの結果をまとめる（シートの並び順のまま。請求書にだけある行は最後に付ける）。
 * @return {{items:Array, orderOk:boolean, moveIds:string[], invSum:number, sheetSum:number}}
 */
function invBuildCompare_(invRows, sheetRows, invSubtotal) {
  const m = invMatch_(invRows, sheetRows);
  const byShIdx = {};
  m.pairs.forEach(function (p) { byShIdx[p.sh] = p; });
  const pairsInSheetOrder = m.pairs.slice().sort(function (x, y) { return x.sh - y.sh; });
  const moves = invMoveSet_(pairsInSheetOrder);
  const items = [];
  sheetRows.forEach(function (b, j) {
    const p = byShIdx[j];
    if (!p) { items.push({ type: 'extra', sh: b, inv: null, invIdx: -1, diffs: [], sev: 'ng' }); return; }
    const a = invRows[p.inv];
    const diffs = invDiffFields_(a, b);
    items.push({ type: 'pair', sh: b, inv: a, invIdx: p.inv, diffs: diffs, sev: invSeverity_(diffs) });
  });
  m.missingInv.forEach(function (k) {
    items.push({ type: 'missing', sh: null, inv: invRows[k], invIdx: k, diffs: [], sev: 'ng' });
  });
  let invSum = 0, shSum = 0;
  invRows.forEach(function (a) { invSum += a.amt || 0; });
  sheetRows.forEach(function (b) { shSum += b.amt || 0; });
  return {
    items: items,
    orderOk: moves.length === 0,
    moveIds: moves.map(function (j) { return sheetRows[j].id; }),
    invSum: invSum,
    sheetSum: shSum,
    invSubtotal: invSubtotal
  };
}

/* =====================================================================
 * ここから「ドライブ・シートに触れる部分」
 * ===================================================================== */

/** フォルダが指定のフォルダの下にあるか（指定のフォルダ自身も可） */
function invIsUnderRoot_(folder) {
  let cur = folder;
  for (let depth = 0; depth < 12; depth++) {
    if (cur.getId() === INVOICE_ROOT_FOLDER_ID) return true;
    const ps = cur.getParents();
    if (!ps.hasNext()) return false;
    cur = ps.next();
  }
  return false;
}

/** ファイルが指定のフォルダの下のPDFか確認して、ファイルを返す（違えば例外） */
function invCheckFile_(fileId) {
  const file = DriveApp.getFileById(fileId);
  if (file.getMimeType() !== MimeType.PDF) throw new Error('PDFファイルを選んでください。');
  const ps = file.getParents();
  let ok = false;
  while (ps.hasNext()) { if (invIsUnderRoot_(ps.next())) { ok = true; break; } }
  if (!ok) throw new Error('指定のフォルダの外のファイルは読み込めません。');
  return file;
}

/**
 * 請求書フォルダの中身を返す（フォルダとPDFだけ）。folderId を省略すると、指定のフォルダ。
 * @return {{id:string,name:string,isRoot:boolean,folders:Array,files:Array}}
 */
function inv_listFolder(folderId) {
  const id = folderId || INVOICE_ROOT_FOLDER_ID;
  const folder = DriveApp.getFolderById(id);
  if (!invIsUnderRoot_(folder)) throw new Error('指定のフォルダの外は開けません。');
  const folders = [];
  const fi = folder.getFolders();
  while (fi.hasNext()) { const f = fi.next(); folders.push({ id: f.getId(), name: f.getName() }); }
  folders.sort(function (a, b) { return a.name < b.name ? -1 : a.name > b.name ? 1 : 0; });
  const files = [];
  const pi = folder.getFilesByType(MimeType.PDF);
  while (pi.hasNext()) {
    const f = pi.next();
    files.push({ id: f.getId(), name: f.getName(), size: f.getSize(), updated: Utilities.formatDate(f.getLastUpdated(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm') });
  }
  files.sort(function (a, b) { return a.name < b.name ? -1 : a.name > b.name ? 1 : 0; });
  return { id: folder.getId(), name: folder.getName(), isRoot: folder.getId() === INVOICE_ROOT_FOLDER_ID, folders: folders, files: files };
}

/** 請求書を読む（Gemini）。同じファイルは6時間キャッシュして、直した後の再表示では読み直さない */
function invGetInvoice_(file) {
  const cache = CacheService.getScriptCache();
  const key = 'inv2_' + file.getId() + '_' + file.getLastUpdated().getTime();
  const hit = cache.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* 読み直す */ } }
  const r = readInvoiceWithGemini_(file.getBlob());
  const out = {
    fileName: file.getName(),
    vendor: r.data.vendor || '',
    billingPeriod: r.data.billingPeriod || '',
    subtotalExTax: Number(r.data.subtotalExTax) || 0,
    tax: Number(r.data.tax) || 0,
    rows: invNormalizeInvoice_(r.data),
    model: r.model
  };
  try { cache.put(key, JSON.stringify(out), 21600); } catch (e) { /* 大きすぎる場合は保存しない */ }
  return out;
}

/** 期間内の「完了」行を、シートの並び順で取り出す */
function invLoadSheetRows_(vendor, startDate, endDate) {
  const sheet = getTargetSheet(vendor);
  if (!sheet) throw new Error('対象の会社シートが見つかりません。');
  const values = sheet.getDataRange().getValues();
  const start = new Date(startDate).getTime();
  const end = new Date(endDate).getTime();
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (String(r[18]).trim() !== '完了') continue; // S列：月計行・未登録行は除く
    let t;
    if (r[2] instanceof Date) t = new Date(Utilities.formatDate(r[2], 'JST', 'yyyy-MM-dd')).getTime();
    else t = new Date(String(r[2] || '').substring(0, 10).replace(/\//g, '-')).getTime();
    if (!(t >= start && t <= end)) continue;
    rows.push({
      id: String(r[0]),
      row: i + 1,
      md: invMonthDay_(r[2]),
      d: invMdDisp_(invMonthDay_(r[2])),
      m: String(r[3] == null ? '' : r[3]),
      dia: invNum_(r[4]),
      len: invNum_(r[5]),
      tol: r[6] == null ? '' : String(r[6]),
      q: invNum_(r[8]),
      kg: invNum_(r[9]),
      up: invNum_(r[10]),
      amt: invNum_(r[13]),
      fl: String(r[15] || '').trim() === '✓' ? '✓' : '',
      rem: r[16] == null ? '' : String(r[16])
    });
  }
  return rows;
}

/** 画面に返す形にする（Date・undefinedなどを含めない） */
function invForClient_(cmp, invoice, sheetRows) {
  const dispInv = function (a) {
    return a ? { i: a.i, d: invMdDisp_(a.d), m: a.m, dia: a.dia, len: a.len, q: a.q, kg: a.kg, up: a.up, amt: a.amt, fl: a.fl, rem: a.rem } : null;
  };
  const dispSh = function (b) {
    return b ? { id: b.id, d: b.d, m: b.m, dia: b.dia, len: b.len, q: b.q, kg: b.kg, up: b.up, amt: b.amt, fl: b.fl, rem: b.rem } : null;
  };
  return {
    fileName: invoice.fileName,
    invoiceVendor: invoice.vendor,
    subtotalExTax: invoice.subtotalExTax,
    invRowCount: invoice.rows.length,
    invSum: cmp.invSum,
    sheetSum: cmp.sheetSum,
    orderOk: cmp.orderOk,
    moveIds: cmp.moveIds,
    items: cmp.items.map(function (it) {
      return { type: it.type, sev: it.sev, diffs: it.diffs, invIdx: it.invIdx, sh: dispSh(it.sh), inv: dispInv(it.inv) };
    }),
    invList: invoice.rows.map(dispInv)
  };
}

/**
 * 請求書を読んで、会社別シートの期間内の「完了」行と突き合わせる（読み取り専用・シートは書き換えない）
 * @param {string} vendor 会社名（シート名）
 * @param {string} startDate "yyyy-MM-dd"
 * @param {string} endDate "yyyy-MM-dd"
 * @param {string} fileId 請求書PDFのファイルID
 */
function inv_compare(vendor, startDate, endDate, fileId) {
  const file = invCheckFile_(fileId);
  const invoice = invGetInvoice_(file);
  const sheetRows = invLoadSheetRows_(vendor, startDate, endDate);
  const cmp = invBuildCompare_(invoice.rows, sheetRows, invoice.subtotalExTax);
  return invForClient_(cmp, invoice, sheetRows);
}

/** 列番号（A=1）。書き換えてよい項目だけ */
const INV_WRITE_COLS = { d: 3, m: 4, dia: 5, len: 6, q: 9, kg: 10, up: 11, amt: 14, fl: 16, rem: 17 };

/**
 * 指定した行の指定した項目を書き換える。行はA列のIDで探す（行番号は使わない）。
 * @param {string} vendor
 * @param {Array<{id:string, field:string, value:*}>} changes
 */
function inv_applyFixes(vendor, startDate, changes) {
  const sheet = getTargetSheet(vendor);
  if (!sheet) return { success: false, msg: '対象の会社シートが見つかりません。' };
  if (!changes || !changes.length) return { success: false, msg: '変更がありません。' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const values = sheet.getDataRange().getValues();
    const rowOf = {};
    for (let i = 1; i < values.length; i++) rowOf[String(values[i][0])] = i + 1;
    const startYear = startDate ? new Date(startDate).getFullYear() : new Date().getFullYear();
    // まず全部を検査して、1つでも不正なら何も書かない
    const plan = [];
    for (let c = 0; c < changes.length; c++) {
      const ch = changes[c];
      const col = INV_WRITE_COLS[ch.field];
      const rn = rowOf[String(ch.id)];
      if (!col) return { success: false, msg: '書き換えできない項目です：' + ch.field };
      if (!rn) return { success: false, msg: '対象の行が見つかりません（ID: ' + ch.id + '）。もう一度、読み込んでください。' };
      if (String(values[rn - 1][18]).trim() !== '完了') return { success: false, msg: '完了していない行は書き換えません。' };
      plan.push({ rn: rn, field: ch.field, col: col, value: ch.value });
    }
    for (let p = 0; p < plan.length; p++) {
      const x = plan[p];
      const cell = sheet.getRange(x.rn, x.col);
      const v = x.value;
      if (x.field === 'd') {
        const md = invMonthDay_(v);
        if (!md) return { success: false, msg: '入庫日の形が正しくありません：' + v };
        const old = values[x.rn - 1][2];
        let year = startYear;
        if (old instanceof Date) year = old.getFullYear();
        else { const m = String(old || '').match(/^(\d{4})/); if (m) year = Number(m[1]); }
        const mm = md.split('/');
        cell.setValue(year + '/' + ('0' + mm[0]).slice(-2) + '/' + ('0' + mm[1]).slice(-2)); // 文字列で保存（受入と同じ）
      } else if (x.field === 'q' || x.field === 'len') {
        const n = invNum_(v); if (n === null) return { success: false, msg: '数字で入力してください。' };
        cell.setValue(n);
      } else if (x.field === 'dia') {
        const n = invNum_(v); cell.setValue(n === null ? '' : n);
      } else if (x.field === 'kg') {
        const n = invNum_(v); cell.setValue(n === null ? '' : roundToDecimalPlaces(n, 2)).setNumberFormat('0.00');
      } else if (x.field === 'up') {
        const n = invNum_(v); if (n === null) return { success: false, msg: '数字で入力してください。' };
        cell.setValue(roundToDecimalPlaces(n, 2)).setNumberFormat('#,##0.00');
      } else if (x.field === 'amt') {
        const n = invNum_(v); if (n === null) return { success: false, msg: '数字で入力してください。' };
        cell.setValue(n).setNumberFormat('#,##0');                                   // N: 総額(最終)
        sheet.getRange(x.rn, 13).setValue(roundToDecimalPlaces(n, 1)).setNumberFormat('#,##0.0'); // M: 金額(生)も合わせる
      } else if (x.field === 'fl') {
        cell.setValue(String(v) === '✓' ? '✓' : '');
      } else if (x.field === 'rem') {
        cell.setValue(typeof toHalfWidthRemark === 'function' ? toHalfWidthRemark(v) : String(v || ''));
      } else { // m
        cell.setValue(String(v == null ? '' : v));
      }
    }
    return { success: true, msg: plan.length + 'か所を書き換えました。' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 期間内の「完了」行の並びを、指定した順番に入れ替える。
 * 行の中身（A〜T列の値・表示形式・背景色）を、期間内の「完了」行がもともと使っていた行の枠の中で入れ替えるだけで、
 * 枠の外（他の月の行・月計行・未登録の行）は動かさない。IDやロットNoは行と一緒に動く。
 * @param {string[]} idOrder 新しい並び順（期間内の「完了」行のIDを、上から順に）。今の期間内の「完了」行と過不足なく同じであること
 */
function inv_applyReorder(vendor, startDate, endDate, idOrder) {
  const sheet = getTargetSheet(vendor);
  if (!sheet) return { success: false, msg: '対象の会社シートが見つかりません。' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const cur = invLoadSheetRows_(vendor, startDate, endDate); // 今の並び（行番号つき）
    const curIds = cur.map(function (r) { return r.id; });
    if (!idOrder || idOrder.length !== curIds.length) return { success: false, msg: 'シートの内容が変わっています。もう一度、読み込んでください。' };
    const a = curIds.slice().sort().join('|'), b = idOrder.slice().map(String).sort().join('|');
    if (a !== b) return { success: false, msg: 'シートの内容が変わっています。もう一度、読み込んでください。' };

    const lastCol = Math.min(sheet.getLastColumn(), 21); // A〜U（U＝ミルシート受領）
    const slots = cur.map(function (r) { return r.row; }).sort(function (x, y) { return x - y; });
    const snap = {}; // ID → {v, f, nf, bg}
    cur.forEach(function (r) {
      const rg = sheet.getRange(r.row, 1, 1, lastCol);
      const vals = rg.getValues()[0], fmls = rg.getFormulas()[0];
      const content = vals.map(function (v, i) { return fmls[i] ? fmls[i] : v; });
      snap[r.id] = { c: content, nf: rg.getNumberFormats()[0], bg: rg.getBackgrounds()[0] };
    });
    // 変わらない枠は書かない
    let moved = 0;
    for (let s = 0; s < slots.length; s++) {
      const newId = String(idOrder[s]);
      const oldId = cur.filter(function (r) { return r.row === slots[s]; })[0].id;
      if (newId === oldId) continue;
      const sn = snap[newId];
      const rg = sheet.getRange(slots[s], 1, 1, lastCol);
      rg.setValues([sn.c]);
      rg.setNumberFormats([sn.nf]);
      rg.setBackgrounds([sn.bg]);
      moved++;
    }
    return { success: true, msg: moved + '行の位置を入れ替えました。', moved: moved };
  } finally {
    lock.releaseLock();
  }
}
