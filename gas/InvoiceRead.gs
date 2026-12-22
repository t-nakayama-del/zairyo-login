/**
 * 請求書PDFの読み取り（Gemini API）— 試験用
 *
 * 目的：Googleドライブの請求書PDFを Gemini に読ませて、明細を表（JSON）で取り出せるかを試す。
 * ★この試験用の関数は、スプレッドシート（会社別シート・在庫マスタなど）には一切書き込まない。
 *   結果は「実行ログ」に出すだけ。
 *
 * 【事前準備】（スクリプトのエディタ ＞ プロジェクトの設定 ＞ スクリプト プロパティ）
 *   GEMINI_API_KEY : AI Studio で作ったAPIキー（★コードには絶対に書かない）
 *   GEMINI_MODEL   : （任意）モデル名。未設定なら下の INVOICE_DEFAULT_MODEL を使う
 *
 * 【使い方】
 *   testInvoiceReadFolder() … 下の INVOICE_TEST_FOLDER_ID（10月分フォルダ）の全PDFを読んで、ログに出す
 *   testInvoiceReadFile('ファイルID') … 1ファイルだけ読む
 *
 * ★PDFの内容（取引先・金額）はGoogleのAI（Gemini API）に送られる。
 */

// 試験に使うフォルダ（請求書 ＞ 2026 ＞ 10月分）
const INVOICE_TEST_FOLDER_ID = '1SZRkjkhSKOa6QlS1whzIZ4CpIQ3o5gSS';
// モデル名の既定値（Flash-Lite系の最新を指す別名）。使えない場合は、スクリプトプロパティ GEMINI_MODEL で上書きする
const INVOICE_DEFAULT_MODEL = 'gemini-flash-lite-latest';

/** 請求書1通をGeminiに読ませるときの指示 */
const INVOICE_PROMPT = [
  'これは日本の仕入先から届いた請求書（PDF）です。明細を、書かれているとおりに正確に読み取ってください。',
  '',
  '【守ること】',
  '・見えている文字と数字をそのまま写す。推測や計算で補わない。読めない項目は null にする。',
  '・数字はカンマを外した数値にする（例 1,921,040 → 1921040）。',
  '・明細の行は、請求書に書かれている順番のまま、1行も飛ばさずに出す。',
  '・「前回請求額」「入金額」「繰越」「御入金」「振込」などの行は明細に含めない（rows に入れない）。振込先の案内（例：「振込（八十二）」、銀行名、口座番号）も明細ではないので含めない。',
  '・送料、梱包、立替運賃などの諸経費の行は、明細として rows に入れる。',
  '・手書きのチェックマークや丸印は無視する。',
  '・備考欄、摘要欄、品名の下に書かれた注記（半切、直送、第二工場、員数単価、ミルシート番号など）は remark に、そのまま入れる。',
  '・単位（kg、本、個、P、式など）は、重量の単位と員数の単位をそれぞれ読む。',
  '・請求書の「税抜の合計」（今回御買上額／売上額／対象額）を subtotalExTax に、消費税を tax に入れる。',
  '',
  '【各行の項目】',
  'date: 日付（月/日。例 10/01）／ product: 品名・材質（見えるとおり。複数の欄にまたがる場合は続けて書く）／',
  'diameter: 径（数値。φや Ø の後の数字）／ length: 長さ（数値）／ tolerance: 公差（例 -15/-20。なければ null）／',
  'count: 本数（員数）／ weight: 重量（kg。なければ null）／ unitPrice: 単価／ amount: 金額／',
  'weightUnit: 重量欄の単位／ countUnit: 員数欄の単位／ remark: 備考・摘要（なければ null）／ mill: ミルシート番号（なければ null）'
].join('\n');

/** 返してほしいJSONの形（Gemini の responseSchema） */
function invoiceResponseSchema_() {
  const num = { type: 'NUMBER', nullable: true };
  const str = { type: 'STRING', nullable: true };
  return {
    type: 'OBJECT',
    properties: {
      vendor: str,
      billingPeriod: str,
      subtotalExTax: num,
      tax: num,
      rows: {
        type: 'ARRAY',
        items: {
          type: 'OBJECT',
          properties: {
            date: str, product: str, diameter: num, length: num, tolerance: str,
            count: num, weight: num, unitPrice: num, amount: num,
            weightUnit: str, countUnit: str, remark: str, mill: str
          },
          required: ['date', 'product', 'amount']
        }
      }
    },
    required: ['subtotalExTax', 'rows']
  };
}

/**
 * PDF（Blob）を Gemini に読ませて、解析済みのオブジェクトを返す。
 * @param {GoogleAppsScript.Base.Blob} blob PDFのBlob
 * @return {{data: Object, usage: Object, model: string}}
 */
function readInvoiceWithGemini_(blob) {
  const props = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('GEMINI_API_KEY');
  if (!apiKey) throw new Error('スクリプトプロパティ GEMINI_API_KEY が未設定です。');
  const model = props.getProperty('GEMINI_MODEL') || INVOICE_DEFAULT_MODEL;

  const payload = {
    contents: [{
      role: 'user',
      parts: [
        { inline_data: { mime_type: 'application/pdf', data: Utilities.base64Encode(blob.getBytes()) } },
        { text: INVOICE_PROMPT }
      ]
    }],
    generationConfig: {
      temperature: 0,
      responseMimeType: 'application/json',
      responseSchema: invoiceResponseSchema_()
    }
  };

  // ★APIキーは URL に付けず、ヘッダーで渡す（URLはログなどに残りやすいため）
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  const body = res.getContentText();
  if (code !== 200) throw new Error('Gemini API エラー ' + code + '：' + body.slice(0, 500));

  const json = JSON.parse(body);
  const cand = json.candidates && json.candidates[0];
  const text = cand && cand.content && cand.content.parts && cand.content.parts.map(function (p) { return p.text || ''; }).join('');
  if (!text) throw new Error('Gemini の返答が空です（finishReason=' + (cand && cand.finishReason) + '）');
  return { data: JSON.parse(text), usage: json.usageMetadata || {}, model: model };
}

/** 読み取り結果の簡易チェック（金額の合計が、請求書の税抜合計と合うか）をログ用の文字列にする */
function summarizeInvoiceRead_(name, r) {
  const rows = r.data.rows || [];
  let sum = 0;
  rows.forEach(function (x) { sum += Number(x.amount) || 0; });
  const total = Number(r.data.subtotalExTax) || 0;
  return name + '：' + rows.length + '行 / 明細の金額合計 ' + sum + ' / 請求書の税抜合計 ' + total +
    ' → ' + (Math.abs(sum - total) <= rows.length ? '一致' : '★不一致（差 ' + (sum - total) + '）') +
    ' / 使用トークン 入力 ' + (r.usage.promptTokenCount || '?') + '・出力 ' + (r.usage.candidatesTokenCount || '?') +
    ' / モデル ' + r.model;
}

/** 1ファイルだけ読む（試験用）。結果は実行ログに出す。 */
function testInvoiceReadFile(fileId) {
  const file = DriveApp.getFileById(fileId);
  const r = readInvoiceWithGemini_(file.getBlob());
  Logger.log(summarizeInvoiceRead_(file.getName(), r));
  Logger.log(JSON.stringify(r.data, null, 1));
  return r.data;
}

/** 10月分フォルダの全PDFを読む（試験用）。結果は実行ログに出す。シートへは書き込まない。 */
function testInvoiceReadFolder() {
  const files = DriveApp.getFolderById(INVOICE_TEST_FOLDER_ID).getFilesByType(MimeType.PDF);
  const out = [];
  while (files.hasNext()) {
    const f = files.next();
    try {
      const r = readInvoiceWithGemini_(f.getBlob());
      Logger.log(summarizeInvoiceRead_(f.getName(), r));
      Logger.log(JSON.stringify(r.data));
      out.push(f.getName());
    } catch (e) {
      Logger.log(f.getName() + '：読み取りに失敗 ' + e.message);
    }
  }
  Logger.log('完了：' + out.length + '件');
}
