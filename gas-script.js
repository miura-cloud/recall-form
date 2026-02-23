/**
 * ============================================================
 *  Google Apps Script — リコール回収フォームデータをスプレッドシートに記録
 * ============================================================
 *
 *  【セットアップ手順】
 *  1. Google スプレッドシートを新規作成
 *  2. メニュー「拡張機能」→「Apps Script」を開く
 *  3. このコードを貼り付けて保存（Ctrl+S）
 *  4. 「デプロイ」→「新しいデプロイ」→種類「ウェブアプリ」
 *     ・実行ユーザー  : 自分
 *     ・アクセスできるユーザー : 全員
 *  5. 表示された「ウェブアプリURL」をコピー
 *  6. custom-form.html の GAS_URL 変数に貼り付ける
 * ============================================================
 */

const SHEET_NAME = '回収申請';  // ← シート名を変更可能

/**
 * CORS ヘッダーを付けた JSON レスポンスを返すヘルパー
 */
function createCorsJsonResponse(obj) {
  const output = ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);

  // 必要に応じてオリジンを絞る（例: 'https://example.com'）
  output.setHeader('Access-Control-Allow-Origin', '*');
  output.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  output.setHeader('Access-Control-Allow-Headers', 'Content-Type');

  return output;
}

/** POST リクエストを受け取るエントリーポイント */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    const ss  = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);

    // シートが無ければ自動作成＆ヘッダー追加
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow([
        'タイムスタンプ', '姓', '名', '電話番号', 'メールアドレス',
        '郵便番号', '住所', '建物名・部屋番号',
        '製品名/型番', 'シリアル番号', '購入日', '購入先', '所有台数',
        '回収方法', '希望対応', '希望連絡方法',
        '症状発生', '症状・状況詳細'
      ]);
      // ヘッダー行の書式設定
      sheet.getRange(1, 1, 1, 18)
        .setFontWeight('bold')
        .setBackground('#9c8e00')
        .setFontColor('#FFFFFF');
      sheet.setFrozenRows(1); // ヘッダー固定
    }

    // JSON パース（フロントからは text/plain として JSON 文字列が送られてくる想定）
    const data = JSON.parse(e.postData.contents);

    // 1行追加
    sheet.appendRow([
      data.timestamp     || new Date().toLocaleString('ja-JP'),
      data.lastName      || '',
      data.firstName     || '',
      data.phone         || '',
      data.email         || '',
      data.zip           || '',
      data.address       || '',
      data.addressDetail || '',
      data.productName   || '',
      data.serialNo      || '',
      data.purchaseDate  || '',
      data.purchaseStore || '',
      data.units         || '',
      data.returnMethod  || '',
      data.compensation  || '',
      data.contactPref   || '',
      data.hasDamage     || '',
      data.damageDetail  || '',
    ]);

    return createCorsJsonResponse({ result: 'success' });

  } catch (err) {
    return createCorsJsonResponse({ result: 'error', message: err.message });

  } finally {
    lock.releaseLock();
  }
}

/** GET リクエスト（動作確認用）*/
function doGet() {
  return createCorsJsonResponse({ result: 'ok', message: '✅ GAS is running correctly.' });
}
