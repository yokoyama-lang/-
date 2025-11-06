// ✅ Step 1: Google Apps Script (GAS) backend for saving images + metadata
// ---------------------------------------------------------------
// このスクリプトを Google Apps Script の新しいプロジェクトに貼り付けてください。
// 目的: React アプリから送信された画像データ（base64）とメタ情報を保存し、Google Drive に画像を保存、Google Sheets にログを記録します。

const SPREADSHEET_ID = '＜スプレッドシートIDをここに＞'; // Google Sheets の ID
const TARGET_FOLDER_ID = '＜DriveフォルダIDをここに＞'; // Google Drive の保存先フォルダID
const REQUIRED_TOKEN = ''; // 任意: APIキーによる簡易認証（不要なら空欄でOK）

function doOptions(e) {
  return ContentService.createTextOutput('')
    .setMimeType(ContentService.MimeType.JSON)
    .setContent(JSON.stringify({ status: 'ok' }))
    .setHeader('Access-Control-Allow-Origin', '*')
    .setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS')
    .setHeader('Access-Control-Allow-Headers', 'Content-Type, X-API-KEY');
}

function doPost(e) {
  const headers = {
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Methods': 'POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type, X-API-KEY'
  };

  try {
    let payload = {};
    if (e.postData && e.postData.type === 'application/json') {
      payload = JSON.parse(e.postData.contents);
    } else if (e.parameter && Object.keys(e.parameter).length) {
      payload = e.parameter;
    } else {
      return buildResponse(400, { error: 'No payload received' }, headers);
    }

    // APIキー検証（任意）
    const apiKey = payload._apiKey || e.parameter._apiKey;
    if (REQUIRED_TOKEN && apiKey !== REQUIRED_TOKEN) {
      return buildResponse(401, { error: 'Unauthorized' }, headers);
    }

    const orderId = payload.orderId || `CARD-${Date.now()}`;
    const name = payload.name || '';
    const videoUrl = payload.videoUrl || '';
    const imageDataUrl = payload.imageDataUrl || '';

    if (!imageDataUrl) {
      appendSheetRow(orderId, name, videoUrl, '', '');
      return buildResponse(200, { ok: true, orderId, msg: 'Metadata only saved' }, headers);
    }

    // DataURL 解析
    const matches = imageDataUrl.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
    if (!matches) return buildResponse(400, { error: 'Invalid image data' }, headers);

    const mimeType = matches[1];
    const b64 = matches[2];
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), mimeType, `${orderId}.jpg`);

    // Driveに保存
    const folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); // 任意で公開可

    const fileUrl = file.getUrl();
    const fileId = file.getId();

    // Sheetsに記録
    appendSheetRow(orderId, name, videoUrl, fileId, fileUrl);

    return buildResponse(200, { ok: true, orderId, fileId, fileUrl }, headers);
  } catch (err) {
    console.error(err);
    return buildResponse(500, { error: err.message }, headers);
  }
}

function appendSheetRow(orderId, name, videoUrl, fileId, fileUrl) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheets()[0];
  const ts = new Date().toISOString();
  sheet.appendRow([ts, orderId, name, videoUrl, fileId, fileUrl]);
}

function buildResponse(status, obj, headers) {
  const out = ContentService.createTextOutput(JSON.stringify(obj));
  out.setMimeType(ContentService.MimeType.JSON);
  Object.entries(headers).forEach(([k, v]) => out.setHeader(k, v));
  return out;
}

/*
📘 手順:
1️⃣ Google Drive にフォルダを作り、URL末尾のIDを TARGET_FOLDER_ID に設定。
2️⃣ Google Sheets を作成し、SPREADSHEET_ID にIDを設定（1行目: Timestamp, OrderID, Name, VideoURL, FileID, FileURL）。
3️⃣ Google Apps Script 新規プロジェクトを開き、このコードを貼り付け。
4️⃣ [デプロイ]→[新しいデプロイ]→[ウェブアプリ] を選択。
   実行するユーザー: 自分 / アクセス: 全員(匿名ユーザー含む)。
5️⃣ 公開URLを React 側の SAVE_ENDPOINT に貼り付けて保存テスト。
6️⃣ STORESで購入時、お客様は「受付番号」を備考欄に入力。
*/
