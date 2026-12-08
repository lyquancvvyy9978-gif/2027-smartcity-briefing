/**
 * 2027 智慧城市展｜參展廠商安全承諾書暨施工申請上傳工具
 * Google Apps Script 後端（上傳檔案至 Google 雲端硬碟並記錄於 Google 試算表）
 *
 * 部署步驟：
 * 1. 前往 https://script.google.com/ 建立新專案
 * 2. 將本程式碼完整貼上至 Code.gs
 * 3. 修改下方 CONFIG 中的 ROOT_FOLDER_ID（您的 Google 雲端硬碟資料夾 ID）
 * 4. 點選右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 5. 複製部署後的「網頁應用程式網址」，貼回網頁端設定或填入 safety-upload.html 的 GAS_WEB_APP_URL
 */

const CONFIG = {
  // 【必填】請替換為您 Google 雲端硬碟目標資料夾的 ID（網址 /folders/ 後面的字串）
  ROOT_FOLDER_ID: '請填入您的_GOOGLE_DRIVE_資料夾_ID',

  // 【選填】紀錄繳交清單的 Google 試算表 ID；若留空，首次提交時會自動於目標資料夾內建立試算表
  SPREADSHEET_ID: '',

  // 是否於提交成功後自動寄發確認信給參展廠商（每日配額依 Google 帳號方案而定）
  SEND_CONFIRMATION_EMAIL: true,

  // 展覽名稱（用於信件主旨與試算表標題）
  EVENT_NAME: '2027 智慧城市展',
};

const DOC_ITEMS = [
  { code: '01', title: '繳交施工前安全衛生承諾書', required: true },
  { code: '02', title: '繳交裝潢切結書', required: true },
  { code: '03', title: '申請搭建二（多）層樓攤位', required: false },
  { code: '04', title: '申請搭建超高建築', required: false },
  { code: '05', title: '申請攤位內懸升汽球', required: false },
  { code: '06', title: '申請設立電視牆', required: false },
  { code: '07', title: '申請設置音響設備', required: false },
  { code: '08', title: '申請重型車輛入場', required: false },
  { code: '09', title: '申請展期車輛及摩托車入場', required: false },
  { code: '10', title: '申請包柱美化裝潢', required: false },
];

/**
 * 健康檢查端點（供前端「測試連線」使用）
 */
function doGet() {
  const configured =
    CONFIG.ROOT_FOLDER_ID &&
    CONFIG.ROOT_FOLDER_ID !== '請填入您的_GOOGLE_DRIVE_資料夾_ID';
  return jsonResponse({
    ok: true,
    configured: configured,
    service: CONFIG.EVENT_NAME + ' 參展廠商安全承諾書上傳服務',
    version: '1.0.0',
    timestamp: new Date().toISOString(),
  });
}

/**
 * 接收前端上傳請求（init / upload / complete）
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: '未收到有效請求內容' });
    }

    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;

    if (action === 'init') {
      return handleInit(payload);
    }
    if (action === 'upload') {
      return handleUpload(payload);
    }
    if (action === 'complete') {
      return handleComplete(payload);
    }

    return jsonResponse({ ok: false, error: '不支援的操作類型：' + action });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  }
}

/**
 * 步驟 1：建立該參展廠商的專屬子資料夾
 */
function handleInit(payload) {
  const rootFolder = getRootFolder();
  const tz = Session.getScriptTimeZone() || 'Asia/Taipei';
  const now = new Date();
  const stamp = Utilities.formatDate(now, tz, 'yyyyMMdd_HHmmss');
  const receiptId =
    'SCSE2027-' +
    Utilities.formatDate(now, tz, 'yyyyMMdd') +
    '-' +
    Math.random().toString(36).substring(2, 6).toUpperCase();

  const booth = sanitizeName(payload.booth || '未填攤位');
  const company = sanitizeName(payload.company || '未填廠商');
  const folderName = booth + '_' + company + '_' + stamp;

  const subFolder = rootFolder.createFolder(folderName);

  return jsonResponse({
    ok: true,
    receiptId: receiptId,
    folderId: subFolder.getId(),
    folderName: folderName,
    folderUrl: subFolder.getUrl(),
  });
}

/**
 * 步驟 2：將單一檔案解碼並寫入廠商子資料夾
 */
function handleUpload(payload) {
  if (!payload.folderId || !payload.base64Data) {
    return jsonResponse({ ok: false, error: '缺少資料夾 ID 或檔案內容' });
  }

  const folder = DriveApp.getFolderById(payload.folderId);
  const bytes = Utilities.base64Decode(payload.base64Data);
  const itemCode = sanitizeName(payload.itemCode || '00');
  const itemTitle = sanitizeName(payload.itemTitle || '未分類');
  const origName = sanitizeName(payload.fileName || 'upload.bin');
  const savedName = itemCode + '_' + itemTitle + '_' + origName;

  const blob = Utilities.newBlob(
    bytes,
    payload.mimeType || 'application/octet-stream',
    savedName
  );
  const file = folder.createFile(blob);

  return jsonResponse({
    ok: true,
    fileId: file.getId(),
    fileName: file.getName(),
    fileUrl: file.getUrl(),
  });
}

/**
 * 步驟 3：寫入 Google 試算表總表，並依設定寄出確認通知信
 */
function handleComplete(payload) {
  const sheet = getOrCreateLogSheet();
  const tz = Session.getScriptTimeZone() || 'Asia/Taipei';
  const timestamp = Utilities.formatDate(
    new Date(),
    tz,
    'yyyy-MM-dd HH:mm:ss'
  );

  const uploadedMap = payload.uploadedByItem || {};
  const docCells = DOC_ITEMS.map(function (item) {
    const files = uploadedMap[item.code] || [];
    if (!files.length) return '';
    return files
      .map(function (f) {
        return f.fileName + (f.fileUrl ? ' (' + f.fileUrl + ')' : '');
      })
      .join('\n');
  });

  const row = [
    timestamp,
    payload.receiptId || '',
    payload.company || '',
    payload.booth || '',
    payload.contact || '',
    payload.phone || '',
    payload.email || '',
    payload.notes || '',
    payload.totalFiles || 0,
    payload.folderUrl || '',
  ].concat(docCells);

  sheet.appendRow(row);

  let emailSent = false;
  if (CONFIG.SEND_CONFIRMATION_EMAIL && payload.email) {
    try {
      const uploadedLines = DOC_ITEMS.filter(function (item) {
        return (uploadedMap[item.code] || []).length > 0;
      }).map(function (item) {
        const files = uploadedMap[item.code];
        return (
          '・' +
          item.code +
          ' ' +
          item.title +
          '：' +
          files
            .map(function (f) {
              return f.origName || f.fileName;
            })
            .join('、')
        );
      });

      const body = [
        payload.contact + ' 您好：',
        '',
        '我們已收到貴公司提交的「' +
          CONFIG.EVENT_NAME +
          ' 參展廠商安全承諾書暨施工申請文件」，資訊如下：',
        '',
        '收執編號：' + (payload.receiptId || '-'),
        '提交時間：' + timestamp,
        '參展廠商：' + (payload.company || '-'),
        '攤位編號：' + (payload.booth || '-'),
        '上傳檔案總數：' + (payload.totalFiles || 0) + ' 份',
        '',
        '已上傳項目明細：',
        uploadedLines.join('\n'),
        '',
        '此為系統自動寄發之收執通知，請保留此信件以備查驗。',
        CONFIG.EVENT_NAME + ' 大會工作小組 敬上',
      ].join('\n');

      MailApp.sendEmail({
        to: payload.email,
        subject:
          '【收執通知】' +
          CONFIG.EVENT_NAME +
          ' 安全承諾書上傳成功（' +
          (payload.booth || '') +
          ' ' +
          (payload.company || '') +
          '）',
        body: body,
      });
      emailSent = true;
    } catch (mailErr) {
      // 寄信失敗不影響上傳成功結果
      emailSent = false;
    }
  }

  return jsonResponse({
    ok: true,
    emailSent: emailSent,
    spreadsheetUrl: sheet.getParent().getUrl(),
  });
}

function getRootFolder() {
  if (
    !CONFIG.ROOT_FOLDER_ID ||
    CONFIG.ROOT_FOLDER_ID === '請填入您的_GOOGLE_DRIVE_資料夾_ID'
  ) {
    throw new Error(
      '尚未於 Code.gs 設定 ROOT_FOLDER_ID，請填入 Google 雲端硬碟資料夾 ID 後重新部署。'
    );
  }
  return DriveApp.getFolderById(CONFIG.ROOT_FOLDER_ID);
}

function getOrCreateLogSheet() {
  let ss;
  if (CONFIG.SPREADSHEET_ID) {
    ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  } else {
    const rootFolder = getRootFolder();
    const sheetTitle = CONFIG.EVENT_NAME + '_安全承諾書繳交紀錄';
    const existing = rootFolder.getFilesByName(sheetTitle);
    if (existing.hasNext()) {
      ss = SpreadsheetApp.openById(existing.next().getId());
    } else {
      ss = SpreadsheetApp.create(sheetTitle);
      const file = DriveApp.getFileById(ss.getId());
      rootFolder.addFile(file);
      DriveApp.getRootFolder().removeFile(file);
    }
  }

  const sheet = ss.getSheets()[0];
  if (sheet.getLastRow() === 0) {
    const headers = [
      '提交時間',
      '收執編號',
      '參展廠商名稱',
      '攤位編號',
      '聯絡人',
      '聯絡電話',
      '電子郵件',
      '備註說明',
      '檔案總數',
      '雲端資料夾連結',
    ].concat(
      DOC_ITEMS.map(function (item) {
        return item.code + '_' + item.title + (item.required ? ' (*)' : '');
      })
    );
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function sanitizeName(str) {
  return String(str || '')
    .replace(/[\\/:*?"<>|#%]/g, '_')
    .trim()
    .slice(0, 80);
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}
