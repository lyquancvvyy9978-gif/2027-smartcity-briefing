/**
 * 2027 智慧城市展｜數位健康韌性醫療館 參與及報名頁面
 * Google Apps Script 後端（寫入 Google 試算表 ＋ 自動寄發承辦窗口通知信與報名者確認信）
 *
 * 部署步驟：
 * 1. 建立（或開啟）一個 Google 試算表，點選上方「擴充功能」→「Apps Script」
 *    （或直接前往 https://script.google.com/ 建立新專案）
 * 2. 將本程式碼完整貼上至 Code.gs，並按 Ctrl+S 儲存
 * 3. 修改下方 CONFIG 中的 NOTIFY_EMAILS（承辦窗口收件信箱，多筆請用逗號分隔）
 *    - 若從試算表內開啟 Apps Script，SPREADSHEET_ID 可留空，系統會直接寫入該試算表
 * 4. 點選右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 5. 複製部署後的「網頁應用程式網址」，填入 join.html 的 GAS_WEB_APP_URL（或先在預覽頁右上角設定測試）
 */

const CONFIG = {
  // 【選填】指定寫入的 Google 試算表 ID（網址 /d/ 與 /edit 之間的字串）
  // - 若本腳本是從 Google 試算表內「擴充功能 → Apps Script」建立，留空即可自動寫入該試算表
  // - 若為獨立專案且留空，首次收到報名時會自動於您的 Google 雲端硬碟建立試算表並記住 ID
  SPREADSHEET_ID: '',

  // 試算表工作表名稱
  SHEET_NAME: '參與登記名單',

  // 【建議填寫】承辦窗口通知信收件人（多位請用逗號分隔，例如 'ray@example.com, team@example.com'）
  // 若留空，預設寄給部署本腳本的 Google 帳號信箱
  NOTIFY_EMAILS: '',

  // 是否自動寄送通知信給承辦窗口
  SEND_STAFF_NOTIFICATION: true,

  // 是否自動寄送確認回執信給報名者
  SEND_CONFIRMATION_EMAIL: true,

  // 活動名稱（用於信件主旨與試算表標題）
  EVENT_NAME: '2027 智慧城市展「數位健康韌性醫療館」',
};

const SHEET_HEADERS = [
  '登記時間',
  '登記編號',
  '參與方案',
  '方案金額',
  '公司／機構名稱',
  '所屬產業領域',
  '統一編號',
  '聯絡人姓名',
  '職稱／部門',
  '電子信箱',
  '聯絡電話',
  '預計展示主題',
  '海外貴賓住宿人數',
  '3/18 場域參訪人數',
  '3/17 論壇講者預備',
  '預計出席人數',
  '補充需求或備註',
  '窗口通知',
  '報名者確認信',
];

/**
 * 健康檢查端點（供前端測試連線使用）
 */
function doGet() {
  return jsonResponse({
    ok: true,
    service: CONFIG.EVENT_NAME + ' 參與報名接收服務',
    version: '1.0.0',
    sendStaffNotification: CONFIG.SEND_STAFF_NOTIFICATION,
    sendConfirmationEmail: CONFIG.SEND_CONFIRMATION_EMAIL,
    timestamp: new Date().toISOString(),
  });
}

/**
 * 接收前端報名表單 POST 請求
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: '未收到有效請求內容' });
    }

    const payload = JSON.parse(e.postData.contents);
    if (!payload.company || !payload.contactName || !payload.email) {
      return jsonResponse({ ok: false, error: '缺少必填欄位（公司名稱、聯絡人或電子信箱）' });
    }

    const tz = Session.getScriptTimeZone() || 'Asia/Taipei';
    const now = new Date();
    const timestamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
    const regId =
      payload.regId ||
      'SC27-' +
        Utilities.formatDate(now, tz, 'MMdd') +
        '-' +
        Math.floor(1000 + Math.random() * 9000);

    const sheet = getOrCreateRegisterSheet();
    const spreadsheetUrl = sheet.getParent().getUrl();

    let staffNotified = false;
    let applicantNotified = false;

    // 1. 寄送通知信給承辦窗口
    if (CONFIG.SEND_STAFF_NOTIFICATION) {
      const recipients = resolveStaffEmails();
      if (recipients) {
        try {
          sendStaffEmail(recipients, regId, timestamp, payload, spreadsheetUrl);
          staffNotified = true;
        } catch (staffMailErr) {
          staffNotified = false;
        }
      }
    }

    // 2. 寄送確認回執信給報名者
    if (CONFIG.SEND_CONFIRMATION_EMAIL && payload.email) {
      try {
        sendApplicantEmail(regId, timestamp, payload);
        applicantNotified = true;
      } catch (appMailErr) {
        applicantNotified = false;
      }
    }

    // 3. 寫入 Google 試算表
    const row = [
      timestamp,
      regId,
      payload.planName || '',
      payload.planPrice || '',
      payload.company || '',
      payload.industry || '',
      payload.taxId || '',
      payload.contactName || '',
      payload.jobTitle || '',
      payload.email || '',
      payload.phone || '',
      payload.showcaseTopic || '',
      payload.vipCount || '',
      payload.visitSeats || '',
      payload.speakerInfo || '',
      payload.forumAttendees || '',
      payload.notes || '',
      staffNotified ? '已寄送' : '未寄送',
      applicantNotified ? '已寄送' : '未寄送',
    ];

    sheet.appendRow(row);

    return jsonResponse({
      ok: true,
      regId: regId,
      timestamp: timestamp,
      staffNotified: staffNotified,
      applicantNotified: applicantNotified,
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * 取得或自動建立報名紀錄試算表
 */
function getOrCreateRegisterSheet() {
  let ss = null;

  if (CONFIG.SPREADSHEET_ID) {
    ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  } else {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  }

  if (!ss) {
    const props = PropertiesService.getScriptProperties();
    const savedId = props.getProperty('AUTO_SPREADSHEET_ID');
    if (savedId) {
      try {
        ss = SpreadsheetApp.openById(savedId);
      } catch (e) {
        ss = null;
      }
    }
    if (!ss) {
      ss = SpreadsheetApp.create(CONFIG.EVENT_NAME + '_參與報名紀錄');
      props.setProperty('AUTO_SPREADSHEET_ID', ss.getId());
    }
  }

  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    sheet = ss.getSheets()[0];
    if (sheet.getLastRow() === 0) {
      sheet.setName(CONFIG.SHEET_NAME);
    } else {
      sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    }
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(SHEET_HEADERS);
    sheet.setFrozenRows(1);
    const headerRange = sheet.getRange(1, 1, 1, SHEET_HEADERS.length);
    headerRange.setBackground('#0b6e75');
    headerRange.setFontColor('#ffffff');
    headerRange.setFontWeight('bold');
  }

  return sheet;
}

/**
 * 決定承辦窗口通知信收件人
 */
function resolveStaffEmails() {
  const configured = String(CONFIG.NOTIFY_EMAILS || '').trim();
  if (configured) return configured;
  try {
    return Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || '';
  } catch (e) {
    return '';
  }
}

/**
 * 寄送通知信給承辦窗口
 */
function sendStaffEmail(recipients, regId, timestamp, p, spreadsheetUrl) {
  const lines = [
    '收到一筆新的「' + CONFIG.EVENT_NAME + '」線上參與登記：',
    '',
    '登記編號：' + regId,
    '登記時間：' + timestamp,
    '參與方案：' + (p.planName || '-') + '（' + (p.planPrice || '-') + '）',
    '公司／機構：' + (p.company || '-'),
    '產業領域：' + (p.industry || '-'),
    '統一編號：' + (p.taxId || '未填寫'),
    '聯絡人：' + (p.contactName || '-') + '（' + (p.jobTitle || '-') + '）',
    '電子信箱：' + (p.email || '-'),
    '聯絡電話：' + (p.phone || '-'),
  ];

  if (p.showcaseTopic) lines.push('預計展示主題：' + p.showcaseTopic);
  if (p.vipCount !== '' && p.vipCount !== undefined) {
    lines.push('海外貴賓住宿：' + p.vipCount + ' 名');
  }
  if (p.visitSeats !== '' && p.visitSeats !== undefined) {
    lines.push('3/18 場域參訪：' + p.visitSeats + ' 名');
  }
  if (p.speakerInfo) lines.push('3/17 論壇講者預備：' + p.speakerInfo);
  if (p.forumAttendees) lines.push('預計出席人數：' + p.forumAttendees + ' 位');
  if (p.notes) lines.push('補充備註：' + p.notes);

  lines.push('');
  lines.push('完整報名總表：' + spreadsheetUrl);

  MailApp.sendEmail({
    to: recipients,
    replyTo: p.email || undefined,
    subject:
      '【新報名通知】' +
      (p.planName || '參與登記') +
      '｜' +
      (p.company || '') +
      '（' +
      regId +
      '）',
    body: lines.join('\n'),
  });
}

/**
 * 寄送確認回執信給報名者
 */
function sendApplicantEmail(regId, timestamp, p) {
  const isPartnerWithVip = p.plan === 'pilot' || p.plan === 'cocreate';
  const lines = [
    (p.contactName || '貴賓') + ' 您好：',
    '',
    '感謝您登記參與「' + CONFIG.EVENT_NAME + '」，我們已收到您的報名資料，摘要如下：',
    '',
    '登記編號：' + regId,
    '登記時間：' + timestamp,
    '參與方案：' + (p.planName || '-') + '（' + (p.planPrice || '-') + '）',
    '公司／機構：' + (p.company || '-'),
    '聯絡人：' + (p.contactName || '-') + '（' + (p.jobTitle || '-') + '）',
    '聯絡電話：' + (p.phone || '-'),
  ];

  if (p.showcaseTopic) lines.push('預計展示主題：' + p.showcaseTopic);
  if (p.vipCount !== '' && p.vipCount !== undefined) {
    lines.push('預計申請海外貴賓住宿：' + p.vipCount + ' 名');
  }
  if (p.visitSeats !== '' && p.visitSeats !== undefined) {
    lines.push('3/18 國際貴賓場域參訪：' + p.visitSeats + ' 名');
  }
  if (p.speakerInfo) lines.push('3/17 論壇講者預備：' + p.speakerInfo);
  if (p.forumAttendees) lines.push('預計出席人數：' + p.forumAttendees + ' 位');
  if (p.notes) lines.push('備註事項：' + p.notes);

  lines.push('');
  lines.push('後續流程說明：');
  lines.push('・主辦單位窗口將於 2 個工作天內與您聯繫，確認展位配置、合約或論壇席次。');
  if (isPartnerWithVip) {
    lines.push('・提醒：海外貴賓展期免費住宿（3/15–3/17 共 3 晚）須於 2027/1/20 前提交名單並配合大會飯店。');
  }
  lines.push('');
  lines.push('此為系統自動寄發之登記確認信，請保留本信件以利後續聯繫。');
  lines.push(CONFIG.EVENT_NAME + ' 籌備工作小組 敬上');

  MailApp.sendEmail({
    to: p.email,
    subject: '【登記確認】' + CONFIG.EVENT_NAME + '（編號：' + regId + '）',
    body: lines.join('\n'),
  });
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}
