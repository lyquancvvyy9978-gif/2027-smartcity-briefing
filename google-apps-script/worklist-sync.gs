/**
 * 智慧城市展暨淨零城市展｜設計工作項目總表 — Google Apps Script 即時同步 API
 *
 * 部署步驟：
 * 1. 【重要】若原始檔案仍為 Excel (.xlsx) 格式，請先於 Google 試算表左上角點選
 *    「檔案」→「另存為 Google 試算表」，取得轉換後的試算表 ID（網址 /d/ 與 /edit 之間的字串）。
 *    （若想直接讀取 .xlsx 檔，請於 Apps Script 左側「服務 +」新增「Drive API」進階服務）
 * 2. 打開轉換後的試算表 → 上方選單「擴充功能」→「Apps Script」（或前往 https://script.google.com/ 建立新專案）
 * 3. 將本檔案程式碼完整貼入 Code.gs，若為獨立專案請確認下方 CONFIG.SPREADSHEET_ID
 * 4. 點選右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 5. 複製部署後的「網頁應用程式網址」（https://script.google.com/macros/s/.../exec），
 *    貼到網頁端「同步設定」或寫入 design-worklist.html 的 DEFAULT_GAS_WEB_APP_URL 即可即時同步！
 */

const CONFIG = {
  // 試算表 ID（若此腳本是從試算表「擴充功能 → Apps Script」建立，留空即可自動讀取目前試算表）
  SPREADSHEET_ID: '1ZU3nSlOgZQ2n1ag3i11lEL4JfKo8PJAm',

  // 快取秒數（避免短時間頻繁存取逾時；前端點「立即同步」會帶 refresh=1 強制更新）
  CACHE_SECONDS: 60,

  // 頁面標題與原始連結
  TITLE: '智慧城市展暨淨零城市展 — 設計工作項目總表',
};

const SHEET_DEFS = [
  { key: 'pre_expo', label: '展前製作物', match: ['展前製作物'] },
  { key: 'opening_rooms', label: '開幕・會議室・媒合・休息', match: ['開幕', '會議室', '媒合'] },
  { key: 'floor_4f', label: '4F 展區製作物', match: ['4F'] },
  { key: 'floor_1f', label: '1F・館外・B1・7F', match: ['1F'] },
  { key: 'netzero_summit', label: '淨零城市峰會', match: ['淨零城市峰會', '淨零'] },
  { key: 'press_conf', label: '展前記者會', match: ['展前記者會', '記者會'] },
];

/**
 * Web App GET 進入點
 * 支援參數：
 *   - action=ping      : 測試連線與回傳試算表基本資訊
 *   - action=data      : （預設）回傳所有工作表解析後的工作項目 JSON
 *   - refresh=1        : 略過快取強制重新讀取試算表
 *   - callback=fnName  : 選填，支援 JSONP（本機 file:// 開啟網頁時亦可用）
 */
function doGet(e) {
  const params = (e && e.parameter) || {};
  const action = params.action || 'data';
  const callback = params.callback || '';

  try {
    if (action === 'ping') {
      const opened = openTargetSpreadsheet();
      try {
        const ss = opened.spreadsheet;
        return buildResponse({
          ok: true,
          service: CONFIG.TITLE + ' 即時同步 API',
          version: '1.0.0',
          spreadsheetTitle: ss.getName(),
          spreadsheetUrl: ss.getUrl(),
          sheetNames: ss.getSheets().map(function (s) { return s.getName(); }),
          convertedFromXlsx: opened.isTemp,
          timestamp: new Date().toISOString(),
        }, callback);
      } finally {
        opened.cleanup();
      }
    }

    const forceRefresh = params.refresh === '1' || params.refresh === 'true';
    const cache = CacheService.getScriptCache();
    const cacheKey = 'WORKLIST_SYNC_V1';

    if (!forceRefresh) {
      const cached = cache.get(cacheKey);
      if (cached) {
        return buildRawJsonResponse(cached, callback);
      }
    }

    const payload = buildWorklistPayload();
    const serialized = JSON.stringify(payload);

    // CacheService 單筆上限 100KB，超過時僅略過快取不影響回傳
    if (serialized.length < 95000) {
      try {
        cache.put(cacheKey, serialized, CONFIG.CACHE_SECONDS);
      } catch (cacheErr) {
        // ignore cache quota error
      }
    }

    return buildRawJsonResponse(serialized, callback);
  } catch (err) {
    return buildResponse({
      ok: false,
      error: err && err.message ? err.message : String(err),
      timestamp: new Date().toISOString(),
    }, callback);
  }
}

/**
 * 開啟目標試算表：
 * 1. 若為綁定型腳本，優先使用 getActiveSpreadsheet()
 * 2. 否則以 CONFIG.SPREADSHEET_ID 開啟原生 Google 試算表
 * 3. 若檔案為 .xlsx 且專案已啟用 Drive 進階服務，自動暫存轉換後讀取並清理暫存檔
 */
function openTargetSpreadsheet() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active && (!CONFIG.SPREADSHEET_ID || active.getId() === CONFIG.SPREADSHEET_ID)) {
    return { spreadsheet: active, isTemp: false, cleanup: function () {} };
  }

  if (!CONFIG.SPREADSHEET_ID) {
    throw new Error('尚未設定 CONFIG.SPREADSHEET_ID，且找不到目前綁定的試算表。');
  }

  try {
    var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    return { spreadsheet: ss, isTemp: false, cleanup: function () {} };
  } catch (openErr) {
    // 檢查是否為 .xlsx 檔案，嘗試透過 Drive API 暫存轉換
    if (typeof Drive !== 'undefined' && Drive.Files) {
      try {
        var tempId = convertXlsxToTempSheet(CONFIG.SPREADSHEET_ID);
        var tempSs = SpreadsheetApp.openById(tempId);
        return {
          spreadsheet: tempSs,
          isTemp: true,
          cleanup: function () {
            try {
              DriveApp.getFileById(tempId).setTrashed(true);
            } catch (e) {}
          },
        };
      } catch (convErr) {
        throw new Error(
          '無法透過 Drive API 轉換 .xlsx 檔案（' + convErr.message + '）。' +
          '建議直接於 Google 試算表點選「檔案 → 另存為 Google 試算表」，並將新的試算表 ID 填入 CONFIG.SPREADSHEET_ID。'
        );
      }
    }

    throw new Error(
      '無法直接開啟試算表（' + openErr.message + '）。' +
      '若來源檔案為 Excel (.xlsx) 格式，請於 Google 試算表點選「檔案 → 另存為 Google 試算表」後填入新的 ID；' +
      '或於 Apps Script 左側「服務 +」新增「Drive API」以支援直接讀取 .xlsx。'
    );
  }
}

function convertXlsxToTempSheet(fileId) {
  var resource = {
    name: '_tmp_worklist_sync_' + Date.now(),
    title: '_tmp_worklist_sync_' + Date.now(),
    mimeType: MimeType.GOOGLE_SHEETS,
  };
  // 相容 Drive API v3 (copy) 與 v2 (copy)
  var copied = Drive.Files.copy(resource, fileId);
  return copied.id;
}

/**
 * 讀取所有工作表並組合為前端所需的標準 JSON 結構
 */
function buildWorklistPayload() {
  var opened = openTargetSpreadsheet();
  try {
    var ss = opened.spreadsheet;
    var sheets = ss.getSheets();
    var allItems = [];
    var allYearsSet = {};
    var ownersInfo = { '2026': '', '2025': '' };
    var nextId = 1;

    sheets.forEach(function (sheet) {
      var sheetName = sheet.getName();
      var def = resolveSheetDef(sheetName);
      var range = sheet.getDataRange();
      var values = range.getValues();
      var richValues = [];
      try {
        richValues = range.getRichTextValues();
      } catch (e) {
        richValues = [];
      }

      if (!values || values.length === 0) return;

      var parsed = parseSheetRows(def, sheetName, values, richValues, nextId, ownersInfo);
      parsed.items.forEach(function (item) {
        allItems.push(item);
        (item.years || []).forEach(function (y) {
          allYearsSet[y] = true;
        });
      });
      nextId = parsed.nextId;
    });

    var sortedYears = Object.keys(allYearsSet)
      .map(function (y) { return Number(y); })
      .filter(function (y) { return !isNaN(y); })
      .sort(function (a, b) { return b - a; });

    if (sortedYears.length === 0) {
      sortedYears = [2027, 2026, 2025, 2024, 2023, 2022];
    }

    return {
      ok: true,
      syncedAt: new Date().toISOString(),
      meta: {
        title: CONFIG.TITLE,
        sourceTitle: ss.getName(),
        sourceUrl: 'https://docs.google.com/spreadsheets/d/' + (CONFIG.SPREADSHEET_ID || ss.getId()) + '/edit',
        years: sortedYears,
        owners: ownersInfo,
      },
      items: allItems,
    };
  } finally {
    opened.cleanup();
  }
}

function resolveSheetDef(sheetName) {
  for (var i = 0; i < SHEET_DEFS.length; i++) {
    var def = SHEET_DEFS[i];
    for (var j = 0; j < def.match.length; j++) {
      if (sheetName.indexOf(def.match[j]) !== -1) {
        return def;
      }
    }
  }
  return { key: 'other_' + sheetName, label: sheetName };
}

function parseSheetRows(def, sheetName, values, richValues, startId, ownersInfo) {
  var items = [];
  var id = startId;

  function cellStr(r, c) {
    if (!values[r] || c >= values[r].length) return '';
    return formatCellValue(values[r][c]);
  }

  function rowLinks(r, cols) {
    var found = [];
    var seen = {};
    cols.forEach(function (c) {
      // 1. RichText links
      if (richValues[r] && richValues[r][c]) {
        var rt = richValues[r][c];
        try {
          var directUrl = rt.getLinkUrl();
          if (directUrl && !seen[directUrl]) {
            seen[directUrl] = true;
            found.push({ label: rt.getText() || '雲端 / 參考連結', url: directUrl });
          }
          var runs = rt.getRuns ? rt.getRuns() : [];
          runs.forEach(function (run) {
            var u = run.getLinkUrl();
            if (u && !seen[u]) {
              seen[u] = true;
              found.push({ label: (run.getText() || '').trim() || '雲端 / 參考連結', url: u });
            }
          });
        } catch (e) {}
      }
      // 2. Plain text URLs
      var text = cellStr(r, c);
      var matches = text.match(/https?:\/\/[^\s\)\],\"']+/g) || [];
      matches.forEach(function (u) {
        u = u.replace(/[.,;:]+$/, '');
        if (!seen[u]) {
          seen[u] = true;
          found.push({ label: '雲端 / 參考連結', url: u });
        }
      });
    });
    return found;
  }

  // 從標題列動態偵測所有年份欄（例如 2028, 2027, 2026圖案, 2025設計物...）
  function detectHeaderYears(headerRow) {
    var years = [];
    var colMap = {};
    (headerRow || []).forEach(function (cell, idx) {
      var s = formatCellValue(cell);
      var m = s.match(/(202\d)/);
      if (m) {
        var yr = Number(m[1]);
        if (years.indexOf(yr) === -1) years.push(yr);
        colMap[yr] = idx;
      }
    });
    years.sort(function (a, b) { return b - a; });
    return { years: years, colMap: colMap };
  }

  // 1. 展前製作物
  if (def.key === 'pre_expo') {
    var hy = detectHeaderYears(values[0]);
    var sheetYears = hy.years.length ? hy.years : [2027, 2026, 2025, 2024];
    var currentParent = '';

    for (var r = 1; r < values.length; r++) {
      var title = cellStr(r, 0);
      var copyText = cellStr(r, 1);
      var driveName = cellStr(r, 2);
      var qty = cleanNum(cellStr(r, 7));
      var size = cellStr(r, 8);
      var draftFmt = formatDateCell(values[r][9]);
      var doneFmt = formatDateCell(values[r][10]);

      if (!title && !copyText && !driveName && !size && !doneFmt) continue;
      if (title) {
        currentParent = title;
      } else {
        var sub = copyText.split('\n')[0].substring(0, 30);
        title = currentParent ? currentParent + ' - ' + sub : sub;
      }

      var yearNotes = collectYearNotes(values[r], hy.colMap);
      var mentioned = detectYearsInText([title, copyText, driveName, draftFmt, doneFmt].join(' '));
      items.push({
        id: id++,
        sheet: def.label,
        sheetKey: def.key,
        code: 'PRE-' + pad2(r + 1),
        zone: '展前宣傳',
        category: currentParent && currentParent !== title ? currentParent : '展前製作物',
        title: title,
        copy: copyText,
        size: size,
        qty: qty,
        vendor: '',
        driveName: driveName,
        links: rowLinks(r, [1, 2]),
        draftDate: draftFmt,
        doneDate: doneFmt,
        status: inferStatus(doneFmt, draftFmt, copyText),
        years: sheetYears,
        highlightYears: mentioned.length ? mentioned : sheetYears.slice(0, 2),
        yearNotes: yearNotes,
      });
    }
    return { items: items, nextId: id };
  }

  // 2. 開幕・會議室・媒合・休息
  if (def.key === 'opening_rooms') {
    var hy2 = detectHeaderYears(values[0]);
    var sheetYears2 = hy2.years.length ? hy2.years : [2027, 2026, 2025, 2024];
    var currentZone = '開幕典禮／大會主舞台';
    var codeMap = { '44958': '2-1', '44959': '2-2', '45047': '5-1', '45048': '5-2' };

    for (var r2 = 1; r2 < values.length; r2++) {
      var rawCode = cleanNum(cellStr(r2, 0));
      var loc = cellStr(r2, 1);
      var size2 = cellStr(r2, 2);
      var drive2 = cellStr(r2, 3);
      var y26 = cellStr(r2, 5);
      var y25 = cellStr(r2, 6);
      var propFmt = formatDateCell(values[r2][8]);
      var doneFmt2 = formatDateCell(values[r2][9]);

      if (!rawCode && !loc && !size2 && !drive2 && !y26 && !y25 && !doneFmt2) continue;
      if (r2 === 1) continue;
      if (r2 === 2) {
        if (y26) ownersInfo['2026'] = y26;
        if (y25) ownersInfo['2025'] = y25;
        continue;
      }

      var codeClean = codeMap[rawCode] || rawCode;
      if (loc && /(展中會議室A|展中會議室B|展中會議室C|媒合洽談區|4F用餐區|4F咖啡區|買主洽談區|記者室|綜合交流區|VIP Room|AI專區|非凡攤位|4F\s*沒有)/.test(loc)) {
        currentZone = loc.replace(/\n+/g, ' ');
        if ((size2 === '' || size2 === '示意圖請放這') && !doneFmt2 && !propFmt) continue;
        if (/4F\s*沒有/.test(loc)) {
          currentZone = currentZone + ' (備用/未設)';
          continue;
        }
      }

      var title2 = loc ? loc.replace(/\n+/g, ' ') : (size2 ? size2.split('\n')[0] : drive2);
      if (!title2) continue;

      var status2 = size2.trim() === '沒有' ? '不需製作' : inferStatus(doneFmt2, propFmt, size2 + ' ' + doneFmt2);
      var yearNotes2 = collectYearNotes(values[r2], hy2.colMap);
      var mentioned2 = detectYearsInText([loc, size2, drive2, y26, y25, propFmt, doneFmt2].join(' '));

      items.push({
        id: id++,
        sheet: def.label,
        sheetKey: def.key,
        code: codeClean || ('OP-' + pad2(r2 + 1)),
        zone: currentZone,
        category: currentZone.split(' ')[0] || '公設空間',
        title: title2,
        copy: [y25, y26].filter(Boolean).join('\n'),
        size: size2,
        qty: '',
        vendor: '',
        driveName: drive2,
        links: rowLinks(r2, [2, 3, 5, 6]),
        draftDate: propFmt,
        doneDate: doneFmt2,
        status: status2,
        years: sheetYears2,
        highlightYears: mentioned2.length ? mentioned2 : sheetYears2.slice(0, 2),
        yearNotes: yearNotes2,
      });
    }
    return { items: items, nextId: id };
  }

  // 3. 4F
  if (def.key === 'floor_4f') {
    var hy3 = detectHeaderYears(values[0]);
    var sheetYears3 = hy3.years.length ? hy3.years : [2027, 2026, 2025, 2024, 2023, 2022];

    for (var r3 = 1; r3 < values.length; r3++) {
      var code3 = cleanNum(cellStr(r3, 0));
      var proj3 = cellStr(r3, 1);
      var prod3 = cellStr(r3, 2);
      var copy3 = cellStr(r3, 3);
      var drive3 = cellStr(r3, 4);
      var vendor3 = cellStr(r3, 10);
      var driveLink3 = cellStr(r3, 11);
      var qty3 = cleanNum(cellStr(r3, 13));
      var size3 = cellStr(r3, 14);
      var draft3 = formatDateCell(values[r3][15]);
      var done3 = formatDateCell(values[r3][16]);

      if (!prod3 && copy3 === 'S區入口處') {
        prod3 = 'ESG X型展架 (S區入口處)';
        size3 = vendor3;
        drive3 = driveLink3;
        driveLink3 = '';
        vendor3 = '';
      }
      if (!prod3 && !copy3) continue;

      var yearNotes3 = collectYearNotes(values[r3], hy3.colMap);
      var mentioned3 = detectYearsInText([copy3, draft3, done3].join(' '));
      items.push({
        id: id++,
        sheet: def.label,
        sheetKey: def.key,
        code: code3 || ('4F-' + pad2(r3 + 1)),
        zone: '4F',
        category: proj3 || '4F',
        title: prod3.replace(/\n+/g, ' '),
        copy: copy3,
        size: size3,
        qty: qty3,
        vendor: vendor3,
        driveName: drive3 || (!/^https?:/.test(driveLink3) ? driveLink3 : ''),
        links: rowLinks(r3, [3, 4, 11]),
        draftDate: draft3,
        doneDate: done3,
        status: inferStatus(done3, draft3, copy3),
        years: sheetYears3,
        highlightYears: mentioned3.length ? mentioned3 : sheetYears3.slice(0, 2),
        yearNotes: yearNotes3,
      });
    }
    return { items: items, nextId: id };
  }

  // 4. 1F
  if (def.key === 'floor_1f') {
    var hy4 = detectHeaderYears(values[0]);
    var sheetYears4 = hy4.years.length ? hy4.years : [2027, 2026, 2025, 2024, 2023, 2022];
    var currentArea = '館外';

    for (var r4 = 1; r4 < values.length; r4++) {
      var area4 = cellStr(r4, 0);
      if (area4) currentArea = area4;
      var code4 = cleanNum(cellStr(r4, 1));
      var proj4 = cellStr(r4, 2);
      var prod4 = cellStr(r4, 3);
      var copy4 = cellStr(r4, 4);
      var drive4 = cellStr(r4, 5);
      var vendor4 = cellStr(r4, 11);
      var driveLink4 = cellStr(r4, 12);
      var qty4 = cleanNum(cellStr(r4, 14));
      var size4 = cellStr(r4, 15);
      var draft4 = formatDateCell(values[r4][16]);
      var done4 = formatDateCell(values[r4][17]);

      if (!prod4 && !copy4 && !drive4) continue;
      if (prod4.indexOf('在四樓頁面') !== -1) continue;

      var title4 = (prod4 || proj4 || drive4).replace(/\n+/g, ' ');
      if (!title4) continue;

      var yearNotes4 = collectYearNotes(values[r4], hy4.colMap);
      var mentioned4 = detectYearsInText([copy4, drive4, draft4, done4].join(' '));
      items.push({
        id: id++,
        sheet: def.label,
        sheetKey: def.key,
        code: code4 || ('1F-' + pad2(r4 + 1)),
        zone: currentArea,
        category: proj4 ? proj4.replace(/\n+/g, ' ') : currentArea,
        title: title4,
        copy: copy4,
        size: size4,
        qty: qty4,
        vendor: vendor4,
        driveName: drive4 || (!/^https?:/.test(driveLink4) ? driveLink4 : ''),
        links: rowLinks(r4, [4, 5, 12]),
        draftDate: draft4,
        doneDate: done4,
        status: inferStatus(done4, draft4, copy4),
        years: sheetYears4,
        highlightYears: mentioned4.length ? mentioned4 : sheetYears4.slice(0, 2),
        yearNotes: yearNotes4,
      });
    }
    return { items: items, nextId: id };
  }

  // 5. 淨零城市峰會
  if (def.key === 'netzero_summit') {
    var headerIdx = -1;
    for (var r5 = 0; r5 < values.length; r5++) {
      if (cellStr(r5, 0) === '編號' || cellStr(r5, 1) === '輸出需求') {
        headerIdx = r5;
        break;
      }
    }
    var lastCode5 = '';
    for (var i5 = headerIdx + 1; i5 < values.length; i5++) {
      var code5 = cleanNum(cellStr(i5, 0));
      var reqType5 = cellStr(i5, 1);
      var size5 = cellStr(i5, 2);
      var name5 = cellStr(i5, 3);
      if (!code5 && !reqType5 && !size5 && !name5) continue;
      if (code5) lastCode5 = code5;

      items.push({
        id: id++,
        sheet: def.label,
        sheetKey: def.key,
        code: lastCode5 || ('NZ-' + pad2(i5 + 1)),
        zone: '淨零城市峰會',
        category: reqType5 || '峰會製作物',
        title: reqType5 ? name5 + '（' + reqType5 + '）' : name5,
        copy: name5.indexOf('視覺確認中') !== -1 ? '視覺確認中' : '',
        size: size5,
        qty: '1',
        vendor: '',
        driveName: '',
        links: [],
        draftDate: '',
        doneDate: '',
        status: name5.indexOf('確認中') !== -1 ? '初稿/修改中' : '待確認/規劃中',
        years: [2027, 2026],
        highlightYears: [2027, 2026],
        yearNotes: {},
      });
    }
    return { items: items, nextId: id };
  }

  // 6. 展前記者會
  if (def.key === 'press_conf') {
    var pressLinks = rowLinks(0, [0, 1, 2, 3, 4, 5]).concat(rowLinks(1, [0, 1, 2, 3, 4, 5]));
    var hy6 = detectHeaderYears(values[2]);
    var sheetYears6 = hy6.years.length ? hy6.years : [2026, 2025, 2024];

    for (var r6 = 3; r6 < values.length; r6++) {
      var title6 = cellStr(r6, 0);
      var eta6 = cellStr(r6, 1);
      var size6 = cellStr(r6, 2);
      var designReq6 = cellStr(r6, 3);
      var textReq6 = cellStr(r6, 4);
      var qty6 = cleanNum(cellStr(r6, 5));
      var drive6 = cellStr(r6, 6);
      var draft6 = formatDateCell(values[r6][10]);
      var done6 = formatDateCell(values[r6][11]);

      if (!title6 && !eta6 && !size6 && !designReq6 && !done6) continue;
      if (!eta6 && !size6 && !designReq6 && !done6) continue;

      var status6 = (qty6 === 'X' || title6.indexOf('今年應該不用') !== -1)
        ? '不需製作'
        : inferStatus(done6, draft6, title6 + ' ' + qty6);

      var vendor6 = '';
      if (title6.indexOf('浩智/天力') !== -1) vendor6 = '浩智 / 天力';
      else if (title6.indexOf('浩智') !== -1) vendor6 = '浩智';
      else if (qty6.indexOf('天力') !== -1) vendor6 = '天力';

      var copyParts = [];
      if (designReq6) copyParts.push('【設計需求】\n' + designReq6);
      if (textReq6) copyParts.push('【文字需求】\n' + textReq6);
      if (eta6) copyParts.push('【預計日期】' + eta6);

      var yearNotes6 = collectYearNotes(values[r6], hy6.colMap);
      items.push({
        id: id++,
        sheet: def.label,
        sheetKey: def.key,
        code: 'PR-' + pad2(r6 - 2),
        zone: '展前記者會',
        category: '記者會設計需求物',
        title: title6.replace(/\n+/g, ' '),
        copy: copyParts.join('\n\n'),
        size: size6,
        qty: qty6,
        vendor: vendor6,
        driveName: drive6,
        links: pressLinks.slice(0, 2),
        draftDate: draft6,
        doneDate: done6,
        status: status6,
        years: sheetYears6,
        highlightYears: [sheetYears6[0] || 2026],
        yearNotes: yearNotes6,
      });
    }
    return { items: items, nextId: id };
  }

  return { items: items, nextId: id };
}

function collectYearNotes(row, colMap) {
  var notes = {};
  Object.keys(colMap).forEach(function (yr) {
    var val = formatCellValue(row[colMap[yr]]);
    if (val) notes[yr] = val;
  });
  return notes;
}

function formatCellValue(val) {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone() || 'Asia/Taipei', 'yyyy/MM/dd');
  }
  return String(val).trim();
}

function formatDateCell(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone() || 'Asia/Taipei', 'yyyy/MM/dd');
  }
  var s = String(val).trim();
  if (/^\d{5}(\.0)?$/.test(s)) {
    var n = Math.floor(Number(s));
    if (n >= 43000 && n <= 50000) {
      var d = new Date(Date.UTC(1899, 11, 30) + n * 86400000);
      return Utilities.formatDate(d, 'UTC', 'yyyy/MM/dd');
    }
  }
  return s;
}

function cleanNum(s) {
  if (!s) return '';
  return /^\d+\.0$/.test(s) ? s.slice(0, -2) : s;
}

function pad2(n) {
  return n < 10 ? '0' + n : String(n);
}

function detectYearsInText(s) {
  var matches = (s || '').match(/202\d/g) || [];
  var map = {};
  matches.forEach(function (y) { map[Number(y)] = true; });
  return Object.keys(map).map(Number).sort(function (a, b) { return b - a; });
}

function inferStatus(doneStr, draftStr, notesStr) {
  var combined = (doneStr || '') + ' ' + (notesStr || '');
  if (/(完稿|完成|上傳完稿)/.test(combined)) return '已完成';
  if (doneStr && /^202\d\/\d{1,2}\/\d{1,2}/.test(doneStr)) return '已完成';
  if ((notesStr === '沒有' || notesStr === 'X' || combined.indexOf('今年應該不用') !== -1) && !doneStr) {
    return '不需製作';
  }
  if (draftStr) return '初稿/修改中';
  return '待確認/規劃中';
}

function buildResponse(obj, callback) {
  return buildRawJsonResponse(JSON.stringify(obj), callback);
}

function buildRawJsonResponse(jsonStr, callback) {
  if (callback && /^[A-Za-z_$][0-9A-Za-z_$.]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + jsonStr + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(jsonStr)
    .setMimeType(ContentService.MimeType.JSON);
}
