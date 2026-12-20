
/******************************************************
 * 🌱 綠色採購回報管理系統
 * Backend: Google Apps Script
 *
 * 使用服務：
 * - Google Sheets：回報資料
 * - Google Drive：附件儲存
 * - LINE LIFF：使用者登入
 *
 * 安全原則：
 * - 必須通過 LINE ID Token 驗證
 * - 必須在員工白名單內才能填報
 * - 填報人只能讀取及修改自己的資料
 * - 管理員須使用獨立 PIN 登入
 ******************************************************/

const CONFIG = {
  PURCHASE_SHEET: '採購回報',
  REQUEST_SHEET: '簡易需求',
  MAX_FILE_SIZE: 5 * 1024 * 1024,
  ALLOWED_MIME_TYPES: [
    'application/pdf',
    'image/jpeg',
    'image/png'
  ],
  ADMIN_CACHE_SECONDS: 3600
};

const PURCHASE_HEADERS = [
  '回報編號',
  '建立時間',
  'LINE使用者ID',
  '填報姓名',
  '部門',
  '採購日期',
  '供應商',
  '品項名稱',
  '採購金額',
  '綠色採購認定',
  '綠色採購類型',
  '備註',
  '附件連結',
  '處理狀態',
  '會計認定',
  '最後更新時間'
];

const REQUEST_HEADERS = [
  '回報編號',
  '建立時間',
  'LINE使用者ID',
  '填報姓名',
  '部門',
  '需求類型',
  '需求內容',
  '備註',
  '附件連結',
  '處理狀態',
  '最後更新時間'
];


/******************************************************
 * 一、系統初始化
 ******************************************************/

/**
 * 第一次部署前執行一次。
 * 自動建立 Google Sheets 工作表及 Drive 附件資料夾。
 */
function setupSystem() {
  const props = PropertiesService.getScriptProperties();

  let spreadsheetId = props.getProperty('SPREADSHEET_ID');
  let spreadsheet;

  if (spreadsheetId) {
    spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  } else {
    spreadsheet = SpreadsheetApp.create('綠色採購回報管理資料庫');
    props.setProperty('SPREADSHEET_ID', spreadsheet.getId());
  }

  createSheetIfNeeded_(
    spreadsheet,
    CONFIG.PURCHASE_SHEET,
    PURCHASE_HEADERS
  );

  createSheetIfNeeded_(
    spreadsheet,
    CONFIG.REQUEST_SHEET,
    REQUEST_HEADERS
  );

  let folderId = props.getProperty('UPLOAD_FOLDER_ID');

  if (!folderId) {
    const folder = DriveApp.createFolder('綠色採購回報附件');
    folderId = folder.getId();
    props.setProperty('UPLOAD_FOLDER_ID', folderId);
  }

  Logger.log('系統初始化完成');
  Logger.log('試算表網址：' + spreadsheet.getUrl());
  Logger.log('附件資料夾 ID：' + folderId);

  return {
    success: true,
    spreadsheetUrl: spreadsheet.getUrl(),
    uploadFolderId: folderId
  };
}


function createSheetIfNeeded_(spreadsheet, sheetName, headers) {
  let sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold');
  }

  return sheet;
}


/******************************************************
 * 二、網頁入口
 ******************************************************/

function doGet(e) {
  const page = e && e.parameter ? e.parameter.page : '';

  if (page === 'admin') {
    return HtmlService.createTemplateFromFile('Admin')
      .evaluate()
      .setTitle('綠色採購管理後台')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('綠色採購回報系統')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}


function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}


/******************************************************
 * 三、系統設定及安全驗證
 ******************************************************/

/**
 * 必須在 Apps Script Script Properties 設定：
 *
 * LINE_CHANNEL_ID
 * ALLOWED_LINE_USER_IDS
 * SPREADSHEET_ID
 * UPLOAD_FOLDER_ID
 * ADMIN_PIN
 * ADMIN_EMAILS
 *
 * ALLOWED_LINE_USER_IDS 格式：
 * Uxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx
 * Uyyyyyyyyyyyyyyyyyyyyyyyyyyyyyyyy
 *
 * 多位員工可用逗號或換行分隔。
 */


/**
 * 驗證 LINE ID Token。
 * 不信任前端自行傳送的姓名或 LINE ID。
 */
function verifyLineUser_(idToken) {
  if (!idToken) {
    throw new Error('請先使用 LINE 登入。');
  }

  const props = PropertiesService.getScriptProperties();

  const channelId = props.getProperty('LINE_CHANNEL_ID');
  const allowedIds = props.getProperty('ALLOWED_LINE_USER_IDS');

  if (!channelId) {
    throw new Error('系統尚未設定 LINE_CHANNEL_ID。');
  }

  if (!allowedIds || !allowedIds.trim()) {
    throw new Error('尚未設定員工白名單，系統暫停使用。');
  }

  const response = UrlFetchApp.fetch(
    'https://api.line.me/oauth2/v2.1/verify',
    {
      method: 'post',
      payload: {
        id_token: idToken,
        client_id: channelId
      },
      muteHttpExceptions: true
    }
  );

  if (response.getResponseCode() !== 200) {
    throw new Error('LINE 登入驗證失敗，請重新登入。');
  }

  const claims = JSON.parse(response.getContentText());

  if (!claims.sub) {
    throw new Error('無法取得 LINE 使用者識別資料。');
  }

  const employeeIds = allowedIds
    .split(/[\n,;]+/)
    .map(id => id.trim())
    .filter(Boolean);

  if (employeeIds.indexOf(claims.sub) === -1) {
    throw new Error('您尚未取得本系統使用權限，請聯絡管理人員。');
  }

  return {
    lineUserId: claims.sub,
    name: claims.name || ''
  };
}


/**
 * 取得使用者身分。
 * 前端登入後可呼叫此函式確認是否有權限。
 */
function getCurrentUser(idToken) {
  const user = verifyLineUser_(idToken);

  return {
    success: true,
    lineUserId: user.lineUserId,
    name: user.name
  };
}


/******************************************************
 * 四、共用工具
 ******************************************************/

function getSpreadsheet_() {
  const id = PropertiesService.getScriptProperties()
    .getProperty('SPREADSHEET_ID');

  if (!id) {
    throw new Error('尚未初始化資料庫，請先執行 setupSystem()。');
  }

  return SpreadsheetApp.openById(id);
}


function getSheet_(sheetName) {
  const sheet = getSpreadsheet_().getSheetByName(sheetName);

  if (!sheet) {
    throw new Error('找不到資料工作表：' + sheetName);
  }

  return sheet;
}


function createRecordId_(prefix) {
  const date = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyyMMdd'
  );

  return prefix + '-' + date + '-' +
    Utilities.getUuid().substring(0, 8).toUpperCase();
}


function getCellValue_(row, index) {
  return row[index] === undefined ? '' : row[index];
}


function sendAdminNotification_(subject, body) {
  const emails = PropertiesService.getScriptProperties()
    .getProperty('ADMIN_EMAILS');

  if (!emails) return;

  emails.split(',')
    .map(email => email.trim())
    .filter(Boolean)
    .forEach(email => {
      MailApp.sendEmail({
        to: email,
        subject: subject,
        body: body
      });
    });
}


/******************************************************
 * 五、附件上傳
 ******************************************************/

/**
 * 附件資料格式：
 * {
 *   name: '檔案名稱.pdf',
 *   mimeType: 'application/pdf',
 *   data: 'base64字串'
 * }
 */
function saveAttachment_(fileData) {
  if (!fileData || !fileData.data) {
    return '';
  }

  const mimeType = String(fileData.mimeType || '')
    .toLowerCase();

  if (CONFIG.ALLOWED_MIME_TYPES.indexOf(mimeType) === -1) {
    throw new Error('僅允許上傳 PDF、JPG、PNG 檔案。');
  }

  const base64 = String(fileData.data);

  const estimatedSize = Math.floor(base64.length * 3 / 4);

  if (estimatedSize > CONFIG.MAX_FILE_SIZE) {
    throw new Error('附件不可超過 5MB。');
  }

  const folderId = PropertiesService.getScriptProperties()
    .getProperty('UPLOAD_FOLDER_ID');

  if (!folderId) {
    throw new Error('尚未設定附件資料夾。');
  }

  const bytes = Utilities.base64Decode(base64);

  if (bytes.length > CONFIG.MAX_FILE_SIZE) {
    throw new Error('附件不可超過 5MB。');
  }

  const safeName = String(fileData.name || 'attachment')
    .replace(/[\\/:*?"<>|]/g, '_')
    .substring(0, 100);

  const blob = Utilities.newBlob(
    bytes,
    mimeType,
    safeName
  );

  const file = DriveApp.getFolderById(folderId)
    .createFile(blob);

  // 不設定為公開存取，維持 Drive 原有權限。
  return file.getUrl();
}


/******************************************************
 * 六、綠色採購回報
 ******************************************************/

/**
 * 新增採購回報。
 *
 * data 欄位：
 * idToken、department、purchaseDate、supplier、
 * itemName、amount、ecoDecision、ecoType、note、attachment
 */
function savePurchase(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    if (!data) {
      throw new Error('沒有收到回報資料。');
    }

    const user = verifyLineUser_(data.idToken);

    const amount = Number(data.amount);

    if (!data.itemName || !data.supplier) {
      throw new Error('請填寫採購品項及供應商。');
    }

    if (!Number.isFinite(amount) || amount < 0) {
      throw new Error('採購金額格式不正確。');
    }

    if (
      data.ecoDecision === '是' &&
      !data.ecoType
    ) {
      throw new Error('請選擇綠色採購類型。');
    }

    const attachmentUrl = saveAttachment_(data.attachment);

    const sheet = getSheet_(CONFIG.PURCHASE_SHEET);
    const recordId = createRecordId_('GP');
    const now = new Date();

    const row = [
      recordId,
      now,
      user.lineUserId,
      user.name,
      data.department || '',
      data.purchaseDate || '',
      data.supplier,
      data.itemName,
      amount,
      data.ecoDecision || '否',
      data.ecoDecision === '是' ? (data.ecoType || '') : '',
      data.note || '',
      attachmentUrl,
      '待處理',
      '待會計認定',
      now
    ];

    sheet.appendRow(row);

    sendAdminNotification_(
      '【綠色採購】收到新回報 ' + recordId,
      [
        '收到一筆新的綠色採購回報。',
        '',
        '回報編號：' + recordId,
        '填報人：' + user.name,
        '品項：' + data.itemName,
        '供應商：' + data.supplier,
        '金額：' + amount,
        '請登入管理後台查看。'
      ].join('\n')
    );

    return {
      success: true,
      recordId: recordId,
      message: '採購回報已成功送出。'
    };

  } finally {
    lock.releaseLock();
  }
}


/******************************************************
 * 七、簡易需求回報
 ******************************************************/

/**
 * 新增簡易需求。
 *
 * data 欄位：
 * idToken、department、requestType、
 * content、note、attachment
 */
function saveSimpleRequest(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    if (!data) {
      throw new Error('沒有收到回報資料。');
    }

    const user = verifyLineUser_(data.idToken);

    if (!data.content || !data.requestType) {
      throw new Error('請填寫需求類型及需求內容。');
    }

    const attachmentUrl = saveAttachment_(data.attachment);

    const sheet = getSheet_(CONFIG.REQUEST_SHEET);
    const recordId = createRecordId_('SR');
    const now = new Date();

    sheet.appendRow([
      recordId,
      now,
      user.lineUserId,
      user.name,
      data.department || '',
      data.requestType,
      data.content,
      data.note || '',
      attachmentUrl,
      '待處理',
      now
    ]);

    sendAdminNotification_(
      '【簡易需求】收到新回報 ' + recordId,
      [
        '收到一筆新的簡易需求。',
        '',
        '回報編號：' + recordId,
        '填報人：' + user.name,
        '需求類型：' + data.requestType,
        '需求內容：' + data.content,
        '請登入管理後台查看。'
      ].join('\n')
    );

    return {
      success: true,
      recordId: recordId,
      message: '需求回報已成功送出。'
    };

  } finally {
    lock.releaseLock();
  }
}


/******************************************************
 * 八、填報人查詢自己的回報
 ******************************************************/

/**
 * 查詢本人全部回報。
 * 不接受前端指定 LINE ID。
 */
function getMyRecords(idToken) {
  const user = verifyLineUser_(idToken);

  const purchases = getMySheetRecords_(
    CONFIG.PURCHASE_SHEET,
    user.lineUserId,
    'purchase'
  );

  const requests = getMySheetRecords_(
    CONFIG.REQUEST_SHEET,
    user.lineUserId,
    'request'
  );

  return {
    success: true,
    records: purchases.concat(requests)
      .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt))
  };
}


function getMySheetRecords_(sheetName, lineUserId, type) {
  const sheet = getSheet_(sheetName);
  const values = sheet.getDataRange().getValues();

  if (values.length <= 1) return [];

  return values.slice(1)
    .filter(row => String(row[2]) === lineUserId)
    .map(row => {
      if (type === 'purchase') {
        return {
          type: 'purchase',
          recordId: row[0],
          createdAt: row[1],
          department: row[4],
          purchaseDate: row[5],
          supplier: row[6],
          itemName: row[7],
          amount: row[8],
          ecoDecision: row[9],
          ecoType: row[10],
          note: row[11],
          attachmentUrl: row[12],
          status: row[13],
          accountingStatus: row[14]
        };
      }

      return {
        type: 'request',
        recordId: row[0],
        createdAt: row[1],
        department: row[4],
        requestType: row[5],
        content: row[6],
        note: row[7],
        attachmentUrl: row[8],
        status: row[9]
      };
    });
}


/**
 * 查詢本人單筆回報。
 */
function getMyRecord(idToken, type, recordId) {
  const user = verifyLineUser_(idToken);

  const sheetName = type === 'purchase'
    ? CONFIG.PURCHASE_SHEET
    : CONFIG.REQUEST_SHEET;

  const sheet = getSheet_(sheetName);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    const row = values[i];

    if (
      String(row[0]) === String(recordId) &&
      String(row[2]) === user.lineUserId
    ) {
      const records = getMySheetRecords_(
        sheetName,
        user.lineUserId,
        type
      );

      const record = records.find(
        item => String(item.recordId) === String(recordId)
      );

      return {
        success: true,
        record: record || null
      };
    }
  }

  throw new Error('找不到資料，或您沒有權限查看。');
}


/******************************************************
 * 九、填報人修改自己的回報
 ******************************************************/

/**
 * 只能修改本人資料。
 * 不允許修改回報編號、LINE ID、處理狀態、會計認定。
 */
function updateMyRecord(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const user = verifyLineUser_(data.idToken);

    const type = data.type;
    const isPurchase = type === 'purchase';

    const sheetName = isPurchase
      ? CONFIG.PURCHASE_SHEET
      : CONFIG.REQUEST_SHEET;

    const sheet = getSheet_(sheetName);
    const values = sheet.getDataRange().getValues();

    let targetRow = -1;

    for (let i = 1; i < values.length; i++) {
      if (
        String(values[i][0]) === String(data.recordId) &&
        String(values[i][2]) === user.lineUserId
      ) {
        targetRow = i + 1;
        break;
      }
    }

    if (targetRow === -1) {
      throw new Error('找不到資料，或您沒有修改權限。');
    }

    const oldRow = values[targetRow - 1];

    if (isPurchase) {
      const amount = Number(data.amount);

      if (!data.itemName || !data.supplier) {
        throw new Error('請填寫採購品項及供應商。');
      }

      if (!Number.isFinite(amount) || amount < 0) {
        throw new Error('採購金額格式不正確。');
      }

      if (data.ecoDecision === '是' && !data.ecoType) {
        throw new Error('請選擇綠色採購類型。');
      }

      let attachmentUrl = oldRow[12];

      if (data.attachment && data.attachment.data) {
        attachmentUrl = saveAttachment_(data.attachment);
      }

      sheet.getRange(targetRow, 5, 1, 9).setValues([[
        data.department || '',
        data.purchaseDate || '',
        data.supplier,
        data.itemName,
        amount,
        data.ecoDecision || '否',
        data.ecoDecision === '是' ? (data.ecoType || '') : '',
        data.note || '',
        attachmentUrl
      ]]);

      sheet.getRange(targetRow, 16).setValue(new Date());

    } else {
      if (!data.content || !data.requestType) {
        throw new Error('請填寫需求類型及內容。');
      }

      let attachmentUrl = oldRow[8];

      if (data.attachment && data.attachment.data) {
        attachmentUrl = saveAttachment_(data.attachment);
      }

      sheet.getRange(targetRow, 5, 1, 5).setValues([[
        data.department || '',
        data.requestType,
        data.content,
        data.note || '',
        attachmentUrl
      ]]);

      sheet.getRange(targetRow, 11).setValue(new Date());
    }

    return {
      success: true,
      message: '資料已更新。'
    };

  } finally {
    lock.releaseLock();
  }
}


/******************************************************
 * 十、管理員登入
 ******************************************************/

/**
 * 管理員 PIN 存放於 Script Properties。
 * 不可放在前端 HTML。
/**
 * 管理員登入
 * 連續錯誤 5 次，鎖定 15 分鐘
 */
function adminLogin(pin) {
  const props = PropertiesService.getScriptProperties();
  const cache = CacheService.getScriptCache();
  const lock = LockService.getScriptLock();

  lock.waitLock(10000);

  try {
    const adminPin = props.getProperty('ADMIN_PIN');

    if (!adminPin) {
      throw new Error('尚未設定管理員 PIN。');
    }

    const now = Date.now();
    const lockUntil = Number(
      props.getProperty('ADMIN_LOCK_UNTIL') || 0
    );

    if (now < lockUntil) {
      const minutes = Math.ceil((lockUntil - now) / 60000);
      return {
        success: false,
        message: '登入失敗次數過多，請約 ' + minutes + ' 分鐘後再試。'
      };
    }

    if (
      typeof pin !== 'string' ||
      pin.length > 128 ||
      pin !== adminPin
    ) {
      let attempts = Number(
        props.getProperty('ADMIN_LOGIN_ATTEMPTS') || 0
      );

      attempts++;

      props.setProperty(
        'ADMIN_LOGIN_ATTEMPTS',
        String(attempts)
      );

      if (attempts >= 5) {
        props.setProperty(
          'ADMIN_LOCK_UNTIL',
          String(now + 15 * 60 * 1000)
        );

        props.setProperty('ADMIN_LOGIN_ATTEMPTS', '0');

        return {
          success: false,
          message: '登入錯誤次數過多，請 15 分鐘後再試。'
        };
      }

      return {
        success: false,
        message: '管理員 PIN 錯誤。'
      };
    }

    // 登入成功，清除失敗紀錄
    props.deleteProperty('ADMIN_LOGIN_ATTEMPTS');
    props.deleteProperty('ADMIN_LOCK_UNTIL');

    // 建立高隨機性的登入 Token
    const token =
      Utilities.getUuid() + Utilities.getUuid();

    // Token 有效時間 30 分鐘
    cache.put(
      'ADMIN_TOKEN_' + token,
      'VALID',
      1800
    );

    return {
      success: true,
      token: token
    };

  } finally {
    lock.releaseLock();
  }
}


/**
 * 驗證管理員 Token
 * 每次管理操作都必須呼叫
 */
function verifyAdmin_(token) {
  if (
    typeof token !== 'string' ||
    token.length < 30 ||
    token.length > 128
  ) {
    return false;
  }

  const cache = CacheService.getScriptCache();

  const result = cache.get(
    'ADMIN_TOKEN_' + token
  );

  return result === 'VALID';
}


/**
 * 管理員登出
 */
function adminLogout(token) {
  if (typeof token !== 'string') {
    return false;
  }

  CacheService.getScriptCache().remove(
    'ADMIN_TOKEN_' + token
  );

  return true;
}


/******************************************************
 * 十一、管理員查詢全部資料
 ******************************************************/
function getAdminData(token) {
  if (!verifyAdmin_(token)) {
    throw new Error('登入已失效，請重新登入。');
  }

  // 這裡保留你原本 getAdminData 的資料讀取程式
  function getAdminData(token) {
  verifyAdmin_(token);

  const purchaseSheet = getSheet_(CONFIG.PURCHASE_SHEET);
  const requestSheet = getSheet_(CONFIG.REQUEST_SHEET);

  const purchases = purchaseSheet.getDataRange().getValues();
  const requests = requestSheet.getDataRange().getValues();

  return {
    success: true,

    purchases: purchases.slice(1).map((row, index) => ({
      rowNumber: index + 2,
      recordId: row[0],
      createdAt: row[1],
      lineUserId: row[2],
      name: row[3],
      department: row[4],
      purchaseDate: row[5],
      supplier: row[6],
      itemName: row[7],
      amount: row[8],
      ecoDecision: row[9],
      ecoType: row[10],
      note: row[11],
      attachmentUrl: row[12],
      status: row[13],
      accountingStatus: row[14]
    })),

    requests: requests.slice(1).map((row, index) => ({
      rowNumber: index + 2,
      recordId: row[0],
      createdAt: row[1],
      lineUserId: row[2],
      name: row[3],
      department: row[4],
      requestType: row[5],
      content: row[6],
      note: row[7],
      attachmentUrl: row[8],
      status: row[9]
    }))
  };
}
}


/******************************************************
 * 十二、管理員更新處理狀態
 ******************************************************/

/**
 * 管理員可修改處理狀態。
 *
 * data：
 * token、type、recordId、status、accountingStatus
 */
function adminUpdateStatus(data) {
  if (!data || !verifyAdmin_(data.token)) {
    throw new Error('登入已失效，請重新登入。');
  }

  // 這裡保留你原本 adminUpdateStatus 的狀態更新程式
  function adminUpdateStatus(data) {
  verifyAdmin_(data.token);

  const isPurchase = data.type === 'purchase';

  const sheet = getSheet_(
    isPurchase
      ? CONFIG.PURCHASE_SHEET
      : CONFIG.REQUEST_SHEET
  );

  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(data.recordId)) {
      const rowNumber = i + 1;

      const allowedStatuses = [
        '待處理',
        '處理中',
        '已完成',
        '退回補件'
      ];

      if (
        data.status &&
        allowedStatuses.indexOf(data.status) === -1
      ) {
        throw new Error('不合法的處理狀態。');
      }

      if (data.status) {
        sheet.getRange(
          rowNumber,
          isPurchase ? 14 : 10
        ).setValue(data.status);
      }

      if (
        isPurchase &&
        data.accountingStatus !== undefined
      ) {
        const allowedAccounting = [
          '待會計認定',
          '認定符合',
          '認定不符合'
        ];

        if (
          allowedAccounting.indexOf(data.accountingStatus) === -1
        ) {
          throw new Error('不合法的會計認定狀態。');
        }

        sheet.getRange(rowNumber, 15)
          .setValue(data.accountingStatus);
      }

      if (isPurchase) {
        sheet.getRange(rowNumber, 16).setValue(new Date());
      } else {
        sheet.getRange(rowNumber, 11).setValue(new Date());
      }

      return {
        success: true,
        message: '資料狀態已更新。'
      };
    }
  }

  throw new Error('找不到指定的回報資料。');
}
}
