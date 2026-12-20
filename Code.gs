
/******************************************************
 * 🌱 綠色採購回報管理系統
 * Backend: Google Apps Script
 *
 * C 方案：
 * - 任何取得 LIFF 連結的人均可登入及提交
 * - 必須通過 LINE ID Token 驗證
 * - 填報人只能讀取及修改自己的資料
 * - 管理員使用獨立 PIN 登入
 ******************************************************/


/******************************************************
 * 一、系統設定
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

  ADMIN_CACHE_SECONDS: 1800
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

const ADMIN_LOGIN_MAX_ATTEMPTS = 5;
const ADMIN_LOGIN_LOCK_SECONDS = 15 * 60;


/******************************************************
 * 二、系統初始化
 ******************************************************/

/**
 * 第一次使用時手動執行 setupSystem()。
 * 會建立資料試算表、工作表及附件資料夾。
 */
function setupSystem() {
  const props = PropertiesService.getScriptProperties();

  let spreadsheetId = props.getProperty('SPREADSHEET_ID');
  let spreadsheet;

  if (spreadsheetId) {
    spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  } else {
    spreadsheet = SpreadsheetApp.create(
      '綠色採購回報管理資料庫'
    );

    props.setProperty(
      'SPREADSHEET_ID',
      spreadsheet.getId()
    );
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

  if (folderId) {
    DriveApp.getFolderById(folderId);
  } else {
    const folder = DriveApp.createFolder(
      '綠色採購回報附件'
    );

    folderId = folder.getId();

    props.setProperty(
      'UPLOAD_FOLDER_ID',
      folderId
    );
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


/**
 * 建立工作表，或檢查既有工作表欄位。
 * 不會覆蓋既有資料。
 */
function createSheetIfNeeded_(
  spreadsheet,
  sheetName,
  headers
) {
  let sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(
      1,
      1,
      1,
      headers.length
    ).setValues([headers]);

    sheet.setFrozenRows(1);

    sheet.getRange(
      1,
      1,
      1,
      headers.length
    ).setFontWeight('bold');

    return sheet;
  }

  if (sheet.getLastColumn() < headers.length) {
    throw new Error(
      '工作表「' + sheetName +
      '」欄位數量不足，請檢查工作表設定。'
    );
  }

  const existingHeaders = sheet
    .getRange(1, 1, 1, headers.length)
    .getDisplayValues()[0];

  const matches = headers.every(
    (header, index) =>
      existingHeaders[index] === header
  );

  if (!matches) {
    throw new Error(
      '工作表「' + sheetName +
      '」的欄位名稱與系統設定不一致。' +
      '為避免影響既有資料，系統已停止初始化。'
    );
  }

  return sheet;
}


/******************************************************
 * 三、網頁入口
 ******************************************************/

function doGet(e) {
  const page = e && e.parameter
    ? e.parameter.page
    : '';

  if (page === 'admin') {
    return HtmlService
      .createTemplateFromFile('Admin')
      .evaluate()
      .setTitle('綠色採購管理後台')
      .addMetaTag(
        'viewport',
        'width=device-width, initial-scale=1'
      );
  }

  return HtmlService
    .createTemplateFromFile('Index')
    .evaluate()
    .setTitle('綠色採購回報系統')
    .addMetaTag(
      'viewport',
      'width=device-width, initial-scale=1'
    );
}


function include(filename) {
  return HtmlService
    .createHtmlOutputFromFile(filename)
    .getContent();
}


/******************************************************
 * 四、LINE 身分驗證
 *
 * Script Properties：
 * LINE_CHANNEL_ID
 * SPREADSHEET_ID
 * UPLOAD_FOLDER_ID
 * ADMIN_PIN
 * ADMIN_EMAILS（選填）
 *
 * C 方案不使用員工白名單。
 ******************************************************/

function verifyLineUser_(idToken) {
  if (
    typeof idToken !== 'string' ||
    !idToken.trim() ||
    idToken.length > 10000 ||
    idToken.split('.').length !== 3
  ) {
    throw new Error(
      'LINE 登入資訊格式不正確，請重新登入。'
    );
  }

  const props = PropertiesService.getScriptProperties();
  const channelId = props.getProperty('LINE_CHANNEL_ID');

  if (!channelId) {
    throw new Error(
      '系統尚未設定 LINE_CHANNEL_ID。'
    );
  }

  let response;

  try {
    response = UrlFetchApp.fetch(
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

  } catch (error) {
    console.error(
      'LINE 驗證服務連線失敗：',
      error
    );

    throw new Error(
      '目前無法連線 LINE 驗證服務，請稍後再試。'
    );
  }

  if (response.getResponseCode() !== 200) {
    throw new Error(
      'LINE 登入驗證失敗，請重新登入。'
    );
  }

  let claims;

  try {
    claims = JSON.parse(
      response.getContentText()
    );

  } catch (error) {
    throw new Error(
      'LINE 驗證資料格式錯誤。'
    );
  }

  if (
    claims.iss !== 'https://access.line.me' ||
    claims.aud !== channelId ||
    typeof claims.sub !== 'string' ||
    !claims.sub ||
    typeof claims.exp !== 'number' ||
    claims.exp <= Math.floor(Date.now() / 1000)
  ) {
    throw new Error(
      'LINE 登入資訊無效或已過期，請重新登入。'
    );
  }

  return {
    lineUserId: claims.sub,

    name: (
      typeof claims.name === 'string' &&
      claims.name.trim()
    )
      ? claims.name.trim().substring(0, 100)
      : 'LINE 使用者'
  };
}


function getCurrentUser(idToken) {
  const user = verifyLineUser_(idToken);

  return {
    success: true,
    lineUserId: user.lineUserId,
    name: user.name
  };
}


/******************************************************
 * 五、共用工具
 ******************************************************/

function formatDateForClient_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      "yyyy-MM-dd'T'HH:mm:ss"
    );
  }

  return value == null
    ? ''
    : String(value);
}


function getSpreadsheet_() {
  const id = PropertiesService
    .getScriptProperties()
    .getProperty('SPREADSHEET_ID');

  if (!id) {
    throw new Error(
      '尚未初始化資料庫，請先執行 setupSystem()。'
    );
  }

  return SpreadsheetApp.openById(id);
}


function getSheet_(sheetName) {
  const sheet = getSpreadsheet_()
    .getSheetByName(sheetName);

  if (!sheet) {
    throw new Error(
      '找不到資料工作表：' + sheetName
    );
  }

  return sheet;
}


function createRecordId_(prefix) {
  const date = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyyMMdd'
  );

  return prefix +
    '-' +
    date +
    '-' +
    Utilities.getUuid()
      .substring(0, 8)
      .toUpperCase();
}


/**
 * 限制文字欄位長度及型別。
 */
function validateText_(
  value,
  fieldName,
  maxLength,
  required
) {
  if (
    value === undefined ||
    value === null
  ) {
    value = '';
  }

  if (typeof value !== 'string') {
    throw new Error(
      fieldName + '格式不正確。'
    );
  }

  const text = value.trim();

  if (required && !text) {
    throw new Error(
      fieldName + '不可空白。'
    );
  }

  if (text.length > maxLength) {
    throw new Error(
      fieldName +
      '不得超過 ' +
      maxLength +
      ' 字。'
    );
  }

  return text;
}


/**
 * 檢查日期欄位。
 * 接受 YYYY-MM-DD 格式。
 */
function validateDate_(value, fieldName) {
  if (
    value === undefined ||
    value === null ||
    value === ''
  ) {
    return '';
  }

  if (typeof value !== 'string') {
    throw new Error(
      fieldName + '格式不正確。'
    );
  }

  const text = value.trim();

  if (!/^\d{4}-\d{2}-\d{2}$/.test(text)) {
    throw new Error(
      fieldName + '格式不正確。'
    );
  }

  const parts = text.split('-').map(Number);

  const date = new Date(
    parts[0],
    parts[1] - 1,
    parts[2]
  );

  if (
    date.getFullYear() !== parts[0] ||
    date.getMonth() !== parts[1] - 1 ||
    date.getDate() !== parts[2]
  ) {
    throw new Error(
      fieldName + '不是有效日期。'
    );
  }

  return text;
}


/**
 * 管理員通知。
 * ADMIN_EMAILS 可用逗號、分號或換行分隔。
 */
function sendAdminNotification_(subject, body) {
  const emails = PropertiesService
    .getScriptProperties()
    .getProperty('ADMIN_EMAILS');

  if (!emails) {
    console.warn(
      '尚未設定 ADMIN_EMAILS，略過通知。'
    );

    return;
  }

  const emailList = [
    ...new Set(
      emails
        .split(/[,;\n]+/)
        .map(email => email.trim())
        .filter(email =>
          /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)
        )
    )
  ];

  if (emailList.length === 0) {
    console.warn(
      'ADMIN_EMAILS 沒有有效的 Email 地址。'
    );

    return;
  }

  emailList.forEach(email => {
    try {
      MailApp.sendEmail({
        to: email,
        subject: subject,
        body: body
      });

      console.log(
        '管理員通知已寄出：' + email
      );

    } catch (error) {
      console.error(
        '管理員通知寄送失敗：' + email,
        error
      );
    }
  });
}


/**
 * 將錯誤訊息安全地轉成一般字串。
 */
function getErrorMessage_(error) {
  if (
    error &&
    typeof error.message === 'string'
  ) {
    return error.message;
  }

  return String(error || '系統發生錯誤。');
}


/******************************************************
 * 六、附件上傳
 ******************************************************/

/**
 * 儲存附件。
 *
 * fileData：
 * {
 *   name: 'file.pdf',
 *   mimeType: 'application/pdf',
 *   data: 'base64...'
 * }
 *
 * 限制：
 * - PDF、JPG、PNG
 * - 最大 5MB
 * - 檢查實際檔案簽章
 */
function saveAttachment_(fileData) {
  if (!fileData) {
    return '';
  }

  if (
    typeof fileData !== 'object' ||
    Array.isArray(fileData)
  ) {
    throw new Error(
      '附件資料格式不正確。'
    );
  }

  if (!fileData.data) {
    return '';
  }

  if (
    typeof fileData.data !== 'string' ||
    typeof fileData.name !== 'string' ||
    typeof fileData.mimeType !== 'string'
  ) {
    throw new Error(
      '附件資料格式不正確。'
    );
  }

  const mimeType = fileData.mimeType.toLowerCase();

  if (!CONFIG.ALLOWED_MIME_TYPES.includes(mimeType)) {
    throw new Error(
      '僅允許上傳 PDF、JPG、PNG 檔案。'
    );
  }

  const base64 = fileData.data;

  if (
    !base64 ||
    base64.length % 4 !== 0 ||
    !/^[A-Za-z0-9+/]*={0,2}$/.test(base64)
  ) {
    throw new Error(
      '附件編碼格式不正確。'
    );
  }

  const maxBase64Length =
    Math.ceil(CONFIG.MAX_FILE_SIZE / 3) * 4;

  if (base64.length > maxBase64Length) {
    throw new Error(
      '附件不可超過 5MB。'
    );
  }

  let bytes;

  try {
    bytes = Utilities.base64Decode(base64);

  } catch (error) {
    throw new Error(
      '附件解碼失敗，請重新上傳。'
    );
  }

  if (
    bytes.length === 0 ||
    bytes.length > CONFIG.MAX_FILE_SIZE
  ) {
    throw new Error(
      '附件不可為空，且不可超過 5MB。'
    );
  }

  function byteAt(index) {
    return (bytes[index] + 256) % 256;
  }

  let validSignature = false;

  if (mimeType === 'application/pdf') {
    validSignature =
      bytes.length >= 5 &&
      byteAt(0) === 0x25 &&
      byteAt(1) === 0x50 &&
      byteAt(2) === 0x44 &&
      byteAt(3) === 0x46 &&
      byteAt(4) === 0x2D;

  } else if (mimeType === 'image/jpeg') {
    validSignature =
      bytes.length >= 3 &&
      byteAt(0) === 0xFF &&
      byteAt(1) === 0xD8 &&
      byteAt(2) === 0xFF;

  } else if (mimeType === 'image/png') {
    const pngSignature = [
      0x89,
      0x50,
      0x4E,
      0x47,
      0x0D,
      0x0A,
      0x1A,
      0x0A
    ];

    validSignature =
      bytes.length >= 8 &&
      pngSignature.every(
        (value, index) =>
          byteAt(index) === value
      );
  }

  if (!validSignature) {
    throw new Error(
      '檔案內容與宣告格式不符，請重新上傳。'
    );
  }

  const safeName = fileData.name
    .replace(/[\\/:*?"<>|]/g, '_')
    .substring(0, 100);

  const extension = safeName
    .split('.')
    .pop()
    .toLowerCase();

  const expectedExtensions = {
    'application/pdf': ['pdf'],
    'image/jpeg': ['jpg', 'jpeg'],
    'image/png': ['png']
  };

  if (
    !expectedExtensions[mimeType].includes(extension)
  ) {
    throw new Error(
      '檔案副檔名與檔案格式不符。'
    );
  }

  const folderId = PropertiesService
    .getScriptProperties()
    .getProperty('UPLOAD_FOLDER_ID');

  if (!folderId) {
    throw new Error(
      '尚未設定附件資料夾。'
    );
  }

  const blob = Utilities.newBlob(
    bytes,
    mimeType,
    safeName
  );

  const folder = DriveApp.getFolderById(folderId);
  const file = folder.createFile(blob);

  // 不自動將附件設為公開。
  return file.getUrl();
}


/**
 * 依附件網址取得 Drive 檔案 ID。
 */
function getDriveFileIdFromUrl_(url) {
  if (
    typeof url !== 'string' ||
    !url
  ) {
    return '';
  }

  const match = url.match(
    /\/d\/([a-zA-Z0-9_-]+)/
  );

  return match ? match[1] : '';
}


/**
 * 清理本次新增但未成功寫入資料的附件。
 */
function deleteAttachmentByUrl_(url) {
  const fileId = getDriveFileIdFromUrl_(url);

  if (!fileId) {
    return;
  }

  try {
    DriveApp.getFileById(fileId).setTrashed(true);

  } catch (error) {
    console.error(
      '清理未使用附件失敗：',
      error
    );
  }
}


/******************************************************
 * 七、綠色採購回報
 ******************************************************/

function savePurchase(data) {
  let attachmentUrl = '';

  try {
    if (
      !data ||
      typeof data !== 'object' ||
      Array.isArray(data)
    ) {
      throw new Error(
        '回報資料格式不正確。'
      );
    }

    const itemName = validateText_(
      data.itemName,
      '採購品項',
      200,
      true
    );

    const supplier = validateText_(
      data.supplier,
      '供應商',
      200,
      true
    );

    const department = validateText_(
      data.department,
      '部門',
      100,
      false
    );

    const purchaseDate = validateDate_(
      data.purchaseDate,
      '採購日期'
    );

    const note = validateText_(
      data.note,
      '備註',
      2000,
      false
    );

    if (!['是', '否'].includes(data.ecoDecision)) {
      throw new Error(
        '綠色採購認定格式不正確。'
      );
    }

    const user = verifyLineUser_(data.idToken);

    const amount = Number(data.amount);

    if (
      data.amount === '' ||
      data.amount === null ||
      data.amount === undefined ||
      !Number.isFinite(amount) ||
      amount < 0 ||
      amount > 999999999
    ) {
      throw new Error(
        '採購金額格式不正確。'
      );
    }

    let ecoType = '';

    if (data.ecoDecision === '是') {
      ecoType = validateText_(
        data.ecoType,
        '綠色採購類型',
        100,
        true
      );
    }

    attachmentUrl = saveAttachment_(
      data.attachment
    );

    const sheet = getSheet_(
      CONFIG.PURCHASE_SHEET
    );

    const recordId = createRecordId_('GP');
    const now = new Date();

    const row = [
      recordId,
      now,
      user.lineUserId,
      user.name,
      department,
      purchaseDate,
      supplier,
      itemName,
      amount,
      data.ecoDecision,
      ecoType,
      note,
      attachmentUrl,
      '待處理',
      '待會計認定',
      now
    ];

    const lock = LockService.getScriptLock();

    if (!lock.tryLock(10000)) {
      throw new Error(
        '系統忙碌中，請稍後再試。'
      );
    }

    try {
      sheet.appendRow(row);

    } finally {
      lock.releaseLock();
    }

    // 資料成功寫入後，才寄送通知。
    sendAdminNotification_(
      '【綠色採購】收到新回報 ' + recordId,

      [
        '收到一筆新的綠色採購回報。',
        '',
        '回報編號：' + recordId,
        '填報人：' + user.name,
        '品項：' + itemName,
        '供應商：' + supplier,
        '金額：' + amount,
        '請登入管理後台查看。'
      ].join('\n')
    );

    return {
      success: true,
      recordId: recordId,
      message: '採購回報已成功送出。'
    };

  } catch (error) {
    if (attachmentUrl) {
      deleteAttachmentByUrl_(attachmentUrl);
    }

    console.error(
      '採購回報失敗：',
      error
    );

    throw error;
  }
}


/******************************************************
 * 八、簡易需求回報
 ******************************************************/

function saveSimpleRequest(data) {
  let attachmentUrl = '';

  try {
    if (
      !data ||
      typeof data !== 'object' ||
      Array.isArray(data)
    ) {
      throw new Error(
        '回報資料格式不正確。'
      );
    }

    const requestType = validateText_(
      data.requestType,
      '需求類型',
      100,
      true
    );

    const content = validateText_(
      data.content,
      '需求內容',
      3000,
      true
    );

    const department = validateText_(
      data.department,
      '部門',
      100,
      false
    );

    const note = validateText_(
      data.note,
      '備註',
      2000,
      false
    );

    const user = verifyLineUser_(data.idToken);

    attachmentUrl = saveAttachment_(
      data.attachment
    );

    const sheet = getSheet_(
      CONFIG.REQUEST_SHEET
    );

    const recordId = createRecordId_('SR');
    const now = new Date();

    const row = [
      recordId,
      now,
      user.lineUserId,
      user.name,
      department,
      requestType,
      content,
      note,
      attachmentUrl,
      '待處理',
      now
    ];

    const lock = LockService.getScriptLock();

    if (!lock.tryLock(10000)) {
      throw new Error(
        '系統忙碌中，請稍後再試。'
      );
    }

    try {
      sheet.appendRow(row);

    } finally {
      lock.releaseLock();
    }

    sendAdminNotification_(
      '【簡易需求】收到新回報 ' + recordId,

      [
        '收到一筆新的簡易需求。',
        '',
        '回報編號：' + recordId,
        '填報人：' + user.name,
        '需求類型：' + requestType,
        '需求內容：' + content,
        '請登入管理後台查看。'
      ].join('\n')
    );

    return {
      success: true,
      recordId: recordId,
      message: '需求回報已成功送出。'
    };

  } catch (error) {
    if (attachmentUrl) {
      deleteAttachmentByUrl_(attachmentUrl);
    }

    console.error(
      '簡易需求回報失敗：',
      error
    );

    throw error;
  }
}


/******************************************************
 * 九、填報人查詢自己的回報
 ******************************************************/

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

    records: purchases
      .concat(requests)
      .sort((a, b) =>
        new Date(b.createdAt) -
        new Date(a.createdAt)
      )
  };
}


function getMyRecord(
  idToken,
  type,
  recordId
) {
  const user = verifyLineUser_(idToken);

  if (!['purchase', 'request'].includes(type)) {
    throw new Error(
      '不合法的回報類型。'
    );
  }

  if (
    typeof recordId !== 'string' ||
    !recordId.trim() ||
    recordId.length > 100
  ) {
    throw new Error(
      '回報編號格式不正確。'
    );
  }

  const sheetName = type === 'purchase'
    ? CONFIG.PURCHASE_SHEET
    : CONFIG.REQUEST_SHEET;

  const sheet = getSheet_(sheetName);
  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    const row = values[i];

    if (
      String(row[0]) === recordId.trim() &&
      String(row[2]) === user.lineUserId
    ) {
      const records = getMySheetRecords_(
        sheetName,
        user.lineUserId,
        type
      );

      const record = records.find(
        item =>
          String(item.recordId) === recordId.trim()
      );

      return {
        success: true,
        record: record || null
      };
    }
  }

  throw new Error(
    '找不到資料，或您沒有權限查看。'
  );
}


function getMySheetRecords_(
  sheetName,
  lineUserId,
  type
) {
  const sheet = getSheet_(sheetName);
  const values = sheet.getDataRange().getValues();

  if (values.length <= 1) {
    return [];
  }

  return values
    .slice(1)
    .filter(row =>
      String(row[2]) === lineUserId
    )
    .map(row => {
      if (type === 'purchase') {
        return {
          type: 'purchase',

          recordId: String(row[0]),

          createdAt: formatDateForClient_(
            row[1]
          ),

          department: row[4],

          purchaseDate: formatDateForClient_(
            row[5]
          ),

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

        recordId: String(row[0]),

        createdAt: formatDateForClient_(
          row[1]
        ),

        department: row[4],
        requestType: row[5],
        content: row[6],
        note: row[7],
        attachmentUrl: row[8],
        status: row[9]
      };
    });
}


/******************************************************
 * 十、填報人修改自己的回報
 *
 * 不允許修改：
 * 回報編號、建立時間、LINE ID、填報姓名、
 * 處理狀態、會計認定
 ******************************************************/

function updateMyRecord(data) {
  if (
    !data ||
    typeof data !== 'object' ||
    Array.isArray(data)
  ) {
    throw new Error(
      '提交資料格式不正確。'
    );
  }

  if (!['purchase', 'request'].includes(data.type)) {
    throw new Error(
      '不合法的回報類型。'
    );
  }

  if (
    typeof data.recordId !== 'string' ||
    !data.recordId.trim() ||
    data.recordId.length > 100
  ) {
    throw new Error(
      '回報編號格式不正確。'
    );
  }

  const user = verifyLineUser_(data.idToken);
  const isPurchase = data.type === 'purchase';

  let fields;

  if (isPurchase) {
    const amount = Number(data.amount);

    if (
      data.amount === '' ||
      data.amount === null ||
      data.amount === undefined ||
      !Number.isFinite(amount) ||
      amount < 0 ||
      amount > 999999999
    ) {
      throw new Error(
        '採購金額格式不正確。'
      );
    }

    if (!['是', '否'].includes(data.ecoDecision)) {
      throw new Error(
        '綠色採購認定格式不正確。'
      );
    }

    fields = {
      department: validateText_(
        data.department,
        '部門',
        100,
        false
      ),

      purchaseDate: validateDate_(
        data.purchaseDate,
        '採購日期'
      ),

      supplier: validateText_(
        data.supplier,
        '供應商',
        200,
        true
      ),

      itemName: validateText_(
        data.itemName,
        '採購品項',
        200,
        true
      ),

      amount: amount,

      ecoDecision: data.ecoDecision,

      ecoType: data.ecoDecision === '是'
        ? validateText_(
            data.ecoType,
            '綠色採購類型',
            100,
            true
          )
        : '',

      note: validateText_(
        data.note,
        '備註',
        2000,
        false
      )
    };

  } else {
    fields = {
      department: validateText_(
        data.department,
        '部門',
        100,
        false
      ),

      requestType: validateText_(
        data.requestType,
        '需求類型',
        100,
        true
      ),

      content: validateText_(
        data.content,
        '需求內容',
        3000,
        true
      ),

      note: validateText_(
        data.note,
        '備註',
        2000,
        false
      )
    };
  }

  const sheetName = isPurchase
    ? CONFIG.PURCHASE_SHEET
    : CONFIG.REQUEST_SHEET;

  const sheet = getSheet_(sheetName);
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(10000)) {
    throw new Error(
      '系統忙碌中，請稍後再試。'
    );
  }

  let newAttachmentUrl = '';

  try {
    const values = sheet.getDataRange().getValues();

    let currentRow = -1;
    let oldRow;

    // 在鎖定期間確認資料擁有權。
    for (let i = 1; i < values.length; i++) {
      if (
        String(values[i][0]) === data.recordId.trim() &&
        String(values[i][2]) === user.lineUserId
      ) {
        currentRow = i + 1;
        oldRow = values[i];
        break;
      }
    }

    if (currentRow === -1) {
      throw new Error(
        '找不到資料，或您沒有修改權限。'
      );
    }

    const oldAttachmentUrl = isPurchase
      ? oldRow[12]
      : oldRow[8];

    let attachmentUrl = oldAttachmentUrl;

    // 有新附件才上傳。
    if (
      data.attachment &&
      data.attachment.data
    ) {
      newAttachmentUrl = saveAttachment_(
        data.attachment
      );

      attachmentUrl = newAttachmentUrl;
    }

    if (isPurchase) {
      sheet.getRange(
        currentRow,
        5,
        1,
        9
      ).setValues([[
        fields.department,
        fields.purchaseDate,
        fields.supplier,
        fields.itemName,
        fields.amount,
        fields.ecoDecision,
        fields.ecoType,
        fields.note,
        attachmentUrl
      ]]);

      sheet.getRange(
        currentRow,
        16
      ).setValue(new Date());

    } else {
      sheet.getRange(
        currentRow,
        5,
        1,
        5
      ).setValues([[
        fields.department,
        fields.requestType,
        fields.content,
        fields.note,
        attachmentUrl
      ]]);

      sheet.getRange(
        currentRow,
        11
      ).setValue(new Date());
    }

    return {
      success: true,
      message: '資料已更新。'
    };

  } catch (error) {
    // 如果新附件已上傳，但資料更新失敗，
    // 嘗試將新附件移至垃圾桶。
    if (newAttachmentUrl) {
      deleteAttachmentByUrl_(
        newAttachmentUrl
      );
    }

    throw error;

  } finally {
    lock.releaseLock();
  }
}


/******************************************************
 * 十一、管理員登入
 *
 * - PIN 錯誤累積 5 次，暫停登入 15 分鐘
 * - 登入成功後清除失敗紀錄
 * - 管理員 Token 有效期限 30 分鐘
 ******************************************************/

function adminLogin(pin) {
  const props = PropertiesService.getScriptProperties();
  const adminPin = props.getProperty('ADMIN_PIN');

  if (!adminPin) {
    throw new Error(
      '尚未設定管理員 PIN。'
    );
  }

  if (
    typeof pin !== 'string' ||
    !pin ||
    pin.length > 128
  ) {
    return {
      success: false,
      message: '管理員 PIN 錯誤。'
    };
  }

  const cache = CacheService.getScriptCache();
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(5000)) {
    throw new Error(
      '系統忙碌中，請稍後再試。'
    );
  }

  try {
    const lockUntil = Number(
      cache.get('ADMIN_LOGIN_LOCK_UNTIL') || 0
    );

    if (lockUntil > Date.now()) {
      const remainingMinutes = Math.ceil(
        (lockUntil - Date.now()) / 60000
      );

      return {
        success: false,

        message:
          '登入錯誤次數過多，請約 ' +
          remainingMinutes +
          ' 分鐘後再試。'
      };
    }

    if (pin !== adminPin) {
      let attempts = Number(
        cache.get('ADMIN_LOGIN_FAIL_COUNT') || 0
      );

      attempts++;

      if (attempts >= ADMIN_LOGIN_MAX_ATTEMPTS) {
        const newLockUntil =
          Date.now() +
          ADMIN_LOGIN_LOCK_SECONDS * 1000;

        cache.put(
          'ADMIN_LOGIN_LOCK_UNTIL',
          String(newLockUntil),
          ADMIN_LOGIN_LOCK_SECONDS
        );

        cache.remove(
          'ADMIN_LOGIN_FAIL_COUNT'
        );

        return {
          success: false,
          message:
            '登入錯誤次數過多，請 15 分鐘後再試。'
        };
      }

      cache.put(
        'ADMIN_LOGIN_FAIL_COUNT',
        String(attempts),
        ADMIN_LOGIN_LOCK_SECONDS
      );

      return {
        success: false,

        message:
          '管理員 PIN 錯誤，剩餘嘗試次數：' +
          (
            ADMIN_LOGIN_MAX_ATTEMPTS -
            attempts
          )
      };
    }

    cache.remove('ADMIN_LOGIN_FAIL_COUNT');
    cache.remove('ADMIN_LOGIN_LOCK_UNTIL');

    const token =
      Utilities.getUuid() +
      Utilities.getUuid();

    cache.put(
      'ADMIN_TOKEN_' + token,
      'VALID',
      CONFIG.ADMIN_CACHE_SECONDS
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
 * 驗證管理員 Token。
 */
function verifyAdmin_(token) {
  if (
    typeof token !== 'string' ||
    token.length < 30 ||
    token.length > 128
  ) {
    return false;
  }

  return CacheService
    .getScriptCache()
    .get('ADMIN_TOKEN_' + token) === 'VALID';
}


/**
 * 管理員登出。
 */
function adminLogout(token) {
  if (
    typeof token !== 'string' ||
    token.length < 30 ||
    token.length > 128
  ) {
    return false;
  }

  CacheService
    .getScriptCache()
    .remove('ADMIN_TOKEN_' + token);

  return true;
}


/******************************************************
 * 十二、管理員查詢全部資料
 ******************************************************/

function getAdminData(token) {
  if (!verifyAdmin_(token)) {
    throw new Error(
      '登入已失效，請重新登入。'
    );
  }

  const purchaseSheet = getSheet_(
    CONFIG.PURCHASE_SHEET
  );

  const requestSheet = getSheet_(
    CONFIG.REQUEST_SHEET
  );

  const purchases = purchaseSheet
    .getDataRange()
    .getValues();

  const requests = requestSheet
    .getDataRange()
    .getValues();

  return {
    success: true,

    // 使用原始資料列索引，
    // 避免空白列造成 rowNumber 錯誤。
    purchases: purchases
      .slice(1)
      .map((row, index) => ({
        rowNumber: index + 2,
        row: row
      }))
      .filter(item => item.row[0] !== '')
      .map(item => {
        const row = item.row;

        return {
          rowNumber: item.rowNumber,

          recordId: String(row[0]),

          createdAt: formatDateForClient_(
            row[1]
          ),

          lineUserId: row[2],
          name: row[3],
          department: row[4],

          purchaseDate: formatDateForClient_(
            row[5]
          ),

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
      }),

    requests: requests
      .slice(1)
      .map((row, index) => ({
        rowNumber: index + 2,
        row: row
      }))
      .filter(item => item.row[0] !== '')
      .map(item => {
        const row = item.row;

        return {
          rowNumber: item.rowNumber,

          recordId: String(row[0]),

          createdAt: formatDateForClient_(
            row[1]
          ),

          lineUserId: row[2],
          name: row[3],
          department: row[4],
          requestType: row[5],
          content: row[6],
          note: row[7],
          attachmentUrl: row[8],
          status: row[9]
        };
      })
  };
}


/******************************************************
 * 十三、管理員更新處理狀態
 ******************************************************/

function adminUpdateStatus(data) {
  if (
    !data ||
    typeof data !== 'object' ||
    Array.isArray(data)
  ) {
    throw new Error(
      '回報資料格式不正確。'
    );
  }

  if (!verifyAdmin_(data.token)) {
    throw new Error(
      '登入已失效，請重新登入。'
    );
  }

  if (
    !['purchase', 'request'].includes(data.type) ||
    typeof data.recordId !== 'string' ||
    !data.recordId.trim() ||
    data.recordId.length > 100
  ) {
    throw new Error(
      '回報資料格式不正確。'
    );
  }

  const allowedStatuses = [
    '待處理',
    '處理中',
    '已完成',
    '退回補件'
  ];

  if (!allowedStatuses.includes(data.status)) {
    throw new Error(
      '不合法的處理狀態。'
    );
  }

  const isPurchase = data.type === 'purchase';

  const allowedAccounting = [
    '待會計認定',
    '認定符合',
    '認定不符合'
  ];

  if (
    isPurchase &&
    Object.prototype.hasOwnProperty.call(
      data,
      'accountingStatus'
    ) &&
    !allowedAccounting.includes(data.accountingStatus)
  ) {
    throw new Error(
      '不合法的會計認定狀態。'
    );
  }

  const lock = LockService.getScriptLock();

  if (!lock.tryLock(10000)) {
    throw new Error(
      '系統忙碌中，請稍後再試。'
    );
  }

  try {
    // 取得鎖後再次檢查 Token。
    if (!verifyAdmin_(data.token)) {
      throw new Error(
        '登入已失效，請重新登入。'
      );
    }

    const sheet = getSheet_(
      isPurchase
        ? CONFIG.PURCHASE_SHEET
        : CONFIG.REQUEST_SHEET
    );

    const values = sheet
      .getDataRange()
      .getValues();

    for (let i = 1; i < values.length; i++) {
      if (
        String(values[i][0]) ===
        data.recordId.trim()
      ) {
        const rowNumber = i + 1;

        sheet.getRange(
          rowNumber,
          isPurchase ? 14 : 10
        ).setValue(data.status);

        if (
          isPurchase &&
          Object.prototype.hasOwnProperty.call(
            data,
            'accountingStatus'
          )
        ) {
          sheet.getRange(
            rowNumber,
            15
          ).setValue(data.accountingStatus);
        }

        sheet.getRange(
          rowNumber,
          isPurchase ? 16 : 11
        ).setValue(new Date());

        return {
          success: true,
          message: '資料狀態已更新。'
        };
      }
    }

    throw new Error(
      '找不到指定的回報資料。'
    );

  } finally {
    lock.releaseLock();
  }
}


/******************************************************
 * 十四、系統設定檢查
 *
 * 可在 Apps Script 編輯器手動執行
 * checkSystemSettings()
 ******************************************************/

function checkSystemSettings() {
  const props = PropertiesService.getScriptProperties();

  const requiredProperties = [
    'LINE_CHANNEL_ID',
    'SPREADSHEET_ID',
    'UPLOAD_FOLDER_ID',
    'ADMIN_PIN'
  ];

  const missing = requiredProperties.filter(
    key => !props.getProperty(key)
  );

  if (missing.length > 0) {
    throw new Error(
      '缺少必要設定：' +
      missing.join('、')
    );
  }

  // 確認試算表及資料夾可以存取。
  const spreadsheet = getSpreadsheet();

  const folderId = props.getProperty(
    'UPLOAD_FOLDER_ID'
  );

  DriveApp.getFolderById(folderId);

  const purchaseSheet = spreadsheet.getSheetByName(
    CONFIG.PURCHASE_SHEET
  );

  const requestSheet = spreadsheet.getSheetByName(
    CONFIG.REQUEST_SHEET
  );

  if (!purchaseSheet || !requestSheet) {
    throw new Error(
      '資料工作表不存在，請先執行 setupSystem()。'
    );
  }

  Logger.log('系統設定檢查完成。');
  Logger.log('試算表：' + spreadsheet.getUrl());
  Logger.log('採購回報工作表：正常');
  Logger.log('簡易需求工作表：正常');
  Logger.log('附件資料夾：正常');

  return {
    success: true,
    message: '系統設定檢查完成。',
    spreadsheetUrl: spreadsheet.getUrl()
  };
}


/**
 * 內部使用的試算表取得函式。
 */
function getSpreadsheet() {
  return getSpreadsheet_();
}
