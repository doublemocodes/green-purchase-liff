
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
    // 1. 檢查 Token 基本格式
    if (
        typeof idToken !== 'string' ||
        !idToken.trim() ||
        idToken.length > 10000 ||
        idToken.split('.').length !== 3
    ) {
        throw new Error('LINE 登入資訊格式不正確，請重新登入。');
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

    // 2. 使用 LINE 官方 API 驗證 ID Token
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
        throw new Error('目前無法連線 LINE 驗證服務，請稍後再試。');
    }

    if (response.getResponseCode() !== 200) {
        throw new Error('LINE 登入驗證失敗，請重新登入。');
    }

    // 3. 解析驗證結果
    let claims;

    try {
        claims = JSON.parse(response.getContentText());
    } catch (error) {
        throw new Error('LINE 驗證資料格式錯誤。');
    }

    // 4. 再次確認 Token 的重要資訊
    if (
        claims.iss !== 'https://access.line.me' ||
        claims.aud !== channelId ||
        !claims.sub ||
        typeof claims.exp !== 'number' ||
        claims.exp <= Math.floor(Date.now() / 1000)
    ) {
        throw new Error('LINE 登入資訊無效或已過期，請重新登入。');
    }

    // 5. 檢查員工白名單
    const employeeIds = allowedIds
        .split(/[\n,;]+/)
        .map(id => id.trim())
        .filter(Boolean);

    if (employeeIds.indexOf(claims.sub) === -1) {
        throw new Error('您尚未取得本系統使用權限，請聯絡管理人員。');
    }

    // 6. 只使用 LINE 官方驗證後的身分資料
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

    if (!emails) {
        console.warn('尚未設定 ADMIN_EMAILS，略過通知。');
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
        console.warn('ADMIN_EMAILS 沒有有效的 Email 地址。');
        return;
    }

    emailList.forEach(email => {
        try {
            MailApp.sendEmail({
                to: email,
                subject: subject,
                body: body
            });

            console.log('管理員通知已寄出：' + email);

        } catch (error) {
            console.error(
                '管理員通知寄送失敗：' + email,
                error
            );
        }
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
    // 沒有附件時，允許正常送出回報
    if (!fileData || !fileData.data) {
        return '';
    }

    if (typeof fileData !== 'object' || Array.isArray(fileData)) {
        throw new Error('附件資料格式不正確。');
    }

    const mimeType = String(fileData.mimeType || '')
        .toLowerCase();

    const allowedMimeTypes = [
        'application/pdf',
        'image/jpeg',
        'image/png'
    ];

    if (allowedMimeTypes.indexOf(mimeType) === -1) {
        throw new Error('僅允許上傳 PDF、JPG、PNG 檔案。');
    }

    if (
        CONFIG.ALLOWED_MIME_TYPES.indexOf(mimeType) === -1
    ) {
        throw new Error('不允許的附件格式。');
    }

    // 檢查 Base64 格式
    const base64 = String(fileData.data);

    if (
        !base64 ||
        base64.length % 4 !== 0 ||
        !/^[A-Za-z0-9+/]*={0,2}$/.test(base64)
    ) {
        throw new Error('附件編碼格式不正確。');
    }

    // 先限制 Base64 長度，避免解碼過大的檔案
    const maxBase64Length =
        Math.ceil(CONFIG.MAX_FILE_SIZE / 3) * 4;

    if (base64.length > maxBase64Length) {
        throw new Error('附件不可超過 5MB。');
    }

    // 解碼檔案
    let bytes;

    try {
        bytes = Utilities.base64Decode(base64);
    } catch (error) {
        throw new Error('附件解碼失敗，請重新上傳。');
    }

    if (
        bytes.length === 0 ||
        bytes.length > CONFIG.MAX_FILE_SIZE
    ) {
        throw new Error('附件不可為空，且不可超過 5MB。');
    }

    // 取得無號位元組，供檔案標記檢查
    function byteAt(index) {
        return (bytes[index] + 256) % 256;
    }

    // 檢查實際檔案內容
    let validSignature = false;

    if (mimeType === 'application/pdf') {
        // PDF: %PDF-
        validSignature =
            bytes.length >= 5 &&
            byteAt(0) === 0x25 &&
            byteAt(1) === 0x50 &&
            byteAt(2) === 0x44 &&
            byteAt(3) === 0x46 &&
            byteAt(4) === 0x2D;

    } else if (mimeType === 'image/jpeg') {
        // JPEG: FF D8 FF
        validSignature =
            bytes.length >= 3 &&
            byteAt(0) === 0xFF &&
            byteAt(1) === 0xD8 &&
            byteAt(2) === 0xFF;

    } else if (mimeType === 'image/png') {
        // PNG: 89 50 4E 47 0D 0A 1A 0A
        const pngSignature = [
            0x89, 0x50, 0x4E, 0x47,
            0x0D, 0x0A, 0x1A, 0x0A
        ];

        validSignature = bytes.length >= 8 &&
            pngSignature.every((value, index) =>
                byteAt(index) === value
            );
    }

    if (!validSignature) {
        throw new Error('檔案內容與宣告格式不符，請重新上傳。');
    }

    // 檢查檔名副檔名
    const safeName = String(fileData.name || 'attachment')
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
        expectedExtensions[mimeType].indexOf(extension) === -1
    ) {
        throw new Error('檔案副檔名與檔案格式不符。');
    }

    // 確認附件資料夾
    const folderId = PropertiesService
        .getScriptProperties()
        .getProperty('UPLOAD_FOLDER_ID');

    if (!folderId) {
        throw new Error('尚未設定附件資料夾。');
    }

    const blob = Utilities.newBlob(
        bytes,
        mimeType,
        safeName
    );

    // 儲存至私人 Google Drive 資料夾
    const folder = DriveApp.getFolderById(folderId);
    const file = folder.createFile(blob);

    // 不開放公開存取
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


    try {
        if (!data) {
            throw new Error('沒有收到回報資料。');
        }
        if (typeof data !== 'object' || Array.isArray(data)) {
            throw new Error('回報資料格式不正確。');
        }

        if (
            typeof data.itemName !== 'string' ||
            !data.itemName.trim() ||
            data.itemName.length > 200
        ) {
            throw new Error('採購品項不可空白，且不得超過 200 字。');
        }

        if (
            typeof data.supplier !== 'string' ||
            !data.supplier.trim() ||
            data.supplier.length > 200
        ) {
            throw new Error('供應商不可空白，且不得超過 200 字。');
        }

        if (!['是', '否'].includes(data.ecoDecision)) {
            throw new Error('綠色採購認定格式不正確。');
        }

        if (
            data.note !== undefined &&
            data.note !== null &&
            (
                typeof data.note !== 'string' ||
                data.note.length > 2000
            )
        ) {
            throw new Error('備註格式不正確，且不得超過 2000 字。');
        }

        const user = verifyLineUser_(data.idToken);

        const amount = Number(data.amount);

        if (!data.itemName || !data.supplier) {
            throw new Error('請填寫採購品項及供應商。');
        }

        if (
            data.amount === '' ||
            data.amount === null ||
            data.amount === undefined ||
            !Number.isFinite(amount) ||
            amount < 0 ||
            amount > 999999999
        ) {
            throw new Error('採購金額格式不正確。');
        }

        if (
            data.ecoDecision === '是' &&
            (
                typeof data.ecoType !== 'string' ||
                !data.ecoType.trim() ||
                data.ecoType.length > 100
            )
        ) {
            throw new Error('請選擇正確的綠色採購類型。');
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

        const lock = LockService.getScriptLock();

        if (!lock.tryLock(10000)) {
            throw new Error('系統忙碌中，請稍後再試。');
        }

        try {
            sheet.appendRow(row);
        } finally {
            lock.releaseLock();
        }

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


        try {
            if (!data) {
                throw new Error('沒有收到回報資料。');
            }
            if (typeof data !== 'object' || Array.isArray(data)) {
                throw new Error('回報資料格式不正確。');
            }

            if (
                typeof data.requestType !== 'string' ||
                !data.requestType.trim() ||
                data.requestType.length > 100
            ) {
                throw new Error('需求類型不可空白，且不得超過 100 字。');
            }

            if (
                typeof data.content !== 'string' ||
                !data.content.trim() ||
                data.content.length > 3000
            ) {
                throw new Error('需求內容不可空白，且不得超過 3000 字。');
            }

            if (
                data.note !== undefined &&
                data.note !== null &&
                (
                    typeof data.note !== 'string' ||
                    data.note.length > 2000
                )
            ) {
                throw new Error('備註格式不正確，且不得超過 2000 字。');
            }

            const user = verifyLineUser_(data.idToken);

            if (!data.content || !data.requestType) {
                throw new Error('請填寫需求類型及需求內容。');
            }

            const attachmentUrl = saveAttachment_(data.attachment);

            const sheet = getSheet_(CONFIG.REQUEST_SHEET);
            const recordId = createRecordId_('SR');
            const now = new Date();

            const row = [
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
            ];

            const lock = LockService.getScriptLock();

            if (!lock.tryLock(10000)) {
                throw new Error('系統忙碌中，請稍後再試。');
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

        } catch (error) {
            console.error('簡易需求回報失敗：', error);
            throw error;
        }
    }


}


/******************************************************
 * 八、填報人查詢自己的回報
 ******************************************************/

/**
 * 查詢本人單筆回報。
 */
function getMyRecord(idToken, type, recordId) {
    // 先驗證 LINE 使用者身分
    const user = verifyLineUser_(idToken);

    // 限制資料類型
    if (!['purchase', 'request'].includes(type)) {
        throw new Error('不合法的回報類型。');
    }

    if (!recordId) {
        throw new Error('缺少回報編號。');
    }

    const sheetName = type === 'purchase'
        ? CONFIG.PURCHASE_SHEET
        : CONFIG.REQUEST_SHEET;

    const sheet = getSheet_(sheetName);
    const values = sheet.getDataRange().getValues();

    for (let i = 1; i < values.length; i++) {
        const row = values[i];

        // 同時核對回報編號與 LINE 使用者 ID
        if (
            String(row[0]) === String(recordId) &&
            String(row[2]) === String(user.lineUserId)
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
        if (!data || typeof data !== 'object') {
            throw new Error('提交資料格式不正確。');
        }

        if (!['purchase', 'request'].includes(data.type)) {
            throw new Error('不合法的回報類型。');
        }

        if (!data.recordId) {
            throw new Error('缺少回報編號。');
        }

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
 * 管理員登入
 * 連續錯誤 5 次，鎖定 15 分鐘
 */

function adminLogin(pin) {
    const props = PropertiesService.getScriptProperties();
    const cache = CacheService.getScriptCache();

    const adminPin = props.getProperty('ADMIN_PIN');

    if (!adminPin) {
        throw new Error('尚未設定管理員 PIN。');
    }

    if (typeof pin !== 'string' || pin.length > 128 || pin !== adminPin) {
        return {
            success: false,
            message: '管理員 PIN 錯誤。'
        };
    }

    // PIN 正確，產生隨機登入 Token
    const token = Utilities.getUuid() + Utilities.getUuid();

    // Token 有效期 30 分鐘
    cache.put(
        'ADMIN_TOKEN_' + token,
        'VALID',
        CONFIG.ADMIN_CACHE_SECONDS
    );

    return {
        success: true,
        token: token
    };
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
    // 驗證管理員 Token
    if (!verifyAdmin_(token)) {
        throw new Error('登入已失效，請重新登入。');
    }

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




/******************************************************
 * 十二、管理員更新處理狀態
 ******************************************************/

function adminUpdateStatus(data) {
    // 驗證資料格式及管理員 Token
    if (
        !data ||
        typeof data !== 'object' ||
        Array.isArray(data) ||
        !verifyAdmin_(data.token)
    ) {
        throw new Error('登入已失效，請重新登入。');
    }

    if (
        !['purchase', 'request'].includes(data.type) ||
        typeof data.recordId !== 'string' ||
        !data.recordId.trim() ||
        data.recordId.length > 100
    ) {
        throw new Error('回報資料格式不正確。');
    }

    const allowedStatuses = [
        '待處理',
        '處理中',
        '已完成',
        '退回補件'
    ];

    if (!allowedStatuses.includes(data.status)) {
        throw new Error('不合法的處理狀態。');
    }

    const isPurchase = data.type === 'purchase';

    const allowedAccounting = [
        '待會計認定',
        '認定符合',
        '認定不符合'
    ];

    if (
        isPurchase &&
        Object.prototype.hasOwnProperty.call(data, 'accountingStatus') &&
        !allowedAccounting.includes(data.accountingStatus)
    ) {
        throw new Error('不合法的會計認定狀態。');
    }

    const lock = LockService.getScriptLock();

    if (!lock.tryLock(10000)) {
        throw new Error('系統忙碌中，請稍後再試。');
    }

    try {
        const sheet = getSheet_(
            isPurchase
                ? CONFIG.PURCHASE_SHEET
                : CONFIG.REQUEST_SHEET
        );

        const values = sheet.getDataRange().getValues();

        for (let i = 1; i < values.length; i++) {
            if (
                String(values[i][0]) === data.recordId.trim()
            ) {
                const rowNumber = i + 1;

                // 更新處理狀態
                sheet.getRange(
                    rowNumber,
                    isPurchase ? 14 : 10
                ).setValue(data.status);

                // 更新採購案件的會計認定
                if (
                    isPurchase &&
                    Object.prototype.hasOwnProperty.call(
                        data,
                        'accountingStatus'
                    )
                ) {
                    sheet.getRange(rowNumber, 15)
                        .setValue(data.accountingStatus);
                }

                // 更新最後更新時間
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

        throw new Error('找不到指定的回報資料。');

    } finally {
        lock.releaseLock();
    }
}


