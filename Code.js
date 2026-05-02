// ===== INVOICE AUTOMATION — Google Apps Script =====
// Flow: GAS OCR + Regex เป็นหลัก → เปิด USE_AI_FALLBACK เมื่อ Invoice ไม่ตายตัว

// ===== CONFIG =====
var CONFIG = {
  SHEET_NAME: 'InvoiceData',
  FOLDER_NAME: 'Invoice Uploads',

  // ─── AI Fallback ───────────────────────────────────────────
  // false = Script-Only (Invoice รูปแบบตายตัว — เร็ว ไม่ใช้ quota)
  // true  = ถ้า OCR อ่านได้ < MIN_FIELDS_REQUIRED ให้ส่งต่อ Gemini
  USE_AI_FALLBACK: false,

  GEMINI_MODEL: 'gemini-2.0-flash-lite',
  GEMINI_FALLBACK_MODEL: 'gemini-1.5-flash-8b',
  GEMINI_MAX_RETRIES: 2,

  MAX_FILE_SIZE_MB: 20,
  SCRIPT_PROP_KEY: 'INVOICE_SETUP_DONE',
  MIN_FIELDS_REQUIRED: 2
};

// ===== HEADERS =====
var HEADERS = [
  'Timestamp', 'File Name', 'File URL',
  'จาก / Supplier', 'ถึง / Customer', 'เลขที่ Invoice', 'วันที่ออก', 'กำหนดชำระ',
  'ราคาก่อน VAT', 'VAT', 'ยอดรวมสุทธิ', 'รายการ', 'Currency',
  'Status', 'Notes'
];

// ============================================================
//  API KEY — เก็บใน Script Properties ไม่โชว์ในโค้ด
// ============================================================
function getApiKey_() {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('ยังไม่ได้ตั้ง API Key');
  return key;
}

function setApiKey() {
  var ui = SpreadsheetApp.getUi();
  var result = ui.prompt('ตั้งค่า Gemini API Key', 'วาง API Key:', ui.ButtonSet.OK_CANCEL);
  if (result.getSelectedButton() !== ui.Button.OK) return;
  var key = result.getResponseText().trim();
  if (!key) { ui.alert('❌ API Key ว่างเปล่า'); return; }
  PropertiesService.getScriptProperties().setProperty('GEMINI_API_KEY', key);
  ui.alert('✅ บันทึก API Key แล้ว');
}

// ============================================================
//  SETUP & MENU — รันครั้งแรก
// ============================================================
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Invoice AI')
    .addItem('⚙️ ตั้งค่า Gemini API Key', 'setApiKey')
    .addItem('🚀 Setup ระบบ (รันครั้งแรก)', 'setup')
    .addToUi();
}

function setup() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty(CONFIG.SCRIPT_PROP_KEY) === 'true') {
    Logger.log('✅ Setup เคยทำแล้ว');
    showSetupInfo_();
    return;
  }
  runFirstTimeSetup_();
}

function runFirstTimeSetup_() {
  Logger.log('🚀 เริ่ม First-time Setup...');

  var ss     = getOrCreateSpreadsheet_();
  var sheet  = getOrCreateSheet_(ss);
  var folder = getOrCreateFolder_();

  PropertiesService.getScriptProperties().setProperties({
    SPREADSHEET_ID: ss.getId(),
    FOLDER_ID: folder.getId(),
    [CONFIG.SCRIPT_PROP_KEY]: 'true'
  });

  Logger.log('✅ Setup สำเร็จ!');
  Logger.log('   Sheet  : ' + ss.getUrl());
  Logger.log('   Folder : https://drive.google.com/drive/folders/' + folder.getId());

  try {
    SpreadsheetApp.getUi().alert(
      '✅ Setup สำเร็จ!\n\n' +
      'Sheet: ' + ss.getUrl() + '\n\n' +
      'ขั้นตอนต่อไป:\n' +
      '1. เมนู Invoice AI → ตั้งค่า API Key (กรณีต้องการใช้ AI)\n' +
      '2. Deploy → New Deployment → Web App\n' +
      '3. เปิด Web App URL'
    );
  } catch (e) {}
}

function showSetupInfo_() {
  var p = PropertiesService.getScriptProperties();
  Logger.log('Spreadsheet ID : ' + p.getProperty('SPREADSHEET_ID'));
  Logger.log('Folder ID      : ' + p.getProperty('FOLDER_ID'));
}

// ============================================================
//  WEB APP
// ============================================================
function doGet(e) {
  ensureSetup_();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Invoice AI — ระบบดึงข้อมูลอัตโนมัติ')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  ensureSetup_();
  try {
    var params = JSON.parse(e.postData.contents);
    if (params.action === 'processInvoice') {
      return toJson_(processInvoice_(params));
    }
    return jsonError_('Unknown action');
  } catch (err) {
    return jsonError_(err.message);
  }
}



// ============================================================
//  CORE — Process Invoice
//  1) บันทึกไฟล์ → Drive
//  2) GAS OCR + Regex
//  3) ถ้า < MIN_FIELDS_REQUIRED → Claude AI
//  4) บันทึกลง Sheet
// ============================================================
function processInvoice_(params) {
  var fileName = params.fileName || 'invoice.pdf';
  var mimeType = params.mimeType || 'application/pdf';
  var base64   = params.base64   || '';

  if (!base64) return { success: false, error: 'ไม่พบข้อมูลไฟล์' };

  var sizeBytes = Math.round(base64.length * 0.75);
  if (sizeBytes > CONFIG.MAX_FILE_SIZE_MB * 1024 * 1024) {
    return { success: false, error: 'ไฟล์ใหญ่เกิน ' + CONFIG.MAX_FILE_SIZE_MB + 'MB' };
  }

  // Step 1: บันทึกไฟล์ + ได้ blob กลับมาสำหรับ OCR
  var saveResult = saveFileToDrive_(fileName, mimeType, base64);

  // Step 2: GAS อ่านด้วย OCR + Regex
  var extracted = extractWithGAS_(saveResult.fileId, mimeType);
  Logger.log('GAS result: ' + JSON.stringify(extracted));

  // Step 3: ตรวจเงื่อนไข
  var keyFields = countKeyFields_(extracted);
  Logger.log('Key fields found: ' + keyFields + ' | USE_AI_FALLBACK: ' + CONFIG.USE_AI_FALLBACK);

  if (!CONFIG.USE_AI_FALLBACK) {
    // ─── Script-Only Mode ───────────────────────────────────
    // ไม่ใช้ AI ไม่ว่า field จะครบหรือไม่
    extracted.status = keyFields >= CONFIG.MIN_FIELDS_REQUIRED ? 'GAS-Parsed' : 'GAS-Partial';
    if (keyFields < CONFIG.MIN_FIELDS_REQUIRED) {
      extracted.notes = (extracted.notes || '') +
        ' [Script-Only: ' + keyFields + '/' + CONFIG.MIN_FIELDS_REQUIRED + ' fields]';
      Logger.log('⚠️ Script-Only: ได้แค่ ' + keyFields + ' fields (เปิด USE_AI_FALLBACK เพื่อใช้ AI)');
    }
  } else if (keyFields < CONFIG.MIN_FIELDS_REQUIRED) {
    // ─── AI Fallback Mode ────────────────────────────────────
    Logger.log('⚡ GAS อ่านไม่ครบ → ส่งให้ Gemini AI');
    extracted = extractWithGemini_(base64, mimeType);
    extracted.status = 'AI-Assisted';
    extracted.notes  = (extracted.notes || '') + ' [GAS:' + keyFields + '/' + CONFIG.MIN_FIELDS_REQUIRED + ' → AI]';
  } else {
    extracted.status = 'GAS-Parsed';
  }

  // Step 4: บันทึกลง Sheet
  var rowData = buildRow_(fileName, saveResult.fileUrl, extracted);
  appendToSheet_(rowData);

  return { success: true, fileUrl: saveResult.fileUrl, data: extracted };
}

// ============================================================
//  STEP 2A — GAS OCR + Regex
// ============================================================
function extractWithGAS_(fileId, mimeType) {
  var text = '';
  var tempDocId = null;

  try {
    // เรียก Drive API v2 ผ่าน UrlFetchApp → ไม่ต้อง enable Drive Advanced Service
    var token = ScriptApp.getOAuthToken();
    var copyUrl = 'https://www.googleapis.com/drive/v2/files/' + fileId +
                  '/copy?ocr=true&ocrLanguage=th%2Ben';

    var copyRes = UrlFetchApp.fetch(copyUrl, {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token },
      contentType: 'application/json',
      payload: JSON.stringify({
        title: '_ocr_temp_',
        mimeType: 'application/vnd.google-apps.document'
      }),
      muteHttpExceptions: true
    });

    var copyCode = copyRes.getResponseCode();
    if (copyCode !== 200) {
      var copyErr = copyRes.getContentText();
      Logger.log('Drive copy error ' + copyCode + ': ' + copyErr);
      return { error: 'OCR ไม่สำเร็จ (' + copyCode + '): ' + copyErr, status: 'GAS-Error' };
    }

    tempDocId = JSON.parse(copyRes.getContentText()).id;
    text = DocumentApp.openById(tempDocId).getBody().getText();
    Logger.log('OCR text (' + text.length + ' chars):\n' + text.substring(0, 400));

  } catch (e) {
    Logger.log('OCR Error: ' + e.message);
    return { error: 'OCR ไม่สำเร็จ: ' + e.message, status: 'GAS-Error' };
  } finally {
    if (tempDocId) { try { DriveApp.getFileById(tempDocId).setTrashed(true); } catch (e2) {} }
  }

  // ตรวจคุณภาพ OCR text ก่อน parse
  if (!isTextReadable_(text)) {
    Logger.log('OCR quality poor');
    return { error: 'OCR อ่านไม่ได้ (ข้อความไม่ชัดเจน)', status: 'GAS-LowQuality' };
  }

  return parseInvoiceText_(text);
}

// ตรวจว่า OCR text อ่านได้จริงหรือเปล่า
// เงื่อนไข: ยาวพอ + สัดส่วนอักขระที่อ่านได้ > 55%
function isTextReadable_(text) {
  if (!text || text.length < 80) return false;
  var readable = (text.match(/[\u0E00-\u0E7Fa-zA-Z0-9\s\.,\-:\/%฿()\[\]]/g) || []).length;
  var ratio = readable / text.length;
  Logger.log('OCR readability: ' + Math.round(ratio * 100) + '%  (' + readable + '/' + text.length + ')');
  return ratio > 0.55;
}

// ===== Thai month name → number =====
var THAI_MONTHS_ = {
  'มกราคม':1,'กุมภาพันธ์':2,'มีนาคม':3,'เมษายน':4,
  'พฤษภาคม':5,'มิถุนายน':6,'กรกฎาคม':7,'สิงหาคม':8,
  'กันยายน':9,'ตุลาคม':10,'พฤศจิกายน':11,'ธันวาคม':12,
  'ม.ค.':1,'ก.พ.':2,'มี.ค.':3,'เม.ย.':4,
  'พ.ค.':5,'มิ.ย.':6,'ก.ค.':7,'ส.ค.':8,
  'ก.ย.':9,'ต.ค.':10,'พ.ย.':11,'ธ.ค.':12
};

// รูปแบบตัวเลขวันที่  dd/mm/yyyy หรือ yyyy-mm-dd
var DATE_NUM_RE_   = /(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})/;
// รูปแบบชื่อเดือนไทย  dd เดือน yyyy
var DATE_THAI_RE_  = /(\d{1,2})\s+(มกราคม|กุมภาพันธ์|มีนาคม|เมษายน|พฤษภาคม|มิถุนายน|กรกฎาคม|สิงหาคม|กันยายน|ตุลาคม|พฤศจิกายน|ธันวาคม|ม\.ค\.|ก\.พ\.|มี\.ค\.|เม\.ย\.|พ\.ค\.|มิ\.ย\.|ก\.ค\.|ส\.ค\.|ก\.ย\.|ต\.ค\.|พ\.ย\.|ธ\.ค\.)\s+(\d{4})/;

function parseInvoiceText_(text) {
  var t = text;
  var r = {};

  // ===== Invoice Number =====
  // รองรับ format: "เลขที่ใบแจ้งหนี้ (Invoice No.): INV-xxx"
  var invM = t.match(
    /(?:invoice\s*(?:no\.?|number|num|#)|เลขที่(?:ใบแจ้งหนี้|ใบกำกับภาษี|ใบกำกับ|เอกสาร)?|inv\.?\s*no\.?|เลขที่|เอกสารเลขที่|เลขที่บิล)(?:[^\n]{0,30}?[:\-]|[:\-]?)\s*([A-Z0-9\u0E00-\u0E7F\-\/\.]+)/i
  );
  r.invoiceNumber = invM ? invM[1].trim() : '';

  // ===== Invoice Date =====
  // รองรับ format: "วันที่ออก (Date): 23 เมษายน 2026"
  r.invoiceDate = findDate_(t,
    /(?:invoice\s*date|วันที่(?:ออกเอกสาร|ออกใบแจ้งหนี้|ออกใบกำกับ|ที่ออก|ออก)?|date\s*of\s*invoice|date)(?:[^\n]{0,40}?[:\-]|[:\-]?)\s*/i
  );

  // ===== Due Date =====
  // รองรับ format: "วันครบกำหนดชำระ (Due Date): 23 พฤษภาคม 2026"
  r.dueDate = findDate_(t,
    /(?:due\s*date|payment\s*due|กำหนดชำระ(?:เงิน)?|วันครบกำหนด(?:ชำระ)?|ชำระภายใน)(?:[^\n]{0,40}?[:\-]|[:\-]?)\s*/i
  );

  // ===== Total Amount =====
  // ลองหลาย keyword ตามลำดับ
  var totalKW = [
    /(?:grand\s*total|total\s*amount|total\s*due|net\s*total|amount\s*due)/i,
    /(?:รวมทั้งสิ้น|ยอดรวมทั้งสิ้น|ยอดชำระทั้งสิ้น)/,
    /(?:ยอดรวมสุทธิ|ยอดสุทธิ|จำนวนเงินรวมทั้งสิ้น|รวมเงินทั้งสิ้น)/,
    /(?:ยอดรวม|รวมทั้งหมด|จำนวนเงินสุทธิ)/
  ];
  r.total = findAmount_(t, totalKW);

  // ===== Subtotal =====
  var subKW = [
    /(?:subtotal|sub\s*total|amount\s*before\s*tax)/i,
    /(?:ยอดก่อนภาษี|ราคาก่อนภาษี|รวมก่อนภาษี|มูลค่าสินค้า|รวมมูลค่าสินค้า|จำนวนเงินก่อนภาษี)/
  ];
  r.subtotal = findAmount_(t, subKW);

  // ===== Tax / VAT =====
  var taxKW = [
    /(?:vat\s*(?:7%?|amount)?|tax\s*amount)/i,
    /(?:ภาษีมูลค่าเพิ่ม|ภาษี\s*(?:7%?)?|ภาษีมูลค่า)/
  ];
  r.tax = findAmount_(t, taxKW);

  // ===== Currency =====
  var curr = t.match(/\b(THB|USD|EUR|GBP|JPY|CNY|SGD|AUD|HKD)\b/);
  r.currency = curr ? curr[1] : (t.indexOf('฿') >= 0 ? 'THB' : 'THB');

  // ===== Supplier =====
  // หา บริษัท/ห้างหุ้นส่วน ก่อน — ครอบคลุมรูปแบบไทยมาตรฐาน
  var supTH = t.match(/(บริษัท|ห้างหุ้นส่วนจำกัด|ห้างหุ้นส่วน|หจก\.?)[^\n]{2,60}(?:จำกัด(?:\s*\(มหาชน\))?|มหาชน)?/);
  if (supTH) {
    r.supplier = supTH[0].trim();
  } else {
    // fallback หา Co., Ltd / Company
    var supEN = t.match(/^(.{5,80}(?:co\.?,?\s*ltd\.?|company\s*limited|corporation|public\s*co\.?).*?)$/im);
    r.supplier = supEN ? supEN[1].trim() : '';
  }

  // ===== Customer / Bill To =====
  r.customer = findPartyByLabel_(t, [
    /(?:bill\s*to|customer|client|recipient|ship\s*to)/i,
    /(?:ถึง|ชื่อลูกค้า|ลูกค้า|ผู้ซื้อ|ผู้รับใบแจ้งหนี้)/i
  ]);

  // ===== Line Items =====
  // นับบรรทัดที่มีลักษณะ: ลำดับ + รายละเอียด + จำนวนเงิน
  var lines = t.match(/^\s*\d{1,3}[\.\)]\s*.{3,}.+[\d,]+\.\d{2}\s*$/gm);
  if (!lines) lines = t.match(/^\s*\d{1,3}\s{2,}.{3,}.+[\d,]+\.\d{2}\s*$/gm);
  r.lineItems = lines ? lines.length + ' รายการ' : '';

  r.notes = '';
  return r;
}

// ===== findDate_: หาวันที่ตาม keyword label =====
function findDate_(text, labelRe) {
  var m = text.match(new RegExp(labelRe.source + DATE_NUM_RE_.source, 'i'));
  if (m) return normalizeDate_(m[1], m[2], m[3]);
  var m2 = text.match(new RegExp(labelRe.source + DATE_THAI_RE_.source, 'i'));
  if (m2) return normalizeDateThai_(m2[1], m2[2], m2[3]);
  return '';
}

// ===== findAmount_: ลองหลาย keyword แล้วเอาตัวแรกที่เจอ =====
function findAmount_(text, keywordList) {
  var numRe = /([฿$]?\s*[\d,]+(?:\.\d{1,2})?)/;
  for (var i = 0; i < keywordList.length; i++) {
    var m = text.match(new RegExp(keywordList[i].source + '[^\\n]{0,30}?' + numRe.source, 'i'));
    if (m) return cleanNumber_(m[1]);
  }
  return '';
}

function findPartyByLabel_(text, labelList) {
  for (var i = 0; i < labelList.length; i++) {
    var re = new RegExp(labelList[i].source + '\\s*[:\\-]?\\s*\\n?([^\\n]{2,100})', 'i');
    var m = text.match(re);
    if (m && m[1]) {
      var value = m[1].trim();
      if (!/\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}/.test(value) && !/[฿$]/.test(value)) {
        return value;
      }
    }
  }
  return '';
}

// ===== helpers =====
function normalizeDate_(d, m, y) {
  var day = pad_(d), mon = pad_(m), yr = String(y);
  // ปี 2 หลัก → สมมติ พ.ศ.
  if (yr.length === 2) yr = '25' + yr;
  // พ.ศ. → ค.ศ.
  if (parseInt(yr) > 2400) yr = String(parseInt(yr) - 543);
  return yr + '-' + mon + '-' + day;
}

function normalizeDateThai_(d, monthName, y) {
  var mon = THAI_MONTHS_[monthName] || 1;
  return normalizeDate_(d, mon, y);
}

function pad_(n) { return String(n).length < 2 ? '0' + String(n) : String(n); }

function cleanNumber_(s) {
  // แปลงตัวเลขไทย ๐-๙ → 0-9 ด้วย
  return s.replace(/[฿$,\s]/g, '')
          .replace(/[๐๑๒๓๔๕๖๗๘๙]/g, function(c) {
            return String('๐๑๒๓๔๕๖๗๘๙'.indexOf(c));
          })
          .trim();
}

// นับ field สำคัญที่ได้ — ถ้า OCR ล้มเหลวคืน 0 ทันที
function countKeyFields_(d) {
  if (d.status === 'GAS-Error' || d.status === 'GAS-LowQuality') return 0;
  var count = 0;
  if (d.invoiceNumber && d.invoiceNumber.length > 0) count++;
  if (d.total         && d.total.length > 0)         count++;
  if (d.invoiceDate   && d.invoiceDate.length > 0)   count++;
  if (d.supplier      && d.supplier.length > 0)      count++;
  return count;
}

// ============================================================
//  STEP 2B — Gemini AI (fallback เท่านั้น)
// ============================================================
function extractWithGemini_(base64, mimeType) {
  var apiKey;
  try { apiKey = getApiKey_(); } catch (e) {
    Logger.log('⚠️ ไม่มี API Key — return empty');
    return { error: e.message, status: 'No-API-Key' };
  }

  var clean = base64.replace(/^data:[^;]+;base64,/, '');

  var payload = {
    contents: [{
      parts: [
        { inline_data: { mime_type: mimeType, data: clean } },
        { text: GEMINI_PROMPT_ }
      ]
    }],
    generationConfig: { maxOutputTokens: 1024, temperature: 0 }
  };

  var opts = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  // ลอง primary model ก่อน → ถ้า 429 ให้ retry → ถ้าหมด retry ลอง fallback model
  var models = [CONFIG.GEMINI_MODEL, CONFIG.GEMINI_FALLBACK_MODEL];

  for (var m = 0; m < models.length; m++) {
    var model = models[m];
    var url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
              model + ':generateContent?key=' + apiKey;

    var res, code, body;
    var maxRetries = (m === 0) ? CONFIG.GEMINI_MAX_RETRIES : 1;

    for (var attempt = 0; attempt <= maxRetries; attempt++) {
      res  = UrlFetchApp.fetch(url, opts);
      code = res.getResponseCode();
      body = JSON.parse(res.getContentText());

      if (code === 429) {
        var errMsg429 = body.error && body.error.message ? body.error.message : '';
        Logger.log('⚠️ 429 Quota (' + model + ') attempt ' + attempt + ': ' + errMsg429);

        if (attempt < maxRetries) {
          // parse "Please retry in X.XXs" จาก error message
          var retryMatch = errMsg429.match(/retry in ([\d.]+)s/i);
          var waitSec = retryMatch ? Math.ceil(parseFloat(retryMatch[1])) + 2 : 30;
          waitSec = Math.min(waitSec, 55); // Apps Script timeout-safe
          Logger.log('   รอ ' + waitSec + 's แล้ว retry...');
          Utilities.sleep(waitSec * 1000);
          continue; // retry
        }
        // หมด retry สำหรับ model นี้ → ลอง model ถัดไป
        Logger.log('   หมด retry → ลอง fallback model');
        break;
      }

      if (code !== 200) {
        var errMsg = body.error && body.error.message ? body.error.message : JSON.stringify(body);
        Logger.log('Gemini Error (' + model + '): ' + errMsg);
        return { error: 'Gemini API Error (' + code + '): ' + errMsg, status: 'AI-Error' };
      }

      // สำเร็จ
      try {
        var text  = body.candidates[0].content.parts[0].text;
        var match = text.match(/\{[\s\S]*\}/);
        var result = match ? JSON.parse(match[0]) : { error: 'Parse failed', status: 'AI-Error' };
        if (m > 0 || attempt > 0) {
          result.notes = (result.notes || '') + ' [model:' + model + (attempt > 0 ? ' retry:' + attempt : '') + ']';
        }
        return result;
      } catch (e) {
        return { error: 'AI Error: ' + e.message, status: 'AI-Error' };
      }
    }
  }

  return {
    error: 'Gemini quota หมดทุก model กรุณารอสักครู่แล้วลองใหม่ หรืออัปเกรด API Key',
    status: 'AI-QuotaExceeded'
  };
}

var GEMINI_PROMPT_ =
  'ดึงข้อมูลจาก Invoice นี้ ตอบเป็น JSON อย่างเดียว:\n' +
  '{"supplier":"","customer":"","invoiceNumber":"","invoiceDate":"YYYY-MM-DD","dueDate":"YYYY-MM-DD",' +
  '"subtotal":"","tax":"","total":"","currency":"THB","lineItems":"","notes":""}' +
  '\nถ้าไม่พบข้อมูลใดใส่ "" ห้ามมีข้อความนอก JSON';

// ============================================================
//  GOOGLE DRIVE
// ============================================================
function saveFileToDrive_(fileName, mimeType, base64) {
  var props  = PropertiesService.getScriptProperties();
  var folder = DriveApp.getFolderById(props.getProperty('FOLDER_ID'));

  var raw  = base64.replace(/^data:[^;]+;base64,/, '');
  var blob = Utilities.newBlob(Utilities.base64Decode(raw), mimeType, fileName);

  var ts    = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  var parts = fileName.split('.');
  var ext   = parts.length > 1 ? '.' + parts.pop() : '';
  blob.setName(parts.join('.') + '_' + ts + ext);

  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { fileId: file.getId(), fileUrl: file.getUrl() };
}

// ============================================================
//  GOOGLE SHEETS
// ============================================================
function appendToSheet_(rowData) {
  var props = PropertiesService.getScriptProperties();
  var ss    = SpreadsheetApp.openById(props.getProperty('SPREADSHEET_ID'));
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAME) || getOrCreateSheet_(ss);
  sheet.appendRow(rowData);
  sheet.getRange(sheet.getLastRow(), 1, 1, rowData.length).setBackground('#e6f4ea');
}

function buildRow_(fileName, fileUrl, d) {
  var ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  return [
    ts, fileName, fileUrl,
    d.supplier || '', d.customer || '', d.invoiceNumber || '', d.invoiceDate || '', d.dueDate || '',
    d.subtotal || '', d.tax || '', d.total || '', d.lineItems || '',
    d.currency || 'THB', d.status || 'Processed', d.notes || ''
  ];
}

// ============================================================
//  SPREADSHEET / SHEET / FOLDER helpers
// ============================================================
function getOrCreateSpreadsheet_() {
  var props = PropertiesService.getScriptProperties();
  var id    = props.getProperty('SPREADSHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var ss = SpreadsheetApp.create('Invoice Automation — ' + CONFIG.SHEET_NAME);
  Logger.log('สร้าง Spreadsheet: ' + ss.getUrl());
  return ss;
}

function getOrCreateSheet_(ss) {
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    var def = ss.getSheetByName('Sheet1');
    if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  }
  if (!sheetHeadersMatch_(sheet)) setupSheetHeader_(sheet);
  return sheet;
}

function sheetHeadersMatch_(sheet) {
  var existing = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  for (var i = 0; i < HEADERS.length; i++) {
    if (existing[i] !== HEADERS[i]) return false;
  }
  return true;
}

function setupSheetHeader_(sheet) {
  var r = sheet.getRange(1, 1, 1, HEADERS.length);
  r.setValues([HEADERS])
   .setBackground('#1a7a4a').setFontColor('#ffffff')
   .setFontWeight('bold').setFontSize(11)
   .setHorizontalAlignment('center')
   .setBorder(true, true, true, true, true, true);
  sheet.setFrozenRows(1);
  [150,180,60,200,200,140,110,110,120,90,120,100,80,90,200]
    .forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
  sheet.hideColumns(3); // ซ่อน File URL
}

function getOrCreateFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id    = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var folder = DriveApp.createFolder(CONFIG.FOLDER_NAME);
  Logger.log('สร้าง Folder: ' + CONFIG.FOLDER_NAME);
  return folder;
}

// ============================================================
//  UTILITIES
// ============================================================
function ensureSetup_() {
  if (PropertiesService.getScriptProperties().getProperty(CONFIG.SCRIPT_PROP_KEY) !== 'true') {
    runFirstTimeSetup_();
  }
}

function toJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function jsonError_(msg) {
  return toJson_({ success: false, error: msg });
}

// ============================================================
//  MENU
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Invoice AI')
    .addItem('Setup ระบบ', 'setup')
    .addItem('ตั้งค่า API Key (Gemini)', 'setApiKey')
    .addSeparator()
    .addItem('เปิด Web App URL', 'openWebApp_')
    .addItem('ดู IDs', 'showSetupInfo_')
    .addSeparator()
    .addItem('ล้างข้อมูลทดสอบ', 'clearTestData_')
    .addToUi();
}

function openWebApp_() {
  var url = ScriptApp.getService().getUrl();
  SpreadsheetApp.getUi().alert(url
    ? 'Web App URL:\n' + url
    : '⚠️ ยังไม่ได้ Deploy → Deploy > New Deployment > Web App');
}

function clearTestData_() {
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('ยืนยัน?', 'ลบข้อมูลทั้งหมด (ยกเว้น Header)', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  var props = PropertiesService.getScriptProperties();
  var sheet = SpreadsheetApp.openById(props.getProperty('SPREADSHEET_ID'))
                .getSheetByName(CONFIG.SHEET_NAME);
  if (sheet && sheet.getLastRow() > 1) {
    sheet.deleteRows(2, sheet.getLastRow() - 1);
    ui.alert('✅ ลบแล้ว');
  } else {
    ui.alert('ไม่มีข้อมูล');
  }
}

// ============================================================
//  CLIENT-CALLABLE (google.script.run จาก HTML)
// ============================================================
function getSheetUrl() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  return id ? 'https://docs.google.com/spreadsheets/d/' + id : '';
}

function processInvoiceFromClient(fileName, mimeType, base64) {
  ensureSetup_();
  return processInvoice_({ fileName: fileName, mimeType: mimeType, base64: base64 });
}

// ============================================================
//  DEBUG — รันใน Apps Script Editor แล้วดู Logs
//  วิธีใช้: เลือกฟังก์ชัน debugLastInvoice แล้วกด Run
// ============================================================
function debugLastInvoice() {
  var props  = PropertiesService.getScriptProperties();
  var folder = DriveApp.getFolderById(props.getProperty('FOLDER_ID'));
  var files  = folder.getFiles();
  var file   = null;
  while (files.hasNext()) { file = files.next(); }
  if (!file) { Logger.log('ไม่พบไฟล์ใน folder'); return; }

  Logger.log('=== ไฟล์: ' + file.getName() + ' ===');

  // OCR
  var resource = { title: '_debug_ocr_', mimeType: 'application/vnd.google-apps.document' };
  var copy = Drive.Files.copy(resource, file.getId(), { ocr: true, ocrLanguage: 'th+en' });
  var text = DocumentApp.openById(copy.id).getBody().getText();
  DriveApp.getFileById(copy.id).setTrashed(true);

  Logger.log('=== OCR TEXT (500 chars) ===\n' + text.substring(0, 500));
  Logger.log('=== OCR TEXT ต่อ (500 chars) ===\n' + text.substring(500, 1000));

  var parsed = parseInvoiceText_(text);
  Logger.log('=== PARSED RESULT ===');
  Logger.log('supplier     : ' + parsed.supplier);
  Logger.log('invoiceNumber: ' + parsed.invoiceNumber);
  Logger.log('invoiceDate  : ' + parsed.invoiceDate);
  Logger.log('dueDate      : ' + parsed.dueDate);
  Logger.log('subtotal     : ' + parsed.subtotal);
  Logger.log('tax          : ' + parsed.tax);
  Logger.log('total        : ' + parsed.total);
}
