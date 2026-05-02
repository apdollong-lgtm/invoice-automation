var APP = {
  name: 'Delivery Automation',
  sheets: {
    bills: 'Bills',
    assignments: 'Assignments',
    deliveryLogs: 'DeliveryLogs',
    drivers: 'Drivers',
    settings: 'Settings'
  },
  folders: {
    root: 'Delivery Automation',
    bills: 'Bill Uploads',
    proofs: 'Delivery Proofs'
  },
  statuses: {
    new: 'NEW',
    assigned: 'ASSIGNED',
    inTransit: 'IN_TRANSIT',
    delivered: 'DELIVERED',
    failed: 'FAILED'
  },
  settings: {
    lineChannelAccessToken: 'LINE_CHANNEL_ACCESS_TOKEN',
    lineAssignTarget: 'LINE_ASSIGN_TARGET',
    lineSummaryTarget: 'LINE_SUMMARY_TARGET',
    adminEmails: 'ADMIN_EMAILS',
    viewerEmails: 'VIEWER_EMAILS',
    defaultRole: 'DEFAULT_ROLE',
    mapLinkBase: 'MAP_LINK_BASE'
  }
};

var SCHEMA = {};

SCHEMA[APP.sheets.bills] = [
  'billId',
  'createdAt',
  'createdBy',
  'fileName',
  'fileId',
  'fileUrl',
  'mimeType',
  'ocrText',
  'customerName',
  'documentNumber',
  'deliveryAddress',
  'status',
  'assignedDriverId',
  'assignedDriverName',
  'lineNotifiedAt',
  'notes',
  'updatedAt'
];

SCHEMA[APP.sheets.assignments] = [
  'assignmentId',
  'billId',
  'driverId',
  'driverName',
  'assignedBy',
  'assignedAt',
  'status',
  'scheduledDate',
  'lineTarget',
  'lineStatus',
  'lineResponse',
  'notes'
];

SCHEMA[APP.sheets.deliveryLogs] = [
  'logId',
  'assignmentId',
  'billId',
  'driverId',
  'driverName',
  'eventType',
  'eventAt',
  'latitude',
  'longitude',
  'accuracyMeters',
  'photoFileId',
  'photoFileUrl',
  'notes'
];

SCHEMA[APP.sheets.drivers] = [
  'driverId',
  'driverName',
  'email',
  'phone',
  'lineUserId',
  'role',
  'status',
  'vehicle',
  'plateNo'
];

SCHEMA[APP.sheets.settings] = ['key', 'value', 'description'];

function doGet() {
  ensureSetup_();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP.name)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    var payload = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    return jsonOutput_(api(payload.action, payload.payload || {}));
  } catch (error) {
    return jsonOutput_(buildErrorResponse_(error, 'doPost'));
  }
}

function api(action, payload) {
  return withErrorHandling_(action || 'unknown', function () {
    ensureSetup_();
    var user = getCurrentUserContext_();

    switch (action) {
      case 'bootstrap':
        return buildBootstrapResponse_(user);
      case 'uploadBill':
        assertRole_(user.role, ['Admin']);
        return uploadBill_(payload, user);
      case 'assignBill':
        assertRole_(user.role, ['Admin']);
        return assignBill_(payload, user);
      case 'getDriverJobs':
        assertRole_(user.role, ['Driver', 'Admin']);
        return getDriverJobs_(payload, user);
      case 'submitCheckIn':
        assertRole_(user.role, ['Driver', 'Admin']);
        return submitCheckIn_(payload, user);
      case 'saveSettings':
        assertRole_(user.role, ['Admin']);
        return saveSettings_(payload);
      case 'sendDailySummary':
        assertRole_(user.role, ['Admin']);
        return sendDailySummaryToLine();
      case 'debugSchema':
        return {
          success: true,
          schema: SCHEMA,
          setupGuide: buildSetupGuide_()
        };
      default:
        throw new Error('Unknown action: ' + action);
    }
  });
}

function sendDailySummaryToLine() {
  return withErrorHandling_('sendDailySummary', function () {
    ensureSetup_();
    var settings = getSettingsMap_();
    var target = settings[APP.settings.lineSummaryTarget];
    if (!target) {
      return {
        success: false,
        message: 'LINE summary target is not configured.'
      };
    }

    var summary = computeSummary_();
    var lines = [
      'Daily Delivery Summary',
      'Date: ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      'Bills today: ' + summary.totalBills,
      'Assigned: ' + summary.assigned,
      'Delivered: ' + summary.delivered,
      'In transit: ' + summary.inTransit,
      'Pending: ' + summary.pending
    ];

    var response = pushLineMessage_(target, lines.join('\n'));
    logEvent_('INFO', 'daily_summary_sent', response);
    return {
      success: true,
      summary: summary,
      line: response
    };
  });
}

function bootstrapData() {
  return api('bootstrap', {});
}

function ensureSetup_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Apps Script must be bound to a Google Spreadsheet.');
  }

  Object.keys(APP.sheets).forEach(function (key) {
    var name = APP.sheets[key];
    var headers = SCHEMA[name];
    var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
    ensureHeaders_(sheet, headers);
  });

  seedSettings_();
  seedDrivers_();
  ensureDriveFolders_();
}

function buildBootstrapResponse_(user) {
  var settings = getSettingsMap_();
  var bills = listRows_(APP.sheets.bills);
  var assignments = listRows_(APP.sheets.assignments);
  var drivers = listRows_(APP.sheets.drivers).filter(function (driver) {
    return normalizeValue_(driver.status || 'ACTIVE') === 'ACTIVE';
  });
  var jobs = filterJobsForUser_(assignments, user);

  return {
    success: true,
    appName: APP.name,
    role: user.role,
    currentUser: user,
    drivers: drivers,
    bills: bills,
    assignments: assignments,
    jobs: jobs,
    summary: computeSummary_(),
    setupGuide: buildSetupGuide_(),
    schema: SCHEMA,
    settings: settings
  };
}

function uploadBill_(payload, user) {
  validateRequired_(payload, ['fileName', 'mimeType', 'base64']);

  var folderIds = ensureDriveFolders_();
  var fileBlob = Utilities.newBlob(
    Utilities.base64Decode(stripBase64Prefix_(payload.base64)),
    payload.mimeType,
    payload.fileName
  );
  var file = DriveApp.getFolderById(folderIds.billsFolderId).createFile(fileBlob);
  var ocr = runDriveOcr_(file.getId());
  var extracted = extractBillFields_(ocr.text || '', payload.manualFields || {});
  var billId = buildId_('BILL');
  var bill = {
    billId: billId,
    createdAt: nowIso_(),
    createdBy: user.email || user.name,
    fileName: payload.fileName,
    fileId: file.getId(),
    fileUrl: file.getUrl(),
    mimeType: payload.mimeType,
    ocrText: ocr.text || '',
    customerName: extracted.customerName,
    documentNumber: extracted.documentNumber || billId,
    deliveryAddress: extracted.deliveryAddress,
    status: APP.statuses.new,
    assignedDriverId: '',
    assignedDriverName: '',
    lineNotifiedAt: '',
    notes: payload.notes || extracted.notes || '',
    updatedAt: nowIso_()
  };

  appendRow_(APP.sheets.bills, bill);
  logEvent_('INFO', 'bill_uploaded', {
    billId: bill.billId,
    documentNumber: bill.documentNumber,
    customerName: bill.customerName
  });

  return {
    success: true,
    bill: bill,
    ocr: ocr,
    extracted: extracted
  };
}

function assignBill_(payload, user) {
  validateRequired_(payload, ['billId', 'driverId']);

  var bills = listRows_(APP.sheets.bills);
  var drivers = listRows_(APP.sheets.drivers);
  var bill = findByField_(bills, 'billId', payload.billId);
  var driver = findByField_(drivers, 'driverId', payload.driverId);

  if (!bill) throw new Error('Bill not found: ' + payload.billId);
  if (!driver) throw new Error('Driver not found: ' + payload.driverId);

  var assignment = {
    assignmentId: buildId_('ASN'),
    billId: bill.billId,
    driverId: driver.driverId,
    driverName: driver.driverName,
    assignedBy: user.email || user.name,
    assignedAt: nowIso_(),
    status: APP.statuses.assigned,
    scheduledDate: payload.scheduledDate || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    lineTarget: driver.lineUserId || '',
    lineStatus: '',
    lineResponse: '',
    notes: payload.notes || ''
  };

  appendRow_(APP.sheets.assignments, assignment);
  updateRowByField_(APP.sheets.bills, 'billId', bill.billId, {
    status: APP.statuses.assigned,
    assignedDriverId: driver.driverId,
    assignedDriverName: driver.driverName,
    updatedAt: nowIso_()
  });

  var notifyResult = notifyAssignment_(bill, driver, assignment);
  updateRowByField_(APP.sheets.assignments, 'assignmentId', assignment.assignmentId, {
    lineStatus: notifyResult.success ? 'SENT' : 'SKIPPED',
    lineResponse: JSON.stringify(notifyResult)
  });
  updateRowByField_(APP.sheets.bills, 'billId', bill.billId, {
    lineNotifiedAt: notifyResult.success ? nowIso_() : ''
  });

  logEvent_('INFO', 'bill_assigned', {
    billId: bill.billId,
    driverId: driver.driverId,
    assignmentId: assignment.assignmentId
  });

  return {
    success: true,
    assignment: assignment,
    notification: notifyResult
  };
}

function getDriverJobs_(payload, user) {
  var driverId = payload.driverId || user.driverId;
  var assignments = listRows_(APP.sheets.assignments);
  var bills = listRows_(APP.sheets.bills);
  var jobs = assignments.filter(function (assignment) {
    if (user.role === 'Admin' && !driverId) return true;
    return assignment.driverId === driverId;
  }).map(function (assignment) {
    var bill = findByField_(bills, 'billId', assignment.billId) || {};
    return mergeObjects_(assignment, {
      customerName: bill.customerName || '',
      documentNumber: bill.documentNumber || '',
      deliveryAddress: bill.deliveryAddress || '',
      billStatus: bill.status || '',
      fileUrl: bill.fileUrl || ''
    });
  });

  return {
    success: true,
    jobs: jobs
  };
}

function submitCheckIn_(payload, user) {
  validateRequired_(payload, ['assignmentId', 'eventType', 'latitude', 'longitude']);

  var assignments = listRows_(APP.sheets.assignments);
  var assignment = findByField_(assignments, 'assignmentId', payload.assignmentId);
  if (!assignment) throw new Error('Assignment not found: ' + payload.assignmentId);

  var proofInfo = {
    photoFileId: '',
    photoFileUrl: ''
  };

  if (payload.photoBase64 && payload.photoMimeType && payload.photoFileName) {
    var folderIds = ensureDriveFolders_();
    var photoBlob = Utilities.newBlob(
      Utilities.base64Decode(stripBase64Prefix_(payload.photoBase64)),
      payload.photoMimeType,
      payload.photoFileName
    );
    var photo = DriveApp.getFolderById(folderIds.proofsFolderId).createFile(photoBlob);
    proofInfo.photoFileId = photo.getId();
    proofInfo.photoFileUrl = photo.getUrl();
  }

  var logRow = {
    logId: buildId_('LOG'),
    assignmentId: assignment.assignmentId,
    billId: assignment.billId,
    driverId: assignment.driverId,
    driverName: assignment.driverName,
    eventType: payload.eventType,
    eventAt: nowIso_(),
    latitude: payload.latitude,
    longitude: payload.longitude,
    accuracyMeters: payload.accuracyMeters || '',
    photoFileId: proofInfo.photoFileId,
    photoFileUrl: proofInfo.photoFileUrl,
    notes: payload.notes || ''
  };

  appendRow_(APP.sheets.deliveryLogs, logRow);

  var newStatus = payload.eventType === 'DELIVERED' ? APP.statuses.delivered : APP.statuses.inTransit;
  updateRowByField_(APP.sheets.assignments, 'assignmentId', assignment.assignmentId, {
    status: newStatus,
    notes: payload.notes || assignment.notes || ''
  });
  updateRowByField_(APP.sheets.bills, 'billId', assignment.billId, {
    status: newStatus,
    updatedAt: nowIso_()
  });

  logEvent_('INFO', 'delivery_log_saved', {
    assignmentId: assignment.assignmentId,
    eventType: payload.eventType
  });

  return {
    success: true,
    log: logRow
  };
}

function saveSettings_(payload) {
  var entries = payload.entries || {};
  var settingsSheet = getSheet_(APP.sheets.settings);
  var existing = listRows_(APP.sheets.settings);
  Object.keys(entries).forEach(function (key) {
    var row = findByField_(existing, 'key', key);
    if (row) {
      updateRowByField_(APP.sheets.settings, 'key', key, { value: entries[key] });
    } else {
      appendRow_(APP.sheets.settings, {
        key: key,
        value: entries[key],
        description: 'Added from web app'
      });
    }
  });
  SpreadsheetApp.flush();
  return {
    success: true,
    settings: getSettingsMap_()
  };
}

function notifyAssignment_(bill, driver, assignment) {
  var settings = getSettingsMap_();
  var target = driver.lineUserId || settings[APP.settings.lineAssignTarget];
  if (!target) {
    return {
      success: false,
      reason: 'No LINE target configured'
    };
  }

  var message = [
    'New delivery job assigned',
    'Bill: ' + (bill.documentNumber || bill.billId),
    'Customer: ' + (bill.customerName || '-'),
    'Address: ' + (bill.deliveryAddress || '-'),
    'Driver: ' + (driver.driverName || '-'),
    'Assignment: ' + assignment.assignmentId
  ].join('\n');

  return pushLineMessage_(target, message);
}

function pushLineMessage_(target, text) {
  var settings = getSettingsMap_();
  var token = settings[APP.settings.lineChannelAccessToken];
  if (!token) {
    return {
      success: false,
      reason: 'LINE channel access token not configured'
    };
  }

  var response = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + token
    },
    payload: JSON.stringify({
      to: target,
      messages: [
        {
          type: 'text',
          text: text
        }
      ]
    }),
    muteHttpExceptions: true
  });

  return {
    success: response.getResponseCode() >= 200 && response.getResponseCode() < 300,
    statusCode: response.getResponseCode(),
    body: response.getContentText()
  };
}

function runDriveOcr_(fileId) {
  var tempDocId = null;
  try {
    var response = UrlFetchApp.fetch(
      'https://www.googleapis.com/drive/v2/files/' + fileId + '/copy?ocr=true&ocrLanguage=en%2Eth',
      {
        method: 'post',
        contentType: 'application/json',
        headers: {
          Authorization: 'Bearer ' + ScriptApp.getOAuthToken()
        },
        payload: JSON.stringify({
          title: 'OCR_TEMP_' + nowIso_(),
          mimeType: 'application/vnd.google-apps.document'
        }),
        muteHttpExceptions: true
      }
    );

    if (response.getResponseCode() !== 200) {
      throw new Error('Drive OCR failed: ' + response.getContentText());
    }

    tempDocId = JSON.parse(response.getContentText()).id;
    var text = DocumentApp.openById(tempDocId).getBody().getText();
    return {
      success: true,
      text: text
    };
  } finally {
    if (tempDocId) {
      try {
        DriveApp.getFileById(tempDocId).setTrashed(true);
      } catch (cleanupError) {
        logEvent_('WARN', 'ocr_temp_cleanup_failed', { message: cleanupError.message });
      }
    }
  }
}

function extractBillFields_(ocrText, manualFields) {
  var text = ocrText || '';
  var lines = text.split(/\r?\n/).map(function (line) {
    return line.replace(/\s+/g, ' ').trim();
  }).filter(Boolean);

  var customerName = manualFields.customerName || pickByLabel_(text, [
    'customer',
    'bill to',
    'consignee',
    'ship to'
  ]) || lines[1] || '';

  var documentNumber = manualFields.documentNumber || pickRegex_(text, [
    /\b(?:invoice|bill|document)\s*(?:no|number|#)?[:\s]*([A-Z0-9\-\/]{4,})/i,
    /\b([A-Z]{2,6}-\d{3,}|\d{6,})\b/
  ]) || '';

  var deliveryAddress = manualFields.deliveryAddress || pickAddress_(text, lines) || '';

  return {
    customerName: customerName,
    documentNumber: documentNumber,
    deliveryAddress: deliveryAddress,
    notes: lines.length ? 'OCR extracted ' + lines.length + ' text lines' : 'OCR text empty'
  };
}

function buildSetupGuide_() {
  return {
    steps: [
      'Bind the Apps Script project to a Google Spreadsheet.',
      'Open the project once and run any function such as ensureSetup_ to create sheets and folders.',
      'Fill Drivers with driver email, LINE user id or group target, and role Driver.',
      'Fill Settings with LINE channel access token, admin/viewer email lists, and fallback notification targets.',
      'Deploy as Web App with execute as user accessing the app when role-by-email is required.',
      'Create a time-driven trigger for sendDailySummaryToLine to push the end-of-day report.'
    ],
    sheets: SCHEMA
  };
}

function computeSummary_() {
  var bills = listRows_(APP.sheets.bills);
  var assignments = listRows_(APP.sheets.assignments);
  return {
    totalBills: bills.length,
    assigned: countByField_(assignments, 'status', APP.statuses.assigned),
    delivered: countByField_(assignments, 'status', APP.statuses.delivered),
    inTransit: countByField_(assignments, 'status', APP.statuses.inTransit),
    pending: bills.filter(function (bill) {
      return bill.status !== APP.statuses.delivered;
    }).length
  };
}

function filterJobsForUser_(assignments, user) {
  if (user.role === 'Admin' || user.role === 'Viewer') return assignments;
  return assignments.filter(function (assignment) {
    return assignment.driverId === user.driverId;
  });
}

function getCurrentUserContext_() {
  var email = '';
  try {
    email = Session.getActiveUser().getEmail() || '';
  } catch (error) {}

  var settings = getSettingsMap_();
  var drivers = listRows_(APP.sheets.drivers);
  var driver = findByField_(drivers, 'email', email);
  var admins = splitCsv_(settings[APP.settings.adminEmails]);
  var viewers = splitCsv_(settings[APP.settings.viewerEmails]);
  var role = settings[APP.settings.defaultRole] || 'Viewer';
  var driverId = '';
  var name = email || 'Preview User';

  if (driver) {
    role = 'Driver';
    driverId = driver.driverId;
    name = driver.driverName || name;
  } else if (admins.indexOf(email) !== -1) {
    role = 'Admin';
  } else if (viewers.indexOf(email) !== -1) {
    role = 'Viewer';
  } else if (!email) {
    role = 'Admin';
  }

  return {
    email: email,
    name: name,
    role: role,
    driverId: driverId
  };
}

function seedSettings_() {
  var rows = listRows_(APP.sheets.settings);
  if (rows.length) return;

  var defaults = [
    [APP.settings.lineChannelAccessToken, '', 'LINE Messaging API channel access token'],
    [APP.settings.lineAssignTarget, '', 'Fallback LINE user or group id for new assignment notifications'],
    [APP.settings.lineSummaryTarget, '', 'LINE group id for the daily summary'],
    [APP.settings.adminEmails, '', 'Comma-separated admin emails'],
    [APP.settings.viewerEmails, '', 'Comma-separated viewer emails'],
    [APP.settings.defaultRole, 'Viewer', 'Fallback role when email is not mapped'],
    [APP.settings.mapLinkBase, 'https://www.google.com/maps/search/?api=1&query=', 'Base map link for addresses']
  ];

  getSheet_(APP.sheets.settings).getRange(2, 1, defaults.length, defaults[0].length).setValues(defaults);
}

function seedDrivers_() {
  var rows = listRows_(APP.sheets.drivers);
  if (rows.length) return;

  var sampleDrivers = [
    ['DRV-001', 'Somchai Driver', 'somchai@example.com', '0800000001', '', 'Driver', 'ACTIVE', 'Van', 'AB-1234'],
    ['DRV-002', 'Anong Driver', 'anong@example.com', '0800000002', '', 'Driver', 'ACTIVE', 'Truck', 'BC-2345']
  ];
  getSheet_(APP.sheets.drivers).getRange(2, 1, sampleDrivers.length, sampleDrivers[0].length).setValues(sampleDrivers);
}

function ensureDriveFolders_() {
  var props = PropertiesService.getScriptProperties();
  var rootId = props.getProperty('DELIVERY_ROOT_FOLDER_ID');
  var billsId = props.getProperty('DELIVERY_BILLS_FOLDER_ID');
  var proofsId = props.getProperty('DELIVERY_PROOFS_FOLDER_ID');

  var root = rootId ? DriveApp.getFolderById(rootId) : getOrCreateFolderByName_(APP.folders.root, DriveApp.getRootFolder());
  var bills = billsId ? DriveApp.getFolderById(billsId) : getOrCreateFolderByName_(APP.folders.bills, root);
  var proofs = proofsId ? DriveApp.getFolderById(proofsId) : getOrCreateFolderByName_(APP.folders.proofs, root);

  props.setProperties({
    DELIVERY_ROOT_FOLDER_ID: root.getId(),
    DELIVERY_BILLS_FOLDER_ID: bills.getId(),
    DELIVERY_PROOFS_FOLDER_ID: proofs.getId()
  });

  return {
    rootFolderId: root.getId(),
    billsFolderId: bills.getId(),
    proofsFolderId: proofs.getId()
  };
}

function getOrCreateFolderByName_(name, parent) {
  var folders = parent.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : parent.createFolder(name);
}

function ensureHeaders_(sheet, headers) {
  var range = sheet.getRange(1, 1, 1, headers.length);
  var existing = range.getValues()[0];
  var needsUpdate = headers.some(function (header, index) {
    return existing[index] !== header;
  });

  if (needsUpdate) {
    range.setValues([headers]);
    sheet.setFrozenRows(1);
  }
}

function listRows_(sheetName) {
  var sheet = getSheet_(sheetName);
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0];
  return values.slice(1).filter(function (row) {
    return row.join('') !== '';
  }).map(function (row) {
    var obj = {};
    headers.forEach(function (header, index) {
      obj[header] = row[index];
    });
    return obj;
  });
}

function appendRow_(sheetName, rowObject) {
  var headers = SCHEMA[sheetName];
  var row = headers.map(function (header) {
    return rowObject[header] !== undefined ? rowObject[header] : '';
  });
  getSheet_(sheetName).appendRow(row);
}

function updateRowByField_(sheetName, fieldName, matchValue, patch) {
  var sheet = getSheet_(sheetName);
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return false;
  var headers = values[0];
  var fieldIndex = headers.indexOf(fieldName);
  if (fieldIndex === -1) throw new Error('Field not found: ' + fieldName);

  for (var rowIndex = 1; rowIndex < values.length; rowIndex += 1) {
    if (String(values[rowIndex][fieldIndex]) === String(matchValue)) {
      headers.forEach(function (header, index) {
        if (patch[header] !== undefined) values[rowIndex][index] = patch[header];
      });
      sheet.getRange(rowIndex + 1, 1, 1, headers.length).setValues([values[rowIndex]]);
      return true;
    }
  }
  return false;
}

function getSettingsMap_() {
  var rows = listRows_(APP.sheets.settings);
  return rows.reduce(function (acc, row) {
    acc[row.key] = row.value;
    return acc;
  }, {});
}

function getSheet_(name) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Sheet not found: ' + name);
  return sheet;
}

function withErrorHandling_(eventName, fn) {
  try {
    return fn();
  } catch (error) {
    logEvent_('ERROR', eventName, {
      message: error.message,
      stack: error.stack
    });
    return buildErrorResponse_(error, eventName);
  }
}

function buildErrorResponse_(error, source) {
  return {
    success: false,
    error: error.message || String(error),
    source: source
  };
}

function logEvent_(level, eventName, details) {
  console.log(JSON.stringify({
    timestamp: nowIso_(),
    level: level,
    event: eventName,
    details: details || {}
  }));
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function validateRequired_(payload, requiredKeys) {
  requiredKeys.forEach(function (key) {
    if (payload[key] === undefined || payload[key] === null || payload[key] === '') {
      throw new Error('Missing required field: ' + key);
    }
  });
}

function assertRole_(role, allowedRoles) {
  if (allowedRoles.indexOf(role) === -1) {
    throw new Error('Access denied for role: ' + role);
  }
}

function findByField_(rows, field, value) {
  return rows.find(function (row) {
    return String(row[field]) === String(value);
  });
}

function mergeObjects_(base, extra) {
  var result = {};
  Object.keys(base || {}).forEach(function (key) { result[key] = base[key]; });
  Object.keys(extra || {}).forEach(function (key) { result[key] = extra[key]; });
  return result;
}

function countByField_(rows, field, expectedValue) {
  return rows.filter(function (row) {
    return String(row[field]) === String(expectedValue);
  }).length;
}

function normalizeValue_(value) {
  return String(value || '').toUpperCase().trim();
}

function splitCsv_(value) {
  return String(value || '')
    .split(',')
    .map(function (item) { return item.trim(); })
    .filter(Boolean);
}

function stripBase64Prefix_(value) {
  return String(value || '').replace(/^data:.*;base64,/, '');
}

function buildId_(prefix) {
  return prefix + '-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
}

function nowIso_() {
  return new Date().toISOString();
}

function pickByLabel_(text, labels) {
  var lowered = String(text || '').toLowerCase();
  for (var i = 0; i < labels.length; i += 1) {
    var label = labels[i].toLowerCase();
    var index = lowered.indexOf(label);
    if (index === -1) continue;
    var slice = text.slice(index, index + 180);
    var match = slice.match(/[:\-]\s*([^\n]+)/);
    if (match && match[1]) return match[1].trim();
  }
  return '';
}

function pickRegex_(text, regexList) {
  for (var i = 0; i < regexList.length; i += 1) {
    var match = String(text || '').match(regexList[i]);
    if (match && match[1]) return match[1].trim();
    if (match && match[0]) return match[0].trim();
  }
  return '';
}

function pickAddress_(text, lines) {
  var labeled = pickByLabel_(text, ['address', 'delivery address', 'ship to']);
  if (labeled) return labeled;

  var addressLine = lines.find(function (line) {
    return /(\d+.*(?:road|rd\.|street|st\.|soi|moo|district|province|bangkok))/i.test(line);
  });
  return addressLine || '';
}
