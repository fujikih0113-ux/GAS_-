var SHEET_SASH  = 'サッシ網戸';
var SHEET_MAINT = 'メンテナンス';
var SHEET_STAFF = '担当者マスタ';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('サッシ・網戸＆メンテナンス管理')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

// 担当者マスタ
function getStaffList() {
  var sheet = getSpreadsheet().getSheetByName(SHEET_STAFF);
  var last = sheet.getLastRow();
  if (last < 1) return [];
  return sheet.getRange(1, 1, last, 1).getValues().map(function(r){ return r[0]; }).filter(function(v){ return v !== ''; });
}

// 日付フォーマット
function formatDateVal(val) {
  if (!val || val === '') return '';
  try {
    var d = (val instanceof Date) ? val : new Date(val);
    if (isNaN(d.getTime())) return '';
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  } catch(e) { return ''; }
}

function parseDate(str) {
  if (!str) return '';
  var d = new Date(str);
  return isNaN(d.getTime()) ? '' : d;
}

// サッシ網戸 - 列順: 現場名/住所/担当者/サッシ金額/サッシ納入日/サッシ請求/網戸金額/網戸取付日/網戸請求/鍵持参日
function getSashData() {
  var sheet = getSpreadsheet().getSheetByName(SHEET_SASH);
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var rows = sheet.getRange(2, 1, last - 1, 10).getValues();
  return rows.map(function(row, i) {
    return {
      rowIndex:          i + 2,
      siteName:          row[0],
      address:           row[1],
      staff:             row[2],
      sashAmount:        row[3],
      sashDeliveryDate:  formatDateVal(row[4]),
      sashBilled:        row[5] === true,
      screenAmount:      row[6],
      screenInstallDate: formatDateVal(row[7]),
      screenBilled:      row[8] === true,
      keyDate:           formatDateVal(row[9])
    };
  });
}

function addSashData(data) {
  try {
    getSpreadsheet().getSheetByName(SHEET_SASH).appendRow([
      data.siteName   || '',
      data.address    || '',
      data.staff      || '',
      data.sashAmount   !== '' ? Number(data.sashAmount)   : '',
      parseDate(data.sashDeliveryDate),
      data.sashBilled === true,
      data.screenAmount !== '' ? Number(data.screenAmount) : '',
      parseDate(data.screenInstallDate),
      data.screenBilled === true,
      parseDate(data.keyDate)
    ]);
    return { success: true };
  } catch(e) { return { success: false, error: e.message }; }
}

function deleteSashRow(rowIndex) {
  try {
    getSpreadsheet().getSheetByName(SHEET_SASH).deleteRow(rowIndex);
    return { success: true };
  } catch(e) { return { success: false, error: e.message }; }
}

// col: サッシ請求=6, 網戸請求=9
function toggleSashCheckbox(rowIndex, col, value) {
  try {
    getSpreadsheet().getSheetByName(SHEET_SASH).getRange(rowIndex, col).setValue(value);
    return { success: true };
  } catch(e) { return { success: false, error: e.message }; }
}

// メンテナンス - 列順: 現場名/担当者/メンテ内容/メンテ金額/メンテ請求
function getMaintenanceData() {
  var sheet = getSpreadsheet().getSheetByName(SHEET_MAINT);
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var rows = sheet.getRange(2, 1, last - 1, 5).getValues();
  return rows.map(function(row, i) {
    return {
      rowIndex: i + 2,
      siteName: row[0],
      staff:    row[1],
      content:  row[2],
      amount:   row[3],
      billed:   row[4] === true
    };
  });
}

function addMaintenanceData(data) {
  try {
    getSpreadsheet().getSheetByName(SHEET_MAINT).appendRow([
      data.siteName || '',
      data.staff    || '',
      data.content  || '',
      data.amount !== '' ? Number(data.amount) : '',
      data.billed === true
    ]);
    return { success: true };
  } catch(e) { return { success: false, error: e.message }; }
}

function deleteMaintenanceRow(rowIndex) {
  try {
    getSpreadsheet().getSheetByName(SHEET_MAINT).deleteRow(rowIndex);
    return { success: true };
  } catch(e) { return { success: false, error: e.message }; }
}

// メンテ請求はシート列5
function toggleMaintenanceCheckbox(rowIndex, value) {
  try {
    getSpreadsheet().getSheetByName(SHEET_MAINT).getRange(rowIndex, 5).setValue(value);
    return { success: true };
  } catch(e) { return { success: false, error: e.message }; }
}

// サッシ網戸 行更新
function updateSashData(rowIndex, data) {
  try {
    getSpreadsheet().getSheetByName(SHEET_SASH).getRange(rowIndex, 1, 1, 10).setValues([[
      data.siteName   || '',
      data.address    || '',
      data.staff      || '',
      data.sashAmount   !== '' ? Number(data.sashAmount)   : '',
      parseDate(data.sashDeliveryDate),
      data.sashBilled === true,
      data.screenAmount !== '' ? Number(data.screenAmount) : '',
      parseDate(data.screenInstallDate),
      data.screenBilled === true,
      parseDate(data.keyDate)
    ]]);
    return { success: true };
  } catch(e) { return { success: false, error: e.message }; }
}

// メンテナンス 行更新
function updateMaintenanceData(rowIndex, data) {
  try {
    getSpreadsheet().getSheetByName(SHEET_MAINT).getRange(rowIndex, 1, 1, 5).setValues([[
      data.siteName || '',
      data.staff    || '',
      data.content  || '',
      data.amount !== '' ? Number(data.amount) : '',
      data.billed === true
    ]]);
    return { success: true };
  } catch(e) { return { success: false, error: e.message }; }
}
