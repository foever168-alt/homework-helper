const CONFIG = {
  PROTOCOL_VERSION: 3,
  SUSPENDED_SEAT: 26,
  TIME_ZONE: 'Asia/Taipei',
  MAX_LATE_DAYS: 3,
  RECENT_WINDOW_DAYS: 5,
  ACTIVE_TOTAL: 32,
  COLLECTION_GROUPS: {
    g1: { label: '1～10號', start: 1, end: 10 },
    g2: { label: '11～20號', start: 11, end: 20 },
    g3: { label: '21～33號', start: 21, end: 33 }
  }
};

// Run once from the editor of the script attached to the intended spreadsheet.
// A web app has no active spreadsheet, so it uses this stored ID thereafter.
function initializeForThisSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('請從正式收作業試算表的「擴充功能 → Apps Script」執行此函式');
  const properties = PropertiesService.getScriptProperties();
  const existingId = properties.getProperty('DATA_SPREADSHEET_ID');
  if (existingId && existingId !== spreadsheet.getId()) throw new Error('現有資料表 ID 不同，已停止設定，避免寫入錯誤表格');
  properties.setProperty('DATA_SPREADSHEET_ID', spreadsheet.getId());
  return '已連結正式試算表；請確認 2026-11-16 分頁的座號與姓名名單仍適用。';
}

function doGet(e) {
  const params = e && e.parameter ? e.parameter : {};
  if (params.action === 'health') {
    return jsonOutput_({ ok: true, protocolVersion: CONFIG.PROTOCOL_VERSION,
      spreadsheetConfigured: Boolean(PropertiesService.getScriptProperties().getProperty('DATA_SPREADSHEET_ID')) });
  }
  if (params.action === 'status' || params.action === 'recentAssignments' || params.action === 'receipt') {
    const callback = String(params.callback || 'callback');
    if (!/^[A-Za-z_$][0-9A-Za-z_$\.]{0,80}$/.test(callback)) {
      return jsonOutput_({ ok: false, error: 'callback 格式不正确' });
    }
    let value;
    if (params.action === 'receipt') {
      try {
        value = getReceipt_(JSON.parse(params.record || '{}'));
      } catch (error) {
        value = { ok: false, error: String(error && error.message || error) };
      }
    } else if (params.action === 'recentAssignments') {
      try {
        value = { ok: true, assignments: getRecentAssignments_() };
      } catch (error) {
        value = { ok: false, error: String(error && error.message || error) };
      }
    } else {
      const id = String(params.id || '');
      const cached = id ? CacheService.getScriptCache().get(`sync:${id}`) : null;
      value = cached ? JSON.parse(cached) : { pending: true };
    }
    return ContentService.createTextOutput(`${callback}(${JSON.stringify(value)});`)
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return jsonOutput_({ ok: true, service: '作業收件小幫手', time: new Date().toISOString() });
}

function getRecentAssignments_() {
  const properties = PropertiesService.getScriptProperties();
  const spreadsheetId = properties.getProperty('DATA_SPREADSHEET_ID');
  if (!spreadsheetId) return [];
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  const indexSheet = spreadsheet.getSheetByName('總覽');
  if (!indexSheet || indexSheet.getLastRow() < 5) return [];
  const rowCount = indexSheet.getLastRow() - 4;
  const values = indexSheet.getRange(5, 1, rowCount, 2).getValues();
  const displayValues = indexSheet.getRange(5, 1, rowCount, 2).getDisplayValues();
  const now = new Date();
  const unique = new Map();
  for (let i = values.length - 1; i >= 0; i -= 1) {
    const completedAt = values[i][0] instanceof Date ? values[i][0] : new Date(values[i][0]);
    if (Number.isNaN(completedAt.getTime())) continue;
    const originalDate = Utilities.formatDate(completedAt, CONFIG.TIME_ZONE, 'yyyy-MM-dd');
    let lateDays;
    try { lateDays = getElapsedDays_(originalDate, now); } catch (error) { continue; }
    // Today and the previous four calendar days appear in the dropdown.
    if (lateDays < 0 || lateDays >= CONFIG.RECENT_WINDOW_DAYS) continue;
    const parsed = parseIndexAssignmentLabel_(String(displayValues[i][1] || '').trim());
    if (!parsed.assignmentName) continue;
    const key = `${originalDate}|${parsed.assignmentName}|${parsed.collectionGroup}`;
    if (!unique.has(key)) unique.set(key, {
      originalDate,
      assignmentName: parsed.assignmentName,
      collectionGroup: parsed.collectionGroup
    });
  }
  return [...unique.values()].sort((a, b) => b.originalDate.localeCompare(a.originalDate));
}

function parseIndexAssignmentLabel_(label) {
  const text = String(label || '').trim();
  for (const groupId of Object.keys(CONFIG.COLLECTION_GROUPS)) {
    const suffix = `｜${CONFIG.COLLECTION_GROUPS[groupId].label}`;
    if (text.endsWith(suffix)) return { assignmentName: text.slice(0, -suffix.length).trim(), collectionGroup: groupId };
  }
  return { assignmentName: text, collectionGroup: 'all' };
}

function doPost(e) {
  let requestId = '';
  try {
    if (!e || !e.parameter) throw new Error('缺少请求参数');
    const payload = JSON.parse(e.parameter.payload || '{}');
    requestId = String(payload.id || '');
    validatePayload_(payload);
    const result = payload.type === 'late' ? saveLateSubmission_(payload) : saveAssignment_(payload);
    const response = {
      ok: true,
      type: payload.type || 'initial',
      spreadsheetId: result.id,
      spreadsheetUrl: result.url,
      detailSheetName: result.detailSheetName,
      message: result.message || '登记完成'
    };
    cacheResponse_(requestId, response);
    return jsonOutput_(response);
  } catch (error) {
    console.error(error);
    const response = { ok: false, error: String(error && error.message || error) };
    cacheResponse_(requestId, response);
    return jsonOutput_(response);
  }
}

function cacheResponse_(requestId, response) {
  if (/^[0-9A-Za-z_-]{8,80}$/.test(requestId)) {
    CacheService.getScriptCache().put(`sync:${requestId}`, JSON.stringify(response), 300);
  }
}

function saveAssignment_(data) {
  const properties = PropertiesService.getScriptProperties();
  const completedAt = new Date(data.completedAt);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('系统正在保存另一笔登记，请稍后再试');
  try {
    const spreadsheet = getOrCreateDataSpreadsheet_(properties);
    const roster = loadRoster_(properties, spreadsheet);
    const indexSheet = ensureIndexSheet_(spreadsheet);
    // A receipt in the same index row makes a repeated request safe after a lost response.
    const receipt = getReceiptFromIndex_(indexSheet, data);
    if (receipt.saved) return { id: spreadsheet.getId(), url: spreadsheet.getUrl(), detailSheetName: receipt.detailSheetName, message: '此筆登記已在雲端' };
    if (receipt.uncertain) throw new Error('找到相似紀錄，請先人工核對，未自動重複寫入');
    const dailySheet = getOrCreateDailySheet_(spreadsheet, completedAt);
    if (dailySheet.getRange(1, 11, Math.max(1, dailySheet.getLastRow()), 1).getDisplayValues().some(row => row[0] === data.id)) {
      throw new Error('此筆已寫入日期分頁但總覽缺少索引，請先人工核對；未重複寫入');
    }
    const blockStartRow = writeDailyBlock_(dailySheet, data, roster, completedAt);
    appendIndexRow_(indexSheet, dailySheet, blockStartRow, data, completedAt);
    SpreadsheetApp.flush();
    return { id: spreadsheet.getId(), url: spreadsheet.getUrl(), detailSheetName: dailySheet.getName() };
  } finally {
    lock.releaseLock();
  }
}

function saveLateSubmission_(data) {
  const properties = PropertiesService.getScriptProperties();
  const receivedAt = new Date(data.completedAt);
  const lateDays = getLateDays_(data.originalDate, receivedAt);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('系统正在保存另一笔登记，请稍后再试');
  try {
    const spreadsheet = getOrCreateDataSpreadsheet_(properties);
    const indexSheet = ensureIndexSheet_(spreadsheet);
    const dailySheet = spreadsheet.getSheetByName(data.originalDate);
    if (!dailySheet) throw new Error(`找不到 ${data.originalDate} 的原始收件分页`);
    if (dailySheet.getRange(1, 11, Math.max(1, dailySheet.getLastRow()), 1).getDisplayValues().some(row => row[0] === data.id)) {
      return { id: spreadsheet.getId(), url: spreadsheet.getUrl(), detailSheetName: dailySheet.getName(), message: '此筆補交已在雲端' };
    }
    const startRow = findAssignmentBlock_(dailySheet, data.assignmentName, data.collectionGroup || 'all');
    if (!startRow) throw new Error('在原收件日找不到这个作业名称');

    const tableHeaderRow = startRow + 7;
    dailySheet.getRange(tableHeaderRow, 1, 1, 5)
      .setValues([['座号', '姓名', '状态', '补交时间', '收作业人']])
      .setFontWeight('bold').setBackground('#B8DCEF');
    dailySheet.getRange(tableHeaderRow, 7, 1, 4)
      .setValues([['补交座号', '补交日数', '补交时间', '收作业人']])
      .setFontWeight('bold').setBackground('#F8DF93');

    const seats = data.lateSeats.slice().sort((a, b) => a - b);
    // Validate the whole batch before changing the first student's status.
    seats.forEach(seat => {
      const seatRow = startRow + 8 + seat - 1;
      if (Number(dailySheet.getRange(seatRow, 1).getValue()) !== seat ||
          String(dailySheet.getRange(seatRow, 3).getDisplayValue()).trim() !== '缺交') {
        throw new Error(`${seat} 號目前無法補登，整批未寫入`);
      }
    });
    seats.forEach(seat => {
      const seatRow = startRow + 8 + seat - 1;
      if (Number(dailySheet.getRange(seatRow, 1).getValue()) !== seat) {
        throw new Error(`找不到 ${seat} 号的原始登记列`);
      }
      const currentStatus = String(dailySheet.getRange(seatRow, 3).getDisplayValue()).trim();
      if (currentStatus !== '缺交') throw new Error(`${seat} 号目前不是缺交状态，无法重复补登`);
      dailySheet.getRange(seatRow, 3, 1, 3).setValues([[
        lateDayLabel_(lateDays) + '補交',
        receivedAt,
        sheetText_(getCollector_(data))
      ]]);
      dailySheet.getRange(seatRow, 4).setNumberFormat('yyyy/mm/dd hh:mm');

      const logStart = startRow + 8;
      const logValues = dailySheet.getRange(logStart, 7, 33, 1).getDisplayValues();
      let logOffset = logValues.findIndex(row => !row[0]);
      if (logOffset < 0) logOffset = 32;
      dailySheet.getRange(logStart + logOffset, 7, 1, 4).setValues([[
        seat,
        lateDayLabel_(lateDays),
        receivedAt,
        sheetText_(getCollector_(data))
      ]]);
      dailySheet.getRange(logStart + logOffset, 9).setNumberFormat('yyyy/mm/dd hh:mm');
    });

    const summary = refreshAssignmentSummary_(dailySheet, startRow);
    refreshIndexRow_(indexSheet, dailySheet, startRow, getIndexAssignmentLabel_(data), summary);
    ensureLateConditionalFormatting_(dailySheet, startRow);
    SpreadsheetApp.flush();
    // Only the completed batch receives a durable receipt. A partial failure stays uncertain.
    const receiptRow = startRow + 8 + seats[seats.length - 1] - 1;
    dailySheet.getRange(receiptRow, 11).setValue(data.id);
    SpreadsheetApp.flush();
    return {
      id: spreadsheet.getId(),
      url: spreadsheet.getUrl(),
      detailSheetName: dailySheet.getName(),
      message: `${seats.join('、')}號已登記為${lateDayLabel_(lateDays)}補交`
    };
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateDataSpreadsheet_(properties) {
  const existingId = properties.getProperty('DATA_SPREADSHEET_ID');
  if (!existingId) throw new Error('尚未設定 DATA_SPREADSHEET_ID；為避免寫入另一份表格，已停止收件');
  return SpreadsheetApp.openById(existingId);
}

function ensureIndexSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName('總覽');
  if (!sheet) {
    const sheets = spreadsheet.getSheets();
    sheet = sheets.length === 1 && sheets[0].getLastRow() === 0 ? sheets[0] : spreadsheet.insertSheet();
    sheet.setName('總覽');
  }
  const isExistingOverview = sheet.getRange('A1').getValue() === '收作業小老師收作業';
  if (!isExistingOverview) {
    if (sheet.getLastRow() || sheet.getLastColumn()) throw new Error('總覽標題異常，為避免清除舊資料，已停止收件');
    sheet.getRange('A1:I1').merge().setValue('收作業小老師收作業').setFontSize(20).setFontWeight('bold').setHorizontalAlignment('center').setBackground('#F7BFD5');
    sheet.setFrozenRows(4);
  } else if (String(sheet.getRange('F4').getDisplayValue()).trim() !== '已經補交') {
    sheet.insertColumnBefore(6);
  }
  sheet.setColumnWidths(1, 1, 145); sheet.setColumnWidths(2, 1, 220); sheet.setColumnWidths(3, 1, 160);
  sheet.setColumnWidths(4, 2, 90); sheet.setColumnWidths(6, 1, 150); sheet.setColumnWidths(7, 1, 240); sheet.setColumnWidths(8, 2, 135);
  sheet.getRange('A2:I2').merge().setValue('補交完成的學生會統一列在「已經補交」，不區分第幾日；缺交欄只保留目前尚未繳交者。').setHorizontalAlignment('center').setBackground('#FFF0F5');
  sheet.getRange('A4:I4').setValues([['完成时间', '作业名称', '收作业人', '已交人数', '缺交人数', '已經補交', '缺交／不用收座号', '明细分页', '查看']]).setFontWeight('bold').setBackground('#B8DCEF');
  return sheet;
}

function getOrCreateDailySheet_(spreadsheet, completedAt) {
  const sheetName = Utilities.formatDate(completedAt, CONFIG.TIME_ZONE, 'yyyy-MM-dd');
  let sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
    sheet.setTabColor('#F7BFD5');
    sheet.setColumnWidth(1, 80); sheet.setColumnWidth(2, 160); sheet.setColumnWidth(3, 110);
    sheet.setColumnWidth(4, 145); sheet.setColumnWidth(5, 145); sheet.setColumnWidth(6, 24);
    sheet.setColumnWidth(7, 90); sheet.setColumnWidth(8, 95); sheet.setColumnWidth(9, 145); sheet.setColumnWidth(10, 145);
  }
  return sheet;
}

function writeDailyBlock_(sheet, data, roster, completedAt) {
  const submitted = new Set((data.submitted || []).map(Number));
  const exempt = new Set((data.exempt || []).map(Number));
  const targetSeats = new Set(getTargetSeats_(data.collectionGroup || 'all'));
  const scopeLabel = getCollectionGroupLabel_(data.collectionGroup || 'all');
  const rows = [];
  for (let seat = 1; seat <= 33; seat += 1) {
    rows.push([
      seat,
      roster.get(seat) || '',
      getCollectionStatus_(seat, targetSeats, submitted, exempt),
      '',
      ''
    ]);
  }
  const startRow = sheet.getLastRow() ? sheet.getLastRow() + 3 : 1;
  sheet.getRange(startRow, 11).setValue(data.id);
  sheet.getRange(startRow, 1, 1, 6).merge().setValue(sheetText_(data.assignmentName)).setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center').setBackground('#F7BFD5');
  sheet.getRange(startRow + 1, 1, 5, 2).setValues([
    ['作业名称', sheetText_(data.assignmentName)],
    ['收作业人', sheetText_(getCollector_(data))],
    ['开始时间', new Date(data.startedAt)],
    ['完成时间', completedAt],
    ['缺交／不用收座号', formatSeatSummary_(data.missing || [], data.exempt || [], data.type === 'segmented')]
  ]);
  sheet.getRange(startRow + 6, 1, 1, 2).setValues([['收件範圍', scopeLabel]]);
  sheet.getRange(startRow + 3, 2, 2, 1).setNumberFormat('yyyy/mm/dd hh:mm');
  sheet.getRange(startRow + 7, 1, 1, 5).setValues([['座号', '姓名', '状态', '补交时间', '收作业人']]).setFontWeight('bold').setBackground('#B8DCEF');
  sheet.getRange(startRow + 7, 7, 1, 4).setValues([['补交座号', '补交日数', '补交时间', '收作业人']]).setFontWeight('bold').setBackground('#F8DF93');
  sheet.getRange(startRow + 8, 1, rows.length, 5).setValues(rows);
  sheet.getRange(startRow + 1, 1, 5, 1).setFontWeight('bold').setBackground('#FFF0F5');
  sheet.getRange(startRow + 6, 1).setFontWeight('bold').setBackground('#FFF0F5');
  sheet.getRange(startRow + 8, 1, rows.length, 1).setHorizontalAlignment('center');
  sheet.getRange(startRow + 8, 3, rows.length, 1).setHorizontalAlignment('center');
  const statusRange = sheet.getRange(startRow + 8, 3, rows.length, 1);
  const existingRules = sheet.getConditionalFormatRules();
  sheet.setConditionalFormatRules(existingRules.concat([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('已交').setBackground('#BFE5D1').setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('缺交').setBackground('#F7BFD5').setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('本輪不收').setBackground('#E8E5EE').setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('本次不用收').setBackground('#B8DCEF').setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('休学').setBackground('#DDD9DF').setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextContains('补交').setBackground('#F8DF93').setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextContains('補交').setBackground('#F8DF93').setRanges([statusRange]).build()
  ]));
  sheet.getRange(startRow, 1, 41, 10).setVerticalAlignment('middle');
  return startRow;
}

function appendIndexRow_(indexSheet, dailySheet, blockStartRow, data, completedAt) {
  const row = Math.max(indexSheet.getLastRow() + 1, 5);
  indexSheet.getRange(row, 1, 1, 10).setValues([[
    completedAt,
    sheetText_(getIndexAssignmentLabel_(data)),
    sheetText_(getCollector_(data)),
    data.submitted.length,
    data.missing.length,
    '無',
    formatSeatSummary_(data.missing, data.exempt || [], data.type === 'segmented'),
    dailySheet.getName(),
    '',
    data.id
  ]]);
  indexSheet.getRange(row, 1).setNumberFormat('yyyy/mm/dd hh:mm');
  indexSheet.getRange(row, 9).setFormula(`=HYPERLINK("#gid=${dailySheet.getSheetId()}&range=A${blockStartRow}","查看")`);
}

function getReceipt_(data) {
  if (!/^[0-9A-Za-z_-]{8,80}$/.test(String(data.id || ''))) return { ok: false, error: '紀錄編號格式不正確' };
  const spreadsheetId = PropertiesService.getScriptProperties().getProperty('DATA_SPREADSHEET_ID');
  if (!spreadsheetId) return { ok: true, saved: false };
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  if (data.type === 'late') {
    const sheet = spreadsheet.getSheetByName(String(data.originalDate || ''));
    if (!sheet) return { ok: true, saved: false, uncertain: true, error: '原收件日尚未建立，請核對補交資料' };
    const ids = sheet.getRange(1, 11, Math.max(sheet.getLastRow(), 1), 1).getDisplayValues();
    if (ids.some(row => row[0] === data.id)) return { ok: true, saved: true, detailSheetName: sheet.getName() };
    // Old late-submission records have no receipt; a replay could change a student's status twice.
    const block = findAssignmentBlock_(sheet, String(data.assignmentName || ''), data.collectionGroup || 'all');
    if (block && Array.isArray(data.lateSeats) && data.lateSeats.some(seat =>
      String(sheet.getRange(block + 8 + seat - 1, 3).getDisplayValue()).includes('補交') ||
      String(sheet.getRange(block + 8 + seat - 1, 3).getDisplayValue()).includes('补交'))) {
      return { ok: true, saved: false, uncertain: true, error: '已有補交資料，請人工核對' };
    }
    return { ok: true, saved: false };
  }
  const indexSheet = spreadsheet.getSheetByName('總覽');
  const receipt = indexSheet ? getReceiptFromIndex_(indexSheet, data) : { saved: false };
  if (receipt.saved || receipt.uncertain) return { ok: true, ...receipt };
  const sheet = spreadsheet.getSheetByName(Utilities.formatDate(new Date(data.completedAt), CONFIG.TIME_ZONE, 'yyyy-MM-dd'));
  if (sheet && sheet.getRange(1, 11, Math.max(1, sheet.getLastRow()), 1).getDisplayValues().some(row => row[0] === data.id)) {
    return { ok: true, saved: false, uncertain: true, error: '日期分頁已有此筆，但總覽索引缺失，請人工核對' };
  }
  return { ok: true, saved: false };
}

function getReceiptFromIndex_(sheet, data) {
  if (sheet.getLastRow() < 5) return { saved: false };
  const rows = sheet.getRange(5, 1, sheet.getLastRow() - 4, 10).getValues();
  const exact = rows.find(row => String(row[9]) === String(data.id));
  if (exact) return { saved: true, detailSheetName: String(exact[7]) };
  // Older entries have no ID. A manual screenshot import can match the summary
  // while omitting or changing individual seats, so never issue a receipt for it.
  const completed = new Date(data.completedAt);
  const minute = Number.isNaN(completed.getTime()) ? '' : Utilities.formatDate(completed, CONFIG.TIME_ZONE, 'yyyy/MM/dd HH:mm');
  const expectedName = getIndexAssignmentLabel_(data);
  const expectedCollector = getCollector_(data).replace(/^[=+\-@]/, "'$&");
  const candidates = rows.filter(row => !row[9] && row[0] instanceof Date &&
    Utilities.formatDate(row[0], CONFIG.TIME_ZONE, 'yyyy/MM/dd HH:mm') === minute &&
    String(row[1]).trim() === expectedName && String(row[2]).trim() === expectedCollector);
  if (candidates.length) return { saved: false, uncertain: true, error: '找到同時間的舊紀錄；請逐號核對手動匯入資料' };
  return { saved: false };
}

function findAssignmentBlock_(sheet, assignmentName, collectionGroup) {
  const values = sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), 2).getDisplayValues();
  const expectedScope = getCollectionGroupLabel_(collectionGroup || 'all');
  let matchedRow = 0;
  for (let i = 0; i < values.length - 1; i += 1) {
    if (String(values[i][0]).trim() === assignmentName && String(values[i + 1][0]).trim() === '作业名称' && String(values[i + 1][1]).trim() === assignmentName) {
      const scopeLabel = String(values[i + 6] && values[i + 6][1] || '').trim() || '全班';
      if (scopeLabel === expectedScope) {
        if (matchedRow) throw new Error('同一天、同一範圍有多筆同名作業，請老師人工核對；未自動補登');
        matchedRow = i + 1;
      }
    }
  }
  return matchedRow;
}

function refreshAssignmentSummary_(sheet, startRow) {
  const statuses = sheet.getRange(startRow + 8, 3, 33, 1).getDisplayValues().map(row => String(row[0]).trim());
  const missing = [];
  const exempt = [];
  const late = [];
  let submittedCount = 0;
  statuses.forEach((status, index) => {
    const seat = index + 1;
    if (seat === CONFIG.SUSPENDED_SEAT || status === '本輪不收') return;
    if (status === '缺交') missing.push(seat);
    else if (status === '本次不用收') exempt.push(seat);
    else if (status === '已交') submittedCount += 1;
    else if (/[\u88dc补]交/.test(status)) { submittedCount += 1; late.push(seat); }
  });
  const scopeLabel = String(sheet.getRange(startRow + 6, 2).getDisplayValue()).trim() || '全班';
  sheet.getRange(startRow + 5, 2).setValue(formatSeatSummary_(missing, exempt, scopeLabel !== '全班'));
  return { submittedCount, missing, exempt, late, isSegmented: scopeLabel !== '全班' };
}

function refreshIndexRow_(indexSheet, dailySheet, startRow, assignmentName, summary) {
  const lastRow = indexSheet.getLastRow();
  if (lastRow < 5) return;
  const values = indexSheet.getRange(5, 1, lastRow - 4, 9).getDisplayValues();
  const formulas = indexSheet.getRange(5, 9, lastRow - 4, 1).getFormulas();
  for (let i = 0; i < values.length; i += 1) {
    const sameAssignment = String(values[i][1]).trim() === assignmentName;
    const sameSheet = String(values[i][7]).trim() === dailySheet.getName();
    const sameBlock = String(formulas[i][0]).includes(`range=A${startRow}`);
    if (sameAssignment && sameSheet && sameBlock) {
      indexSheet.getRange(i + 5, 4, 1, 4).setValues([[
        summary.submittedCount,
        summary.missing.length,
        formatLateSeats_(summary.late || []),
        formatSeatSummary_(summary.missing, summary.exempt || [], Boolean(summary.isSegmented))
      ]]);
      return;
    }
  }
}

function ensureLateConditionalFormatting_(sheet, startRow) {
  const range = sheet.getRange(startRow + 8, 3, 33, 1);
  const rules = sheet.getConditionalFormatRules();
  const missingRules = ['补交', '補交'].filter(text => !rules.some(rule => {
    const condition = rule.getBooleanCondition();
    return condition && condition.getCriteriaType() === SpreadsheetApp.BooleanCriteria.TEXT_CONTAINS &&
      String(condition.getCriteriaValues()[0]) === text &&
      rule.getRanges().some(existing => existing.getA1Notation() === range.getA1Notation());
  }));
  if (missingRules.length) sheet.setConditionalFormatRules(rules.concat(missingRules.map(text =>
    SpreadsheetApp.newConditionalFormatRule().whenTextContains(text).setBackground('#F8DF93').setRanges([range]).build()
  )));
}

function loadRoster_(properties, dataSpreadsheet) {
  const spreadsheetId = properties.getProperty('ROSTER_SPREADSHEET_ID');
  const sheetName = properties.getProperty('ROSTER_SHEET_NAME') || (spreadsheetId ? '原班名單' : '2026-11-16');
  const source = (spreadsheetId ? SpreadsheetApp.openById(spreadsheetId) : dataSpreadsheet).getSheetByName(sheetName);
  if (!source) throw new Error(`找不到名單工作表：${sheetName}`);
  // A dated page has a seven-row header; its first block contains seats 1–33.
  const startRow = spreadsheetId ? 2 : 9;
  if (source.getLastRow() < startRow + 32) throw new Error('名單資料不足 33 筆，請檢查來源分頁');
  const values = source.getRange(startRow, 1, spreadsheetId ? source.getLastRow() - 1 : 33, 2).getDisplayValues();
  const roster = new Map();
  values.forEach(row => {
    const seat = Number(row[0]);
    const name = String(row[1] || '').trim();
    if (Number.isInteger(seat) && seat >= 1 && seat <= 33 && name) roster.set(seat, name);
  });
  if (roster.size < 32) throw new Error('學生名單不足 32 人，請檢查座號與姓名欄');
  return roster;
}

function validatePayload_(data) {
  if (!data || typeof data !== 'object') throw new Error('缺少登记资料');
  if (!/^[0-9A-Za-z_-]{8,80}$/.test(String(data.id || ''))) throw new Error('记录编号格式不正确');
  const assignmentName = String(data.assignmentName || '').trim();
  if (!assignmentName) throw new Error('缺少作业名称');
  if ([...assignmentName].length > 12) throw new Error('作业名称最多 12 个字');
  const collector = getCollector_(data);
  if (!collector || [...collector].length > 20) throw new Error('收作业人必须为 1 至 20 个字');
  if (typeof data.completedAt !== 'string' || Number.isNaN(Date.parse(data.completedAt))) throw new Error('完成时间格式不正确');
  if (!['initial', 'segmented', 'late'].includes(String(data.type || 'initial'))) throw new Error('登记类型不正确');

  if (data.type === 'late') {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(data.originalDate || ''))) throw new Error('原收件日期格式不正确');
    getLateDays_(data.originalDate, new Date(data.completedAt));
    if (!Array.isArray(data.lateSeats) || !data.lateSeats.length) throw new Error('请至少选择一个补交座号');
    validateActiveSeats_(data.lateSeats);
    if (new Set(data.lateSeats).size !== data.lateSeats.length) throw new Error('补交座号不可重复');
    const lateTargetSeats = new Set(getTargetSeats_(data.collectionGroup || 'all'));
    if (data.lateSeats.some(seat => !lateTargetSeats.has(seat))) throw new Error('补交座号超出所选的原收件范围');
    return;
  }

  if (!Array.isArray(data.submitted) || !Array.isArray(data.missing) || (data.exempt != null && !Array.isArray(data.exempt))) throw new Error('座号资料格式不正确');
  const exemptValues = data.exempt || [];
  validateActiveSeats_(data.submitted);
  validateActiveSeats_(data.missing);
  validateActiveSeats_(exemptValues);
  const submitted = new Set(data.submitted);
  const missing = new Set(data.missing);
  const exempt = new Set(exemptValues);
  if (submitted.size !== data.submitted.length || missing.size !== data.missing.length || exempt.size !== exemptValues.length) throw new Error('座号资料不可重复');
  if ([...submitted].some(seat => missing.has(seat) || exempt.has(seat)) || [...missing].some(seat => exempt.has(seat))) throw new Error('已交、缺交与本次不用收座号不可重叠');
  const collectionGroup = data.type === 'segmented' ? String(data.collectionGroup || '') : 'all';
  if (data.type === 'segmented' && !CONFIG.COLLECTION_GROUPS[collectionGroup]) throw new Error('分段收件范围不正确');
  const targetSeats = getTargetSeats_(collectionGroup);
  const targetSet = new Set(targetSeats);
  if (data.type === 'segmented' && exempt.size) throw new Error('分段轮收不使用本次不用收标记');
  if ([...submitted, ...missing, ...exempt].some(seat => !targetSet.has(seat))) throw new Error('座号资料超出本轮收件范围');
  if (submitted.size + missing.size + exempt.size !== targetSeats.length || targetSeats.some(seat => !submitted.has(seat) && !missing.has(seat) && !exempt.has(seat))) {
    throw new Error(data.type === 'segmented' ? '已交与缺交座号必须完整涵盖本轮收件范围' : '已交、缺交与本次不用收座号必须完整涵盖 32 位在籍学生');
  }
  if (typeof data.startedAt !== 'string' || Number.isNaN(Date.parse(data.startedAt))) throw new Error('开始时间格式不正确');
}

function validateActiveSeats_(seats) {
  const valid = seat => Number.isInteger(seat) && seat >= 1 && seat <= 33 && seat !== CONFIG.SUSPENDED_SEAT;
  if (!seats.every(valid)) throw new Error('座号资料包含无效座号');
}

function getCollectionGroupLabel_(collectionGroup) {
  if (!collectionGroup || collectionGroup === 'all') return '全班';
  const group = CONFIG.COLLECTION_GROUPS[collectionGroup];
  if (!group) throw new Error('收件范围不正确');
  return group.label;
}

function getTargetSeats_(collectionGroup) {
  const group = collectionGroup && collectionGroup !== 'all' ? CONFIG.COLLECTION_GROUPS[collectionGroup] : null;
  if (collectionGroup && collectionGroup !== 'all' && !group) throw new Error('收件范围不正确');
  const seats = [];
  for (let seat = 1; seat <= 33; seat += 1) {
    if (seat === CONFIG.SUSPENDED_SEAT) continue;
    if (!group || (seat >= group.start && seat <= group.end)) seats.push(seat);
  }
  return seats;
}

function getCollectionStatus_(seat, targetSeats, submittedSeats, exemptSeats) {
  if (seat === CONFIG.SUSPENDED_SEAT) return '休学';
  if (!targetSeats.has(seat)) return '本輪不收';
  if (exemptSeats && exemptSeats.has(seat)) return '本次不用收';
  return submittedSeats.has(seat) ? '已交' : '缺交';
}

function formatSeatSummary_(missingSeats, exemptSeats, isSegmented) {
  const parts = [];
  if (missingSeats.length) parts.push(`缺交：${missingSeats.join('、')}号`);
  else parts.push(isSegmented ? '本輪無缺交' : '全班無缺交');
  if (exemptSeats.length) parts.push(`本次不用收：${exemptSeats.join('、')}号`);
  return parts.join('；');
}

function formatLateSeats_(lateSeats) {
  return lateSeats.length ? `${lateSeats.join('、')}號` : '無';
}

function getIndexAssignmentLabel_(data) {
  const scopeLabel = getCollectionGroupLabel_(data.collectionGroup || 'all');
  return scopeLabel === '全班' ? String(data.assignmentName || '').trim() : `${String(data.assignmentName || '').trim()}｜${scopeLabel}`;
}

function getElapsedDays_(originalDate, receivedAt) {
  const original = new Date(`${originalDate}T00:00:00+08:00`);
  if (Number.isNaN(original.getTime())) throw new Error('原收件日期不正确');
  const todayText = Utilities.formatDate(receivedAt, CONFIG.TIME_ZONE, 'yyyy-MM-dd');
  const today = new Date(`${todayText}T00:00:00+08:00`);
  return Math.round((today.getTime() - original.getTime()) / 86400000);
}

function getLateDays_(originalDate, receivedAt) {
  const days = getElapsedDays_(originalDate, receivedAt);
  if (days < 0 || days > CONFIG.MAX_LATE_DAYS) throw new Error('補交只接受原收件當日及其後第 1 至第 3 日');
  return days;
}

function lateDayLabel_(days) {
  return days === 0 ? '當日' : `第${days}日`;
}

function sheetText_(value) {
  const text = String(value == null ? '' : value).trim();
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}

function getCollector_(data) {
  return String(data.collector || data.collectorSeat || '').trim();
}

function jsonOutput_(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}
