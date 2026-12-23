// Standalone Apps Script: private teacher review. Set these IDs and email in Script Properties.
// The original collection spreadsheet is always a read-only source in this project.
const CONFIG = {
  SUSPENDED_SEAT: 26,
  TIME_ZONE: 'Asia/Taipei',
  COLLECTION_GROUPS: {
    g1: { label: '1～10號', start: 1, end: 10 },
    g2: { label: '11～20號', start: 11, end: 20 },
    g3: { label: '21～33號', start: 21, end: 33 }
  }
};

function doGet() {
  return reviewHome_();
}

const REVIEW_SHEET = '作業檢核紀錄';
const REVIEW_HEADERS = ['作業識別碼', '檢核版本', '儲存時間', '原收件日期', '作業名稱', '收件範圍', '通過座號', '不通過座號', '檢核資料（JSON）'];

function reviewHome_() {
  try {
    requireReviewTeacher_();
  } catch (_) {
    return HtmlService.createHtmlOutput('此頁僅供獲授權的教師使用。');
  }
  return HtmlService.createHtmlOutputFromFile('Review').setTitle('作業檢核');
}

// Active (not effective) user identity is mandatory, even if deployment permissions change.
function requireReviewTeacher_() {
  const properties = PropertiesService.getScriptProperties();
  const teacher = String(properties.getProperty('REVIEW_TEACHER_EMAIL') || '').trim().toLowerCase();
  const active = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!teacher || !active || active !== teacher) throw new Error('此功能僅供獲授權的教師使用。');
  return properties;
}

function withReviewLock_(action) {
  const properties = requireReviewTeacher_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('系統忙碌，請稍後再試。');
  try {
    const sourceId = String(properties.getProperty('SOURCE_SPREADSHEET_ID') || '').trim();
    const reviewId = String(properties.getProperty('REVIEW_SPREADSHEET_ID') || '').trim();
    if (!sourceId || !reviewId || sourceId === reviewId) {
      throw new Error('來源與檢核試算表必須分別設定且不可相同。未讀寫任何試算表。');
    }
    let source, review;
    try {
      source = SpreadsheetApp.openById(sourceId);
      review = SpreadsheetApp.openById(reviewId);
      // Also verify the returned objects' canonical IDs, independent of configuration formatting.
      if (source.getId() === review.getId()) throw new Error('same file');
    } catch (_) {
      throw new Error('無法安全開啟兩份獨立試算表，請檢查設定與存取權。');
    }
    return action(source, review);
  } finally {
    lock.releaseLock();
  }
}

function listReviewAssignments() {
  return withReviewLock_(source => {
    const result = reviewAssignments_(source, new Date());
    return {
      assignments: result.assignments.map(({ key, originalDate, assignmentName, scopeLabel, completedAt }) =>
        ({ key, originalDate, assignmentName, scopeLabel, completedAt })),
      warnings: result.warnings
    };
  });
}

function getReviewAssignment(key) {
  return withReviewLock_((source, review) => {
    const assignment = selectReviewAssignment_(source, key);
    return reviewDetail_(review, assignment);
  });
}

function saveReviewAssignment(payload) {
  return withReviewLock_((source, review) => {
    if (!payload || typeof payload !== 'object' || typeof payload.revision !== 'string') {
      throw new Error('檢核資料格式不正確。');
    }
    const assignment = selectReviewAssignment_(source, payload.key);
    const current = reviewDetail_(review, assignment);
    if (payload.revision !== current.revision) throw new Error('此作業已由其他操作更新，請重新載入後核對。');
    const marks = validateReviewMarks_(payload.marks, assignment.eligible);
    if (JSON.stringify(marks) === JSON.stringify(current.marks)) return current;
    const revision = String(Number(current.revision) + 1);
    if (!Number.isSafeInteger(Number(revision))) throw new Error('檢核版本超出限制，未儲存。');
    // The source writer runs in another Apps Script project; its lock is independent.
    // Re-resolve immediately before append; never apply a review against a changed source block.
    const latest = selectReviewAssignment_(source, payload.key);
    if (JSON.stringify(latest) !== JSON.stringify(assignment)) {
      throw new Error('收件狀態已變更，請重新載入確認後再儲存。');
    }
    const sheet = getReviewSheet_(review, true);
    // One append-only snapshot: a failed or stale save never overwrites any earlier result.
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, REVIEW_HEADERS.length).setValues([[
      assignment.key, Number(revision), new Date(), assignment.originalDate, sheetText_(assignment.assignmentName),
      assignment.scopeLabel,
      marks.filter(mark => mark.status === 'pass').map(mark => mark.seat).join('、'),
      marks.filter(mark => mark.status === 'fail').map(mark => mark.seat).join('、'),
      JSON.stringify(marks)
    ]]);
    SpreadsheetApp.flush();
    return { key: assignment.key, eligible: assignment.eligible, marks, revision };
  });
}

function reviewAssignments_(spreadsheet, now, selectionKey) {
  const index = spreadsheet.getSheetByName('總覽');
  const result = { assignments: [], warnings: 0 };
  if (!index || index.getLastRow() < 5) return result;
  const count = index.getLastRow() - 4;
  const times = index.getRange(5, 1, count, 1).getValues();
  const titles = index.getRange(5, 2, count, 1).getDisplayValues();
  const links = index.getRange(5, 9, count, 1).getFormulas();
  const names = index.getRange(5, 8, count, 1).getDisplayValues();
  const receipts = index.getRange(5, 10, count, 1).getDisplayValues();
  const keys = new Map();
  const blocks = new Map();
  // Count repeated references across the whole index before trusting any candidate.
  for (let i = 0; i < count; i += 1) {
    const id = String(receipts[i][0]).trim();
    const match = String(links[i][0]).match(/^=HYPERLINK\("#gid=(\d+)&range=A([1-9]\d*)","查看"\)$/i);
    if (id) keys.set(id, (keys.get(id) || 0) + 1);
    if (match) {
      const ref = match[1] + ':' + match[2];
      blocks.set(ref, (blocks.get(ref) || 0) + 1);
    }
  }
  for (let i = 0; i < count; i += 1) {
    const time = times[i][0];
    if (!(time instanceof Date) || Number.isNaN(time.getTime())) continue;
    const originalDate = Utilities.formatDate(time, CONFIG.TIME_ZONE, 'yyyy-MM-dd');
    const age = getElapsedDays_(originalDate, now);
    if (age < 0 || age > 13) continue;
    const { assignmentName, collectionGroup } = parseIndexAssignmentLabel_(titles[i][0]);
    const scopeLabel = getCollectionGroupLabel_(collectionGroup);
    const id = String(receipts[i][0]).trim();
    const link = String(links[i][0]).match(/^=HYPERLINK\("#gid=(\d+)&range=A([1-9]\d*)","查看"\)$/i);
    if (!assignmentName || names[i][0] !== originalDate || !link || blocks.get(link[1] + ':' + link[2]) !== 1 ||
        (id && (!/^[0-9A-Za-z_-]{8,80}$/.test(id) || keys.get(id) !== 1))) {
      result.warnings += 1;
      continue;
    }
    const start = Number(link[2]);
    const key = id ? 'id:' + id : 'legacy:' + link[1] + ':' + start + ':' + time.getTime();
    if (selectionKey && key !== selectionKey) continue;
    const sheet = spreadsheet.getSheetByName(originalDate);
    if (!sheet || String(sheet.getSheetId()) !== link[1] || !Number.isSafeInteger(start) || start + 40 > sheet.getLastRow()) {
      result.warnings += 1;
      continue;
    }
    const eligible = verifyReviewBlock_(sheet, start, time, assignmentName, collectionGroup, scopeLabel, id);
    if (eligible === null) {
      result.warnings += 1;
      continue;
    }
    result.assignments.push({ key, originalDate, assignmentName, scopeLabel, completedAt: time.toISOString(), eligible });
  }
  result.assignments.sort((a, b) => b.completedAt.localeCompare(a.completedAt) || a.key.localeCompare(b.key));
  return result;
}

function verifyReviewBlock_(sheet, row, time, name, group, scope, id) {
  const title = sheet.getRange(row, 1, 2, 2).getDisplayValues();
  const completed = sheet.getRange(row + 4, 1, 1, 2).getValues()[0];
  const range = sheet.getRange(row + 6, 1, 1, 2).getDisplayValues()[0];
  const receipt = String(sheet.getRange(row, 11).getDisplayValue()).trim();
  if (title[0][0].trim() !== name || !/^(作業名稱|作业名称)$/.test(title[1][0].trim()) ||
      title[1][1].trim() !== name || !/^(完成時間|完成时间)$/.test(String(completed[0]).trim()) ||
      !(completed[1] instanceof Date) || completed[1].getTime() !== time.getTime() ||
      receipt !== id) return null;
  const exactScope = range[0].trim() === '收件範圍' && range[1].trim() === scope;
  // Earliest whole-class records have no receipt or scope cells; do not infer a segmented scope.
  const legacyWholeClass = !id && group === 'all' && !range[0].trim() && !range[1].trim();
  if (!exactScope && !legacyWholeClass) return null;
  // Read seat numbers and statuses separately; never read the student-name column.
  const seatValues = sheet.getRange(row + 7, 1, 34, 1).getValues();
  const statusValues = sheet.getRange(row + 7, 3, 34, 1).getDisplayValues();
  if (!/^座[號号]$/.test(String(seatValues[0][0]).trim()) || !/^(狀態|状态)$/.test(statusValues[0][0].trim())) return null;
  const scopeSeats = new Set(getTargetSeats_(group));
  const eligible = [];
  for (let seat = 1; seat <= 33; seat += 1) {
    if (Number(seatValues[seat][0]) !== seat) return null;
    const status = statusValues[seat][0].trim();
    if (scopeSeats.has(seat) && /^(已交|[當当]日[補补]交|第\s*[123]\s*日[補补]交)$/.test(status)) eligible.push(seat);
  }
  return eligible;
}

function selectReviewAssignment_(spreadsheet, key) {
  if (typeof key !== 'string' || !key || key.length > 100) throw new Error('作業識別碼不正確。');
  const assignment = reviewAssignments_(spreadsheet, new Date(), key).assignments.find(item => item.key === key);
  if (!assignment) throw new Error('找不到近兩週內可安全辨識的作業，請重新載入清單。');
  return assignment;
}

function getReviewSheet_(spreadsheet, create) {
  let sheet = spreadsheet.getSheetByName(REVIEW_SHEET);
  if (!sheet && create) {
    sheet = spreadsheet.insertSheet(REVIEW_SHEET);
    sheet.getRange(1, 1, 1, REVIEW_HEADERS.length).setValues([REVIEW_HEADERS]);
  }
  if (sheet && (sheet.getLastRow() < 1 ||
      JSON.stringify(sheet.getRange(1, 1, 1, REVIEW_HEADERS.length).getDisplayValues()[0]) !== JSON.stringify(REVIEW_HEADERS))) {
    throw new Error('檢核紀錄分頁格式不符，已停止操作以保護現有資料。');
  }
  return sheet;
}

function reviewDetail_(spreadsheet, assignment) {
  const { key, eligible } = assignment;
  const sheet = getReviewSheet_(spreadsheet, false);
  if (!sheet || sheet.getLastRow() < 2) return { key, eligible, marks: [], revision: '0' };
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  let latestRow = -1;
  let latestVersion = 0;
  const versions = new Set();
  try {
    rows.forEach((row, i) => {
      if (row[0] !== key) return;
      const version = Number(row[1]);
      if (!Number.isSafeInteger(version) || version < 1 || String(version) !== String(row[1]) || versions.has(version)) {
        throw new Error('invalid revision');
      }
      versions.add(version);
      if (version > latestVersion) { latestVersion = version; latestRow = i + 2; }
    });
    if (latestRow !== -1) {
      const marks = validateReviewMarks_(JSON.parse(sheet.getRange(latestRow, 9).getValue()), eligible);
      return { key, eligible, marks, revision: String(latestVersion) };
    }
  } catch (_) {
    throw new Error('現有檢核紀錄和繳交清單不符，請核對原始資料；未修改任何紀錄。');
  }
  return { key, eligible, marks: [], revision: '0' };
}

function validateReviewMarks_(marks, eligible) {
  if (!Array.isArray(marks) || marks.length > eligible.length) throw new Error('檢核座號格式不正確。');
  const allowed = new Set(eligible);
  const seen = new Set();
  return marks.map(mark => {
    if (!mark || !Number.isInteger(mark.seat) || !allowed.has(mark.seat) || seen.has(mark.seat) ||
        !['pass', 'fail'].includes(mark.status) || (mark.note !== undefined && typeof mark.note !== 'string') ||
        [...(mark.note || '')].length > 300) throw new Error('檢核有重複、未繳交的座號，或備註格式不正確；未儲存。');
    seen.add(mark.seat);
    return { seat: mark.seat, status: mark.status, note: mark.status === 'fail' ? (mark.note || '') : '' };
  }).sort((a, b) => a.seat - b.seat);
}

// Minimal V3 read-only format helpers; no collection or late submission APIs.
function parseIndexAssignmentLabel_(label) {
  const text = String(label || '').trim();
  for (const groupId of Object.keys(CONFIG.COLLECTION_GROUPS)) {
    const suffix = `｜${CONFIG.COLLECTION_GROUPS[groupId].label}`;
    if (text.endsWith(suffix)) return { assignmentName: text.slice(0, -suffix.length).trim(), collectionGroup: groupId };
  }
  return { assignmentName: text, collectionGroup: 'all' };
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

function getElapsedDays_(originalDate, receivedAt) {
  const original = new Date(`${originalDate}T00:00:00+08:00`);
  if (Number.isNaN(original.getTime())) throw new Error('原收件日期不正确');
  const todayText = Utilities.formatDate(receivedAt, CONFIG.TIME_ZONE, 'yyyy-MM-dd');
  const today = new Date(`${todayText}T00:00:00+08:00`);
  return Math.round((today.getTime() - original.getTime()) / 86400000);
}

function sheetText_(value) {
  const text = String(value == null ? '' : value).trim();
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}
