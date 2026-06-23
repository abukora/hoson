/**
 * Shared utilities: spreadsheet setup, cache, settings, security, logging.
 */

function getSS_() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('SPREADSHEET_ID');
  let ss;

  if (ssId) {
    try {
      ss = SpreadsheetApp.openById(ssId);
    } catch (err) {
      ss = null;
    }
  }

  if (!ss) {
    const files = DriveApp.getFilesByName(SS_NAME);
    ss = files.hasNext() ? SpreadsheetApp.open(files.next()) : SpreadsheetApp.create(SS_NAME);
    props.setProperty('SPREADSHEET_ID', ss.getId());
  }

  setupSheets_(ss);
  setupSecurityDefaults_();
  return ss;
}

function setupSheets_(ss) {
  Object.keys(SHEETS).forEach(function (key) {
    const sheetName = SHEETS[key];
    const headers = HEADERS[key];
    let sh = ss.getSheetByName(sheetName);
    if (!sh) sh = ss.insertSheet(sheetName);
    ensureHeaders_(sh, headers);
  });

  seedSettings_(ss);
  seedInitialCourses_(ss);
}

function ensureHeaders_(sheet, headers) {
  const range = sheet.getRange(1, 1, 1, headers.length);
  const existing = range.getValues()[0];
  const needsWrite = headers.some(function (h, i) { return existing[i] !== h; });
  if (needsWrite) {
    range.setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#eef2f6');
  }
}

function setupSecurityDefaults_() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ADMIN_PASSWORD_HASH')) {
    const salt = Utilities.getUuid();
    props.setProperty('ADMIN_PASSWORD_SALT', salt);
    props.setProperty('ADMIN_PASSWORD_HASH', hashPassword_(DEFAULT_ADMIN_PASSWORD, salt));
  }
}

function seedSettings_(ss) {
  const sh = ss.getSheetByName(SHEETS.SETTINGS);
  if (sh.getLastRow() > 1) return;
  const now = nowIso_();
  sh.getRange(2, 1, 10, 3).setValues([
    ['platformName', APP_NAME, now],
    ['allowRegistration', 'true', now],
    ['passingScore', '70', now],
    ['enableCertificates', 'true', now],
    ['enableGamification', 'true', now],
    ['contactWhatsApp', '', now],
    ['contactEmail', '', now],
    ['themePrimary', '#17475f', now],
    ['themeAccent', '#d4af37', now],
    ['studyPlanDays', '30', now]
  ]);
}

function seedInitialCourses_(ss) {
  const courseSheet = ss.getSheetByName(SHEETS.COURSES);
  const lessonSheet = ss.getSheetByName(SHEETS.LESSONS);
  if (courseSheet.getLastRow() > 1) return;

  const now = nowIso_();
  const seed = getSeedData_();
  const courseRows = [];
  const lessonRows = [];
  let lessonCounter = 1;

  seed.forEach(function (course, index) {
    const courseId = String(index + 1);
    courseRows.push([
      courseId,
      course.title,
      course.icon,
      course.color,
      index + 1,
      course.level,
      course.summary,
      true,
      now,
      now
    ]);

    for (let i = 1; i <= course.lessonsCount; i++) {
      const lessonTitle = course.lessonPrefix + ' ' + i;
      lessonRows.push([
        'L' + lessonCounter++,
        courseId,
        i,
        lessonTitle,
        buildDefaultLessonHtml_(course.title, lessonTitle),
        'https://www.youtube.com/',
        'https://drive.google.com/',
        'فهم المفهوم، ربطه بالسلوك اليومي، وتطبيقه في موقف عملي.',
        15,
        true,
        now,
        now
      ]);
    }
  });

  if (courseRows.length) courseSheet.getRange(2, 1, courseRows.length, HEADERS.COURSES.length).setValues(courseRows);
  if (lessonRows.length) lessonSheet.getRange(2, 1, lessonRows.length, HEADERS.LESSONS.length).setValues(lessonRows);
  clearAppCache_();
}

function getSeedData_() {
  return [
    { title: 'أركان الإيمان', icon: 'book-open', color: '#1f7a8c', level: 'مبتدئ', summary: 'تأسيس إيماني مبسط يربط المعرفة بالسلوك.', lessonsCount: 12, lessonPrefix: 'درس في أركان الإيمان' },
    { title: 'النور المبين', icon: 'sparkles', color: '#2e8b57', level: 'مبتدئ', summary: 'رحلة مع الهداية والمعاني القرآنية.', lessonsCount: 15, lessonPrefix: 'ومضة من النور المبين' },
    { title: 'مع الحبيب ﷺ', icon: 'heart', color: '#9b5de5', level: 'متوسط', summary: 'سيرة وقيم نبوية قابلة للتطبيق.', lessonsCount: 13, lessonPrefix: 'وقفة مع السيرة' },
    { title: 'أصول الفهم السديد', icon: 'brain', color: '#f77f00', level: 'متوسط', summary: 'مهارات التفكير والفهم المتزن.', lessonsCount: 12, lessonPrefix: 'قاعدة في الفهم' },
    { title: 'هذه أخلاقي', icon: 'hand-heart', color: '#0077b6', level: 'مبتدئ', summary: 'تربية خلقية عملية للطالب.', lessonsCount: 15, lessonPrefix: 'خلق اليوم' },
    { title: 'شبهات وردود', icon: 'shield-question', color: '#6d597a', level: 'متقدم', summary: 'تعلم هادئ للحوار والتمييز.', lessonsCount: 10, lessonPrefix: 'شبهة وجواب' },
    { title: 'أنا رقمي', icon: 'monitor-smartphone', color: '#00a6a6', level: 'متوسط', summary: 'وعي رقمي وأمان ومسؤولية.', lessonsCount: 10, lessonPrefix: 'مهارة رقمية' },
    { title: 'أنا أقوى', icon: 'badge-check', color: '#ef476f', level: 'متوسط', summary: 'بناء الشخصية والثقة والانضباط.', lessonsCount: 10, lessonPrefix: 'قوة شخصية' },
    { title: 'حياة صحية', icon: 'activity', color: '#43aa8b', level: 'مبتدئ', summary: 'عادات صحية ونفسية متوازنة.', lessonsCount: 7, lessonPrefix: 'عادة صحية' },
    { title: 'أنا في الحياة', icon: 'compass', color: '#577590', level: 'متوسط', summary: 'مهارات حياة ومسؤولية ومبادرة.', lessonsCount: 10, lessonPrefix: 'مهارة حياتية' }
  ];
}

function buildDefaultLessonHtml_(courseTitle, lessonTitle) {
  return [
    '<section class="lesson-body">',
    '<h3>' + escapeHtml_(lessonTitle) + '</h3>',
    '<p><strong>الفكرة الأساسية:</strong> هذا الدرس من كراسة ' + escapeHtml_(courseTitle) + ' يقدّم معنى واضحًا ومباشرًا يساعد الطالب على الفهم والعمل.</p>',
    '<p><strong>دليل:</strong> يتأمل الطالب معنى الدرس من خلال نص شرعي أو قيمة تربوية مناسبة لعمره.</p>',
    '<p><strong>شرح:</strong> نربط المفهوم بمواقف يومية في البيت والمدرسة والعلاقات الرقمية.</p>',
    '<p><strong>تطبيق:</strong> اختر موقفًا واحدًا اليوم تطبّق فيه معنى الدرس، ثم اكتب ملاحظة قصيرة عما تعلمته.</p>',
    '<p><strong>الفائدة:</strong> يتحول العلم إلى عادة نافعة وسلوك ظاهر.</p>',
    '</section>'
  ].join('');
}

function getSheetData_(sheetName) {
  const sh = getSS_().getSheetByName(sheetName);
  const values = sh.getDataRange().getValues();
  if (values.length <= 1) return [];
  const headers = values[0];
  return values.slice(1).filter(function (row) {
    return row.some(function (cell) { return cell !== '' && cell !== null; });
  }).map(function (row, index) {
    const obj = { _row: index + 2 };
    headers.forEach(function (h, i) { obj[h] = row[i]; });
    return obj;
  });
}

function appendRowLocked_(sheetName, row, audit) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = getSS_().getSheetByName(sheetName);
    sh.appendRow(row);
    if (audit) writeAudit_(audit.actorRole, audit.actorId, audit.action, audit.entityType, audit.entityId, audit.details || {});
    return true;
  } finally {
    lock.releaseLock();
  }
}

function updateRowLocked_(sheetName, rowNumber, values, audit) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = getSS_().getSheetByName(sheetName);
    sh.getRange(rowNumber, 1, 1, values.length).setValues([values]);
    if (audit) writeAudit_(audit.actorRole, audit.actorId, audit.action, audit.entityType, audit.entityId, audit.details || {});
    return true;
  } finally {
    lock.releaseLock();
  }
}

function deleteRowLocked_(sheetName, rowNumber, audit) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    getSS_().getSheetByName(sheetName).deleteRow(rowNumber);
    if (audit) writeAudit_(audit.actorRole, audit.actorId, audit.action, audit.entityType, audit.entityId, audit.details || {});
    return true;
  } finally {
    lock.releaseLock();
  }
}

function writeAudit_(actorRole, actorId, action, entityType, entityId, details) {
  const sh = getSS_().getSheetByName(SHEETS.AUDIT_LOG);
  sh.appendRow(['A' + Date.now(), actorRole || 'system', actorId || '', action, entityType, entityId || '', JSON.stringify(details || {}), nowIso_()]);
}

function writeActivity_(studentId, action, entityType, entityId, details) {
  const sh = getSS_().getSheetByName(SHEETS.ACTIVITY_LOG);
  sh.appendRow(['ACT' + Date.now(), studentId || '', action, entityType, entityId || '', JSON.stringify(details || {}), nowIso_()]);
}

function getSettingsMap_() {
  const cached = CacheService.getScriptCache().get(CACHE_KEYS.SETTINGS);
  if (cached) return JSON.parse(cached);
  const rows = getSheetData_(SHEETS.SETTINGS);
  const map = {};
  rows.forEach(function (r) { map[r.Key] = r.Value; });
  CacheService.getScriptCache().put(CACHE_KEYS.SETTINGS, JSON.stringify(map), CACHE_TTL_SECONDS);
  return map;
}

function setSetting_(key, value, actorId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSS_();
    const sh = ss.getSheetByName(SHEETS.SETTINGS);
    const rows = getSheetData_(SHEETS.SETTINGS);
    const found = rows.find(function (r) { return String(r.Key) === String(key); });
    const now = nowIso_();
    if (found) {
      sh.getRange(found._row, 2, 1, 2).setValues([[String(value), now]]);
    } else {
      sh.appendRow([key, String(value), now]);
    }
    CacheService.getScriptCache().remove(CACHE_KEYS.SETTINGS);
    writeAudit_('admin', actorId || 'admin', 'update_setting', 'Setting', key, { value: value });
  } finally {
    lock.releaseLock();
  }
}

function clearAppCache_() {
  const cache = CacheService.getScriptCache();
  cache.remove(CACHE_KEYS.COURSES);
  cache.remove(CACHE_KEYS.SETTINGS);
}

function success_(data, message) {
  return Object.assign({ success: true, message: message || '' }, data || {});
}

function fail_(message, code) {
  return { success: false, message: message || 'حدث خطأ غير متوقع.', code: code || 'ERROR' };
}

function safeRun_(fn) {
  try {
    return fn();
  } catch (err) {
    console.error(err && err.stack ? err.stack : err);
    return fail_(err.message || 'تعذر تنفيذ العملية.');
  }
}

function normalizePhone_(phone) {
  return String(phone || '').replace(/[^\d+]/g, '').replace(/^00/, '+').trim();
}

function sanitizeText_(value, maxLen) {
  return String(value || '').trim().slice(0, maxLen || 500);
}

function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

function hashPassword_(password, salt) {
  const raw = String(salt || DEFAULT_ADMIN_SALT) + ':' + String(password || '');
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    const v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function verifyAdminPassword_(password) {
  const props = PropertiesService.getScriptProperties();
  const salt = props.getProperty('ADMIN_PASSWORD_SALT') || DEFAULT_ADMIN_SALT;
  const hash = props.getProperty('ADMIN_PASSWORD_HASH') || hashPassword_(DEFAULT_ADMIN_PASSWORD, salt);
  return hashPassword_(password, salt) === hash;
}

function requireAdmin_(password) {
  if (!verifyAdminPassword_(password)) throw new Error('كلمة مرور المعلم غير صحيحة.');
}

function nowIso_() {
  return new Date().toISOString();
}

function nextNumericId_(rows, fieldName) {
  return rows.reduce(function (max, row) {
    const n = Number(row[fieldName]);
    return isNaN(n) ? max : Math.max(max, n);
  }, 0) + 1;
}

function nextLessonId_(rows) {
  const max = rows.reduce(function (acc, row) {
    const n = Number(String(row.ID || '').replace(/[^\d]/g, ''));
    return isNaN(n) ? acc : Math.max(acc, n);
  }, 0);
  return 'L' + (max + 1);
}
