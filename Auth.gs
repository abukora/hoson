/**
 * Student authentication and profile services.
 */

function registerStudent(data) {
  return safeRun_(function () {
    const settings = getSettingsMap_();
    if (String(settings.allowRegistration) !== 'true') {
      return fail_('التسجيل مغلق حاليًا من إعدادات المنصة.', 'REGISTRATION_CLOSED');
    }

    const name = sanitizeText_(data && data.name, 120);
    const age = sanitizeText_(data && data.age, 10);
    const phone = normalizePhone_(data && data.phone);
    const email = sanitizeText_(data && data.email, 160);
    if (!name || !phone) return fail_('يرجى إدخال الاسم ورقم الجوال.');

    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const ss = getSS_();
      const sh = ss.getSheetByName(SHEETS.STUDENTS);
      const students = getSheetData_(SHEETS.STUDENTS);
      const existing = students.find(function (s) { return normalizePhone_(s.Phone) === phone; });
      if (existing) {
        const student = rowToStudent_(existing);
        writeActivity_(student.id, 'login_existing_registration', 'Student', student.id, {});
        return success_({ student: student, alreadyRegistered: true }, 'أهلًا بعودتك.');
      }

      const id = 'S' + Date.now();
      const now = nowIso_();
      sh.appendRow([id, name, age, phone, email, 'student', 'active', now, now]);
      writeAudit_('student', id, 'register_student', 'Student', id, { phone: phone });
      writeActivity_(id, 'register', 'Student', id, {});
      return success_({ student: { id: id, name: name, age: age, phone: phone, email: email, role: 'student' }, alreadyRegistered: false }, 'تم التسجيل بنجاح.');
    } finally {
      lock.releaseLock();
    }
  });
}

function loginStudent(phone) {
  return safeRun_(function () {
    const normalized = normalizePhone_(phone);
    if (!normalized) return fail_('يرجى إدخال رقم الجوال.');
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const ss = getSS_();
      const sh = ss.getSheetByName(SHEETS.STUDENTS);
      const rows = getSheetData_(SHEETS.STUDENTS);
      const found = rows.find(function (s) { return normalizePhone_(s.Phone) === normalized; });
      if (!found) return fail_('لم نجد حسابًا بهذا الرقم.');
      if (String(found.Status || 'active') !== 'active') return fail_('هذا الحساب غير مفعل.');
      sh.getRange(found._row, 9).setValue(nowIso_());
      const student = rowToStudent_(found);
      writeActivity_(student.id, 'login', 'Student', student.id, {});
      return success_({ student: student }, 'تم تسجيل الدخول.');
    } finally {
      lock.releaseLock();
    }
  });
}

function getStudentById(id) {
  return safeRun_(function () {
    const studentId = sanitizeText_(id, 80);
    const rows = getSheetData_(SHEETS.STUDENTS);
    const found = rows.find(function (s) { return String(s.ID) === studentId; });
    if (!found) return fail_('انتهت الجلسة أو لم يعد الحساب موجودًا.');
    if (String(found.Status || 'active') !== 'active') return fail_('هذا الحساب غير مفعل.');
    return success_({ student: rowToStudent_(found) });
  });
}

function rowToStudent_(row) {
  return {
    id: String(row.ID || ''),
    name: String(row.Name || ''),
    age: String(row.Age || ''),
    phone: String(row.Phone || ''),
    email: String(row.Email || ''),
    role: String(row.Role || 'student'),
    status: String(row.Status || 'active'),
    registeredAt: row.RegisteredAt || '',
    lastLoginAt: row.LastLoginAt || ''
  };
}
