/**
 * Admin authentication, dashboard bundle, settings, and reporting.
 */

function adminLogin(password) {
  return safeRun_(function () {
    if (!verifyAdminPassword_(password)) return fail_('كلمة مرور المعلم غير صحيحة.');
    writeAudit_('admin', 'admin', 'admin_login', 'Admin', 'admin', {});
    return success_({ role: 'admin' }, 'مرحبًا بك في لوحة المعلم.');
  });
}

function adminChangePassword(oldPassword, newPassword) {
  return safeRun_(function () {
    requireAdmin_(oldPassword);
    const next = String(newPassword || '');
    if (next.length < 8) return fail_('كلمة المرور الجديدة يجب ألا تقل عن 8 أحرف.');
    const props = PropertiesService.getScriptProperties();
    const salt = Utilities.getUuid();
    props.setProperty('ADMIN_PASSWORD_SALT', salt);
    props.setProperty('ADMIN_PASSWORD_HASH', hashPassword_(next, salt));
    writeAudit_('admin', 'admin', 'change_password', 'Admin', 'admin', {});
    return success_({}, 'تم تغيير كلمة المرور.');
  });
}

function getAdminBundle(password) {
  return safeRun_(function () {
    requireAdmin_(password);
    const coursesResult = getCoursesData();
    const students = getSheetData_(SHEETS.STUDENTS).map(rowToStudent_);
    const progress = getSheetData_(SHEETS.PROGRESS);
    const certificates = getSheetData_(SHEETS.CERTIFICATES);
    const settings = getSettingsMap_();
    return success_({
      courses: coursesResult.courses || [],
      students: students,
      progress: progress,
      certificates: certificates,
      settings: settings,
      stats: {
        studentsCount: students.length,
        coursesCount: (coursesResult.courses || []).length,
        lessonsCount: (coursesResult.courses || []).reduce(function (sum, c) { return sum + c.lessons.length; }, 0),
        completedLessonsCount: progress.length,
        certificatesCount: certificates.length
      }
    });
  });
}

function updateSettings(password, settings) {
  return safeRun_(function () {
    requireAdmin_(password);
    Object.keys(settings || {}).forEach(function (key) {
      setSetting_(key, settings[key], 'admin');
    });
    clearAppCache_();
    return success_({}, 'تم حفظ الإعدادات.');
  });
}

function getRecentActivity(password, limit) {
  return safeRun_(function () {
    requireAdmin_(password);
    const rows = getSheetData_(SHEETS.ACTIVITY_LOG);
    rows.sort(function (a, b) { return new Date(b.CreatedAt) - new Date(a.CreatedAt); });
    return success_({ activity: rows.slice(0, Number(limit) || 50) });
  });
}
