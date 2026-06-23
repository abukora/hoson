/**
 * Course retrieval and course admin CRUD.
 */

function getCoursesData() {
  return safeRun_(function () {
    const cached = CacheService.getScriptCache().get(CACHE_KEYS.COURSES);
    if (cached) return success_({ courses: JSON.parse(cached), fromCache: true });

    const courses = getSheetData_(SHEETS.COURSES)
      .filter(function (c) { return String(c.IsActive) !== 'false'; })
      .map(rowToCourse_);

    const lessons = getSheetData_(SHEETS.LESSONS)
      .filter(function (l) { return String(l.IsActive) !== 'false'; })
      .map(rowToLesson_);

    const byCourse = {};
    lessons.forEach(function (lesson) {
      if (!byCourse[lesson.courseId]) byCourse[lesson.courseId] = [];
      byCourse[lesson.courseId].push(lesson);
    });

    courses.forEach(function (course) {
      course.lessons = (byCourse[course.id] || []).sort(function (a, b) { return a.sortOrder - b.sortOrder; });
    });

    courses.sort(function (a, b) { return a.sortOrder - b.sortOrder; });
    CacheService.getScriptCache().put(CACHE_KEYS.COURSES, JSON.stringify(courses), CACHE_TTL_SECONDS);
    return success_({ courses: courses, fromCache: false });
  });
}

function addCourse(password, course) {
  return safeRun_(function () {
    requireAdmin_(password);
    const rows = getSheetData_(SHEETS.COURSES);
    const id = String(nextNumericId_(rows, 'ID'));
    const now = nowIso_();
    const row = [
      id,
      sanitizeText_(course && course.title, 160),
      sanitizeText_(course && course.icon, 80) || 'book-open',
      sanitizeText_(course && course.color, 20) || '#1f7a8c',
      rows.length + 1,
      sanitizeText_(course && course.level, 80) || 'مبتدئ',
      sanitizeText_(course && course.summary, 500),
      true,
      now,
      now
    ];
    if (!row[1]) return fail_('عنوان الكراسة مطلوب.');
    appendRowLocked_(SHEETS.COURSES, row, { actorRole: 'admin', actorId: 'admin', action: 'add_course', entityType: 'Course', entityId: id, details: { title: row[1] } });
    clearAppCache_();
    return success_({ id: id }, 'تمت إضافة الكراسة.');
  });
}

function updateCourse(password, courseId, course) {
  return safeRun_(function () {
    requireAdmin_(password);
    const rows = getSheetData_(SHEETS.COURSES);
    const found = rows.find(function (c) { return String(c.ID) === String(courseId); });
    if (!found) return fail_('الكراسة غير موجودة.');
    const now = nowIso_();
    const updated = [
      found.ID,
      sanitizeText_(course && course.title, 160) || found.Title,
      sanitizeText_(course && course.icon, 80) || found.Icon,
      sanitizeText_(course && course.color, 20) || found.Color,
      Number(found.SortOrder) || 999,
      sanitizeText_(course && course.level, 80) || found.Level,
      sanitizeText_(course && course.summary, 500) || found.Summary,
      String(course && course.isActive) === 'false' ? false : true,
      found.CreatedAt,
      now
    ];
    updateRowLocked_(SHEETS.COURSES, found._row, updated, { actorRole: 'admin', actorId: 'admin', action: 'update_course', entityType: 'Course', entityId: found.ID, details: { title: updated[1] } });
    clearAppCache_();
    return success_({}, 'تم تحديث الكراسة.');
  });
}

function deleteCourse(password, courseId) {
  return safeRun_(function () {
    requireAdmin_(password);
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const ss = getSS_();
      const courseRows = getSheetData_(SHEETS.COURSES);
      const lessonRows = getSheetData_(SHEETS.LESSONS);
      const course = courseRows.find(function (c) { return String(c.ID) === String(courseId); });
      if (!course) return fail_('الكراسة غير موجودة.');
      ss.getSheetByName(SHEETS.COURSES).deleteRow(course._row);
      lessonRows
        .filter(function (l) { return String(l.CourseID) === String(courseId); })
        .sort(function (a, b) { return b._row - a._row; })
        .forEach(function (l) { ss.getSheetByName(SHEETS.LESSONS).deleteRow(l._row); });
      writeAudit_('admin', 'admin', 'delete_course', 'Course', courseId, { title: course.Title });
      clearAppCache_();
      return success_({}, 'تم حذف الكراسة ودروسها.');
    } finally {
      lock.releaseLock();
    }
  });
}

function rowToCourse_(row) {
  return {
    id: String(row.ID || ''),
    title: String(row.Title || ''),
    icon: String(row.Icon || 'book-open'),
    color: String(row.Color || '#1f7a8c'),
    sortOrder: Number(row.SortOrder) || 999,
    level: String(row.Level || ''),
    summary: String(row.Summary || ''),
    isActive: String(row.IsActive) !== 'false',
    lessons: []
  };
}
