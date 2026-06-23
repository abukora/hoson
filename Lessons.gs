/**
 * Lesson admin CRUD and row mappers.
 */

function addLesson(password, lesson) {
  return safeRun_(function () {
    requireAdmin_(password);
    const courseId = sanitizeText_(lesson && lesson.courseId, 40);
    const title = sanitizeText_(lesson && lesson.title, 180);
    if (!courseId || !title) return fail_('يرجى اختيار الكراسة وكتابة عنوان الدرس.');

    const rows = getSheetData_(SHEETS.LESSONS);
    const sameCourse = rows.filter(function (l) { return String(l.CourseID) === String(courseId); });
    const id = nextLessonId_(rows);
    const now = nowIso_();
    const row = [
      id,
      courseId,
      sameCourse.length + 1,
      title,
      String(lesson && lesson.contentHtml || ''),
      sanitizeText_(lesson && lesson.youtubeUrl, 500),
      sanitizeText_(lesson && lesson.bookUrl, 500),
      sanitizeText_(lesson && lesson.objectives, 500),
      Number(lesson && lesson.durationMinutes) || 15,
      true,
      now,
      now
    ];
    appendRowLocked_(SHEETS.LESSONS, row, { actorRole: 'admin', actorId: 'admin', action: 'add_lesson', entityType: 'Lesson', entityId: id, details: { title: title } });
    clearAppCache_();
    return success_({ id: id }, 'تمت إضافة الدرس.');
  });
}

function updateLesson(password, lessonId, lesson) {
  return safeRun_(function () {
    requireAdmin_(password);
    const rows = getSheetData_(SHEETS.LESSONS);
    const found = rows.find(function (l) { return String(l.ID) === String(lessonId); });
    if (!found) return fail_('الدرس غير موجود.');
    const now = nowIso_();
    const row = [
      found.ID,
      sanitizeText_(lesson && lesson.courseId, 40) || found.CourseID,
      Number(lesson && lesson.sortOrder) || Number(found.SortOrder) || 999,
      sanitizeText_(lesson && lesson.title, 180) || found.Title,
      String(lesson && lesson.contentHtml || found.ContentHtml || ''),
      sanitizeText_(lesson && lesson.youtubeUrl, 500) || found.YouTubeUrl,
      sanitizeText_(lesson && lesson.bookUrl, 500) || found.BookUrl,
      sanitizeText_(lesson && lesson.objectives, 500) || found.Objectives,
      Number(lesson && lesson.durationMinutes) || Number(found.DurationMinutes) || 15,
      String(lesson && lesson.isActive) === 'false' ? false : true,
      found.CreatedAt,
      now
    ];
    updateRowLocked_(SHEETS.LESSONS, found._row, row, { actorRole: 'admin', actorId: 'admin', action: 'update_lesson', entityType: 'Lesson', entityId: found.ID, details: { title: row[3] } });
    clearAppCache_();
    return success_({}, 'تم تحديث الدرس.');
  });
}

function deleteLesson(password, lessonId) {
  return safeRun_(function () {
    requireAdmin_(password);
    const rows = getSheetData_(SHEETS.LESSONS);
    const found = rows.find(function (l) { return String(l.ID) === String(lessonId); });
    if (!found) return fail_('الدرس غير موجود.');
    deleteRowLocked_(SHEETS.LESSONS, found._row, { actorRole: 'admin', actorId: 'admin', action: 'delete_lesson', entityType: 'Lesson', entityId: lessonId, details: { title: found.Title } });
    clearAppCache_();
    return success_({}, 'تم حذف الدرس.');
  });
}

function rowToLesson_(row) {
  return {
    id: String(row.ID || ''),
    courseId: String(row.CourseID || ''),
    sortOrder: Number(row.SortOrder) || 999,
    title: String(row.Title || ''),
    contentHtml: String(row.ContentHtml || ''),
    youtubeUrl: String(row.YouTubeUrl || ''),
    bookUrl: String(row.BookUrl || ''),
    objectives: String(row.Objectives || ''),
    durationMinutes: Number(row.DurationMinutes) || 15,
    isActive: String(row.IsActive) !== 'false'
  };
}
