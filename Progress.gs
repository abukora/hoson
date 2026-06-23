/**
 * Progress, assessments, questions, certificates.
 */

function getProgress(studentId) {
  return safeRun_(function () {
    const id = sanitizeText_(studentId, 80);
    const rows = getSheetData_(SHEETS.PROGRESS).filter(function (p) { return String(p.StudentID) === id; });
    const keys = rows.map(function (p) { return String(p.CourseID) + '_' + String(p.LessonIndex); });
    return success_({ keys: keys, records: rows });
  });
}

function saveProgress(studentId, courseId, lessonIndex, courseTitle, lessonTitle, score) {
  return safeRun_(function () {
    const sid = sanitizeText_(studentId, 80);
    const cid = sanitizeText_(courseId, 40);
    const idx = Number(lessonIndex);
    if (!sid || !cid || isNaN(idx)) return fail_('بيانات التقدم غير مكتملة.');

    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const rows = getSheetData_(SHEETS.PROGRESS);
      const exists = rows.some(function (p) {
        return String(p.StudentID) === sid && String(p.CourseID) === cid && Number(p.LessonIndex) === idx;
      });
      if (exists) return success_({ alreadySaved: true }, 'هذا الدرس مكتمل مسبقًا.');

      const progressId = 'P' + Date.now();
      getSS_().getSheetByName(SHEETS.PROGRESS).appendRow([
        progressId,
        sid,
        cid,
        idx,
        sanitizeText_(courseTitle, 180),
        sanitizeText_(lessonTitle, 180),
        Number(score) || 100,
        nowIso_()
      ]);
      writeActivity_(sid, 'complete_lesson', 'Lesson', cid + '_' + idx, { courseTitle: courseTitle, lessonTitle: lessonTitle });
      writeAudit_('student', sid, 'save_progress', 'Progress', progressId, { courseId: cid, lessonIndex: idx });
      maybeIssueCertificate_(sid, cid);
      return success_({ alreadySaved: false }, 'تم حفظ التقدم.');
    } finally {
      lock.releaseLock();
    }
  });
}

function maybeIssueCertificate_(studentId, courseId) {
  const settings = getSettingsMap_();
  if (String(settings.enableCertificates) !== 'true') return;
  const coursesResult = getCoursesData();
  if (!coursesResult.success) return;
  const course = coursesResult.courses.find(function (c) { return String(c.id) === String(courseId); });
  if (!course || !course.lessons.length) return;

  const progress = getSheetData_(SHEETS.PROGRESS).filter(function (p) {
    return String(p.StudentID) === String(studentId) && String(p.CourseID) === String(courseId);
  });
  if (progress.length < course.lessons.length) return;

  const certificates = getSheetData_(SHEETS.CERTIFICATES);
  const exists = certificates.some(function (c) {
    return String(c.StudentID) === String(studentId) && String(c.CourseID) === String(courseId);
  });
  if (exists) return;

  const code = 'CERT-' + Utilities.getUuid().slice(0, 8).toUpperCase();
  getSS_().getSheetByName(SHEETS.CERTIFICATES).appendRow([
    'C' + Date.now(),
    studentId,
    courseId,
    code,
    'شهادة إتمام ' + course.title,
    nowIso_(),
    ''
  ]);
  writeActivity_(studentId, 'issue_certificate', 'Course', courseId, { code: code });
}

function getStudentCertificates(studentId) {
  return safeRun_(function () {
    const id = sanitizeText_(studentId, 80);
    const rows = getSheetData_(SHEETS.CERTIFICATES).filter(function (c) { return String(c.StudentID) === id; });
    return success_({ certificates: rows });
  });
}

function getAssessmentForLesson(courseId, lessonId) {
  return safeRun_(function () {
    const assessments = getSheetData_(SHEETS.ASSESSMENTS).filter(function (a) {
      return String(a.CourseID) === String(courseId) && String(a.LessonID) === String(lessonId) && String(a.IsActive) !== 'false';
    });
    if (!assessments.length) return success_({ assessment: null, questions: [] });
    const assessment = assessments[0];
    const questions = getSheetData_(SHEETS.QUESTIONS).filter(function (q) {
      return String(q.AssessmentID) === String(assessment.ID) && String(q.IsActive) !== 'false';
    }).sort(function (a, b) { return Number(a.SortOrder) - Number(b.SortOrder); }).map(function (q) {
      return {
        id: String(q.ID),
        type: String(q.Type || 'mcq'),
        question: String(q.Question || ''),
        options: q.OptionsJson ? JSON.parse(q.OptionsJson) : [],
        points: Number(q.Points) || 1,
        sortOrder: Number(q.SortOrder) || 999
      };
    });
    return success_({ assessment: assessment, questions: questions });
  });
}

function submitAssessment(studentId, assessmentId, answers) {
  return safeRun_(function () {
    const sid = sanitizeText_(studentId, 80);
    const aid = sanitizeText_(assessmentId, 80);
    const questions = getSheetData_(SHEETS.QUESTIONS).filter(function (q) {
      return String(q.AssessmentID) === aid && String(q.IsActive) !== 'false';
    });
    let total = 0;
    let earned = 0;
    const map = answers || {};
    questions.forEach(function (q) {
      const points = Number(q.Points) || 1;
      total += points;
      if (String(map[q.ID] || '').trim() === String(q.CorrectAnswer || '').trim()) earned += points;
    });
    const score = total ? Math.round((earned / total) * 100) : 0;
    writeActivity_(sid, 'submit_assessment', 'Assessment', aid, { score: score });
    return success_({ score: score, passed: score >= Number(getSettingsMap_().passingScore || 70) });
  });
}
