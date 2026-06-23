/**
 * Hosoon Al-Eman - Google Apps Script Web App
 * Entry points, constants, and bootstrap helpers.
 */

const APP_NAME = 'حصون الإيمان';
const SS_NAME = 'حصون الإيمان - قاعدة البيانات';

const SHEETS = {
  STUDENTS: 'Students',
  COURSES: 'Courses',
  LESSONS: 'Lessons',
  PROGRESS: 'Progress',
  SETTINGS: 'Settings',
  ASSESSMENTS: 'Assessments',
  QUESTIONS: 'Questions',
  CERTIFICATES: 'Certificates',
  ACTIVITY_LOG: 'ActivityLog',
  AUDIT_LOG: 'AuditLog'
};

const HEADERS = {
  STUDENTS: ['ID', 'Name', 'Age', 'Phone', 'Email', 'Role', 'Status', 'RegisteredAt', 'LastLoginAt'],
  COURSES: ['ID', 'Title', 'Icon', 'Color', 'SortOrder', 'Level', 'Summary', 'IsActive', 'CreatedAt', 'UpdatedAt'],
  LESSONS: ['ID', 'CourseID', 'SortOrder', 'Title', 'ContentHtml', 'YouTubeUrl', 'BookUrl', 'Objectives', 'DurationMinutes', 'IsActive', 'CreatedAt', 'UpdatedAt'],
  PROGRESS: ['ID', 'StudentID', 'CourseID', 'LessonIndex', 'CourseTitle', 'LessonTitle', 'Score', 'CompletedAt'],
  SETTINGS: ['Key', 'Value', 'UpdatedAt'],
  ASSESSMENTS: ['ID', 'CourseID', 'LessonID', 'Title', 'PassingScore', 'IsActive', 'CreatedAt', 'UpdatedAt'],
  QUESTIONS: ['ID', 'AssessmentID', 'Type', 'Question', 'OptionsJson', 'CorrectAnswer', 'Points', 'SortOrder', 'Explanation', 'IsActive'],
  CERTIFICATES: ['ID', 'StudentID', 'CourseID', 'CertificateCode', 'Title', 'IssuedAt', 'VerifyUrl'],
  ACTIVITY_LOG: ['ID', 'StudentID', 'Action', 'EntityType', 'EntityID', 'DetailsJson', 'CreatedAt'],
  AUDIT_LOG: ['ID', 'ActorRole', 'ActorID', 'Action', 'EntityType', 'EntityID', 'DetailsJson', 'CreatedAt']
};

const CACHE_KEYS = {
  COURSES: 'courses_bundle_v1',
  SETTINGS: 'settings_v1'
};

const CACHE_TTL_SECONDS = 600;
const DEFAULT_ADMIN_PASSWORD = 'admin123';
const DEFAULT_ADMIN_SALT = 'hosoon-default-salt-change-after-first-login';

function doGet() {
  getSS_();
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle(APP_NAME)
    .setFaviconUrl('https://ssl.gstatic.com/docs/script/images/favicon.ico')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function manualSetup() {
  const ss = getSS_();
  return {
    success: true,
    message: 'تم تجهيز قاعدة البيانات بنجاح.',
    spreadsheetUrl: ss.getUrl()
  };
}
