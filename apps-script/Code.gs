const DASHBOARD_URL = 'https://tvpwork-dotcom.github.io/health_status/';
const MAX_EXCEL_BYTES = 8 * 1024 * 1024;
const MAX_IMPORT_ROWS = 10000;
const PREVIEW_SECONDS = 900;

function settings_() {
  const props = PropertiesService.getScriptProperties();
  const sourceId = (props.getProperty('SPREADSHEET_ID') || '').trim();
  const auditId = (props.getProperty('AUDIT_SPREADSHEET_ID') || '').trim();
  if (!/^[a-zA-Z0-9_-]{20,}$/.test(sourceId)) throw new Error('ยังไม่ได้ตั้งค่า SPREADSHEET_ID');
  return { sourceId, auditId, sheetUpdates: props.getProperty('ENABLE_SHEET_UPDATES') === 'true' };
}

function doGet() {
  const page = HtmlService.createTemplateFromFile('Admin');
  page.dashboardUrl = DASHBOARD_URL;
  page.initialError = '';
  page.dashboardJson = '""';
  try {
    adminIdentity_();
    settings_();
    const dashboard = HtmlService.createHtmlOutputFromFile('Dashboard').getContent()
      .replace('<html lang="th">', '<html lang="th" data-admin-preview>');
    // The embedded document must remain inert until the admin creates the preview frame.
    page.dashboardJson = JSON.stringify(dashboard).replace(/</g, '\\u003c');
  } catch (error) {
    page.initialError = error.message;
  }
  return page.evaluate().setTitle('นำเข้า Excel สำหรับแอดมิน | โรงพยาบาลแม่สะเรียง')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function digest_(value) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value));
}

function withImportLock_(operation) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('มีงานนำเข้าอีกงานกำลังทำงาน กรุณาลองใหม่');
  try {
    return operation();
  } finally {
    lock.releaseLock();
  }
}
