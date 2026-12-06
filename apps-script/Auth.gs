const ADMIN_SESSION_SECONDS = 1800;

function adminEmails_() {
  const value = PropertiesService.getScriptProperties().getProperty('ADMIN_EMAILS') || '';
  return new Set(value.split(/[\s,;]+/).map(email => email.trim().toLowerCase())
    .filter(email => /^[a-z0-9.!#$%&'*+\/=?^_`{|}~-]+@gmail\.com$/.test(email)));
}

function adminIdentity_() {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!email || !adminEmails_().has(email)) {
    throw new Error('บัญชี Google นี้ไม่มีสิทธิ์แอดมิน กรุณาเลือก Gmail ที่ได้รับอนุญาต');
  }
  return email;
}

function startAdminSession() {
  const email = adminIdentity_();
  const token = Utilities.getUuid();
  CacheService.getUserCache().put('session:' + token, email, ADMIN_SESSION_SECONDS);
  return { email, token, sheetUpdates: settings_().sheetUpdates, maxBytes: MAX_EXCEL_BYTES };
}

function requireAdmin_(token) {
  const email = adminIdentity_();
  if (typeof token !== 'string' || !/^[a-f0-9-]{36}$/.test(token) ||
      CacheService.getUserCache().get('session:' + token) !== email) {
    throw new Error('หมดเวลาหรือออกจากระบบแอดมินแล้ว กรุณาลงชื่อเข้าใช้อีกครั้ง');
  }
  return email;
}

function logout(token) {
  requireAdmin_(token);
  CacheService.getUserCache().removeAll(['session:' + token, 'preview:' + token]);
  return true;
}
