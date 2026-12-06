const LOG_COLUMNS = 'import_id import_datetime admin_email file_name file_size sheet_name old_row_count new_row_count import_mode status error_message backup_id'.split(' ');

function auditWorkbook_(config) {
  if (!/^[a-zA-Z0-9_-]{20,}$/.test(config.auditId) || config.auditId === config.sourceId) {
    throw new Error('กรุณาตั้ง AUDIT_SPREADSHEET_ID เป็นไฟล์ Google Sheets แยกสำหรับแอดมิน');
  }
  const file = Drive.Files.get(config.auditId, { fields: 'mimeType,driveId', supportsAllDrives: true });
  if (file.mimeType !== 'application/vnd.google-apps.spreadsheet' || file.driveId) {
    throw new Error('ไฟล์สำรองต้องเป็น Google Sheets แบบ Restricted ใน My Drive');
  }
  const allowed = adminEmails_();
  let page;
  let owner = false;
  do {
    const response = Drive.Permissions.list(config.auditId, {
      fields: 'nextPageToken,permissions(type,emailAddress,role)', pageSize: 100, pageToken: page
    });
    for (const permission of response.permissions || []) {
      if (permission.type !== 'user' || !allowed.has(String(permission.emailAddress || '').toLowerCase())) {
        throw new Error('ตั้งไฟล์สำรองเป็น Restricted และแชร์กับ Gmail แอดมินเท่านั้น');
      }
      if (permission.role === 'owner') owner = true;
    }
    page = response.nextPageToken;
  } while (page);
  if (!owner) throw new Error('ไม่สามารถยืนยันสิทธิ์เข้าถึงไฟล์สำรอง');
  return Sheets.Spreadsheets.get(config.auditId, { fields: 'sheets(properties(sheetId,title))' }).sheets || [];
}

function auditRows_(config, range, render = 'UNFORMATTED_VALUE') {
  return Sheets.Spreadsheets.Values.get(config.auditId, range, { valueRenderOption: render }).values || [];
}

function rowData_(values) {
  return { values: values.map(value => value === null ? {} : { userEnteredValue: sheetValue_(value) }) };
}

function storedText_(value) {
  const text = JSON.stringify(value);
  if (text.length > 49000) throw new Error('มีแถวข้อมูลเดิมยาวเกินขนาดที่ Google Sheets สำรองได้');
  return text;
}

function auditBeforeWrite_(config, before, after, operation) {
  const sheets = auditWorkbook_(config);
  const log = sheets.find(sheet => sheet.properties.title === 'IMPORT_LOG');
  if (log && JSON.stringify(auditRows_(config, 'IMPORT_LOG!A1:L1')[0]) !== JSON.stringify(LOG_COLUMNS)) {
    throw new Error('หัวคอลัมน์ IMPORT_LOG ไม่ถูกต้อง');
  }
  const used = new Set(sheets.map(sheet => sheet.properties.sheetId));
  function freeId() {
    let id;
    do { id = Number.parseInt(Utilities.getUuid().slice(0, 7), 16); } while (!id || used.has(id));
    used.add(id);
    return id;
  }
  const logId = log ? log.properties.sheetId : freeId();
  const backupSheetId = freeId();
  const backupId = 'BACKUP_' + operation.id.replace(/-/g, '');
  const backup = [storedText_({
    sourceId: config.sourceId, before: snapshotHash_(before), after: snapshotHash_(after),
    sheets: before.map(sheet => ({ name: sheet.name, id: sheet.id, count: sheet.rows.length }))
  })];
  for (const sheet of before) for (const row of sheet.rows) backup.push(storedText_(row));
  const when = new Date().toISOString();
  const logRows = before.map((sheet, i) => rowData_([
    operation.id, when, operation.email, operation.file, operation.size, sheet.name,
    sheet.rows.length, after[i].rows.length, operation.mode, 'PENDING', '', backupId
  ]));
  const requests = [];
  if (!log) {
    requests.push({ addSheet: { properties: { sheetId: logId, title: 'IMPORT_LOG' } } });
    logRows.unshift(rowData_(LOG_COLUMNS));
  }
  requests.push({ addSheet: { properties: {
    sheetId: backupSheetId, title: backupId, gridProperties: { rowCount: backup.length, columnCount: 1 }
  } } });
  requests.push({ updateCells: {
    start: { sheetId: backupSheetId, rowIndex: 0, columnIndex: 0 }, fields: 'userEnteredValue',
    rows: backup.map(text => rowData_([text]))
  } });
  requests.push({ appendCells: { sheetId: logId, rows: logRows, fields: 'userEnteredValue' } });
  Sheets.Spreadsheets.batchUpdate({ requests }, config.auditId);
  return backupId;
}

function writeState_(config, operation, status, message) {
  const ids = auditRows_(config, 'IMPORT_LOG!A2:A');
  const data = ids.flatMap((row, i) => row[0] === operation.id
    ? [{ range: 'IMPORT_LOG!J' + (i + 2) + ':K' + (i + 2), values: [[status, message]] }]
    : []);
  if (!data.length) throw new Error('ไม่พบรายการที่ต้องบันทึกผลใน IMPORT_LOG');
  Sheets.Spreadsheets.Values.batchUpdate({ valueInputOption: 'RAW', data }, config.auditId);
}

function sourceWriteRequests_(before, after) {
  return before.flatMap((sheet, i) => {
    const target = after[i];
    const endRowIndex = Math.max(sheet.rows.length, target.rows.length) + 1;
    if (endRowIndex === 1) return [];
    const requests = [];
    if (endRowIndex > sheet.gridRows) requests.push({ appendDimension: { sheetId: sheet.id, dimension: 'ROWS', length: endRowIndex - sheet.gridRows } });
    requests.push({ updateCells: {
      range: { sheetId: sheet.id, startRowIndex: 1, endRowIndex, startColumnIndex: 0, endColumnIndex: SHEET_COLUMNS[sheet.name].length },
      rows: target.rows.map(row => ({ values: row.map(cell => cell ? { userEnteredValue: cell } : {}) })),
      fields: 'userEnteredValue'
    } });
    return requests;
  });
}

function applySheetChanges_(config, before, after, operation) {
  const requests = sourceWriteRequests_(before, after);
  const expectedBefore = snapshotHash_(before);
  const expectedAfter = snapshotHash_(after);
  const backupId = auditBeforeWrite_(config, before, after, operation);
  const names = before.map(sheet => sheet.name);
  if (snapshotHash_(sourceSnapshot_(config, names)) !== expectedBefore) {
    writeState_(config, operation, 'FAILED', 'ข้อมูลต้นทางเปลี่ยนระหว่างสำรอง');
    throw new Error('ข้อมูลต้นทางเปลี่ยนระหว่างสำรอง กรุณาตรวจสอบไฟล์อีกครั้ง');
  }
  let status = 'SUCCESS';
  let message = '';
  try {
    // Sheets applies the two tabs together, including clearing obsolete rows.
    Sheets.Spreadsheets.batchUpdate({ requests }, config.sourceId);
  } catch (error) {
    status = 'NEEDS_REVIEW';
    message = 'ยืนยันผลการเขียนไม่ได้ กรุณาตรวจ Google Sheets และข้อมูลสำรอง';
    try {
      const actual = snapshotHash_(sourceSnapshot_(config, names));
      if (actual === expectedBefore) {
        status = 'FAILED';
        message = 'Google Sheets ปฏิเสธ Batch Update ข้อมูลต้นทางยังอยู่ครบ';
      } else if (actual === expectedAfter) {
        status = 'SUCCESS';
        message = '';
      }
    } catch (verificationError) {
      // A failed read cannot establish the state of the source, so keep the backup.
    }
  }
  try {
    writeState_(config, operation, status, message);
  } catch (error) {
    if (status === 'SUCCESS') {
      return { id: operation.id, backupId, warning: 'อัปเดตข้อมูลแล้ว แต่บันทึกสถานะประวัติไม่สำเร็จ ให้ตรวจ IMPORT_LOG' };
    }
  }
  if (status !== 'SUCCESS') throw new Error(message + ' รหัสสำรอง ' + backupId);
  return { id: operation.id, backupId };
}

function importHistory(token) {
  requireAdmin_(token);
  const config = settings_();
  if (!config.auditId) return [];
  const log = auditWorkbook_(config).some(sheet => sheet.properties.title === 'IMPORT_LOG');
  if (!log) return [];
  return auditRows_(config, 'IMPORT_LOG!A2:L', 'FORMATTED_VALUE').slice(-100).reverse()
    .map(row => LOG_COLUMNS.map((_, i) => row[i] ?? ''));
}

function rollbackImport(token, backupId, confirmed) {
  requireAdmin_(token);
  const config = settings_();
  if (!config.sheetUpdates || confirmed !== true || typeof backupId !== 'string' || !/^BACKUP_[a-f0-9]{32}$/.test(backupId)) {
    throw new Error('ยังไม่ได้ยืนยันการคืนข้อมูล หรือรหัสสำรองไม่ถูกต้อง');
  }
  return withImportLock_(() => {
    const email = requireAdmin_(token);
    const backup = auditWorkbook_(config).some(sheet => sheet.properties.title === backupId);
    if (!backup) throw new Error('ไม่พบข้อมูลสำรอง');
    const data = auditRows_(config, backupId + '!A:A').flat();
    const metadata = JSON.parse(data[0]);
    if (metadata.sourceId !== config.sourceId || !metadata.sheets.length ||
        metadata.sheets.some(sheet => !Object.hasOwn(SHEET_COLUMNS, sheet.name))) throw new Error('ข้อมูลสำรองไม่ตรงกับไฟล์ต้นทาง');
    const current = sourceSnapshot_(config, metadata.sheets.map(sheet => sheet.name));
    if (snapshotHash_(current) !== metadata.after) throw new Error('ข้อมูลปัจจุบันเปลี่ยนจากหลังการนำเข้าครั้งนี้ จึงคืนข้อมูลจากสำเนานี้ไม่ได้');
    let offset = 1;
    const restored = current.map((sheet, i) => {
      const count = metadata.sheets[i].count;
      const rows = data.slice(offset, offset + count).map(line => JSON.parse(line));
      offset += count;
      return { ...sheet, rows };
    });
    if (snapshotHash_(restored) !== metadata.before) throw new Error('ข้อมูลสำรองไม่ครบหรือไม่ถูกต้อง');
    return applySheetChanges_(config, current, restored, {
      id: Utilities.getUuid(), email, file: backupId, size: 0, mode: 'ROLLBACK'
    });
  });
}
