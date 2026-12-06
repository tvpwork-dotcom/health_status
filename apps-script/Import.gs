function assertXlsxArchive_(bytes) {
  const u16 = offset => bytes[offset] + bytes[offset + 1] * 256;
  const u32 = offset => u16(offset) + u16(offset + 2) * 65536;
  let footer = bytes.length - 22;
  while (footer >= Math.max(0, bytes.length - 65557) &&
         (u32(footer) !== 0x06054b50 || footer + 22 + u16(footer + 20) !== bytes.length)) footer--;
  if (footer < 0 || u32(footer) !== 0x06054b50 || u16(footer + 4) || u16(footer + 6)) {
    throw new Error('โครงสร้างไฟล์ .xlsx ไม่ถูกต้อง');
  }
  const entries = u16(footer + 10);
  let offset = u32(footer + 16);
  if (!entries || entries > 3000 || offset + u32(footer + 12) !== footer) throw new Error('โครงสร้างไฟล์ .xlsx ไม่ถูกต้อง');
  let workbook = false;
  let uncompressed = 0;
  for (let i = 0; i < entries; i++) {
    if (offset + 46 > footer || u32(offset) !== 0x02014b50 || (u16(offset + 8) & 1)) {
      throw new Error('ไฟล์ .xlsx เสียหายหรือเข้ารหัส');
    }
    const length = u16(offset + 28);
    const next = offset + 46 + length + u16(offset + 30) + u16(offset + 32);
    uncompressed += u32(offset + 24);
    if (next > footer || uncompressed > 64 * 1024 * 1024) throw new Error('ไฟล์ .xlsx มีข้อมูลหลังคลายบีบอัดเกินขนาดที่รองรับ');
    const name = String.fromCharCode(...bytes.subarray(offset + 46, offset + 46 + Math.min(length, 32)));
    if (name === 'xl/workbook.xml') workbook = true;
    offset = next;
  }
  if (!workbook || offset !== footer) throw new Error('ไฟล์ ZIP นี้ไม่ใช่สมุดงาน Excel .xlsx');
}

function readExcelUpload_(file) {
  if (!file || typeof file.name !== 'string' || file.name.length > 200 || !/\.(xlsx|xls)$/i.test(file.name) ||
      /[\\/\u0000-\u001f]/.test(file.name)) throw new Error('กรุณาเลือกไฟล์ Excel .xlsx หรือ .xls');
  const base64 = file.base64;
  if (typeof base64 !== 'string' || base64.length > 4 * Math.ceil(MAX_EXCEL_BYTES / 3) ||
      base64.length % 4 || !/^[A-Za-z0-9+/]+={0,2}$/.test(base64)) throw new Error('ไฟล์ว่าง ไม่ถูกต้อง หรือมีขนาดเกิน 8 MB');
  const signed = Utilities.base64Decode(base64);
  if (!signed.length || signed.length > MAX_EXCEL_BYTES) throw new Error('ไฟล์มีขนาดเกิน 8 MB');
  const bytes = Uint8Array.from(signed);
  const xlsx = file.name.toLowerCase().endsWith('.xlsx');
  const signature = xlsx ? [80, 75, 3, 4] : [208, 207, 17, 224, 161, 177, 26, 225];
  if (!signature.every((value, i) => bytes[i] === value)) throw new Error('ชนิดไฟล์ไม่ตรงกับนามสกุล Excel');
  if (xlsx) assertXlsxArchive_(bytes);
  if (typeof XLSX === 'undefined') throw new Error('ยังไม่ได้ติดตั้ง VendorSheetJS.gs ใน Apps Script');
  let metadata;
  let workbook;
  try {
    metadata = XLSX.read(bytes, { type: 'array', bookSheets: true });
    const names = Object.keys(SHEET_COLUMNS).filter(name => metadata.SheetNames.includes(name));
    if (!names.length) throw new Error('missing');
    workbook = XLSX.read(bytes, { type: 'array', sheets: names, sheetRows: MAX_IMPORT_ROWS + 2, cellDates: true, cellFormula: true });
  } catch (error) {
    throw new Error(error.message === 'missing' ? 'ไฟล์ต้องมีชีต KPI_FACT หรือ RANK_FACT' : 'เปิดไฟล์ Excel ไม่สำเร็จ');
  }
  const tabs = Object.keys(SHEET_COLUMNS).filter(name => metadata.SheetNames.includes(name))
    .map(name => readValidatedSheet_(workbook.Sheets[name], name));
  return { name: file.name, size: bytes.length, hash: digest_(signed), tabs };
}

function sourceSnapshot_(config, names) {
  const source = Sheets.Spreadsheets.get(config.sourceId, {
    ranges: names.map(name => "'" + name + "'"),
    fields: 'sheets(properties(sheetId,title,gridProperties(rowCount)),data(rowData(values(userEnteredValue))))'
  });
  return names.map(name => {
    const sheet = source.sheets?.find(value => value.properties.title === name);
    const data = sheet?.data?.[0]?.rowData || [];
    const columns = SHEET_COLUMNS[name];
    if (JSON.stringify(data[0]?.values?.map(cell => cell.userEnteredValue?.stringValue || '')) !== JSON.stringify(columns)) {
      throw new Error('หัวคอลัมน์ Google Sheets ของ ' + name + ' ไม่ตรงกับโครงสร้างที่รองรับ');
    }
    const rows = data.slice(1).map(row => {
      if (row.values?.slice(columns.length).some(cell => cell.userEnteredValue)) throw new Error(name + ' มีข้อมูลนอกคอลัมน์ที่กำหนด');
      return columns.map((_, i) => row.values?.[i]?.userEnteredValue || null);
    });
    while (rows.length && rows[rows.length - 1].every(cell => !cell)) rows.pop();
    return { name, id: sheet.properties.sheetId, gridRows: sheet.properties.gridProperties.rowCount, rows };
  });
}

function sheetValue_(value) {
  if (value === null) return null;
  if (typeof value === 'number') return { numberValue: value };
  if (typeof value === 'boolean') return { boolValue: value };
  return { stringValue: String(value) };
}

function snapshotHash_(snapshots) {
  return digest_(JSON.stringify(snapshots.map(sheet => [sheet.name, sheet.id, sheet.rows])));
}

function desiredSnapshot_(original, tabs) {
  return original.map((sheet, i) => ({ ...sheet, rows: tabs[i].rows.map(row => row.map(sheetValue_)) }));
}

function previewExcel(token, file) {
  requireAdmin_(token);
  const cache = CacheService.getUserCache();
  cache.remove('preview:' + token);
  const excel = readExcelUpload_(file);
  const issueCount = excel.tabs.reduce((total, tab) => total + tab.issueCount, 0);
  if (issueCount) return { issueCount, issues: excel.tabs.flatMap(tab => tab.issues).slice(0, 50), tabs: [] };
  const config = settings_();
  const source = sourceSnapshot_(config, excel.tabs.map(tab => tab.name));
  const before = snapshotHash_(source);
  const changed = before !== snapshotHash_(desiredSnapshot_(source, excel.tabs));
  const id = Utilities.getUuid();
  const result = {
    id, fileName: excel.name, size: excel.size, issueCount: 0, issues: [], canCommit: config.sheetUpdates && changed,
    tabs: excel.tabs.map((tab, i) => ({ name: tab.name, columns: tab.columns, rows: tab.rows, oldCount: source[i].rows.length }))
  };
  if (JSON.stringify(result).length > 5 * 1024 * 1024) throw new Error('จำนวนข้อมูลหรือความยาวข้อความในไฟล์เกินขนาดที่รองรับ');
  requireAdmin_(token);
  cache.put('preview:' + token, JSON.stringify({ id, hash: excel.hash, fileName: excel.name, before }), PREVIEW_SECONDS);
  return result;
}

function cancelPreview(token) {
  requireAdmin_(token);
  CacheService.getUserCache().remove('preview:' + token);
  return true;
}

function commitExcel(token, previewId, file, confirmed) {
  requireAdmin_(token);
  if (confirmed !== true) throw new Error('กรุณายืนยันการแทนที่ข้อมูล');
  const config = settings_();
  if (!config.sheetUpdates) throw new Error('ยังไม่ได้เปิดสิทธิ์อัปเดต Google Sheets');
  const excel = readExcelUpload_(file);
  if (excel.tabs.some(tab => tab.issueCount)) throw new Error('ไฟล์ไม่ผ่านการตรวจสอบ');
  return withImportLock_(() => {
    const email = requireAdmin_(token);
    const cache = CacheService.getUserCache();
    const preview = JSON.parse(cache.get('preview:' + token) || 'null');
    if (!preview || preview.id !== previewId || preview.hash !== excel.hash || preview.fileName !== excel.name) {
      throw new Error('ตัวอย่างหมดอายุหรือมีการเปลี่ยนไฟล์ กรุณาตรวจสอบไฟล์อีกครั้ง');
    }
    const before = sourceSnapshot_(config, excel.tabs.map(tab => tab.name));
    if (snapshotHash_(before) !== preview.before) throw new Error('ข้อมูล Google Sheets เปลี่ยนหลังเปิดตัวอย่าง กรุณาตรวจสอบอีกครั้ง');
    const after = desiredSnapshot_(before, excel.tabs);
    if (snapshotHash_(before) === snapshotHash_(after)) throw new Error('ข้อมูลไฟล์นี้ตรงกับข้อมูลที่มีอยู่แล้ว');
    const receipt = applySheetChanges_(config, before, after, { id: preview.id, email, file: excel.name, size: excel.size, mode: 'UPDATE' });
    cache.remove('preview:' + token);
    return receipt;
  });
}
