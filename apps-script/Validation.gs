const SHEET_COLUMNS = {
  KPI_FACT: 'record_id indicator_id category indicator_name fiscal_year_be geo_level geo_name geo_code value unit numerator denominator data_status source_id source_url source_as_of note'.split(' '),
  RANK_FACT: 'record_id report_type disease_group_code disease_group_name fiscal_year_be geo_level geo_name geo_code value unit data_status source_url source_as_of'.split(' ')
};
const NON_NUMERIC_STATUSES = new Set(['not_collected', 'not_in_rank', 'quality_check']);
const NUMBER_COLUMNS = new Set(['fiscal_year_be', 'value', 'numerator', 'denominator']);
const OPTIONAL_COLUMNS = new Set(['note', 'numerator', 'denominator']);
const CODE_COLUMNS = new Set(['geo_code', 'disease_group_code', 'indicator_id']);

function verifiedDate_(value) {
  if (value instanceof Date && Number.isFinite(value.getTime())) value = value.toISOString().slice(0, 10);
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(value));
  if (!match || Number(match[1]) < 1900 || Number(match[1]) > 2100) return '';
  const date = new Date(value + 'T00:00:00Z');
  return Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === value ? value : '';
}

function normalizeField_(field, cell, status) {
  if (cell && (Object.hasOwn(cell, 'f') || Object.hasOwn(cell, 'F') || cell.t === 'e')) {
    throw new Error('พบสูตรหรือข้อผิดพลาดจากสูตร');
  }
  const value = cell?.v;
  if (value == null || (typeof value === 'string' && !value.trim())) {
    if (OPTIONAL_COLUMNS.has(field) || (field === 'value' && NON_NUMERIC_STATUSES.has(status))) return null;
    throw new Error('ต้องมีข้อมูล');
  }
  if (NUMBER_COLUMNS.has(field)) {
    const text = typeof value === 'string' ? value.trim() : '';
    if (typeof value !== 'number' && !/^-?(?:\d+(?:\.\d+)?|\.\d+)$/.test(text)) throw new Error('ต้องเป็นตัวเลข');
    const number = Number(typeof value === 'number' ? value : text);
    if (!Number.isFinite(number) || Math.abs(number) > Number.MAX_SAFE_INTEGER) throw new Error('ตัวเลขอยู่นอกช่วงที่รองรับ');
    if (field === 'fiscal_year_be' && (!Number.isInteger(number) || number < 2565 || number > 2569)) {
      throw new Error('ปีงบประมาณต้องอยู่ระหว่าง 2565 ถึง 2569');
    }
    if (['numerator', 'denominator'].includes(field) && number < 0) throw new Error('ต้องเป็นจำนวนตั้งแต่ศูนย์ขึ้นไป');
    return number;
  }
  if (field === 'source_as_of') {
    const date = verifiedDate_(typeof value === 'string' ? value.trim() : value);
    if (!date) throw new Error('ต้องเป็นวันที่จริงรูปแบบ YYYY-MM-DD (ค.ศ.) หรือเซลล์วันที่ Excel');
    return date;
  }
  const text = typeof value === 'string' ? value.trim() :
    (CODE_COLUMNS.has(field) && Number.isSafeInteger(value) && value >= 0 ? String(cell.w ?? value) : '');
  if (!text || text.length > 2000) throw new Error('ต้องเป็นข้อความที่ยาวไม่เกิน 2,000 อักขระ');
  if (/^[\s\u200B-\u200D\uFEFF]*[=+@\-＝＋＠－]/u.test(text) || /[\x00-\x08\x0b\x0c\x0e-\x1f]/u.test(text)) {
    throw new Error('พบข้อความที่อาจถูกนำไปตีความเป็นสูตร');
  }
  if (field === 'source_url' && !/^https:\/\/[a-z\d][a-z\d.-]*(?::\d+)?(?:[/?#][^\s<>"]*)?$/i.test(text)) {
    throw new Error('ต้องเป็นลิงก์ HTTPS');
  }
  if (field === 'geo_level' && !['COUNTRY', 'REGION', 'PROVINCE', 'DISTRICT'].includes(text.toUpperCase())) throw new Error('ระดับพื้นที่ไม่ถูกต้อง');
  if (field === 'report_type' && !['OPD', 'IPD', 'DEATH'].includes(text.toUpperCase())) throw new Error('ต้องเป็น OPD, IPD หรือ DEATH');
  if (field === 'data_status' && text.toLowerCase() !== 'verified' && !NON_NUMERIC_STATUSES.has(text.toLowerCase())) throw new Error('สถานะข้อมูลไม่ถูกต้อง');
  return field === 'geo_level' || field === 'report_type' ? text.toUpperCase() : field === 'data_status' ? text.toLowerCase() : text;
}

function readValidatedSheet_(sheet, name) {
  const cols = SHEET_COLUMNS[name];
  const range = XLSX.utils.decode_range(sheet?.['!fullref'] || sheet?.['!ref'] || 'A1');
  if (range.e.r > MAX_IMPORT_ROWS || range.e.c >= cols.length) throw new Error(name + ' มีคอลัมน์เกินกำหนดหรือเกิน ' + MAX_IMPORT_ROWS + ' แถว');
  const cellAt = (r, c) => sheet['!data']?.[r]?.[c] || sheet[XLSX.utils.encode_cell({r, c})];
  const headers = Array.from({ length: cols.length }, (_, c) => {
    const cell = cellAt(0, c);
    return cell?.f || cell?.F ? '' : String(cell?.v || '').trim();
  });
  if (new Set(headers).size !== cols.length || cols.some(column => !headers.includes(column))) {
    throw new Error(name + ' มีคอลัมน์ขาด เกิน หรือซ้ำ รายชื่อที่ต้องมีคือ ' + cols.join(', '));
  }
  const positions = cols.map(column => headers.indexOf(column));
  const statusIndex = headers.indexOf('data_status');
  const rows = [];
  const ids = new Set();
  const keys = new Set();
  const issues = [];
  let issueCount = 0;
  const add = (r, field, message) => {
    issueCount++;
    if (issues.length < 50) issues.push(name + ' แถว ' + (r + 1) + ' [' + field + '] ' + message);
  };
  for (let r = 1; r <= range.e.r; r++) {
    const cells = positions.map(c => cellAt(r, c));
    if (cells.every(cell => !cell || (cell.v == null && !cell.f && !cell.F && cell.t !== 'e'))) continue;
    const startProblems = issueCount;
    const status = String(cellAt(r, statusIndex)?.v || '').trim().toLowerCase();
    const row = cells.map((cell, i) => {
      try { return normalizeField_(cols[i], cell, status); }
      catch (error) { add(r, cols[i], error.message); return null; }
    });
    if (issueCount !== startProblems) continue;
    const get = field => row[cols.indexOf(field)];
    const metric = name === 'KPI_FACT' ? [get('indicator_id')] : [get('report_type'), get('disease_group_code')];
    const key = JSON.stringify([...metric, get('fiscal_year_be'), get('geo_level')]);
    const id = get('record_id').toLowerCase();
    if (ids.has(id) || keys.has(key)) add(r, 'record_id', 'พบรายการซ้ำในปี ระดับพื้นที่ และตัวชี้วัดเดียวกัน');
    ids.add(id);
    keys.add(key);
    rows.push(row);
  }
  if (!rows.length && !issueCount) add(1, 'record_id', 'ไม่มีแถวข้อมูลในชีต');
  return { name, columns: cols, rows, issues, issueCount };
}
