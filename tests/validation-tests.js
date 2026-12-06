import assert from 'node:assert/strict';
import { createHash, randomUUID } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { test } from 'node:test';
import { createContext, runInContext } from 'node:vm';

const XLSX = createRequire(import.meta.url)('xlsx');
const KPI = 'record_id indicator_id category indicator_name fiscal_year_be geo_level geo_name geo_code value unit numerator denominator data_status source_id source_url source_as_of note'.split(' ');
const RANK = 'record_id report_type disease_group_code disease_group_name fiscal_year_be geo_level geo_name geo_code value unit data_status source_url source_as_of'.split(' ');
const kpiRow = ['test-a','TEST','ทดสอบ','ตัวอย่างสรุป',2569,'DISTRICT','แม่สะเรียง','5804',42,'ราย',null,null,'verified','TEST','https://example.org/data','2026-01-04',null];
const rankRow = ['OPD_01_2569','OPD','01','ตัวอย่างสรุป',2569,'DISTRICT','แม่สะเรียง','5804',4,'ราย','verified','https://example.org/data','2026-01-04'];
const sourceId = 'source-spreadsheet-for-test';
const auditId = 'audit-spreadsheet-for-test';
const admin = 'fixture-admin@gmail.com';
const contents = ['Code','Auth','Validation','Import','Backup'].map(file =>
  readFileSync(new URL(`../apps-script/${file}.gs`, import.meta.url), 'utf8')).join('\n');

function file({ type = 'xlsx', tabs = { KPI_FACT: [KPI, kpiRow], RANK_FACT: [RANK, rankRow] }, formula } = {}) {
  const book = XLSX.utils.book_new();
  for (const [name, data] of Object.entries(tabs)) {
    const sheet = XLSX.utils.aoa_to_sheet(data);
    if (formula && name === 'KPI_FACT') sheet.I2 = { t: 'n', v: 42, f: '6*7' };
    XLSX.utils.book_append_sheet(book, sheet, name);
  }
  return { name: 'fixture.' + type, base64: XLSX.write(book, { type: 'base64', bookType: type }) };
}

function harness({ enabled = true, shared = false } = {}) {
  let identity = admin;
  let locked = false;
  let onWrite = '';
  let sourceWrites = 0;
  const cache = new Map();
  const audit = new Map();
  const source = new Map([
    ['KPI_FACT', { id: 1295501509, rows: [KPI, kpiRow.map((value, i) => i === 8 ? 13 : value), kpiRow.map((value, i) => i === 0 ? 'old-secondary' : value)] }],
    ['RANK_FACT', { id: 1815666960, rows: [RANK, rankRow.map((value, i) => i === 8 ? 2 : value)] }]
  ]);
  const wrap = value => value === null ? {} : { userEnteredValue: typeof value === 'number' ? { numberValue: value } : { stringValue: value } };
  const unwrap = cell => Object.values(cell.userEnteredValue || {})[0] ?? null;
  const properties = { ADMIN_EMAILS: admin, SPREADSHEET_ID: sourceId, AUDIT_SPREADSHEET_ID: auditId, ENABLE_SHEET_UPDATES: String(enabled) };
  const sheets = {
    get(id, opts) {
      if (id === auditId) {
        return { sheets: [...audit].map(([title, sheet]) => ({ properties: { title, sheetId: sheet.id } })) };
      }
      assert.equal(id, sourceId);
      assert.equal([...opts.fields].filter(c => c === '(').length, [...opts.fields].filter(c => c === ')').length);
      return { sheets: opts.ranges.map(range => {
        const title = range.replaceAll("'", '');
        const tab = source.get(title);
        return { properties: { sheetId: tab.id, title, gridProperties: { rowCount: 100 } },
          data: [{ rowData: tab.rows.map(row => ({ values: row.map(wrap) })) }] };
      }) };
    },
    Values: {
      get(id, range) {
        assert.equal(id, auditId);
        const [, title, startColumn, startRow, endColumn, endRow] = /^(\w+)!([A-Z])(\d*):([A-Z])(\d*)$/.exec(range);
        const rows = audit.get(title).rows;
        return { values: rows.slice(Number(startRow || 1) - 1, Number(endRow || rows.length))
          .map(row => row.slice(startColumn.charCodeAt(0) - 65, endColumn.charCodeAt(0) - 64)) };
      },
      batchUpdate({ valueInputOption, data }, id) {
        assert.equal(id, auditId);
        assert.equal(valueInputOption, 'RAW');
        for (const { range, values } of data) {
          const row = Number(/^IMPORT_LOG!J(\d+):K\d+$/.exec(range)[1]);
          audit.get('IMPORT_LOG').rows[row - 1].splice(9, 2, ...values[0]);
        }
      }
    },
    batchUpdate({ requests }, id) {
      if (id === auditId) {
        for (const request of requests) {
          if (request.addSheet) {
            const { title, sheetId } = request.addSheet.properties;
            audit.set(title, { id: sheetId, rows: [] });
          } else {
            const update = request.updateCells || request.appendCells;
            const tab = [...audit.values()].find(sheet => sheet.id === (update.sheetId || update.start?.sheetId));
            tab.rows.push(...update.rows.map(row => row.values.map(unwrap)));
          }
        }
        return;
      }
      assert.ok(locked);
      sourceWrites++;
      if (onWrite === 'before') throw new Error('simulated atomic rejection');
      for (const { updateCells } of requests) {
        if (!updateCells) continue;
        const { range, rows } = updateCells;
        const tab = [...source.values()].find(sheet => sheet.id === range.sheetId);
        tab.rows = [tab.rows[0], ...rows.map(row => row.values.map(unwrap))];
      }
      if (onWrite === 'after') throw new Error('simulated timeout after commit');
    }
  };
  const context = createContext({ XLSX, Date, Uint8Array,
    Session: { getActiveUser: () => ({ getEmail: () => identity }) },
    CacheService: { getUserCache: () => ({ get: key => cache.get(key), put: (key, value) => cache.set(key, value),
      remove: key => cache.delete(key), removeAll: keys => keys.forEach(key => cache.delete(key)) }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: key => properties[key] }) },
    Utilities: { base64Decode: value => [...Buffer.from(value, 'base64')], base64EncodeWebSafe: bytes => Buffer.from(bytes).toString('base64url'),
      computeDigest: (_algorithm, value) => createHash('sha256').update(Array.isArray(value) ? Buffer.from(value) : value).digest(),
      DigestAlgorithm: { SHA_256: 'SHA-256' }, getUuid: randomUUID },
    Sheets: { Spreadsheets: sheets },
    LockService: { getScriptLock: () => ({ tryLock: () => (locked = true), releaseLock: () => { locked = false; } }) },
    Drive: { Files: { get: () => ({ mimeType: 'application/vnd.google-apps.spreadsheet' }) },
      Permissions: { list: () => ({ permissions: [{ type: 'user', role: 'owner', emailAddress: admin }, ...(shared ? [{ type: 'anyone' }] : [])] }) } }
  });
  runInContext(contents, context);
  return { app: context, source, audit, identity: value => { identity = value; }, fail: where => { onWrite = where; }, writes: () => sourceWrites };
}

test('missing identity and a Gmail outside the allowlist are denied on every admin operation', () => {
  const h = harness();
  assert.equal(h.app.startAdminSession().email, admin);
  const { token } = h.app.startAdminSession();
  for (const email of ['', 'viewer@gmail.com']) {
    h.identity(email);
    for (const name of ['startAdminSession','importHistory','previewExcel','commitExcel','rollbackImport','cancelPreview','logout']) {
      assert.throws(() => h.app[name](token), /ไม่มีสิทธิ์แอดมิน/);
    }
  }
  assert.equal(h.writes(), 0);
});

test('both Excel formats validate and preview without any Sheet writes; cancellation and logout invalidate the preview', () => {
  const h = harness();
  const { token } = h.app.startAdminSession();
  for (const type of ['xlsx', 'xls']) {
    const workbook = file({ type });
    const p = h.app.previewExcel(token, workbook);
    assert.equal(p.issueCount, 0, JSON.stringify(p.issues));
    assert.equal(p.tabs.length, 2);
    assert.equal(p.tabs[1].rows[0][2], '01');
    h.app.cancelPreview(token);
    assert.throws(() => h.app.commitExcel(token, p.id, workbook, true), /ตัวอย่างหมดอายุ/);
  }
  assert.equal(h.writes(), 0);
  assert.equal(h.audit.size, 0);
  h.app.logout(token);
  assert.throws(() => h.app.importHistory(token), /ออกจากระบบ/);
});

test('validation rejects wrong formats, schemas, duplicates, dates, years, blanks, and formulas', () => {
  const h = harness();
  const { token } = h.app.startAdminSession();
  const preview = workbook => h.app.previewExcel(token, workbook);
  assert.throws(() => preview({ name: 'fixture.xlsx', base64: Buffer.from('plain CSV').toString('base64') }), /ชนิดไฟล์/);
  assert.throws(() => preview(file({ tabs: { OTHER: [KPI, kpiRow] } })), /ต้องมีชีต/);
  assert.throws(() => preview(file({ tabs: { KPI_FACT: [[...KPI.slice(0,-1), 'unknown'], kpiRow] } })), /คอลัมน์/);
  assert.match(preview(file({ formula: true })).issues.join(), /สูตร/);
  assert.match(preview(file({ tabs: { KPI_FACT: [KPI, kpiRow, kpiRow] } })).issues.join(), /ซ้ำ/);
  for (const [column, value] of [[4,2570],[8,'invalid'],[8,null],[15,'2026-02-31'],[16,'=IMPORTXML("x","y")']]) {
    const row = kpiRow.map((original, i) => i === column ? value : original);
    assert.ok(preview(file({ tabs: { KPI_FACT: [KPI, row] } })).issueCount > 0);
  }
  assert.equal(h.audit.size, 0);
});

test('update needs confirmation, verifies the prior state, writes once, logs privately, and restores both tabs', () => {
  const h = harness();
  const { token } = h.app.startAdminSession();
  const workbook = file();
  const p = h.app.previewExcel(token, workbook);
  assert.throws(() => h.app.commitExcel(token, p.id, workbook, false), /ยืนยัน/);
  h.source.get('KPI_FACT').rows[1][8] = 27;
  assert.throws(() => h.app.commitExcel(token, p.id, workbook, true), /เปลี่ยนหลังเปิดตัวอย่าง/);
  const p2 = h.app.previewExcel(token, workbook);
  const result = h.app.commitExcel(token, p2.id, workbook, true);
  assert.equal(h.source.get('KPI_FACT').rows.length, 2);
  assert.equal(h.source.get('KPI_FACT').rows[1][8], 42);
  assert.equal(h.source.get('RANK_FACT').rows[1][8], 4);
  assert.equal(h.source.get('KPI_FACT').id, 1295501509);
  assert.equal(h.source.get('RANK_FACT').id, 1815666960);
  assert.equal(h.app.importHistory(token).length, 2);
  assert.equal(h.app.importHistory(token)[0][9], 'SUCCESS');
  assert.equal(h.app.importHistory(token)[0][11], result.backupId);
  assert.throws(() => h.app.commitExcel(token, p2.id, workbook, true), /ตัวอย่างหมดอายุ/);
  assert.equal(h.app.previewExcel(token, workbook).canCommit, false);
  assert.equal(h.writes(), 1);
  h.app.rollbackImport(token, result.backupId, true);
  assert.equal(h.source.get('KPI_FACT').rows[1][8], 27);
  assert.equal(h.source.get('KPI_FACT').rows.length, 3);
  assert.equal(h.source.get('RANK_FACT').rows[1][8], 2);
  assert.equal(h.app.importHistory(token)[0][8], 'ROLLBACK');
});

test('a public audit destination is rejected; atomic failures and ambiguous success are recorded correctly', () => {
  for (const scenario of ['public', 'before', 'after']) {
    const h = harness({ shared: scenario === 'public' });
    const { token } = h.app.startAdminSession();
    const workbook = file();
    const p = h.app.previewExcel(token, workbook);
    h.fail(scenario);
    if (scenario === 'public') {
      assert.throws(() => h.app.commitExcel(token, p.id, workbook, true), /Restricted/);
      assert.equal(h.writes(), 0);
    } else if (scenario === 'before') {
      assert.throws(() => h.app.commitExcel(token, p.id, workbook, true), /Batch Update/);
      assert.equal(h.source.get('KPI_FACT').rows[1][8], 13);
      assert.equal(h.app.importHistory(token)[0][9], 'FAILED');
    } else {
      h.app.commitExcel(token, p.id, workbook, true);
      assert.equal(h.source.get('KPI_FACT').rows[1][8], 42);
      assert.equal(h.app.importHistory(token)[0][9], 'SUCCESS');
    }
  }
});
