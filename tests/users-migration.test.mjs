import assert from 'node:assert/strict';
import fs from 'node:fs';
import test from 'node:test';
import vm from 'node:vm';

class MockSheet {
  constructor(rows) {
    this.rows = rows.map(row => row.slice());
    this.maxColumns = 26;
  }

  getMaxColumns() {
    return this.maxColumns;
  }

  getLastColumn() {
    return Math.max(...this.rows.map(row => row.length));
  }

  insertColumnsAfter(_after, count) {
    this.maxColumns += count;
  }

  getLastRow() {
    for (let index = this.rows.length - 1; index >= 0; index--) {
      if (this.rows[index].some(value => value !== '' && value !== undefined)) {
        return index + 1;
      }
    }
    return 0;
  }

  getRange(row, column, rowCount, columnCount) {
    return {
      getValues: () => Array.from({ length: rowCount }, (_, rowOffset) =>
        Array.from({ length: columnCount }, (_, columnOffset) =>
          this.rows[row - 1 + rowOffset]?.[column - 1 + columnOffset] ?? ''
        )
      ),
      setValues: values => values.forEach((value, rowOffset) => {
        this.rows[row - 1 + rowOffset] ??= [];
        value.forEach((cell, columnOffset) => {
          this.rows[row - 1 + rowOffset][column - 1 + columnOffset] = cell;
        });
      }),
      setFontWeight() {}
    };
  }

  setFrozenRows() {}
}

function createSchemaContext() {
  const context = {};
  vm.createContext(context);
  vm.runInContext(fs.readFileSync('SpreadsheetService.gs', 'utf8'), context);
  return context;
}

test('adds password recovery fields to legacy Users rows without changing existing data', () => {
  const context = createSchemaContext();
  const legacyHeaders = [
    'userId', 'passwordHash', 'salt', 'role', 'playerId', 'displayName',
    'active', 'createdAt', 'updatedAt'
  ];
  const legacyRow = [
    'player.one', 'stored-hash', 'stored-salt', 'player', 'p-001',
    '選手A', true, 'created', 'updated'
  ];
  const sheet = new MockSheet([legacyHeaders, legacyRow]);
  const spreadsheet = { getSheetByName: () => sheet };
  const expectedHeaders = [
    ...legacyHeaders, 'mustChangePassword', 'credentialVersion'
  ];

  context.ensureSheetSchema_(spreadsheet, 'Users', expectedHeaders);
  assert.deepEqual(sheet.rows[0].slice(0, expectedHeaders.length), expectedHeaders);
  assert.deepEqual(sheet.rows[1].slice(0, legacyRow.length), legacyRow);
  assert.deepEqual(sheet.rows[1].slice(legacyHeaders.length), [false, 1]);

  context.ensureSheetSchema_(spreadsheet, 'Users', expectedHeaders);
  assert.deepEqual(sheet.rows[1].slice(legacyHeaders.length), [false, 1]);
});

test('does not migrate a Users sheet with unexpected existing columns', () => {
  const context = createSchemaContext();
  const legacyHeaders = [
    'userId', 'passwordHash', 'salt', 'role', 'playerId', 'displayName',
    'active', 'createdAt', 'updatedAt'
  ];
  const sheet = new MockSheet([
    [...legacyHeaders, 'unexpected'],
    ['player.one', 'stored-hash', 'stored-salt', 'player', 'p-001', '選手A', true, 'created', 'updated', 'keep']
  ]);
  const before = sheet.rows.map(row => row.slice());
  const spreadsheet = { getSheetByName: () => sheet };
  const expectedHeaders = [
    ...legacyHeaders, 'mustChangePassword', 'credentialVersion'
  ];

  assert.throws(
    () => context.ensureSheetSchema_(spreadsheet, 'Users', expectedHeaders),
    /スキーマと一致しません/
  );
  assert.deepEqual(sheet.rows, before);
});

test('does not migrate when a legacy Users sheet has values beyond the recovery fields', () => {
  const context = createSchemaContext();
  const legacyHeaders = [
    'userId', 'passwordHash', 'salt', 'role', 'playerId', 'displayName',
    'active', 'createdAt', 'updatedAt'
  ];
  const sheet = new MockSheet([
    [...legacyHeaders, '', '', 'custom-data'],
    ['player.one', 'stored-hash', 'stored-salt', 'player', 'p-001', '選手A', true, 'created', 'updated', '', '', 'preserve']
  ]);
  const before = sheet.rows.map(row => row.slice());
  const spreadsheet = { getSheetByName: () => sheet };
  const expectedHeaders = [
    ...legacyHeaders, 'mustChangePassword', 'credentialVersion'
  ];

  assert.throws(
    () => context.ensureSheetSchema_(spreadsheet, 'Users', expectedHeaders),
    /スキーマと一致しません/
  );
  assert.deepEqual(sheet.rows, before);
});

test('adds 2026 relevance and idempotency fields to legacy injury rows safely', () => {
  const context = createSchemaContext();
  context.Date = Date;
  context.Utilities = {
    formatDate: (_date, _timezone, _pattern) => '2025'
  };
  const headers = [
    'injuryId', 'playerId', 'injuryDate', 'injuryName', 'bodyPart',
    'symptoms', 'occurrence', 'impact', 'playStatus', 'restStartDate',
    'restEndDate', 'practiceReturnDate', 'matchReturnDate',
    'normalReturnDate', 'recoveryDate', 'recoveryStatus',
    'hospitalVisited', 'hospitalName', 'visitDate', 'department',
    'diagnosis', 'examination', 'treatment', 'medication', 'followUp',
    'nextVisitDate', 'currentStatus', 'painLevel', 'currentImpact',
    'currentAbility', 'restrictedMovement', 'playerComment', 'createdAt',
    'updatedAt', 'updatedBy'
  ];
  const inYearRecord = Array(headers.length).fill('');
  inYearRecord[0] = 'injury-2026';
  inYearRecord[2] = '2026-04-02';
  const historicalRecord = Array(headers.length).fill('');
  historicalRecord[0] = 'injury-2025';
  historicalRecord[2] = new Date('2025-11-02T00:00:00Z');
  const sheet = new MockSheet([headers, inYearRecord, historicalRecord]);
  const spreadsheet = { getSheetByName: () => sheet };
  const expectedHeaders = [
    ...headers, 'affectedIn2026', 'clientRequestId'
  ];

  context.ensureSheetSchema_(spreadsheet, 'Injuries', expectedHeaders);
  assert.deepEqual(sheet.rows[0].slice(0, expectedHeaders.length), expectedHeaders);
  assert.deepEqual(sheet.rows[1].slice(headers.length), [true, '']);
  assert.deepEqual(sheet.rows[2].slice(headers.length), [false, '']);
  assert.equal(sheet.rows[1][0], 'injury-2026');
  assert.equal(sheet.rows[2][0], 'injury-2025');
});
