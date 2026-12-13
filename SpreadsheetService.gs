const DATABASE_PROPERTY_KEY_ = 'DATABASE_SPREADSHEET_ID';
const LEGACY_USERS_HEADERS_ = [
  'userId', 'passwordHash', 'salt', 'role', 'playerId', 'displayName',
  'active', 'createdAt', 'updatedAt'
];
const LEGACY_INJURIES_HEADERS_ = [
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

const SHEET_SCHEMAS_ = {
  Users: [
    'userId', 'passwordHash', 'salt', 'role', 'playerId', 'displayName',
    'active', 'createdAt', 'updatedAt', 'mustChangePassword', 'credentialVersion'
  ],
  Players: [
    'playerId', 'playerName', 'jerseyNumber', 'position', 'active',
    'createdAt', 'updatedAt'
  ],
  Injuries: [
    'injuryId', 'playerId', 'injuryDate', 'injuryName', 'bodyPart',
    'symptoms', 'occurrence', 'impact', 'playStatus', 'restStartDate',
    'restEndDate', 'practiceReturnDate', 'matchReturnDate',
    'normalReturnDate', 'recoveryDate', 'recoveryStatus',
    'hospitalVisited', 'hospitalName', 'visitDate', 'department',
    'diagnosis', 'examination', 'treatment', 'medication', 'followUp',
    'nextVisitDate', 'currentStatus', 'painLevel', 'currentImpact',
    'currentAbility', 'restrictedMovement', 'playerComment', 'createdAt',
    'updatedAt', 'updatedBy', 'affectedIn2026', 'clientRequestId'
  ],
  TrainerActions: [
    'actionId', 'injuryId', 'playerId', 'trainerName', 'actionDate',
    'firstAid', 'icing', 'taping', 'stretching', 'massage',
    'rehabilitation', 'trainingRestriction', 'menuChange', 'otherAction',
    'comment', 'createdAt', 'updatedAt'
  ],
  AccessLogs: ['timestamp', 'userId', 'action', 'targetId', 'result']
};

function initializeDatabase_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const properties = PropertiesService.getScriptProperties();
    const spreadsheetId = properties.getProperty(DATABASE_PROPERTY_KEY_);
    const spreadsheet = spreadsheetId
      ? SpreadsheetApp.openById(spreadsheetId)
      : SpreadsheetApp.create('サッカー選手 怪我管理システム 2026');

    Object.keys(SHEET_SCHEMAS_).forEach(function (sheetName) {
      ensureSheetSchema_(spreadsheet, sheetName, SHEET_SCHEMAS_[sheetName]);
    });

    if (!spreadsheetId) {
      removeUnusedDefaultSheet_(spreadsheet);
      properties.setProperty(DATABASE_PROPERTY_KEY_, spreadsheet.getId());
    }

    return {
      spreadsheetId: spreadsheet.getId(),
      spreadsheetUrl: spreadsheet.getUrl(),
      sheetNames: Object.keys(SHEET_SCHEMAS_)
    };
  } finally {
    lock.releaseLock();
  }
}

function ensureSheetSchema_(spreadsheet, sheetName, headers) {
  const sheet = spreadsheet.getSheetByName(sheetName) || spreadsheet.insertSheet(sheetName);
  if (sheet.getMaxColumns() < headers.length) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      headers.length - sheet.getMaxColumns()
    );
  }

  const firstRow = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    return;
  }

  if ((sheetName === 'Users' && migrateLegacyUsersSheet_(sheet, firstRow)) ||
      (sheetName === 'Injuries' && migrateLegacyInjuriesSheet_(sheet, firstRow))) {
    return;
  }

  const matchesSchema = headers.every(function (header, index) {
    return firstRow[index] === header;
  });
  if (!matchesSchema) {
    throw new Error(
      'シート「' + sheetName + '」の1行目が想定スキーマと一致しません。データを確認してください。'
    );
  }
}

function migrateLegacyUsersSheet_(sheet, firstRow) {
  if (sheet.getLastColumn() > SHEET_SCHEMAS_.Users.length) {
    return false;
  }
  const legacyMatches = LEGACY_USERS_HEADERS_.every(function (header, index) {
    return firstRow[index] === header;
  });
  const unusedColumns = firstRow.slice(LEGACY_USERS_HEADERS_.length).every(function (value) {
    return value === '';
  });
  if (!legacyMatches || !unusedColumns) {
    return false;
  }

  const addedHeaders = SHEET_SCHEMAS_.Users.slice(LEGACY_USERS_HEADERS_.length);
  const startColumn = LEGACY_USERS_HEADERS_.length + 1;
  sheet.getRange(1, startColumn, 1, addedHeaders.length).setValues([addedHeaders]);
  const dataRows = sheet.getLastRow() - 1;
  if (dataRows > 0) {
    const defaults = Array.from({ length: dataRows }, function () {
      return [false, 1];
    });
    sheet.getRange(2, startColumn, dataRows, addedHeaders.length).setValues(defaults);
  }
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, SHEET_SCHEMAS_.Users.length).setFontWeight('bold');
  return true;
}

function migrateLegacyInjuriesSheet_(sheet, firstRow) {
  if (sheet.getLastColumn() > SHEET_SCHEMAS_.Injuries.length) {
    return false;
  }
  const legacyMatches = LEGACY_INJURIES_HEADERS_.every(function (header, index) {
    return firstRow[index] === header;
  });
  const unusedColumns = firstRow.slice(LEGACY_INJURIES_HEADERS_.length).every(function (value) {
    return value === '';
  });
  if (!legacyMatches || !unusedColumns) {
    return false;
  }

  const addedHeaders = SHEET_SCHEMAS_.Injuries.slice(LEGACY_INJURIES_HEADERS_.length);
  const startColumn = LEGACY_INJURIES_HEADERS_.length + 1;
  sheet.getRange(1, startColumn, 1, addedHeaders.length).setValues([addedHeaders]);
  const dataRows = sheet.getLastRow() - 1;
  if (dataRows > 0) {
    const records = sheet.getRange(2, 1, dataRows, LEGACY_INJURIES_HEADERS_.length)
      .getValues();
    const defaults = records.map(function (row) {
      const injuryDate = row[2];
      const year = injuryDate instanceof Date
        ? Utilities.formatDate(injuryDate, 'Asia/Tokyo', 'yyyy')
        : String(injuryDate || '').slice(0, 4);
      return [year === '2026', ''];
    });
    sheet.getRange(2, startColumn, dataRows, addedHeaders.length).setValues(defaults);
  }
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, SHEET_SCHEMAS_.Injuries.length).setFontWeight('bold');
  return true;
}

function removeUnusedDefaultSheet_(spreadsheet) {
  const defaultSheet = spreadsheet.getSheetByName('Sheet1');
  if (defaultSheet && defaultSheet.getLastRow() === 0) {
    spreadsheet.deleteSheet(defaultSheet);
  }
}

function getDatabaseSpreadsheet_() {
  const spreadsheetId = PropertiesService.getScriptProperties()
    .getProperty(DATABASE_PROPERTY_KEY_);
  if (!spreadsheetId) {
    throw new Error('データベースが未初期化です。initializeDatabase_ を実行してください。');
  }
  return SpreadsheetApp.openById(spreadsheetId);
}
