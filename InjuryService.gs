const INJURY_BODY_PARTS_ = [
  '頭・首', '肩', '腕・肘・手', '胸・腹部', '腰・背中', '股関節',
  '太もも', '膝', 'ふくらはぎ', '足首', '足・足指', 'その他'
];

const INJURY_PLAY_STATUSES_ = [
  '怪我をした後もプレーを続けた',
  '一部制限してプレーを続けた',
  '途中でプレーを中止した',
  '休養した'
];

const INJURY_CURRENT_STATUSES_ = [
  '完治', 'ほぼ回復', '改善傾向', '違和感が残っている',
  '痛みが残っている', '治療中', 'リハビリ中', '再発した', 'その他'
];

const INJURY_TEXT_LIMITS_ = {
  injuryName: 100,
  symptoms: 2000,
  occurrence: 2000,
  impact: 2000,
  recoveryStatus: 200,
  hospitalName: 200,
  department: 100,
  diagnosis: 2000,
  examination: 2000,
  treatment: 2000,
  medication: 1000,
  followUp: 500,
  currentImpact: 2000,
  currentAbility: 2000,
  restrictedMovement: 2000,
  playerComment: 2000
};

function listMyInjuries(token) {
  const user = requirePlayer_(token);
  const records = readInjuryRows_().filter(function (item) {
    return item.record.playerId === user.playerId;
  }).map(function (item) {
    return item.record;
  }).sort(function (left, right) {
    return right.injuryDate.localeCompare(left.injuryDate);
  });

  logAccess_(user.userId, 'injury_list', '', 'success');
  return {
    ok: true,
    totalCount: records.length,
    activeCount: records.filter(isActiveInjury_).length,
    injuries: records.map(function (record) {
      return {
        injuryId: record.injuryId,
        injuryDate: record.injuryDate,
        injuryName: record.injuryName,
        bodyPart: record.bodyPart,
        currentStatus: record.currentStatus,
        hospitalVisited: record.hospitalVisited
      };
    })
  };
}

function getMyInjury(token, injuryId) {
  const user = requirePlayer_(token);
  const record = findInjuryById_(injuryId);
  if (!record || record.playerId !== user.playerId) {
    logAccess_(
      user.userId,
      'injury_view',
      typeof injuryId === 'string' ? injuryId.slice(0, 128) : '',
      'failure'
    );
    return { ok: false, message: '怪我情報が見つかりません。' };
  }
  logAccess_(user.userId, 'injury_view', record.injuryId, 'success');
  return { ok: true, injury: publicInjuryRecord_(record) };
}

function saveMyInjury(token, input, requestId) {
  const user = requirePlayer_(token);
  const injuryId = input && typeof input.injuryId === 'string'
    ? input.injuryId.trim()
    : '';
  const isUpdate = injuryId !== '';
  if (isUpdate && !/^[a-zA-Z0-9_-]{1,128}$/.test(injuryId)) {
    return { ok: false, message: '怪我情報IDが不正です。' };
  }
  if (!isUpdate && (typeof requestId !== 'string' || !/^[a-f0-9]{32}$/.test(requestId))) {
    return { ok: false, message: '保存要求を確認できません。画面を再読み込みしてください。' };
  }

  const fields = normalizeInjuryInput_(input);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let saved;
  let action;
  let response;
  let logTarget = injuryId;
  try {
    const sheet = getDatabaseSpreadsheet_().getSheetByName('Injuries');
    const headers = getInjuryHeaders_(sheet);
    if (isUpdate) {
      const current = findInjuryRow_(injuryId);
      if (!current || current.record.playerId !== user.playerId) {
        response = { ok: false, message: '怪我情報が見つからないか、編集できません。' };
        action = 'injury_update';
      } else {
        const expectedUpdatedAt = typeof input.expectedUpdatedAt === 'string'
          ? input.expectedUpdatedAt
          : '';
        if (!expectedUpdatedAt || current.record.updatedAt !== expectedUpdatedAt) {
          response = {
            ok: false,
            message: 'この記録は別の画面で更新されています。再読み込みして内容を確認してください。'
          };
          action = 'injury_update';
        } else {
          const row = headers.map(function (header) {
            if (header === 'injuryId') return current.record.injuryId;
            if (header === 'playerId') return user.playerId;
            if (header === 'createdAt') return current.rawRow[current.columns.createdAt];
            if (header === 'updatedAt') return new Date();
            if (header === 'updatedBy') return user.userId;
            if (header === 'clientRequestId') return current.record.clientRequestId;
            if (Object.prototype.hasOwnProperty.call(fields, header)) return fields[header];
            return current.rawRow[current.columns[header]];
          });
          sheet.getRange(current.rowNumber, 1, 1, headers.length).setValues([row]);
          saved = findInjuryById_(injuryId);
          action = 'injury_update';
        }
      }
    } else {
      const previousSubmission = findInjuryByRequestId_(requestId);
      if (previousSubmission) {
        if (previousSubmission.playerId !== user.playerId) {
          response = { ok: false, message: '保存要求を確認できません。画面を再読み込みしてください。' };
          action = 'injury_create';
          logTarget = '';
        } else {
          response = {
            ok: true,
            injury: publicInjuryRecord_(previousSubmission),
            duplicate: true
          };
        }
      } else {
        const newInjuryId = createUniqueInjuryId_();
        const now = new Date();
        const row = headers.map(function (header) {
          if (header === 'injuryId') return newInjuryId;
          if (header === 'playerId') return user.playerId;
          if (header === 'createdAt' || header === 'updatedAt') return now;
          if (header === 'updatedBy') return user.userId;
          if (header === 'clientRequestId') return requestId;
          if (Object.prototype.hasOwnProperty.call(fields, header)) return fields[header];
          return '';
        });
        sheet.appendRow(row);
        saved = findInjuryById_(newInjuryId);
        action = 'injury_create';
      }
    }
  } finally {
    lock.releaseLock();
  }

  if (response) {
    if (!response.ok) {
      logAccess_(user.userId, action, logTarget, 'failure');
    }
    return response;
  }
  logAccess_(user.userId, action, saved.injuryId, 'success');
  return { ok: true, injury: publicInjuryRecord_(saved) };
}

function publicInjuryRecord_(record) {
  const result = {};
  Object.keys(record).forEach(function (key) {
    if (key !== 'clientRequestId') result[key] = record[key];
  });
  return result;
}

function normalizeInjuryInput_(input) {
  if (!input || typeof input !== 'object' || Array.isArray(input)) {
    throw new Error('入力内容を確認してください。');
  }

  const injuryDate = normalizeDate_(input.injuryDate, '怪我の発生日', true, true);
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  if (injuryDate > '2026-12-31') {
    throw new Error('怪我の発生日は2026年12月31日までの日付を入力してください。');
  }
  if (injuryDate > today) {
    throw new Error('怪我の発生日は今日までの日付を入力してください。');
  }
  const isInTargetYear = injuryDate >= '2026-01-01' && injuryDate <= '2026-12-31';
  const affectedIn2026 = isInTargetYear || input.affectedIn2026 === true;
  if (!affectedIn2026) {
    throw new Error('2026年中にプレーへ影響した過去の怪我のみ登録できます。');
  }

  const injuryName = normalizeText_(input.injuryName, '怪我の名称', true, INJURY_TEXT_LIMITS_.injuryName);
  const bodyPart = normalizeText_(input.bodyPart, '部位', true, 40);
  if (INJURY_BODY_PARTS_.indexOf(bodyPart) === -1) {
    throw new Error('部位の選択内容を確認してください。');
  }
  const playStatus = normalizeText_(input.playStatus, 'プレー継続状況', true, 100);
  if (INJURY_PLAY_STATUSES_.indexOf(playStatus) === -1) {
    throw new Error('プレー継続状況の選択内容を確認してください。');
  }
  const currentStatus = normalizeText_(input.currentStatus, '現在の状態', true, 100);
  if (INJURY_CURRENT_STATUSES_.indexOf(currentStatus) === -1) {
    throw new Error('現在の状態の選択内容を確認してください。');
  }
  const hospitalVisited = normalizeText_(input.hospitalVisited, '受診有無', true, 10);
  if (hospitalVisited !== 'はい' && hospitalVisited !== 'いいえ') {
    throw new Error('病院受診の有無を選択してください。');
  }

  const dates = {};
  [
    'restStartDate', 'restEndDate', 'practiceReturnDate', 'matchReturnDate',
    'normalReturnDate', 'recoveryDate', 'visitDate'
  ].forEach(function (field) {
    dates[field] = normalizeDate_(input[field], field, false, false);
    if (dates[field] && dates[field] < injuryDate) {
      throw new Error('怪我の発生日より前の日付は入力できません。');
    }
  });
  dates.nextVisitDate = normalizeDate_(input.nextVisitDate, '次回受診予定日', false, true);
  if (dates.restStartDate && dates.restEndDate &&
      dates.restEndDate < dates.restStartDate) {
    throw new Error('休養終了日は休養開始日以降の日付を入力してください。');
  }

  const painInput = input.painLevel === undefined || input.painLevel === null
    ? ''
    : String(input.painLevel).trim();
  let painLevel = '';
  if (painInput !== '') {
    if (!/^(?:[0-9]|10)$/.test(painInput)) {
      throw new Error('痛みの程度は0～10の整数で入力してください。');
    }
    painLevel = Number(painInput);
  }

  const fields = {
    injuryDate: injuryDate,
    injuryName: injuryName,
    bodyPart: bodyPart,
    symptoms: normalizeText_(input.symptoms, '症状・詳細', true, INJURY_TEXT_LIMITS_.symptoms),
    occurrence: normalizeText_(input.occurrence, '発生状況', true, INJURY_TEXT_LIMITS_.occurrence),
    impact: normalizeText_(input.impact, 'プレーへの影響', true, INJURY_TEXT_LIMITS_.impact),
    playStatus: playStatus,
    restStartDate: dates.restStartDate,
    restEndDate: dates.restEndDate,
    practiceReturnDate: dates.practiceReturnDate,
    matchReturnDate: dates.matchReturnDate,
    normalReturnDate: dates.normalReturnDate,
    recoveryDate: dates.recoveryDate,
    recoveryStatus: normalizeText_(input.recoveryStatus, '回復状態', false, INJURY_TEXT_LIMITS_.recoveryStatus),
    hospitalVisited: hospitalVisited,
    hospitalName: normalizeText_(input.hospitalName, '医療機関名', false, INJURY_TEXT_LIMITS_.hospitalName),
    visitDate: dates.visitDate,
    department: normalizeText_(input.department, '診療科', false, INJURY_TEXT_LIMITS_.department),
    diagnosis: normalizeText_(input.diagnosis, '診断内容', false, INJURY_TEXT_LIMITS_.diagnosis),
    examination: normalizeText_(input.examination, '検査内容', false, INJURY_TEXT_LIMITS_.examination),
    treatment: normalizeText_(input.treatment, '治療・処置内容', false, INJURY_TEXT_LIMITS_.treatment),
    medication: normalizeText_(input.medication, '薬の処方内容', false, INJURY_TEXT_LIMITS_.medication),
    followUp: normalizeText_(input.followUp, '通院・再診状況', false, INJURY_TEXT_LIMITS_.followUp),
    nextVisitDate: dates.nextVisitDate,
    currentStatus: currentStatus,
    painLevel: painLevel,
    currentImpact: normalizeText_(input.currentImpact, '現在のプレーへの影響', false, INJURY_TEXT_LIMITS_.currentImpact),
    currentAbility: normalizeText_(input.currentAbility, '現在できる運動', false, INJURY_TEXT_LIMITS_.currentAbility),
    restrictedMovement: normalizeText_(input.restrictedMovement, '制限している動作', false, INJURY_TEXT_LIMITS_.restrictedMovement),
    playerComment: normalizeText_(input.playerComment, '選手コメント', false, INJURY_TEXT_LIMITS_.playerComment),
    affectedIn2026: affectedIn2026
  };
  return fields;
}

function normalizeText_(value, label, required, maxLength) {
  const text = value === undefined || value === null
    ? ''
    : typeof value === 'string' ? value.trim() : null;
  if (text === null) {
    throw new Error(label + 'は文字列で入力してください。');
  }
  if (required && !text) {
    throw new Error(label + 'を入力してください。');
  }
  if (text.length > maxLength) {
    throw new Error(label + 'は' + maxLength + '文字以内で入力してください。');
  }
  if (/^[=+\-@]/.test(text)) {
    throw new Error(label + 'の先頭に数式記号は使用できません。');
  }
  return text;
}

function normalizeDate_(value, label, required, allowFuture) {
  const date = value === undefined || value === null ? '' : String(value).trim();
  if (!date) {
    if (required) throw new Error(label + 'を入力してください。');
    return '';
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
    throw new Error(label + 'は年月日を正しく入力してください。');
  }
  const parts = date.split('-').map(Number);
  const check = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
  if (check.getUTCFullYear() !== parts[0] ||
      check.getUTCMonth() !== parts[1] - 1 ||
      check.getUTCDate() !== parts[2]) {
    throw new Error(label + 'は実在する日付を入力してください。');
  }
  if (!allowFuture &&
      date > Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd')) {
    throw new Error(label + 'に未来の日付は入力できません。');
  }
  return date;
}

function readInjuryRows_() {
  const sheet = getDatabaseSpreadsheet_().getSheetByName('Injuries');
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  const columns = {};
  headers.forEach(function (header, index) {
    columns[header] = index;
  });
  SHEET_SCHEMAS_.Injuries.forEach(function (header) {
    if (columns[header] === undefined) {
      throw new Error('Injuriesシートに必要な列がありません: ' + header);
    }
  });
  return values.slice(1).map(function (row, index) {
    return {
      rowNumber: index + 2,
      rawRow: row,
      columns: columns,
      record: injuryRowToRecord_(row, columns)
    };
  });
}

function findInjuryRow_(injuryId) {
  const matches = readInjuryRows_().filter(function (item) {
    return item.record.injuryId === injuryId;
  });
  if (matches.length > 1) {
    throw new Error('怪我情報IDが重複しています。管理者がデータを確認してください。');
  }
  return matches.length ? matches[0] : null;
}

function findInjuryById_(injuryId) {
  if (typeof injuryId !== 'string' || injuryId.length > 128) {
    return null;
  }
  const item = findInjuryRow_(injuryId);
  return item ? item.record : null;
}

function findInjuryByRequestId_(requestId) {
  const matches = readInjuryRows_().filter(function (item) {
    return item.record.clientRequestId === requestId;
  });
  if (matches.length > 1) {
    throw new Error('保存要求IDが重複しています。管理者がデータを確認してください。');
  }
  return matches.length ? matches[0].record : null;
}

function createUniqueInjuryId_() {
  let injuryId = newRandomToken_();
  while (findInjuryById_(injuryId)) {
    injuryId = newRandomToken_();
  }
  return injuryId;
}

function getInjuryHeaders_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  SHEET_SCHEMAS_.Injuries.forEach(function (header) {
    if (headers.indexOf(header) === -1) {
      throw new Error('Injuriesシートに必要な列がありません: ' + header);
    }
  });
  return headers;
}

function injuryRowToRecord_(row, columns) {
  const record = {};
  SHEET_SCHEMAS_.Injuries.forEach(function (header) {
    const value = row[columns[header]];
    if ([
      'injuryDate', 'restStartDate', 'restEndDate', 'practiceReturnDate',
      'matchReturnDate', 'normalReturnDate', 'recoveryDate', 'visitDate',
      'nextVisitDate'
    ].indexOf(header) !== -1) {
      record[header] = sheetDateToString_(value);
    } else if (header === 'createdAt' || header === 'updatedAt') {
      record[header] = sheetTimestampToString_(value);
    } else if (header === 'affectedIn2026') {
      record[header] = isActiveValue_(value);
    } else {
      record[header] = value === null || value === undefined ? '' : value;
    }
  });
  record.restDays = calculateInclusiveDays_(record.restStartDate, record.restEndDate);
  record.recoveryDays = calculateInclusiveDays_(record.injuryDate, record.recoveryDate);
  return record;
}

function sheetDateToString_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, 'Asia/Tokyo', 'yyyy-MM-dd');
  }
  return value === null || value === undefined ? '' : String(value);
}

function sheetTimestampToString_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return value.toISOString();
  }
  return value === null || value === undefined ? '' : String(value);
}

function calculateInclusiveDays_(startDate, endDate) {
  if (!startDate || !endDate) return null;
  const start = Date.parse(startDate + 'T00:00:00Z');
  const end = Date.parse(endDate + 'T00:00:00Z');
  if (!Number.isFinite(start) || !Number.isFinite(end) || end < start) {
    return null;
  }
  return Math.floor((end - start) / 86400000) + 1;
}

function isActiveInjury_(record) {
  return [
    '違和感が残っている', '痛みが残っている', '治療中', 'リハビリ中', '再発した'
  ].indexOf(record.currentStatus) !== -1;
}
