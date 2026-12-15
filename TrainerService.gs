const TRAINER_ACTION_BOOLEAN_FIELDS_ = [
  'icing', 'taping', 'stretching', 'massage', 'rehabilitation',
  'trainingRestriction', 'menuChange'
];

const TRAINER_ACTION_TEXT_LIMITS_ = {
  trainerName: 80,
  firstAid: 1000,
  otherAction: 2000,
  comment: 2000
};

function listTrainerInjuries(token) {
  const user = requireManagementViewer_(token);
  const actions = readTrainerActionRows_().map(function (item) {
    return item.record;
  });
  const records = readInjuryRows_().map(function (item) {
    return item.record;
  }).filter(function (record) {
    return record.affectedIn2026;
  }).sort(function (left, right) {
    return right.injuryDate.localeCompare(left.injuryDate);
  });

  const injuries = records.map(function (record) {
    return {
      injuryId: record.injuryId,
      playerId: record.playerId,
      playerName: getTrainerPlayerName_(record.playerId),
      injuryDate: record.injuryDate,
      injuryName: record.injuryName,
      bodyPart: record.bodyPart,
      currentStatus: record.currentStatus,
      actionCount: actions.filter(function (action) {
        return action.injuryId === record.injuryId;
      }).length
    };
  });

  logAccess_(user.userId, 'trainer_injury_list', '', 'success');
  return { ok: true, totalCount: injuries.length, injuries: injuries };
}

function getTrainerInjury(token, injuryId) {
  const user = requireManagementViewer_(token);
  if (typeof injuryId !== 'string' || !/^[a-zA-Z0-9_-]{1,128}$/.test(injuryId)) {
    return { ok: false, message: '怪我情報IDが不正です。' };
  }

  const injury = findInjuryById_(injuryId);
  if (!injury || !injury.affectedIn2026) {
    logAccess_(user.userId, 'trainer_injury_view', injuryId, 'failure');
    return { ok: false, message: '怪我情報が見つかりません。' };
  }
  const actions = readTrainerActionRows_().filter(function (item) {
    return item.record.injuryId === injury.injuryId;
  }).map(function (item) {
    return item.record;
  }).sort(function (left, right) {
    return left.actionDate.localeCompare(right.actionDate) ||
      left.createdAt.localeCompare(right.createdAt);
  });

  logAccess_(user.userId, 'trainer_injury_view', injury.injuryId, 'success');
  return {
    ok: true,
    injury: publicInjuryRecord_(injury),
    playerName: getTrainerPlayerName_(injury.playerId),
    actions: actions
  };
}

function saveTrainerAction(token, injuryId, input, requestId) {
  const user = requireTrainer_(token);
  if (typeof injuryId !== 'string' || !/^[a-zA-Z0-9_-]{1,128}$/.test(injuryId)) {
    return { ok: false, message: '怪我情報IDが不正です。' };
  }
  if (!input || typeof input !== 'object' || Array.isArray(input)) {
    throw new Error('対応内容を確認してください。');
  }

  const actionId = typeof input.actionId === 'string' ? input.actionId.trim() : '';
  const isUpdate = actionId !== '';
  if ((isUpdate && !/^[a-f0-9]{32}$/.test(actionId)) ||
      (!isUpdate && (typeof requestId !== 'string' || !/^[a-f0-9]{32}$/.test(requestId)))) {
    return { ok: false, message: '保存要求を確認できません。画面を再読み込みしてください。' };
  }

  const injury = findInjuryById_(injuryId);
  if (!injury || !injury.affectedIn2026) {
    logAccess_(user.userId, isUpdate ? 'trainer_action_update' : 'trainer_action_create', injuryId, 'failure');
    return { ok: false, message: '怪我情報が見つかりません。' };
  }
  const fields = normalizeTrainerActionInput_(input, injury);
  const selectedActionId = isUpdate ? actionId : requestId;

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let response;
  let saved;
  let action;
  let targetId = selectedActionId;
  try {
    const sheet = getDatabaseSpreadsheet_().getSheetByName('TrainerActions');
    const headers = getTrainerActionHeaders_(sheet);
    const rows = readTrainerActionRows_();
    const matches = rows.filter(function (item) {
      return item.record.actionId === selectedActionId;
    });
    if (matches.length > 1) {
      throw new Error('対応履歴IDが重複しています。管理者がデータを確認してください。');
    }

    if (isUpdate) {
      action = 'trainer_action_update';
      const current = matches.length ? matches[0] : null;
      if (!current || current.record.injuryId !== injury.injuryId ||
          current.record.playerId !== injury.playerId) {
        response = { ok: false, message: '対応履歴が見つからないか、編集できません。' };
      } else if (typeof input.expectedUpdatedAt !== 'string' ||
          !input.expectedUpdatedAt ||
          current.record.updatedAt !== input.expectedUpdatedAt) {
        response = {
          ok: false,
          message: 'この対応履歴は別の画面で更新されています。再読み込みして内容を確認してください。'
        };
      } else {
        const row = headers.map(function (header) {
          if (header === 'actionId') return current.record.actionId;
          if (header === 'injuryId') return injury.injuryId;
          if (header === 'playerId') return injury.playerId;
          if (header === 'createdAt') return current.rawRow[current.columns.createdAt];
          if (header === 'updatedAt') return new Date();
          if (Object.prototype.hasOwnProperty.call(fields, header)) return fields[header];
          return current.rawRow[current.columns[header]];
        });
        sheet.getRange(current.rowNumber, 1, 1, headers.length).setValues([row]);
        saved = trainerActionRowToRecord_(row, makeTrainerActionColumns_(headers));
      }
    } else {
      action = 'trainer_action_create';
      if (matches.length) {
        const previous = matches[0].record;
        if (previous.injuryId === injury.injuryId && previous.playerId === injury.playerId) {
          response = { ok: true, action: previous, duplicate: true };
        } else {
          response = {
            ok: false,
            message: '保存要求IDを確認できません。画面を再読み込みしてください。'
          };
        }
      } else {
        const now = new Date();
        const row = headers.map(function (header) {
          if (header === 'actionId') return selectedActionId;
          if (header === 'injuryId') return injury.injuryId;
          if (header === 'playerId') return injury.playerId;
          if (header === 'createdAt' || header === 'updatedAt') return now;
          if (Object.prototype.hasOwnProperty.call(fields, header)) return fields[header];
          return '';
        });
        sheet.appendRow(row);
        saved = trainerActionRowToRecord_(row, makeTrainerActionColumns_(headers));
      }
    }
  } finally {
    lock.releaseLock();
  }

  if (response) {
    if (!response.ok) {
      logAccess_(user.userId, action, targetId, 'failure');
    } else {
      logAccess_(user.userId, action, targetId, 'duplicate');
    }
    return response;
  }
  logAccess_(user.userId, action, targetId, 'success');
  return { ok: true, action: saved };
}

function normalizeTrainerActionInput_(input, injury) {
  const actionDate = normalizeDate_(input.actionDate, '対応日', true, false);
  if (actionDate < injury.injuryDate) {
    throw new Error('対応日は怪我の発生日以降の日付を入力してください。');
  }
  const fields = {
    trainerName: normalizeText_(
      input.trainerName,
      '対応したトレーナー名',
      true,
      TRAINER_ACTION_TEXT_LIMITS_.trainerName
    ),
    actionDate: actionDate,
    firstAid: normalizeText_(
      input.firstAid,
      '応急処置内容',
      false,
      TRAINER_ACTION_TEXT_LIMITS_.firstAid
    ),
    otherAction: normalizeText_(
      input.otherAction,
      'その他の対応内容',
      false,
      TRAINER_ACTION_TEXT_LIMITS_.otherAction
    ),
    comment: normalizeText_(
      input.comment,
      'トレーナーコメント',
      false,
      TRAINER_ACTION_TEXT_LIMITS_.comment
    )
  };

  TRAINER_ACTION_BOOLEAN_FIELDS_.forEach(function (field) {
    const value = input[field];
    if (value !== undefined && typeof value !== 'boolean') {
      throw new Error('対応内容の選択を確認してください。');
    }
    fields[field] = value === true;
  });
  const hasActionDetails = Boolean(
    fields.firstAid || fields.otherAction || fields.comment ||
    TRAINER_ACTION_BOOLEAN_FIELDS_.some(function (field) {
      return fields[field];
    })
  );
  if (!hasActionDetails) {
    throw new Error('対応内容またはコメントを1つ以上入力してください。');
  }
  return fields;
}

function readTrainerActionRows_() {
  const sheet = getDatabaseSpreadsheet_().getSheetByName('TrainerActions');
  if (!sheet) {
    throw new Error('TrainerActionsシートがありません。initializeDatabase_ を実行してください。');
  }
  const values = sheet.getDataRange().getValues();
  if (!values.length) {
    throw new Error('TrainerActionsシートのヘッダーを確認してください。');
  }
  const headers = values[0];
  const columns = makeTrainerActionColumns_(headers);
  return values.slice(1).map(function (row, index) {
    return {
      rowNumber: index + 2,
      rawRow: row,
      columns: columns,
      record: trainerActionRowToRecord_(row, columns)
    };
  });
}

function getTrainerActionHeaders_(sheet) {
  if (!sheet) {
    throw new Error('TrainerActionsシートがありません。initializeDatabase_ を実行してください。');
  }
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  makeTrainerActionColumns_(headers);
  return headers;
}

function makeTrainerActionColumns_(headers) {
  const columns = {};
  headers.forEach(function (header, index) {
    columns[header] = index;
  });
  SHEET_SCHEMAS_.TrainerActions.forEach(function (header) {
    if (columns[header] === undefined) {
      throw new Error('TrainerActionsシートに必要な列がありません: ' + header);
    }
  });
  return columns;
}

function trainerActionRowToRecord_(row, columns) {
  const record = {};
  SHEET_SCHEMAS_.TrainerActions.forEach(function (header) {
    const value = row[columns[header]];
    if (header === 'actionDate') {
      record[header] = sheetDateToString_(value);
    } else if (header === 'createdAt' || header === 'updatedAt') {
      record[header] = sheetTimestampToString_(value);
    } else if (TRAINER_ACTION_BOOLEAN_FIELDS_.indexOf(header) !== -1) {
      record[header] = isActiveValue_(value);
    } else {
      record[header] = value === null || value === undefined ? '' : value;
    }
  });
  return record;
}

function getTrainerPlayerName_(playerId) {
  const spreadsheet = getDatabaseSpreadsheet_();
  const playerSheet = spreadsheet.getSheetByName('Players');
  if (!playerSheet) {
    throw new Error('Playersシートがありません。initializeDatabase_ を実行してください。');
  }
  const playerRows = playerSheet.getDataRange().getValues();
  if (playerRows.length) {
    const playerColumns = {};
    playerRows[0].forEach(function (header, index) {
      playerColumns[header] = index;
    });
    if (playerColumns.playerId === undefined || playerColumns.playerName === undefined) {
      throw new Error('Playersシートのヘッダーを確認してください。');
    }
    const matches = playerRows.slice(1).filter(function (row) {
      return String(row[playerColumns.playerId] || '') === playerId;
    });
    if (matches.length > 1) {
      throw new Error('選手IDが重複しています。管理者がPlayersシートを確認してください。');
    }
    if (matches.length === 1 && String(matches[0][playerColumns.playerName] || '').trim()) {
      return String(matches[0][playerColumns.playerName]).trim();
    }
  }

  const usersSheet = spreadsheet.getSheetByName('Users');
  if (!usersSheet) {
    throw new Error('Usersシートがありません。initializeDatabase_ を実行してください。');
  }
  const userRows = usersSheet.getDataRange().getValues();
  if (!userRows.length) {
    throw new Error('Usersシートのヘッダーを確認してください。');
  }
  const userColumns = {};
  userRows[0].forEach(function (header, index) {
    userColumns[header] = index;
  });
  ['role', 'playerId', 'displayName'].forEach(function (header) {
    if (userColumns[header] === undefined) {
      throw new Error('Usersシートに必要な列がありません: ' + header);
    }
  });
  const userMatches = userRows.slice(1).filter(function (row) {
    return row[userColumns.role] === 'player' &&
      String(row[userColumns.playerId] || '') === playerId;
  });
  if (userMatches.length > 1) {
    throw new Error('選手アカウントが重複しています。管理者がUsersシートを確認してください。');
  }
  return userMatches.length
    ? String(userMatches[0][userColumns.displayName] || playerId)
    : playerId;
}
