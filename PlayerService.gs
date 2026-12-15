function listAdminPlayers(token) {
  const trainer = requirePlayerAccountCreator_(token);
  const players = readAdminPlayerRows_();
  const accounts = readAdminAccountRows_();
  const accountByPlayer = Object.create(null);
  accounts.filter(function (account) {
    return account.role === 'player';
  }).forEach(function (account) {
    if (accountByPlayer[account.playerId]) {
      throw new Error('選手アカウントが重複しています。Usersシートを確認してください。');
    }
    accountByPlayer[account.playerId] = account;
  });
  const result = players.map(function (item) {
    const account = accountByPlayer[item.record.playerId];
    return Object.assign({}, item.record, {
      userId: account && isAdminManagerRole_(trainer.role) ? account.userId : '',
      accountActive: account ? account.active : false,
      hasAccount: Boolean(account)
    });
  });
  logAccess_(trainer.userId, 'player_list', '', 'success');
  return { ok: true, players: result };
}

function isAdminManagerRole_(role) {
  return role === 'admin' || role === 'manager';
}

function listManagementPlayerOptions(token) {
  const user = requireManagementViewer_(token);
  const players = readAdminPlayerRows_().map(function (item) {
    return {
      playerId: item.record.playerId,
      playerName: item.record.playerName,
      position: item.record.position
    };
  });
  logAccess_(user.userId, 'player_filter_list', '', 'success');
  return { ok: true, players: players };
}

function saveAdminPlayer(token, input) {
  const trainer = requireAdminManager_(token);
  if (!input || typeof input !== 'object' || Array.isArray(input)) {
    throw new Error('選手情報を確認してください。');
  }
  if (input.playerId !== undefined && input.playerId !== null &&
      typeof input.playerId !== 'string') {
    throw new Error('選手IDを確認してください。');
  }
  const requestedPlayerId = input.playerId && input.playerId.trim()
    ? normalizeAdminPlayerId_(input.playerId)
    : '';
  const playerName = normalizeText_(input.playerName, '選手名', true, 80);
  const jerseyNumber = normalizeText_(input.jerseyNumber, '背番号', false, 3);
  if (jerseyNumber && !/^\d{1,3}$/.test(jerseyNumber)) {
    throw new Error('背番号は1～3桁の数字で入力してください。');
  }
  const position = normalizeText_(input.position, 'ポジション', false, 60);
  if (input.active !== undefined && typeof input.active !== 'boolean') {
    throw new Error('有効状態を確認してください。');
  }
  const active = input.active !== false;
  const expectedUpdatedAt = typeof input.expectedUpdatedAt === 'string'
    ? input.expectedUpdatedAt
    : '';
  if (expectedUpdatedAt && !requestedPlayerId) {
    throw new Error('選手情報を再読み込みしてから編集してください。');
  }
  if (!expectedUpdatedAt && requestedPlayerId) {
    logAccess_(trainer.userId, 'player_save', '', 'failure');
    return { ok: false, message: '新規選手IDはシステムが自動採番します。' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let saved;
  let playerId = '';
  let changedAccountIds = [];
  try {
    const sheet = getDatabaseSpreadsheet_().getSheetByName('Players');
    const headers = getAdminPlayerHeaders_(sheet);
    const players = readAdminPlayerRows_();
    playerId = expectedUpdatedAt
      ? requestedPlayerId
      : generateNextAdminPlayerId_(players);
    const matches = players.filter(function (item) {
      return item.record.playerId === playerId;
    });
    if (matches.length > 1) {
      throw new Error('Playersシートに重複した選手IDがあります。');
    }
    const current = matches.length ? matches[0] : null;
    const now = new Date();
    if (current && !expectedUpdatedAt) {
      logAccess_(trainer.userId, 'player_save', playerId, 'failure');
      return { ok: false, message: 'この選手IDはすでに登録されています。' };
    }
    if (current && current.record.updatedAt !== expectedUpdatedAt) {
      logAccess_(trainer.userId, 'player_save', playerId, 'failure');
      return {
        ok: false,
        message: '選手情報は別の画面で更新されています。再読み込みして内容を確認してください。'
      };
    }
    if (!current && expectedUpdatedAt) {
      logAccess_(trainer.userId, 'player_save', playerId, 'failure');
      return { ok: false, message: '選手情報が見つかりません。' };
    }

    const row = headers.map(function (header) {
      if (header === 'playerId') return playerId;
      if (header === 'playerName') return playerName;
      if (header === 'jerseyNumber') return jerseyNumber;
      if (header === 'position') return position;
      if (header === 'active') return active;
      if (header === 'createdAt') {
        return current ? current.rawRow[current.columns.createdAt] : now;
      }
      if (header === 'updatedAt') return now;
      return current ? current.rawRow[current.columns[header]] : '';
    });
    if (current) {
      sheet.getRange(current.rowNumber, 1, 1, headers.length).setValues([row]);
    } else {
      sheet.appendRow(row);
    }
    saved = adminPlayerRowToRecord_(row, makeAdminPlayerColumns_(headers));

    if (!active && current) {
      changedAccountIds = setAccountsForPlayerInactive_(playerId, now);
    }
  } finally {
    lock.releaseLock();
  }

  logAccess_(trainer.userId, 'player_save', playerId, 'success');
  changedAccountIds.forEach(function (userId) {
    logAccess_(trainer.userId, 'player_account_suspend', userId, 'success');
  });
  return { ok: true, player: saved };
}

function createPlayerAccount(token, playerId, userId) {
  const trainer = requirePlayerAccountCreator_(token);
  const normalizedPlayerId = normalizeAdminPlayerId_(playerId);
  const normalizedUserId = normalizeUserId_(userId);
  if (!/^[a-z0-9._-]{3,64}$/.test(normalizedUserId)) {
    throw new Error('ログインIDは英数字と . _ - を使った3～64文字で入力してください。');
  }

  const temporaryPassword = newTemporaryPassword_();
  const salt = randomBytes_(16);
  const passwordHash = derivePasswordHash_(temporaryPassword, salt);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let player;
  try {
    const matches = readAdminPlayerRows_().filter(function (item) {
      return item.record.playerId === normalizedPlayerId;
    });
    if (matches.length !== 1 || !matches[0].record.active) {
      logAccess_(trainer.userId, 'player_account_create', normalizedPlayerId, 'failure');
      return { ok: false, message: '有効な選手情報を確認してください。' };
    }
    player = matches[0].record;
    const usersSheet = getDatabaseSpreadsheet_().getSheetByName('Users');
    const accounts = readAdminAccountRows_();
    if (accounts.some(function (account) {
      return normalizeUserId_(account.userId) === normalizedUserId;
    })) {
      logAccess_(trainer.userId, 'player_account_create', normalizedPlayerId, 'failure');
      return { ok: false, message: 'このログインIDはすでに使用されています。' };
    }
    if (accounts.some(function (account) {
      return account.role === 'player' && account.playerId === normalizedPlayerId;
    })) {
      logAccess_(trainer.userId, 'player_account_create', normalizedPlayerId, 'failure');
      return { ok: false, message: 'この選手にはすでにアカウントがあります。既存アカウントを再開してください。' };
    }

    const headers = getAdminUserHeaders_(usersSheet);
    const now = new Date();
    const row = headers.map(function (header) {
      if (header === 'userId') return normalizedUserId;
      if (header === 'passwordHash') return passwordHash;
      if (header === 'salt') return bytesToBase64_(salt);
      if (header === 'role') return 'player';
      if (header === 'playerId') return normalizedPlayerId;
      if (header === 'displayName') return player.playerName;
      if (header === 'active') return true;
      if (header === 'createdAt' || header === 'updatedAt') return now;
      if (header === 'mustChangePassword') return true;
      if (header === 'credentialVersion') return 1;
      return '';
    });
    usersSheet.appendRow(row);
  } finally {
    lock.releaseLock();
  }

  logAccess_(trainer.userId, 'player_account_create', normalizedPlayerId, 'success');
  return {
    ok: true,
    userId: normalizedUserId,
    temporaryPassword: temporaryPassword
  };
}

function createStaffAccount(token, role, userId, displayName) {
  const actor = requireAdminManager_(token);
  const allowedRoles = ['admin', 'manager', 'coach', 'trainer', 'staff'];
  const selectedRole = typeof role === 'string' ? role.trim() : '';
  const normalizedUserId = normalizeUserId_(userId);
  const name = normalizeText_(displayName, '表示名', true, 80);
  if (allowedRoles.indexOf(selectedRole) === -1 ||
      !/^[a-z0-9._-]{3,64}$/.test(normalizedUserId)) {
    logAccess_(actor.userId, 'staff_account_create', normalizedUserId, 'failure');
    return { ok: false, message: '役割とログインIDを確認してください。' };
  }
  if (selectedRole === 'admin' && actor.role !== 'admin') {
    logAccess_(actor.userId, 'staff_account_create', normalizedUserId, 'failure');
    return { ok: false, message: '管理者アカウントを作成できるのは管理者のみです。' };
  }

  const temporaryPassword = newTemporaryPassword_();
  const salt = randomBytes_(16);
  const passwordHash = derivePasswordHash_(temporaryPassword, salt);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const accounts = readAdminAccountRows_();
    if (accounts.some(function (account) {
      return normalizeUserId_(account.userId) === normalizedUserId;
    })) {
      logAccess_(actor.userId, 'staff_account_create', normalizedUserId, 'failure');
      return { ok: false, message: 'このログインIDはすでに使用されています。' };
    }

    const usersSheet = getDatabaseSpreadsheet_().getSheetByName('Users');
    const headers = getAdminUserHeaders_(usersSheet);
    const now = new Date();
    const row = headers.map(function (header) {
      if (header === 'userId') return normalizedUserId;
      if (header === 'passwordHash') return passwordHash;
      if (header === 'salt') return bytesToBase64_(salt);
      if (header === 'role') return selectedRole;
      if (header === 'playerId') return '';
      if (header === 'displayName') return name;
      if (header === 'active') return true;
      if (header === 'createdAt' || header === 'updatedAt') return now;
      if (header === 'mustChangePassword') return true;
      if (header === 'credentialVersion') return 1;
      return '';
    });
    usersSheet.appendRow(row);
  } finally {
    lock.releaseLock();
  }

  logAccess_(actor.userId, 'staff_account_create', normalizedUserId, 'success');
  return {
    ok: true,
    userId: normalizedUserId,
    displayName: name,
    role: selectedRole,
    temporaryPassword: temporaryPassword
  };
}

function setPlayerAccountActive(token, userId, active) {
  const trainer = requireAdminManager_(token);
  const normalizedUserId = normalizeUserId_(userId);
  if (!/^[a-z0-9._-]{3,64}$/.test(normalizedUserId) ||
      typeof active !== 'boolean') {
    logAccess_(trainer.userId, 'player_account_status_change', normalizedUserId, 'failure');
    return { ok: false, message: '対象アカウントと有効状態を確認してください。' };
  }
  const target = findUserById_(normalizedUserId);
  if (!target || target.role !== 'player') {
    logAccess_(trainer.userId, 'player_account_status_change', normalizedUserId, 'failure');
    return { ok: false, message: '選手アカウントが見つかりません。' };
  }
  if (active) {
    const matches = readAdminPlayerRows_().filter(function (item) {
      return item.record.playerId === target.playerId && item.record.active;
    });
    if (matches.length !== 1) {
      logAccess_(trainer.userId, 'player_account_status_change', normalizedUserId, 'failure');
      return { ok: false, message: '有効な選手情報がありません。先に選手情報を確認してください。' };
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const current = findUserById_(normalizedUserId);
    if (!current || current.role !== 'player' ||
        current.credentialVersion !== target.credentialVersion) {
      logAccess_(trainer.userId, 'player_account_status_change', normalizedUserId, 'failure');
      return { ok: false, message: 'アカウント情報が更新されています。再読み込みしてください。' };
    }
    if (current.active === active) {
      logAccess_(
        trainer.userId,
        active ? 'player_account_activate' : 'player_account_suspend',
        normalizedUserId,
        'unchanged'
      );
      return { ok: true, active: active, unchanged: true };
    }
    const sheet = getDatabaseSpreadsheet_().getSheetByName('Users');
    const headers = getAdminUserHeaders_(sheet);
    const columns = makeAdminUserColumns_(headers);
    const row = sheet.getRange(current.rowNumber, 1, 1, headers.length).getValues()[0];
    row[columns.active] = active;
    row[columns.updatedAt] = new Date();
    row[columns.credentialVersion] = current.credentialVersion + 1;
    sheet.getRange(current.rowNumber, 1, 1, headers.length).setValues([row]);
  } finally {
    lock.releaseLock();
  }

  logAccess_(
    trainer.userId,
    active ? 'player_account_activate' : 'player_account_suspend',
    normalizedUserId,
    'success'
  );
  return { ok: true, active: active };
}

function normalizeAdminPlayerId_(value) {
  const playerId = typeof value === 'string' ? value.trim() : '';
  if (!/^[A-Za-z0-9._-]{1,64}$/.test(playerId)) {
    throw new Error('選手IDは英数字と . _ - を使った1～64文字で入力してください。');
  }
  return playerId;
}

function generateNextAdminPlayerId_(players) {
  const usedIds = Object.create(null);
  const addPlayerId = function (value) {
    const playerId = String(value || '').trim().toUpperCase();
    if (playerId) usedIds[playerId] = true;
  };
  players.forEach(function (item) {
    addPlayerId(item.record.playerId);
  });
  readAdminAccountRows_().forEach(function (account) {
    addPlayerId(account.playerId);
  });
  readInjuryRows_().forEach(function (item) {
    addPlayerId(item.record.playerId);
  });

  let highestNumber = 0;
  Object.keys(usedIds).forEach(function (playerId) {
    const match = /^P(\d+)$/.exec(playerId);
    if (!match) return;
    const number = Number(match[1]);
    if (!Number.isSafeInteger(number)) {
      throw new Error('自動採番IDの形式を確認してください。');
    }
    highestNumber = Math.max(highestNumber, number);
  });
  if (highestNumber >= Number.MAX_SAFE_INTEGER) {
    throw new Error('選手IDを自動採番できません。管理者にお問い合わせください。');
  }

  let nextNumber = highestNumber + 1;
  let candidate = 'P' + String(nextNumber).padStart(4, '0');
  while (usedIds[candidate]) {
    nextNumber++;
    candidate = 'P' + String(nextNumber).padStart(4, '0');
  }
  return candidate;
}

function readAdminPlayerRows_() {
  const sheet = getDatabaseSpreadsheet_().getSheetByName('Players');
  if (!sheet) {
    throw new Error('Playersシートがありません。initializeDatabase_ を実行してください。');
  }
  const values = sheet.getDataRange().getValues();
  if (!values.length) {
    throw new Error('Playersシートのヘッダーを確認してください。');
  }
  const columns = makeAdminPlayerColumns_(values[0]);
  return values.slice(1).map(function (row, index) {
    return {
      rowNumber: index + 2,
      rawRow: row,
      columns: columns,
      record: adminPlayerRowToRecord_(row, columns)
    };
  });
}

function makeAdminPlayerColumns_(headers) {
  const columns = Object.create(null);
  headers.forEach(function (header, index) {
    columns[header] = index;
  });
  SHEET_SCHEMAS_.Players.forEach(function (header) {
    if (columns[header] === undefined) {
      throw new Error('Playersシートに必要な列がありません: ' + header);
    }
  });
  return columns;
}

function getAdminPlayerHeaders_(sheet) {
  if (!sheet) {
    throw new Error('Playersシートがありません。initializeDatabase_ を実行してください。');
  }
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  makeAdminPlayerColumns_(headers);
  return headers;
}

function adminPlayerRowToRecord_(row, columns) {
  const record = {};
  SHEET_SCHEMAS_.Players.forEach(function (header) {
    const value = row[columns[header]];
    if (header === 'createdAt' || header === 'updatedAt') {
      record[header] = sheetTimestampToString_(value);
    } else if (header === 'active') {
      record[header] = isActiveValue_(value);
    } else {
      record[header] = value === null || value === undefined ? '' : String(value);
    }
  });
  return record;
}

function readAdminAccountRows_() {
  const sheet = getDatabaseSpreadsheet_().getSheetByName('Users');
  if (!sheet) {
    throw new Error('Usersシートがありません。initializeDatabase_ を実行してください。');
  }
  const rows = sheet.getDataRange().getValues();
  if (!rows.length) {
    throw new Error('Usersシートのヘッダーを確認してください。');
  }
  const columns = makeAdminUserColumns_(rows[0]);
  return rows.slice(1).map(function (row, index) {
    return {
      userId: String(row[columns.userId] || ''),
      role: String(row[columns.role] || ''),
      playerId: String(row[columns.playerId] || ''),
      displayName: String(row[columns.displayName] || ''),
      active: isActiveValue_(row[columns.active]),
      credentialVersion: Number(row[columns.credentialVersion]),
      rowNumber: index + 2
    };
  });
}

function getAdminUserHeaders_(sheet) {
  if (!sheet) {
    throw new Error('Usersシートがありません。initializeDatabase_ を実行してください。');
  }
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  makeAdminUserColumns_(headers);
  return headers;
}

function makeAdminUserColumns_(headers) {
  const columns = Object.create(null);
  headers.forEach(function (header, index) {
    columns[header] = index;
  });
  SHEET_SCHEMAS_.Users.forEach(function (header) {
    if (columns[header] === undefined) {
      throw new Error('Usersシートに必要な列がありません: ' + header);
    }
  });
  return columns;
}

function setAccountsForPlayerInactive_(playerId, updatedAt) {
  const sheet = getDatabaseSpreadsheet_().getSheetByName('Users');
  const headers = getAdminUserHeaders_(sheet);
  const columns = makeAdminUserColumns_(headers);
  const users = readAdminAccountRows_().filter(function (account) {
    return account.role === 'player' && account.playerId === playerId && account.active;
  });
  const changed = [];
  users.forEach(function (user) {
    const row = sheet.getRange(user.rowNumber, 1, 1, headers.length).getValues()[0];
    row[columns.active] = false;
    row[columns.updatedAt] = updatedAt;
    row[columns.credentialVersion] = user.credentialVersion + 1;
    sheet.getRange(user.rowNumber, 1, 1, headers.length).setValues([row]);
    changed.push(user.userId);
  });
  return changed;
}
