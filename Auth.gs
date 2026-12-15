const AUTH_PEPPER_PROPERTY_ = 'AUTH_PASSWORD_PEPPER';
const AUTH_DUMMY_SALT_PROPERTY_ = 'AUTH_DUMMY_SALT';
const AUTH_BOOTSTRAP_PROPERTY_ = 'INITIAL_TRAINER_BOOTSTRAP_DIGEST';
const AUTH_OWNER_RECOVERY_PROPERTY_ = 'OWNER_ADMIN_RECOVERY';
const AUTH_PBKDF2_ITERATIONS_ = 600000;
const AUTH_SESSION_TTL_SECONDS_ = 14400;
const AUTH_LOGIN_WINDOW_MS_ = 15 * 60 * 1000;
const AUTH_MAX_LOGIN_FAILURES_ = 5;
const AUTH_OWNER_RECOVERY_TTL_MS_ = 15 * 60 * 1000;
const USER_ROLES_ = ['admin', 'manager', 'coach', 'trainer', 'staff', 'player'];

function login(userId, password) {
  const normalizedId = normalizeUserId_(userId);
  const validId = /^[a-z0-9._-]{3,64}$/.test(normalizedId);
  const user = validId ? findUserById_(normalizedId) : null;
  const attemptKey = loginAttemptKey_(user ? normalizedId : 'unknown');
  if (isLoginLocked_(attemptKey)) {
    return loginFailure_();
  }

  const passwordText = typeof password === 'string' ? password : '';
  const validPasswordLength = passwordText.length > 0 && passwordText.length <= 128;
  const salt = user ? base64ToBytes_(user.salt) : dummySalt_();
  const passwordBytes = utf8Bytes_(
    validPasswordLength ? passwordText + '\u0000' + getPasswordPepper_() : 'invalid-password'
  );
  const candidateHash = PasswordKdf.derivePasswordKey(
    passwordBytes,
    salt,
    AUTH_PBKDF2_ITERATIONS_
  );
  const storedHash = user ? parsePasswordHash_(user.passwordHash) : new Uint8Array(32);
  const authenticated = user !== null &&
    user.active &&
    USER_ROLES_.indexOf(user.role) !== -1 &&
    (user.role !== 'player' || user.playerId !== '') &&
    validPasswordLength &&
    constantTimeEqual_(candidateHash, storedHash);

  if (!authenticated) {
    recordLoginFailure_(attemptKey);
    logAccess_('', 'login', validId ? normalizedId : '', 'failure');
    return loginFailure_();
  }

  clearLoginFailures_(attemptKey);
  const token = createSession_(user.userId, user.credentialVersion);
  try {
    logAccess_(user.userId, 'login', '', 'success');
  } catch (error) {
    revokeSession_(token);
    throw error;
  }

  return {
    ok: true,
    token: token,
    user: publicUser_(user)
  };
}

function logout(token) {
  const session = readSession_(token);
  if (typeof token === 'string' && token) {
    revokeSession_(token);
  }
  if (session) {
    logAccess_(session.userId, 'logout', '', 'success');
  }
  return { ok: true };
}

function getCurrentUser(token) {
  return publicUser_(getSessionUser_(token));
}

function createBootstrapToken_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const properties = PropertiesService.getScriptProperties();
    if (properties.getProperty(AUTH_BOOTSTRAP_PROPERTY_)) {
      throw new Error('初期設定用トークンはすでに発行済みです。');
    }
    if (hasActiveAdministrators_()) {
      throw new Error('有効な管理者が登録済みのため、初期設定用トークンを発行できません。');
    }

    ensureAuthSecrets_();
    const token = newRandomToken_();
    properties.setProperty(AUTH_BOOTSTRAP_PROPERTY_, digestString_(token));
    return token;
  } finally {
    lock.releaseLock();
  }
}

function resetBootstrapToken_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (hasActiveAdministrators_()) {
      throw new Error('有効な管理者が登録済みのため、初期設定用トークンはリセットできません。');
    }
    PropertiesService.getScriptProperties().deleteProperty(AUTH_BOOTSTRAP_PROPERTY_);
  } finally {
    lock.releaseLock();
  }
}

function createInitialAdmin(bootstrapToken, userId, displayName, password) {
  const attemptKey = loginAttemptKey_('bootstrap');
  if (isLoginLocked_(attemptKey)) {
    return { ok: false, message: '初期設定用トークンが無効か、使用済みです。' };
  }
  const properties = PropertiesService.getScriptProperties();
  const expectedDigest = properties.getProperty(AUTH_BOOTSTRAP_PROPERTY_);
  const tokenText = typeof bootstrapToken === 'string' ? bootstrapToken.trim() : '';
  const validTokenFormat = /^[a-f0-9]{64}$/.test(tokenText);
  if (!expectedDigest || !validTokenFormat ||
      !constantTimeEqual_(
        utf8Bytes_(digestString_(tokenText)),
        utf8Bytes_(expectedDigest)
      )) {
    recordLoginFailure_(attemptKey);
    return { ok: false, message: '初期設定用トークンが無効か、使用済みです。' };
  }

  const normalizedId = normalizeUserId_(userId);
  const name = typeof displayName === 'string' ? displayName.trim() : '';
  const passwordText = typeof password === 'string' ? password : '';
  if (!/^[a-z0-9._-]{3,64}$/.test(normalizedId) ||
      name.length < 1 || name.length > 80 ||
      passwordText.length < 9 || passwordText.length > 128) {
    return {
      ok: false,
      message: 'IDは英数字等3～64文字、表示名は1～80文字、パスワードは9～128文字で入力してください。'
    };
  }

  const salt = randomBytes_(16);
  const hash = derivePasswordHash_(passwordText, salt);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (PropertiesService.getScriptProperties().getProperty(AUTH_BOOTSTRAP_PROPERTY_) !==
        expectedDigest || hasActiveAdministrators_()) {
      return { ok: false, message: '初期設定はすでに完了しています。' };
    }

    const sheet = getDatabaseSpreadsheet_().getSheetByName('Users');
    if (findUserById_(normalizedId)) {
      return { ok: false, message: 'このログインIDは使用できません。' };
    }
    const now = new Date();
    sheet.appendRow([
      normalizedId,
      hash,
      bytesToBase64_(salt),
      'admin',
      '',
      name,
      true,
      now,
      now,
      false,
      1
    ]);
    PropertiesService.getScriptProperties().deleteProperty(AUTH_BOOTSTRAP_PROPERTY_);
  } finally {
    lock.releaseLock();
  }

  clearLoginFailures_(attemptKey);
  logAccess_(normalizedId, 'bootstrap_admin', '', 'success');
  return { ok: true, message: '初期管理者を作成しました。ログインしてください。' };
}

function changePassword(token, currentPassword, newPassword) {
  const user = getSessionUser_(token);
  const attemptKey = passwordChangeAttemptKey_(user.userId);
  if (isLoginLocked_(attemptKey)) {
    return { ok: false, message: '変更回数の上限に達しました。15分後に再度お試しください。' };
  }
  if (!verifyPassword_(user, currentPassword)) {
    recordLoginFailure_(attemptKey);
    logAccess_(user.userId, 'password_change', user.userId, 'failure');
    return { ok: false, message: '現在のパスワードを確認してください。' };
  }
  if (typeof newPassword !== 'string' ||
      newPassword.length < 9 || newPassword.length > 128 ||
      newPassword === currentPassword) {
    return {
      ok: false,
      message: '新しいパスワードは9～128文字で、現在のパスワードと異なるものを入力してください。'
    };
  }

  const updatedUser = savePassword_(user, newPassword, false);
  clearLoginFailures_(attemptKey);
  logAccess_(user.userId, 'password_change', user.userId, 'success');
  revokeSession_(token);
  const newToken = createSession_(updatedUser.userId, updatedUser.credentialVersion);
  return { ok: true, token: newToken, user: publicUser_(updatedUser) };
}

function resetUserPassword(token, targetUserId) {
  const actor = requireAdminManager_(token);
  const normalizedTargetId = normalizeUserId_(targetUserId);
  if (!/^[a-z0-9._-]{3,64}$/.test(normalizedTargetId) ||
      normalizedTargetId === normalizeUserId_(actor.userId)) {
    return { ok: false, message: '対象アカウントを確認してください。自分の変更はパスワード変更画面から行ってください。' };
  }

  const target = findUserById_(normalizedTargetId);
  if (!target || !target.active) {
    return { ok: false, message: '対象アカウントを確認してください。' };
  }
  if (actor.role === 'manager' && target.role === 'admin') {
    logAccess_(actor.userId, 'password_reset', target.userId, 'failure');
    return { ok: false, message: '管理者アカウントの再設定は管理者またはプロジェクト所有者に依頼してください。' };
  }
  logAccess_(actor.userId, 'password_reset', target.userId, 'initiated');
  const temporaryPassword = newTemporaryPassword_();
  const updatedUser = savePassword_(target, temporaryPassword, true);
  clearLoginFailures_(loginAttemptKey_(normalizeUserId_(updatedUser.userId)));
  return {
    ok: true,
    userId: updatedUser.userId,
    temporaryPassword: temporaryPassword
  };
}

function createOwnerAdminRecoveryToken_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const properties = PropertiesService.getScriptProperties();
    const existing = properties.getProperty(AUTH_OWNER_RECOVERY_PROPERTY_);
    if (existing) {
      const state = JSON.parse(existing);
      if (state.expiresAt > Date.now()) {
        throw new Error('管理者復旧トークンはすでに発行済みです。期限切れ後に再実行してください。');
      }
      properties.deleteProperty(AUTH_OWNER_RECOVERY_PROPERTY_);
    }

    if (getActiveAdministrators_().length === 0) {
      throw new Error('有効な管理者アカウントがありません。');
    }
    const recoveryToken = newRandomToken_();
    properties.setProperty(AUTH_OWNER_RECOVERY_PROPERTY_, JSON.stringify({
      tokenDigest: digestString_(recoveryToken),
      expiresAt: Date.now() + AUTH_OWNER_RECOVERY_TTL_MS_
    }));
    return recoveryToken;
  } finally {
    lock.releaseLock();
  }
}

function recoverOwnerAdminPassword(recoveryToken, targetUserId) {
  const attemptKey = loginAttemptKey_('owner-recovery');
  if (isLoginLocked_(attemptKey)) {
    return { ok: false, message: '復旧操作が一時的に制限されています。時間をおいて再度お試しください。' };
  }
  const properties = PropertiesService.getScriptProperties();
  const rawState = properties.getProperty(AUTH_OWNER_RECOVERY_PROPERTY_);
  const validTokenFormat = typeof recoveryToken === 'string' &&
    /^[a-f0-9]{64}$/.test(recoveryToken);
  const state = rawState ? JSON.parse(rawState) : null;
  if (!state || state.expiresAt <= Date.now() || !validTokenFormat ||
      !constantTimeEqual_(
        utf8Bytes_(digestString_(recoveryToken)),
        utf8Bytes_(state.tokenDigest)
      )) {
    recordLoginFailure_(attemptKey);
    return { ok: false, message: '復旧トークンが無効か、有効期限が切れています。' };
  }

  const normalizedTargetId = normalizeUserId_(targetUserId);
  const target = /^[a-z0-9._-]{3,64}$/.test(normalizedTargetId)
    ? findUserById_(normalizedTargetId)
    : null;
  if (!target || !target.active || target.role !== 'admin') {
    return { ok: false, message: '有効な管理者ログインIDを確認してください。' };
  }
  const temporaryPassword = newTemporaryPassword_();
  const salt = randomBytes_(16);
  const passwordHash = derivePasswordHash_(temporaryPassword, salt);
  logAccess_('', 'owner_admin_password_reset', target.userId, 'initiated');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let updatedUser;
  try {
    const currentState = properties.getProperty(AUTH_OWNER_RECOVERY_PROPERTY_);
    const currentUser = findUserById_(target.userId);
    if (currentState !== rawState || state.expiresAt <= Date.now() ||
        !currentUser || !currentUser.active ||
        currentUser.credentialVersion !== target.credentialVersion) {
      return { ok: false, message: '復旧状態が変更されています。トークンを再発行してください。' };
    }
    updatedUser = writePasswordChange_(currentUser, passwordHash, salt, true);
    properties.deleteProperty(AUTH_OWNER_RECOVERY_PROPERTY_);
  } finally {
    lock.releaseLock();
  }

  clearLoginFailures_(attemptKey);
  clearLoginFailures_(loginAttemptKey_(normalizeUserId_(updatedUser.userId)));
  return {
    ok: true,
    userId: updatedUser.userId,
    temporaryPassword: temporaryPassword
  };
}

function requireAuthenticatedUser_(token, allowedRoles) {
  const user = getSessionUser_(token);
  if (user.mustChangePassword) {
    throw new Error('続行する前に、再設定された仮パスワードを変更してください。');
  }
  if (allowedRoles && allowedRoles.indexOf(user.role) === -1) {
    throw new Error('この操作を行う権限がありません。');
  }
  return user;
}

function getSessionUser_(token) {
  const session = readSession_(token);
  if (!session || session.expiresAt <= Date.now()) {
    if (typeof token === 'string' && token) {
      revokeSession_(token);
    }
    throw new Error('ログイン状態の有効期限が切れました。もう一度ログインしてください。');
  }

  const user = findUserById_(session.userId);
  if (!user || !user.active) {
    revokeSession_(token);
    throw new Error('このアカウントは無効です。管理者にお問い合わせください。');
  }
  if (session.credentialVersion !== user.credentialVersion) {
    revokeSession_(token);
    throw new Error('認証情報が更新されました。もう一度ログインしてください。');
  }
  return user;
}

function requireManagementViewer_(token) {
  return requireAuthenticatedUser_(token, [
    'admin', 'manager', 'coach', 'trainer', 'staff'
  ]);
}

function requireTrainer_(token) {
  return requireAuthenticatedUser_(token, ['admin', 'manager', 'coach', 'trainer']);
}

function requireAdminManager_(token) {
  return requireAuthenticatedUser_(token, ['admin', 'manager']);
}

function requirePlayerAccountCreator_(token) {
  return requireAuthenticatedUser_(token, ['admin', 'manager', 'coach', 'trainer']);
}

function requirePlayer_(token) {
  const user = requireAuthenticatedUser_(token, ['player']);
  if (!user.playerId || !hasUniquePlayerAccount_(user)) {
    throw new Error('選手アカウントの選手IDが未設定または重複しています。管理者にお問い合わせください。');
  }
  return user;
}

function hasUniquePlayerAccount_(user) {
  const rows = getDatabaseSpreadsheet_().getSheetByName('Users').getDataRange().getValues();
  if (rows.length < 2) {
    return false;
  }
  const columns = {};
  rows[0].forEach(function (header, index) {
    columns[header] = index;
  });
  if (columns.playerId === undefined || columns.role === undefined ||
      columns.active === undefined || columns.userId === undefined) {
    throw new Error('Usersシートの選手ID列を確認してください。');
  }
  const matchingAccounts = rows.slice(1).filter(function (row) {
    return row[columns.role] === 'player' &&
      isActiveValue_(row[columns.active]) &&
      String(row[columns.playerId] || '') === user.playerId;
  });
  return matchingAccounts.length === 1 &&
    normalizeUserId_(matchingAccounts[0][columns.userId]) === normalizeUserId_(user.userId);
}

function createSession_(userId, credentialVersion) {
  const token = newRandomToken_();
  const expiresAt = Date.now() + AUTH_SESSION_TTL_SECONDS_ * 1000;
  const cacheKey = sessionCacheKey_(token);
  CacheService.getScriptCache().put(
    cacheKey,
    JSON.stringify({
      userId: userId,
      credentialVersion: credentialVersion,
      expiresAt: expiresAt
    }),
    AUTH_SESSION_TTL_SECONDS_
  );
  if (!CacheService.getScriptCache().get(cacheKey)) {
    throw new Error('セッションを作成できませんでした。もう一度お試しください。');
  }
  return token;
}

function readSession_(token) {
  if (typeof token !== 'string' || token.length < 32 || token.length > 128) {
    return null;
  }
  const value = CacheService.getScriptCache().get(sessionCacheKey_(token));
  if (!value) {
    return null;
  }
  const session = JSON.parse(value);
  if (session.userId && typeof session.expiresAt === 'number' &&
      session.credentialVersion === undefined) {
    revokeSession_(token);
    return null;
  }
  if (!session.userId || typeof session.credentialVersion !== 'number' ||
      typeof session.expiresAt !== 'number') {
    throw new Error('セッション情報が破損しています。再度ログインしてください。');
  }
  return session;
}

function revokeSession_(token) {
  if (typeof token !== 'string' || token.length < 32 || token.length > 128) {
    return;
  }
  CacheService.getScriptCache().remove(sessionCacheKey_(token));
}

function sessionCacheKey_(token) {
  return 'auth_session_' + digestString_(token);
}

function findUserById_(normalizedId) {
  const sheet = getDatabaseSpreadsheet_().getSheetByName('Users');
  const rows = sheet.getDataRange().getValues();
  if (rows.length < 2) {
    return null;
  }
  const headers = rows[0];
  const column = {};
  headers.forEach(function (header, index) {
    column[header] = index;
  });
  const required = [
    'userId', 'passwordHash', 'salt', 'role', 'playerId', 'displayName',
    'active', 'updatedAt', 'mustChangePassword', 'credentialVersion'
  ];
  required.forEach(function (header) {
    if (column[header] === undefined) {
      throw new Error('Usersシートに必要な列がありません: ' + header);
    }
  });

  const matches = rows.slice(1).filter(function (row) {
    return String(row[column.userId] || '').trim().toLowerCase() === normalizedId;
  });
  if (matches.length > 1) {
    throw new Error('Usersシートに重複したログインIDがあります。管理者がデータを確認してください。');
  }
  if (matches.length === 0) {
    return null;
  }

  const rowIndex = rows.findIndex(function (candidate) {
    return candidate === matches[0];
  });
  const row = matches[0];
  const credentialVersion = Number(row[column.credentialVersion]);
  if (!Number.isInteger(credentialVersion) || credentialVersion < 1) {
    throw new Error('アカウントの認証バージョンが不正です。');
  }
  return {
    userId: String(row[column.userId]),
    passwordHash: String(row[column.passwordHash] || ''),
    salt: String(row[column.salt] || ''),
    role: String(row[column.role] || ''),
    playerId: String(row[column.playerId] || ''),
    displayName: String(row[column.displayName] || ''),
    active: isActiveValue_(row[column.active]),
    mustChangePassword: isActiveValue_(row[column.mustChangePassword]),
    credentialVersion: credentialVersion,
    rowNumber: rowIndex + 1
  };
}

function hasActiveAdministrators_() {
  const sheet = getDatabaseSpreadsheet_().getSheetByName('Users');
  const rows = sheet.getDataRange().getValues();
  if (rows.length < 2) return false;
  const columns = {};
  rows[0].forEach(function (header, index) {
    columns[header] = index;
  });
  if (columns.role === undefined || columns.active === undefined) {
    throw new Error('Usersシートのrole列とactive列を確認してください。');
  }
  return rows.slice(1).some(function (row) {
    return String(row[columns.role] || '') === 'admin' &&
      isActiveValue_(row[columns.active]);
  });
}

function migrateLegacyBootstrapTrainerToAdmin_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let userId = '';
  let result = 'success';
  let migrated = false;
  let message = '';
  try {
    const spreadsheet = getDatabaseSpreadsheet_();
    const usersSheet = spreadsheet.getSheetByName('Users');
    const logsSheet = spreadsheet.getSheetByName('AccessLogs');
    if (!usersSheet || !logsSheet) {
      throw new Error('UsersシートとAccessLogsシートを確認してください。');
    }

    const logRows = logsSheet.getDataRange().getValues();
    if (logRows.length === 0) {
      throw new Error('AccessLogsシートにヘッダーがありません。');
    }
    const logColumns = {};
    logRows[0].forEach(function (header, index) {
      logColumns[header] = index;
    });
    ['userId', 'action', 'result'].forEach(function (header) {
      if (logColumns[header] === undefined) {
        throw new Error('AccessLogsシートに必要な列がありません: ' + header);
      }
    });
    const bootstrapRows = logRows.slice(1).filter(function (row) {
      return String(row[logColumns.action] || '') === 'bootstrap_trainer' &&
        String(row[logColumns.result] || '') === 'success';
    });

    const userRows = usersSheet.getDataRange().getValues();
    if (userRows.length === 0) {
      throw new Error('Usersシートにヘッダーがありません。');
    }
    const userColumns = {};
    userRows[0].forEach(function (header, index) {
      userColumns[header] = index;
    });
    ['userId', 'role', 'active', 'updatedAt', 'credentialVersion'].forEach(function (header) {
      if (userColumns[header] === undefined) {
        throw new Error('Usersシートに必要な列がありません: ' + header);
      }
    });

    if (bootstrapRows.length === 0) {
      const activeAdmins = userRows.slice(1).filter(function (row) {
        return String(row[userColumns.role] || '') === 'admin' &&
          isActiveValue_(row[userColumns.active]);
      });
      if (activeAdmins.length > 0) {
        result = 'unchanged';
        message = '有効な管理者がすでに存在します。';
      } else {
        throw new Error('旧初期トレーナーの成功記録がありません。アカウントを手動で確認してください。');
      }
    } else if (bootstrapRows.length !== 1) {
      throw new Error('旧初期トレーナーの成功記録が複数あります。アカウントを手動で確認してください。');
    } else {
      userId = normalizeUserId_(bootstrapRows[0][logColumns.userId]);
      if (!/^[a-z0-9._-]{3,64}$/.test(userId)) {
        throw new Error('旧初期トレーナーのログインIDが不正です。');
      }
      const matchingRows = userRows.slice(1).map(function (row, index) {
        return { row: row, rowNumber: index + 2 };
      }).filter(function (item) {
        return normalizeUserId_(item.row[userColumns.userId]) === userId;
      });
      if (matchingRows.length !== 1) {
        throw new Error('旧初期トレーナーのアカウントを一意に特定できません。');
      }

      const target = matchingRows[0];
      const currentRole = String(target.row[userColumns.role] || '');
      if (currentRole === 'admin' && isActiveValue_(target.row[userColumns.active])) {
        result = 'unchanged';
        message = '対象アカウントはすでに管理者です。';
      } else {
        if (currentRole !== 'trainer' || !isActiveValue_(target.row[userColumns.active])) {
          throw new Error('旧初期トレーナーの役割または有効状態が想定と異なります。');
        }
        const anotherActiveAdmin = userRows.slice(1).some(function (row, index) {
          return index + 2 !== target.rowNumber &&
            String(row[userColumns.role] || '') === 'admin' &&
            isActiveValue_(row[userColumns.active]);
        });
        if (anotherActiveAdmin) {
          throw new Error('別の有効な管理者が存在するため、自動昇格を中止しました。');
        }

        const credentialVersion = Number(target.row[userColumns.credentialVersion]);
        if (!Number.isInteger(credentialVersion) || credentialVersion < 1) {
          throw new Error('対象アカウントの認証バージョンが不正です。');
        }
        const updatedRow = target.row.slice();
        updatedRow[userColumns.role] = 'admin';
        updatedRow[userColumns.credentialVersion] = credentialVersion + 1;
        updatedRow[userColumns.updatedAt] = new Date();
        usersSheet.getRange(target.rowNumber, 1, 1, userRows[0].length).setValues([updatedRow]);
        migrated = true;
        message = '旧初期トレーナーを管理者へ移行しました。再ログインしてください。';
      }
    }
  } finally {
    lock.releaseLock();
  }

  logAccess_(userId, 'legacy_bootstrap_trainer_promotion', userId, result);
  return {
    ok: true,
    migrated: migrated,
    userId: userId,
    message: message || '移行対象の変更はありません。'
  };
}

function publicUser_(user) {
  return {
    userId: user.userId,
    displayName: user.displayName,
    role: user.role,
    playerId: user.playerId,
    mustChangePassword: user.mustChangePassword
  };
}

function parsePasswordHash_(encodedHash) {
  const parts = String(encodedHash).split('$');
  if (parts.length !== 3 ||
      parts[0] !== 'pbkdf2-sha256' ||
      parts[1] !== String(AUTH_PBKDF2_ITERATIONS_)) {
    throw new Error('パスワードハッシュの形式が未対応です。管理者が認証設定を確認してください。');
  }
  const hash = base64ToBytes_(parts[2]);
  if (hash.length !== 32) {
    throw new Error('パスワードハッシュのデータが不正です。');
  }
  return hash;
}

function derivePasswordHash_(password, salt) {
  const passwordBytes = utf8Bytes_(password + '\u0000' + getPasswordPepper_());
  const hash = PasswordKdf.derivePasswordKey(
    passwordBytes,
    salt,
    AUTH_PBKDF2_ITERATIONS_
  );
  return 'pbkdf2-sha256$' + AUTH_PBKDF2_ITERATIONS_ + '$' + bytesToBase64_(hash);
}

function verifyPassword_(user, password) {
  if (typeof password !== 'string' || password.length < 1 || password.length > 128) {
    return false;
  }
  const candidateHash = PasswordKdf.derivePasswordKey(
    utf8Bytes_(password + '\u0000' + getPasswordPepper_()),
    base64ToBytes_(user.salt),
    AUTH_PBKDF2_ITERATIONS_
  );
  return constantTimeEqual_(candidateHash, parsePasswordHash_(user.passwordHash));
}

function savePassword_(user, password, mustChangePassword) {
  const salt = randomBytes_(16);
  const hash = derivePasswordHash_(password, salt);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const currentUser = findUserById_(user.userId);
    if (!currentUser || !currentUser.active ||
        currentUser.credentialVersion !== user.credentialVersion) {
      throw new Error('アカウント情報が更新されました。画面を再読み込みして再度お試しください。');
    }
    return writePasswordChange_(currentUser, hash, salt, mustChangePassword);
  } finally {
    lock.releaseLock();
  }
}

function writePasswordChange_(user, passwordHash, salt, mustChangePassword) {
  const sheet = getDatabaseSpreadsheet_().getSheetByName('Users');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const column = {};
  headers.forEach(function (header, index) {
    column[header] = index + 1;
  });
  const row = user.rowNumber;
  const nextVersion = user.credentialVersion + 1;
  const updatedRow = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
  updatedRow[column.passwordHash - 1] = passwordHash;
  updatedRow[column.salt - 1] = bytesToBase64_(salt);
  updatedRow[column.mustChangePassword - 1] = mustChangePassword;
  updatedRow[column.credentialVersion - 1] = nextVersion;
  updatedRow[column.updatedAt - 1] = new Date();
  sheet.getRange(row, 1, 1, headers.length).setValues([updatedRow]);
  return findUserById_(user.userId);
}

function getActiveAdministrators_() {
  const sheet = getDatabaseSpreadsheet_().getSheetByName('Users');
  const rows = sheet.getDataRange().getValues();
  if (rows.length < 2) {
    return [];
  }
  const column = {};
  rows[0].forEach(function (header, index) {
    column[header] = index;
  });
  return rows.slice(1)
    .filter(function (row) {
      return String(row[column.role] || '') === 'admin' &&
        isActiveValue_(row[column.active]);
    })
    .map(function (row) {
      return findUserById_(String(row[column.userId] || '').trim().toLowerCase());
    });
}

function getPasswordPepper_() {
  const pepper = PropertiesService.getScriptProperties().getProperty(AUTH_PEPPER_PROPERTY_);
  if (!pepper) {
    throw new Error('認証用秘密情報が未初期化です。初期管理者設定をやり直してください。');
  }
  return pepper;
}

function dummySalt_() {
  const salt = PropertiesService.getScriptProperties().getProperty(AUTH_DUMMY_SALT_PROPERTY_);
  if (!salt) {
    throw new Error('認証用秘密情報が未初期化です。');
  }
  return base64ToBytes_(salt);
}

function ensureAuthSecrets_() {
  const properties = PropertiesService.getScriptProperties();
  if (!properties.getProperty(AUTH_PEPPER_PROPERTY_)) {
    properties.setProperty(AUTH_PEPPER_PROPERTY_, newRandomToken_());
  }
  if (!properties.getProperty(AUTH_DUMMY_SALT_PROPERTY_)) {
    properties.setProperty(
      AUTH_DUMMY_SALT_PROPERTY_,
      bytesToBase64_(randomBytes_(16))
    );
  }
}

function utf8Bytes_(value) {
  const bytes = Utilities.newBlob(String(value), 'text/plain').getBytes();
  return new Uint8Array(bytes.map(function (byte) {
    return byte & 0xff;
  }));
}

function randomBytes_(length) {
  let hex = '';
  while (hex.length < length * 2) {
    hex += Utilities.getUuid().replace(/-/g, '');
  }
  const bytes = new Uint8Array(length);
  for (let index = 0; index < length; index++) {
    bytes[index] = parseInt(hex.slice(index * 2, index * 2 + 2), 16);
  }
  return bytes;
}

function newRandomToken_() {
  return Utilities.getUuid().replace(/-/g, '') +
    Utilities.getUuid().replace(/-/g, '');
}

function newTemporaryPassword_() {
  const alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789';
  const maxByte = Math.floor(256 / alphabet.length) * alphabet.length;
  let password = '';
  while (password.length < 9) {
    const bytes = randomBytes_(16);
    for (let index = 0; index < bytes.length && password.length < 9; index++) {
      if (bytes[index] < maxByte) {
        password += alphabet.charAt(bytes[index] % alphabet.length);
      }
    }
  }
  return password;
}

function bytesToBase64_(bytes) {
  return Utilities.base64EncodeWebSafe(Array.from(bytes, function (byte) {
    return byte > 127 ? byte - 256 : byte;
  }));
}

function base64ToBytes_(value) {
  if (!value) {
    throw new Error('認証データが空です。');
  }
  return new Uint8Array(Utilities.base64DecodeWebSafe(value).map(function (byte) {
    return byte & 0xff;
  }));
}

function digestString_(value) {
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    utf8Bytes_(value)
  );
  return Utilities.base64EncodeWebSafe(digest);
}

function constantTimeEqual_(left, right) {
  const leftLength = left.length;
  const rightLength = right.length;
  const length = Math.max(leftLength, rightLength);
  let difference = leftLength ^ rightLength;
  for (let index = 0; index < length; index++) {
    difference |= (index < leftLength ? left[index] : 0) ^
      (index < rightLength ? right[index] : 0);
  }
  return difference === 0;
}

function normalizeUserId_(userId) {
  return typeof userId === 'string' ? userId.trim().toLowerCase() : '';
}

function isActiveValue_(value) {
  return value === true || value === 1 ||
    String(value).trim().toLowerCase() === 'true';
}

function loginAttemptKey_(normalizedId) {
  return 'auth_attempt_' + digestString_(normalizedId);
}

function passwordChangeAttemptKey_(normalizedId) {
  return 'auth_password_change_' + digestString_(normalizedId);
}

function isLoginLocked_(attemptKey) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const properties = PropertiesService.getScriptProperties();
    const value = properties.getProperty(attemptKey);
    if (!value) {
      return false;
    }
    const state = JSON.parse(value);
    if (Date.now() - state.windowStartedAt >= AUTH_LOGIN_WINDOW_MS_) {
      properties.deleteProperty(attemptKey);
      return false;
    }
    return typeof state.lockedUntil === 'number' && state.lockedUntil > Date.now();
  } finally {
    lock.releaseLock();
  }
}

function recordLoginFailure_(attemptKey) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const properties = PropertiesService.getScriptProperties();
    const now = Date.now();
    const previous = properties.getProperty(attemptKey);
    let state = previous ? JSON.parse(previous) : null;
    if (!state || now - state.windowStartedAt >= AUTH_LOGIN_WINDOW_MS_) {
      state = { failureCount: 0, windowStartedAt: now, lockedUntil: 0 };
    }
    state.failureCount++;
    if (state.failureCount >= AUTH_MAX_LOGIN_FAILURES_) {
      state.lockedUntil = now + AUTH_LOGIN_WINDOW_MS_;
    }
    properties.setProperty(attemptKey, JSON.stringify(state));
  } finally {
    lock.releaseLock();
  }
}

function clearLoginFailures_(attemptKey) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    PropertiesService.getScriptProperties().deleteProperty(attemptKey);
  } finally {
    lock.releaseLock();
  }
}

function loginFailure_() {
  return { ok: false, message: 'ログインIDまたはパスワードを確認してください。' };
}

function logAccess_(userId, action, targetId, result) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getDatabaseSpreadsheet_().getSheetByName('AccessLogs');
    sheet.appendRow([new Date(), userId || '', action, targetId || '', result]);
  } finally {
    lock.releaseLock();
  }
}
