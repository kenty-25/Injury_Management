import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import test from 'node:test';
import vm from 'node:vm';

class MockSheet {
  constructor(name, headers) {
    this.name = name;
    this.rows = [headers];
  }

  getDataRange() {
    return { getValues: () => this.rows.map(row => row.slice()) };
  }

  getLastRow() {
    return this.rows.length;
  }

  getLastColumn() {
    return this.rows[0].length;
  }

  getRange(row, column, rowCount = 1, columnCount = 1) {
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
      setValue: value => {
        this.rows[row - 1] ??= [];
        this.rows[row - 1][column - 1] = value;
      }
    };
  }

  appendRow(row) {
    this.rows.push(row.slice());
  }
}

class MockSpreadsheet {
  constructor() {
    this.sheets = new Map([
      ['Users', new MockSheet('Users', [
        'userId', 'passwordHash', 'salt', 'role', 'playerId', 'displayName',
        'active', 'createdAt', 'updatedAt', 'mustChangePassword', 'credentialVersion'
      ])],
      ['AccessLogs', new MockSheet('AccessLogs', [
        'timestamp', 'userId', 'action', 'targetId', 'result'
      ])],
      ['Players', new MockSheet('Players', [
        'playerId', 'playerName', 'jerseyNumber', 'position', 'active',
        'createdAt', 'updatedAt'
      ])],
      ['Injuries', new MockSheet('Injuries', [
        'injuryId', 'playerId', 'injuryDate', 'injuryName', 'bodyPart',
        'symptoms', 'occurrence', 'impact', 'playStatus', 'restStartDate',
        'restEndDate', 'practiceReturnDate', 'matchReturnDate',
        'normalReturnDate', 'recoveryDate', 'recoveryStatus',
        'hospitalVisited', 'hospitalName', 'visitDate', 'department',
        'diagnosis', 'examination', 'treatment', 'medication', 'followUp',
        'nextVisitDate', 'currentStatus', 'painLevel', 'currentImpact',
        'currentAbility', 'restrictedMovement', 'playerComment', 'createdAt',
        'updatedAt', 'updatedBy', 'affectedIn2026', 'clientRequestId'
      ])],
      ['TrainerActions', new MockSheet('TrainerActions', [
        'actionId', 'injuryId', 'playerId', 'trainerName', 'actionDate',
        'firstAid', 'icing', 'taping', 'stretching', 'massage',
        'rehabilitation', 'trainingRestriction', 'menuChange', 'otherAction',
        'comment', 'createdAt', 'updatedAt'
      ])]
    ]);
  }

  getSheetByName(name) {
    return this.sheets.get(name);
  }
}

function createAuthContext() {
  const properties = new Map([['DATABASE_SPREADSHEET_ID', 'test-db']]);
  const spreadsheet = new MockSpreadsheet();
  const sessions = new Map();
  let kdfCalls = 0;
  const context = {
    Uint8Array,
    PasswordKdf: {
      derivePasswordKey(password, salt) {
        kdfCalls++;
        return new Uint8Array(crypto.createHash('sha256')
          .update(Buffer.from(password))
          .update(Buffer.from(salt))
          .digest());
      }
    },
    LockService: {
      getScriptLock: () => ({ waitLock() {}, releaseLock() {} })
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: key => properties.get(key) || null,
        setProperty: (key, value) => properties.set(key, value),
        deleteProperty: key => properties.delete(key)
      })
    },
    CacheService: {
      getScriptCache: () => ({
        put(key, value, seconds) {
          sessions.set(key, { value, expiresAt: Date.now() + seconds * 1000 });
        },
        get(key) {
          const entry = sessions.get(key);
          if (!entry || entry.expiresAt <= Date.now()) return null;
          return entry.value;
        },
        remove: key => sessions.delete(key)
      })
    },
    SpreadsheetApp: {
      openById: () => spreadsheet
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' },
      getUuid: () => crypto.randomUUID(),
      newBlob: value => ({
        getBytes: () => Array.from(Buffer.from(String(value), 'utf8'), byte =>
          byte > 127 ? byte - 256 : byte
        )
      }),
      computeDigest: (_algorithm, bytes) =>
        Array.from(crypto.createHash('sha256').update(Buffer.from(bytes)).digest(), byte =>
          byte > 127 ? byte - 256 : byte
        ),
      formatDate: (_date, _timezone, pattern) =>
        pattern === 'yyyy-MM-dd' ? '2026-12-13' : '2026',
      base64EncodeWebSafe: bytes =>
        Buffer.from(Array.from(bytes, byte => byte & 0xff)).toString('base64url'),
      base64DecodeWebSafe: value =>
        Array.from(Buffer.from(value, 'base64url'), byte =>
          byte > 127 ? byte - 256 : byte
        )
    }
  };
  vm.createContext(context);
  vm.runInContext(
    fs.readFileSync('SpreadsheetService.gs', 'utf8') +
      '\n' + fs.readFileSync('Auth.gs', 'utf8') +
      '\n' + fs.readFileSync('InjuryService.gs', 'utf8') +
      '\n' + fs.readFileSync('TrainerService.gs', 'utf8') +
      '\n' + fs.readFileSync('PlayerService.gs', 'utf8') +
      '\n' + fs.readFileSync('DashboardService.gs', 'utf8') +
      '\n' + fs.readFileSync('CsvService.gs', 'utf8') +
      '\n' + fs.readFileSync('Code.gs', 'utf8'),
    context
  );
  return { context, properties, spreadsheet, getKdfCalls: () => kdfCalls };
}

test('shows bootstrap setup only while a token is issued and no users exist', () => {
  const { context, properties, spreadsheet } = createAuthContext();
  assert.equal(context.isBootstrapSetupAvailable_(), false);

  properties.set('INITIAL_TRAINER_BOOTSTRAP_DIGEST', 'pending-digest');
  assert.equal(context.isBootstrapSetupAvailable_(), true);

  spreadsheet.getSheetByName('Users').appendRow([
    'admin', 'hash', 'salt', 'admin', '', '管理者',
    true, new Date(), new Date(), false, 1
  ]);
  assert.equal(context.isBootstrapSetupAvailable_(), false);
});

test('trainers manage players, accounts, dashboard filters, and CSV export', () => {
  const { context, spreadsheet } = createAuthContext();
  const bootstrapToken = context.createBootstrapToken_();
  assert.equal(context.createInitialAdmin(
    bootstrapToken,
    'head.coach',
    '管理者',
    'original trainer password'
  ).ok, true);
  const trainerLogin = context.login('head.coach', 'original trainer password');
  assert.equal(trainerLogin.ok, true);

  const savedPlayer = context.saveAdminPlayer(trainerLogin.token, {
    playerName: '選手A',
    jerseyNumber: '10',
    position: 'FW',
    active: true
  });
  assert.equal(savedPlayer.ok, true);
  assert.equal(savedPlayer.player.playerId, 'P0001');
  assert.equal(context.listAdminPlayers(trainerLogin.token).players[0].hasAccount, false);

  const account = context.createPlayerAccount(
    trainerLogin.token,
    savedPlayer.player.playerId,
    'player.a'
  );
  assert.equal(account.ok, true);
  assert.match(account.temporaryPassword, /^[A-Za-z0-9]{9}$/);
  const firstLogin = context.login(account.userId, account.temporaryPassword);
  assert.equal(firstLogin.ok, true);
  assert.equal(firstLogin.user.mustChangePassword, true);
  const passwordChange = context.changePassword(
    firstLogin.token,
    account.temporaryPassword,
    'player password 9'
  );
  assert.equal(passwordChange.ok, true);
  const playerLogin = context.login(account.userId, 'player password 9');
  assert.equal(playerLogin.ok, true);

  const injury = context.saveMyInjury(playerLogin.token, {
    injuryDate: '2026-03-01',
    injuryName: '肉離れ',
    bodyPart: '太もも',
    symptoms: '痛み',
    occurrence: '練習中',
    impact: '走れない',
    playStatus: '途中でプレーを中止した',
    currentStatus: '治療中',
    hospitalVisited: 'いいえ',
    affectedIn2026: true
  }, 'a'.repeat(32));
  assert.equal(injury.ok, true);
  const action = context.saveTrainerAction(trainerLogin.token, injury.injury.injuryId, {
    trainerName: 'トレーナーA',
    actionDate: '2026-03-02',
    firstAid: '患部を確認',
    icing: true,
    taping: false,
    stretching: false,
    massage: false,
    rehabilitation: false,
    trainingRestriction: false,
    menuChange: false,
    otherAction: '',
    comment: ''
  }, 'b'.repeat(32));
  assert.equal(action.ok, true);

  const dashboard = context.getAdminDashboard(trainerLogin.token);
  assert.equal(dashboard.dashboard.playerCount, 1);
  assert.equal(dashboard.dashboard.injuryCount, 1);
  assert.equal(dashboard.dashboard.treatmentPlayerCount, 1);
  assert.equal(context.searchAdminInjuries(trainerLogin.token, {
    player: '選手A',
    bodyPart: '太もも',
    month: '2026-03',
    hospitalVisited: 'いいえ'
  }).totalCount, 1);
  assert.equal(context.searchAdminInjuries(trainerLogin.token, {
    currentStatus: '完治'
  }).totalCount, 0);
  assert.equal(context.searchAdminInjuries(trainerLogin.token, {
    playerId: 'P0001'
  }).totalCount, 1);
  assert.equal(context.searchAdminInjuries(trainerLogin.token, {
    playerId: 'P0001-extra'
  }).totalCount, 0);

  const csv = context.exportAdminInjuriesCsv(trainerLogin.token);
  assert.equal(csv.ok, true);
  assert.match(csv.csv, /選手名/);
  assert.match(csv.csv, /選手A/);
  assert.match(csv.csv, /トレーナーA/);
  assert.match(context.csvEscapeCell_('=1+1'), /^"'=1\+1"$/);
  assert.throws(() => context.getAdminDashboard(playerLogin.token), /権限がありません/);
  assert.throws(() => context.exportAdminInjuriesCsv(playerLogin.token), /権限がありません/);

  const suspended = context.setPlayerAccountActive(
    trainerLogin.token,
    account.userId,
    false
  );
  assert.equal(suspended.ok, true);
  assert.throws(() => context.getCurrentUser(playerLogin.token), /アカウントは無効/);
  assert.equal(context.login(account.userId, 'player password 9').ok, false);
  assert.equal(context.setPlayerAccountActive(
    trainerLogin.token,
    account.userId,
    true
  ).ok, true);
  assert.equal(context.login(account.userId, 'player password 9').ok, true);

  const updatedPlayer = context.saveAdminPlayer(trainerLogin.token, {
    ...savedPlayer.player,
    playerName: '選手A・更新',
    expectedUpdatedAt: savedPlayer.player.updatedAt,
    active: false
  });
  assert.equal(updatedPlayer.ok, true);
  assert.equal(spreadsheet.getSheetByName('Users').rows[2][6], false);
  const secondPlayer = context.saveAdminPlayer(trainerLogin.token, {
    playerName: '選手B',
    position: 'GK',
    active: true
  });
  assert.equal(secondPlayer.player.playerId, 'P0002');
});

test('admin indexes handle prototype-named IDs and CSV guards formulas after whitespace', () => {
  const { context, spreadsheet } = createAuthContext();
  const bootstrapToken = context.createBootstrapToken_();
  context.createInitialAdmin(
    bootstrapToken,
    'head.coach',
    '管理者',
    'original trainer password'
  );
  const trainer = context.login('head.coach', 'original trainer password');
  spreadsheet.getSheetByName('Players').appendRow([
    '__proto__', '特殊ID選手', '', '', true, new Date(), new Date()
  ]);
  spreadsheet.getSheetByName('Users').appendRow([
    'player.proto', 'unused-hash', 'unused-salt', 'player', '__proto__',
    '特殊ID選手', true, new Date(), new Date(), false, 1
  ]);
  const injurySheet = spreadsheet.getSheetByName('Injuries');
  const injuryValues = {
    injuryId: 'prototype-injury',
    playerId: '__proto__',
    injuryDate: '2026-03-01',
    injuryName: '違和感',
    bodyPart: '膝',
    currentStatus: '治療中',
    hospitalVisited: 'いいえ',
    affectedIn2026: true
  };
  const injuryRow = injurySheet.rows[0].map(function (header) {
    return injuryValues[header] === undefined ? '' : injuryValues[header];
  });
  injurySheet.appendRow(injuryRow);

  const players = context.listAdminPlayers(trainer.token).players;
  assert.equal(players[0].userId, 'player.proto');
  assert.equal(players[0].hasAccount, true);
  const dashboard = context.getAdminDashboard(trainer.token).dashboard;
  assert.equal(dashboard.treatmentPlayerCount, 1);
  assert.equal(dashboard.players[0].playerId, '__proto__');
  assert.equal(context.searchAdminInjuries(trainer.token, {
    player: '特殊ID選手'
  }).totalCount, 1);
  assert.equal(context.csvEscapeCell_(' \t=1+1'), '"\' \t=1+1"');
});

test('bootstraps one trainer, enforces login limits, and revokes sessions on logout', () => {
  const { context, spreadsheet, getKdfCalls } = createAuthContext();
  const bootstrapToken = context.createBootstrapToken_();
  assert.equal(bootstrapToken.length, 64);
  assert.equal(context.createInitialAdmin(
    bootstrapToken,
    'Head.Coach',
    '管理者',
    'a secure password 123'
  ).ok, true);

  const users = spreadsheet.getSheetByName('Users');
  const trainerRow = users.rows[1];
  assert.equal(trainerRow[0], 'head.coach');
  assert.equal(trainerRow[3], 'admin');
  assert.match(trainerRow[1], /^pbkdf2-sha256\$600000\$/);
  assert.notEqual(trainerRow[1], 'a secure password 123');
  assert.equal(context.createInitialAdmin(
    bootstrapToken,
    'another.admin',
    'Another',
    'another secure password 456'
  ).ok, false);

  const login = context.login('HEAD.COACH', 'a secure password 123');
  assert.equal(login.ok, true);
  assert.equal(login.user.role, 'admin');
  assert.equal(context.getCurrentUser(login.token).userId, 'head.coach');
  context.logout(login.token);
  assert.throws(() => context.getCurrentUser(login.token), /有効期限が切れました/);

  for (let attempt = 0; attempt < 5; attempt++) {
    assert.equal(context.login('head.coach', 'wrong password').ok, false);
  }
  const callsBeforeLockedAttempt = getKdfCalls();
  assert.equal(context.login('head.coach', 'a secure password 123').ok, false);
  assert.equal(getKdfCalls(), callsBeforeLockedAttempt);
});

test('only admins may create admin accounts while managers can create other staff roles', () => {
  const { context } = createAuthContext();
  const bootstrapToken = context.createBootstrapToken_();
  context.createInitialAdmin(bootstrapToken, 'admin.one', '管理者', 'admin password 123');
  const admin = context.login('admin.one', 'admin password 123');

  const managerAccount = context.createStaffAccount(
    admin.token,
    'manager',
    'manager.one',
    '監督'
  );
  assert.equal(managerAccount.ok, true);
  const managerFirstLogin = context.login(managerAccount.userId, managerAccount.temporaryPassword);
  const managerPasswordChange = context.changePassword(
    managerFirstLogin.token,
    managerAccount.temporaryPassword,
    'manager password 123'
  );
  const manager = context.login(managerAccount.userId, 'manager password 123');
  assert.equal(managerPasswordChange.ok, true);

  assert.equal(context.createStaffAccount(
    manager.token,
    'admin',
    'admin.two',
    '追加管理者'
  ).ok, false);
  assert.equal(context.createStaffAccount(
    manager.token,
    'trainer',
    'trainer.one',
    'トレーナー'
  ).ok, true);
  assert.equal(context.createStaffAccount(
    admin.token,
    'admin',
    'admin.two',
    '追加管理者'
  ).ok, true);
});

test('migrates only the unique legacy bootstrap trainer and revokes their session', () => {
  const { context, spreadsheet } = createAuthContext();
  const bootstrapToken = context.createBootstrapToken_();
  context.createInitialAdmin(bootstrapToken, 'head.coach', '監督', 'admin password 123');
  const users = spreadsheet.getSheetByName('Users');
  users.rows[1][3] = 'trainer';
  spreadsheet.getSheetByName('AccessLogs').appendRow([
    new Date(), 'head.coach', 'bootstrap_trainer', '', 'success'
  ]);
  const login = context.login('head.coach', 'admin password 123');
  assert.equal(login.user.role, 'trainer');

  const migration = context.migrateLegacyBootstrapTrainerToAdmin_();
  assert.equal(migration.ok, true);
  assert.equal(migration.migrated, true);
  assert.equal(users.rows[1][3], 'admin');
  assert.equal(users.rows[1][10], 2);
  assert.throws(() => context.getCurrentUser(login.token), /認証情報が更新されました/);
  assert.equal(context.migrateLegacyBootstrapTrainerToAdmin_().migrated, false);
});

test('refuses to promote an ambiguous legacy bootstrap account', () => {
  const { context, spreadsheet } = createAuthContext();
  const bootstrapToken = context.createBootstrapToken_();
  context.createInitialAdmin(bootstrapToken, 'head.coach', '監督', 'admin password 123');
  const users = spreadsheet.getSheetByName('Users');
  users.rows[1][3] = 'trainer';
  const logs = spreadsheet.getSheetByName('AccessLogs');
  logs.appendRow([new Date(), 'head.coach', 'bootstrap_trainer', '', 'success']);
  logs.appendRow([new Date(), 'head.coach', 'bootstrap_trainer', '', 'success']);

  assert.throws(() => context.migrateLegacyBootstrapTrainerToAdmin_(), /複数あります/);
  assert.equal(users.rows[1][3], 'trainer');
  assert.equal(users.rows[1][10], 1);
});

test('accepts nine-character passwords and rejects shorter passwords', () => {
  const { context } = createAuthContext();
  const bootstrapToken = context.createBootstrapToken_();
  assert.equal(context.createInitialAdmin(
    bootstrapToken,
    'head.coach',
    '管理者',
    'short123'
  ).ok, false);

  const created = context.createInitialAdmin(
    ' \n' + bootstrapToken + ' ',
    'head.coach',
    '管理者',
    'validpass'
  );
  assert.equal(created.ok, true);

  const login = context.login('head.coach', 'validpass');
  assert.equal(login.ok, true);
  assert.equal(context.changePassword(login.token, 'validpass', 'short123').ok, false);
  assert.equal(context.changePassword(login.token, 'validpass', 'newpass99').ok, true);
});

test('role guards return the player identity from the server-side user record', () => {
  const { context, spreadsheet } = createAuthContext();
  context.createBootstrapToken_();
  const users = spreadsheet.getSheetByName('Users');
  const pepper = context.PropertiesService.getScriptProperties()
    .getProperty('AUTH_PASSWORD_PEPPER');
  const salt = Buffer.alloc(16, 7);
  const passwordBytes = Buffer.from('player password 123\u0000' + pepper, 'utf8');
  const hash = crypto.createHash('sha256')
    .update(passwordBytes)
    .update(salt)
    .digest('base64url');
  const base64Salt = salt.toString('base64url');
  users.appendRow([
    'player.one',
    'pbkdf2-sha256$600000$' + hash,
    base64Salt,
    'player',
    'player-001',
    '選手A',
    true,
    new Date(),
    new Date(),
    false,
    1
  ]);

  const login = context.login('player.one', 'player password 123');
  assert.equal(login.ok, true);
  assert.equal(login.user.playerId, 'player-001');
  assert.equal(context.requirePlayer_(login.token).playerId, 'player-001');
  assert.throws(() => context.requireTrainer_(login.token), /権限がありません/);
  users.appendRow([
    'player.two', 'unused-hash', 'unused-salt', 'player', 'player-001',
    'Duplicate', true, new Date(), new Date(), false, 1
  ]);
  assert.throws(() => context.requirePlayer_(login.token), /未設定または重複/);
});

test('trainer resets a password once and the user must change it before using the session', () => {
  const { context, spreadsheet } = createAuthContext();
  const bootstrapToken = context.createBootstrapToken_();
  context.createInitialAdmin(
    bootstrapToken,
    'head.coach',
    '管理者',
    'original trainer password'
  );
  const users = spreadsheet.getSheetByName('Users');
  const pepper = context.PropertiesService.getScriptProperties()
    .getProperty('AUTH_PASSWORD_PEPPER');
  const playerSalt = Buffer.alloc(16, 11);
  const playerPassword = 'original player password';
  const playerHash = crypto.createHash('sha256')
    .update(Buffer.from(playerPassword + '\u0000' + pepper, 'utf8'))
    .update(playerSalt)
    .digest('base64url');
  users.appendRow([
    'player.one',
    'pbkdf2-sha256$600000$' + playerHash,
    playerSalt.toString('base64url'),
    'player',
    'player-001',
    '選手A',
    true,
    new Date(),
    new Date(),
    false,
    1
  ]);

  const trainerLogin = context.login('head.coach', 'original trainer password');
  const playerLogin = context.login('player.one', playerPassword);
  assert.equal(playerLogin.ok, true);
  const reset = context.resetUserPassword(trainerLogin.token, 'player.one');
  assert.equal(reset.ok, true);
  assert.match(reset.temporaryPassword, /^[A-Za-z0-9]{9}$/);
  assert.equal(users.rows[2][9], true);
  assert.equal(users.rows[2][10], 2);
  assert.throws(() => context.getCurrentUser(playerLogin.token), /認証情報が更新されました/);

  const forcedLogin = context.login('player.one', reset.temporaryPassword);
  assert.equal(forcedLogin.ok, true);
  assert.equal(forcedLogin.user.mustChangePassword, true);
  assert.throws(() => context.requirePlayer_(forcedLogin.token), /仮パスワードを変更してください/);

  const changed = context.changePassword(
    forcedLogin.token,
    reset.temporaryPassword,
    'a brand new player password'
  );
  assert.equal(changed.ok, true);
  assert.equal(changed.user.mustChangePassword, false);
  assert.equal(users.rows[2][10], 3);
  assert.throws(() => context.getCurrentUser(forcedLogin.token), /有効期限が切れました/);
  assert.equal(context.requirePlayer_(changed.token).playerId, 'player-001');
  assert.equal(context.login('player.one', playerPassword).ok, false);
});

test('project owner can recover a trainer with a short-lived one-time token', () => {
  const { context } = createAuthContext();
  const bootstrapToken = context.createBootstrapToken_();
  context.createInitialAdmin(
    bootstrapToken,
    'head.coach',
    '管理者',
    'original trainer password'
  );
  const ownerToken = context.createOwnerAdminRecoveryToken_();
  const result = context.recoverOwnerAdminPassword(ownerToken, 'head.coach');
  assert.equal(result.ok, true);
  assert.equal(result.userId, 'head.coach');
  assert.match(result.temporaryPassword, /^[A-Za-z0-9]{9}$/);
  assert.equal(context.recoverOwnerAdminPassword(ownerToken, 'head.coach').ok, false);

  const login = context.login('head.coach', result.temporaryPassword);
  assert.equal(login.ok, true);
  assert.equal(login.user.mustChangePassword, true);
});
