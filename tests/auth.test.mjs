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
    'trainer', 'hash', 'salt', 'trainer', '', '管理者',
    true, new Date(), new Date(), false, 1
  ]);
  assert.equal(context.isBootstrapSetupAvailable_(), false);
});

test('bootstraps one trainer, enforces login limits, and revokes sessions on logout', () => {
  const { context, spreadsheet, getKdfCalls } = createAuthContext();
  const bootstrapToken = context.createBootstrapToken_();
  assert.equal(bootstrapToken.length, 64);
  assert.equal(context.createInitialTrainer(
    bootstrapToken,
    'Head.Coach',
    '管理者',
    'a secure password 123'
  ).ok, true);

  const users = spreadsheet.getSheetByName('Users');
  const trainerRow = users.rows[1];
  assert.equal(trainerRow[0], 'head.coach');
  assert.equal(trainerRow[3], 'trainer');
  assert.match(trainerRow[1], /^pbkdf2-sha256\$600000\$/);
  assert.notEqual(trainerRow[1], 'a secure password 123');
  assert.equal(context.createInitialTrainer(
    bootstrapToken,
    'another.admin',
    'Another',
    'another secure password 456'
  ).ok, false);

  const login = context.login('HEAD.COACH', 'a secure password 123');
  assert.equal(login.ok, true);
  assert.equal(login.user.role, 'trainer');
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

test('accepts nine-character passwords and rejects shorter passwords', () => {
  const { context } = createAuthContext();
  const bootstrapToken = context.createBootstrapToken_();
  assert.equal(context.createInitialTrainer(
    bootstrapToken,
    'head.coach',
    '管理者',
    'short123'
  ).ok, false);

  const created = context.createInitialTrainer(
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
  context.createInitialTrainer(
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
  assert.equal(reset.temporaryPassword.length, 64);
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
  context.createInitialTrainer(
    bootstrapToken,
    'head.coach',
    '管理者',
    'original trainer password'
  );
  const ownerToken = context.createOwnerAdminRecoveryToken_();
  const result = context.recoverOwnerAdminPassword(ownerToken, 'head.coach');
  assert.equal(result.ok, true);
  assert.equal(result.userId, 'head.coach');
  assert.equal(result.temporaryPassword.length, 64);
  assert.equal(context.recoverOwnerAdminPassword(ownerToken, 'head.coach').ok, false);

  const login = context.login('head.coach', result.temporaryPassword);
  assert.equal(login.ok, true);
  assert.equal(login.user.mustChangePassword, true);
});
