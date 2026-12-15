import assert from 'node:assert/strict';
import fs from 'node:fs';
import test from 'node:test';
import vm from 'node:vm';

class MockSheet {
  constructor(headers) {
    this.rows = [headers];
  }

  getDataRange() {
    return { getValues: () => this.rows.map(row => row.slice()) };
  }

  getLastColumn() {
    return this.rows[0].length;
  }

  appendRow(row) {
    this.rows.push(row.slice());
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
      })
    };
  }
}

function createInjuryContext() {
  const injurySheet = new MockSheet([
    'injuryId', 'playerId', 'injuryDate', 'injuryName', 'bodyPart',
    'symptoms', 'occurrence', 'impact', 'playStatus', 'restStartDate',
    'restEndDate', 'practiceReturnDate', 'matchReturnDate',
    'normalReturnDate', 'recoveryDate', 'recoveryStatus',
    'hospitalVisited', 'hospitalName', 'visitDate', 'department',
    'diagnosis', 'examination', 'treatment', 'medication', 'followUp',
    'nextVisitDate', 'currentStatus', 'painLevel', 'currentImpact',
    'currentAbility', 'restrictedMovement', 'playerComment', 'createdAt',
    'updatedAt', 'updatedBy', 'affectedIn2026', 'clientRequestId'
  ]);
  const trainerActionSheet = new MockSheet([
    'actionId', 'injuryId', 'playerId', 'trainerName', 'actionDate',
    'firstAid', 'icing', 'taping', 'stretching', 'massage',
    'rehabilitation', 'trainingRestriction', 'menuChange', 'otherAction',
    'comment', 'createdAt', 'updatedAt'
  ]);
  const playerSheet = new MockSheet([
    'playerId', 'playerName', 'jerseyNumber', 'position', 'active',
    'createdAt', 'updatedAt'
  ]);
  playerSheet.appendRow(['player-A', '選手A', 10, 'FW', true, '', '']);
  const usersSheet = new MockSheet([
    'userId', 'passwordHash', 'salt', 'role', 'playerId', 'displayName',
    'active', 'createdAt', 'updatedAt', 'mustChangePassword', 'credentialVersion'
  ]);
  const accessLogRows = [];
  const spreadsheet = {
    getSheetByName(name) {
      if (name === 'Injuries') return injurySheet;
      if (name === 'TrainerActions') return trainerActionSheet;
      if (name === 'Players') return playerSheet;
      if (name === 'Users') return usersSheet;
      if (name === 'AccessLogs') {
        return { appendRow: row => accessLogRows.push(row) };
      }
      return null;
    }
  };
  let idSequence = 0;
  const context = {
    Uint8Array,
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: key => key === 'DATABASE_SPREADSHEET_ID' ? 'test-db' : null
      })
    },
    SpreadsheetApp: { openById: () => spreadsheet },
    LockService: {
      getScriptLock: () => ({ waitLock() {}, releaseLock() {} })
    },
    Utilities: {
      formatDate: (_date, _timezone, pattern) =>
        pattern === 'yyyy-MM-dd' ? '2026-12-13' : '2026',
      getUuid: () => (++idSequence).toString(16).padStart(8, '0') + '-0000-4000-8000-000000000000'
    }
  };
  vm.createContext(context);
  vm.runInContext(
    fs.readFileSync('SpreadsheetService.gs', 'utf8') +
      '\n' + fs.readFileSync('Auth.gs', 'utf8') +
      '\n' + fs.readFileSync('InjuryService.gs', 'utf8') +
      '\n' + fs.readFileSync('TrainerService.gs', 'utf8'),
    context
  );
  const identities = new Map([
    ['player-a-token', { userId: 'player.a', role: 'player', playerId: 'player-A' }],
    ['player-b-token', { userId: 'player.b', role: 'player', playerId: 'player-B' }],
    ['trainer-token', { userId: 'trainer.one', role: 'trainer', playerId: '' }]
  ]);
  context.requirePlayer_ = token => {
    const user = identities.get(token);
    if (!user || user.role !== 'player') throw new Error('invalid player session');
    return user;
  };
  const requireManagementUser = token => {
    const user = identities.get(token);
    if (!user || user.role === 'player') throw new Error('invalid trainer session');
    return user;
  };
  context.requireManagementViewer_ = requireManagementUser;
  context.requireTrainer_ = requireManagementUser;
  context.logAccess_ = (...entry) => accessLogRows.push(entry);
  context.getDatabaseSpreadsheet_ = () => spreadsheet;
  context.newRandomToken_ = () => (++idSequence).toString(16).padStart(64, '0');
  context.isActiveValue_ = value => value === true || String(value).toLowerCase() === 'true';
  return { context, injurySheet, trainerActionSheet, accessLogRows };
}

function validInput(overrides = {}) {
  return {
    injuryDate: '2026-03-01',
    injuryName: '筋肉痛',
    bodyPart: '太もも',
    symptoms: '張りがある',
    occurrence: '練習中のダッシュで発生',
    impact: '全力疾走に支障がある',
    playStatus: '一部制限してプレーを続けた',
    restStartDate: '',
    restEndDate: '',
    practiceReturnDate: '',
    matchReturnDate: '',
    normalReturnDate: '',
    recoveryDate: '',
    recoveryStatus: '治療中',
    hospitalVisited: 'いいえ',
    hospitalName: '',
    visitDate: '',
    department: '',
    diagnosis: '',
    examination: '',
    treatment: '',
    medication: '',
    followUp: '',
    nextVisitDate: '',
    currentStatus: '治療中',
    painLevel: '',
    currentImpact: '',
    currentAbility: '',
    restrictedMovement: '',
    playerComment: '',
    affectedIn2026: true,
    ...overrides
  };
}

test('player records are isolated, edits are optimistic, and duplicate creates are idempotent', () => {
  const { context, accessLogRows } = createInjuryContext();
  const input = validInput({ playerId: 'player-B' });
  const first = context.saveMyInjury('player-a-token', input, 'a'.repeat(32));
  assert.equal(first.ok, true);
  assert.equal(first.injury.playerId, 'player-A');
  assert.equal(first.injury.hospitalVisited, 'いいえ');
  assert.equal(first.injury.hospitalName, '');

  const duplicate = context.saveMyInjury('player-a-token', input, 'a'.repeat(32));
  assert.equal(duplicate.ok, true);
  assert.equal(duplicate.duplicate, true);
  assert.equal(duplicate.injury.injuryId, first.injury.injuryId);

  const asAnotherPlayer = context.getMyInjury('player-b-token', first.injury.injuryId);
  assert.equal(asAnotherPlayer.ok, false);
  const unauthorizedEdit = context.saveMyInjury('player-b-token', {
    ...validInput(),
    injuryId: first.injury.injuryId,
    expectedUpdatedAt: first.injury.updatedAt
  }, '');
  assert.equal(unauthorizedEdit.ok, false);
  assert.ok(accessLogRows.some(entry =>
    entry[0] === 'player.b' &&
    entry[1] === 'injury_view' &&
    entry[2] === first.injury.injuryId &&
    entry[3] === 'failure'
  ));
  assert.ok(accessLogRows.some(entry =>
    entry[0] === 'player.b' &&
    entry[1] === 'injury_update' &&
    entry[2] === first.injury.injuryId &&
    entry[3] === 'failure'
  ));
  assert.equal(context.listMyInjuries('player-b-token').totalCount, 0);

  const updated = context.saveMyInjury('player-a-token', {
    ...validInput({ impact: '痛みで全力疾走ができない' }),
    injuryId: first.injury.injuryId,
    expectedUpdatedAt: first.injury.updatedAt
  }, '');
  assert.equal(updated.ok, true);
  assert.equal(updated.injury.impact, '痛みで全力疾走ができない');
  assert.equal(context.saveMyInjury('player-a-token', {
    ...validInput(),
    injuryId: first.injury.injuryId,
    expectedUpdatedAt: first.injury.updatedAt
  }, '').ok, false);
});

test('validates 2026 relevance, date order, pain scale, and calculates periods only when complete', () => {
  const { context } = createInjuryContext();
  const historical = validInput({
    injuryDate: '2025-11-20',
    affectedIn2026: false
  });
  assert.throws(
    () => context.saveMyInjury('player-a-token', historical, 'b'.repeat(32)),
    /2026年中にプレーへ影響/
  );

  const record = context.saveMyInjury('player-a-token', validInput({
    injuryDate: '2025-11-20',
    affectedIn2026: true,
    restStartDate: '2026-02-01',
    restEndDate: '2026-02-03',
    recoveryDate: '2026-02-10',
    nextVisitDate: '2027-01-05',
    painLevel: '0'
  }), 'c'.repeat(32));
  assert.equal(record.ok, true);
  assert.equal(record.injury.restDays, 3);
  assert.equal(record.injury.recoveryDays, 83);
  assert.equal(record.injury.painLevel, 0);
  assert.equal(record.injury.affectedIn2026, true);

  assert.throws(
    () => context.saveMyInjury('player-a-token', validInput({
      restStartDate: '2026-03-05',
      restEndDate: '2026-03-04'
    }), 'd'.repeat(32)),
    /休養終了日/
  );
  assert.throws(
    () => context.saveMyInjury('player-a-token', validInput({ painLevel: '11' }), 'e'.repeat(32)),
    /0～10/
  );
  assert.throws(
    () => context.saveMyInjury('player-a-token', validInput({ injuryDate: '2027-01-01' }), 'f'.repeat(32)),
    /2026年12月31日まで/
  );
});

test('trainers can add and edit multiple actions without trusting a client player ID', () => {
  const { context, trainerActionSheet, accessLogRows } = createInjuryContext();
  const injury = context.saveMyInjury(
    'player-a-token',
    validInput(),
    'a'.repeat(32)
  ).injury;
  const input = {
    trainerName: 'トレーナーA',
    actionDate: '2026-03-02',
    firstAid: '患部を確認',
    icing: true,
    taping: false,
    stretching: false,
    massage: false,
    rehabilitation: false,
    trainingRestriction: true,
    menuChange: false,
    otherAction: '',
    comment: 'ダッシュを制限'
  };
  const requestId = 'b'.repeat(32);
  const first = context.saveTrainerAction(
    'trainer-token',
    injury.injuryId,
    { ...input, playerId: 'player-B' },
    requestId
  );
  assert.equal(first.ok, true);
  assert.equal(first.action.playerId, 'player-A');
  assert.equal(first.action.trainerName, 'トレーナーA');
  assert.equal(trainerActionSheet.rows[1][2], 'player-A');

  const duplicate = context.saveTrainerAction(
    'trainer-token',
    injury.injuryId,
    input,
    requestId
  );
  assert.equal(duplicate.ok, true);
  assert.equal(duplicate.duplicate, true);

  const second = context.saveTrainerAction(
    'trainer-token',
    injury.injuryId,
    { ...input, actionDate: '2026-03-03', icing: false },
    'c'.repeat(32)
  );
  assert.equal(second.ok, true);
  const detail = context.getTrainerInjury('trainer-token', injury.injuryId);
  assert.equal(detail.ok, true);
  assert.equal(detail.playerName, '選手A');
  assert.equal(detail.actions.length, 2);

  assert.equal(context.saveTrainerAction(
    'trainer-token',
    injury.injuryId,
    {
      ...input,
      actionId: first.action.actionId,
      expectedUpdatedAt: 'stale',
      comment: '古い内容'
    },
    ''
  ).ok, false);

  const edited = context.saveTrainerAction(
    'trainer-token',
    injury.injuryId,
    {
      ...input,
      actionId: first.action.actionId,
      expectedUpdatedAt: first.action.updatedAt,
      comment: '更新済み'
    },
    ''
  );
  assert.equal(edited.ok, true);
  assert.equal(edited.action.comment, '更新済み');
  assert.equal(context.listTrainerInjuries('trainer-token').injuries[0].actionCount, 2);
  assert.ok(accessLogRows.some(entry =>
    entry[0] === 'trainer.one' &&
    entry[1] === 'trainer_action_update' &&
    entry[3] === 'success'
  ));
});

test('trainer action APIs enforce role and validate action dates and details', () => {
  const { context } = createInjuryContext();
  const injury = context.saveMyInjury(
    'player-a-token',
    validInput(),
    'd'.repeat(32)
  ).injury;
  const input = {
    trainerName: 'トレーナーA',
    actionDate: '2026-03-02',
    firstAid: '',
    icing: false,
    taping: false,
    stretching: false,
    massage: false,
    rehabilitation: false,
    trainingRestriction: false,
    menuChange: false,
    otherAction: '',
    comment: ''
  };
  assert.throws(
    () => context.listTrainerInjuries('player-a-token'),
    /invalid trainer session/
  );
  assert.throws(
    () => context.getTrainerInjury('player-a-token', injury.injuryId),
    /invalid trainer session/
  );
  assert.throws(
    () => context.saveTrainerAction('player-a-token', injury.injuryId, input, 'e'.repeat(32)),
    /invalid trainer session/
  );
  assert.throws(
    () => context.saveTrainerAction(
      'trainer-token',
      injury.injuryId,
      { ...input, actionDate: '2026-02-28', firstAid: '対応' },
      'f'.repeat(32)
    ),
    /怪我の発生日以降/
  );
  assert.throws(
    () => context.saveTrainerAction(
      'trainer-token',
      injury.injuryId,
      { ...input, actionDate: '2026-12-14', firstAid: '対応' },
      '1'.repeat(32)
    ),
    /未来の日付/
  );
  assert.throws(
    () => context.saveTrainerAction('trainer-token', injury.injuryId, input, '2'.repeat(32)),
    /対応内容またはコメント/
  );
});
