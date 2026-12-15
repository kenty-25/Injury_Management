const ADMIN_CSV_COLUMNS_ = [
  ['playerName', '選手名'],
  ['injuryDate', '怪我の発生日'],
  ['injuryName', '怪我の名称'],
  ['bodyPart', '部位'],
  ['playStatus', 'プレー継続状況'],
  ['restPeriod', '休養期間'],
  ['normalReturnDate', '通常プレー復帰日'],
  ['recoveryDate', '完治日'],
  ['hospitalName', '病院名'],
  ['diagnosis', '診断内容'],
  ['treatment', '治療・処置内容'],
  ['trainerActions', 'トレーナー対応内容'],
  ['currentStatus', '現在の状態']
];

function exportAdminInjuriesCsv(token) {
  const trainer = requireTrainer_(token);
  const actionRows = readTrainerActionRows_().map(function (item) {
    return item.record;
  });
  const records = readInjuryRows_().map(function (item) {
    return item.record;
  }).filter(function (record) {
    return record.affectedIn2026;
  }).sort(function (left, right) {
    return left.injuryDate.localeCompare(right.injuryDate);
  });

  const rows = [ADMIN_CSV_COLUMNS_.map(function (column) {
    return csvEscapeCell_(column[1]);
  })];
  records.forEach(function (record) {
    const actions = actionRows.filter(function (action) {
      return action.injuryId === record.injuryId;
    }).sort(function (left, right) {
      return left.actionDate.localeCompare(right.actionDate) ||
        left.createdAt.localeCompare(right.createdAt);
    }).map(function (action) {
      const selected = [];
      if (action.firstAid) selected.push(action.firstAid);
      [
        ['icing', 'アイシング'],
        ['taping', 'テーピング'],
        ['stretching', 'ストレッチ'],
        ['massage', 'マッサージ'],
        ['rehabilitation', 'リハビリ'],
        ['trainingRestriction', 'トレーニング制限'],
        ['menuChange', '練習メニュー変更']
      ].forEach(function (entry) {
        if (action[entry[0]]) selected.push(entry[1]);
      });
      if (action.otherAction) selected.push(action.otherAction);
      if (action.comment) selected.push('コメント: ' + action.comment);
      return action.actionDate + ' ' + action.trainerName + ': ' + selected.join(' / ');
    }).join('\n');

    const values = {
      playerName: getTrainerPlayerName_(record.playerId),
      injuryDate: record.injuryDate,
      injuryName: record.injuryName,
      bodyPart: record.bodyPart,
      playStatus: record.playStatus,
      restPeriod: record.restStartDate || record.restEndDate
        ? record.restStartDate + '～' + record.restEndDate
        : '',
      normalReturnDate: record.normalReturnDate,
      recoveryDate: record.recoveryDate,
      hospitalName: record.hospitalName,
      diagnosis: record.diagnosis,
      treatment: record.treatment,
      trainerActions: actions,
      currentStatus: record.currentStatus
    };
    rows.push(ADMIN_CSV_COLUMNS_.map(function (column) {
      return csvEscapeCell_(values[column[0]]);
    }));
  });

  logAccess_(trainer.userId, 'injury_csv_export', '', 'success');
  return {
    ok: true,
    filename: 'injuries-2026.csv',
    csv: rows.map(function (row) {
      return row.join(',');
    }).join('\r\n')
  };
}

function csvEscapeCell_(value) {
  let text = value === null || value === undefined ? '' : String(value);
  if (/^[\u0000-\u0020]*[=+\-@]/.test(text)) {
    text = "'" + text;
  }
  return '"' + text.replace(/"/g, '""') + '"';
}
