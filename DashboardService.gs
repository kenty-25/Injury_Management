function getAdminDashboard(token) {
  const trainer = requireManagementViewer_(token);
  const records = readInjuryRows_().map(function (item) {
    return item.record;
  }).filter(function (record) {
    return record.affectedIn2026;
  });
  const activePlayers = readAdminPlayerRows_().filter(function (item) {
    return item.record.active;
  });
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const treatmentStatuses = ['治療中', '痛みが残っている', '違和感が残っている', '再発した'];
  const rehabStatuses = ['リハビリ中'];
  const uniquePlayerCount = function (matches) {
    const ids = Object.create(null);
    matches.forEach(function (record) {
      if (record.playerId) ids[record.playerId] = true;
    });
    return Object.keys(ids).length;
  };
  const monthly = Array.from({ length: 12 }, function (_, index) {
    const month = String(index + 1).padStart(2, '0');
    return {
      label: String(index + 1) + '月',
      value: records.filter(function (record) {
        return record.injuryDate.slice(0, 7) === '2026-' + month;
      }).length
    };
  });

  const dashboard = {
    playerCount: activePlayers.length,
    injuryCount: records.length,
    treatmentPlayerCount: uniquePlayerCount(records.filter(function (record) {
      return treatmentStatuses.indexOf(record.currentStatus) !== -1;
    })),
    rehabilitationPlayerCount: uniquePlayerCount(records.filter(function (record) {
      return rehabStatuses.indexOf(record.currentStatus) !== -1;
    })),
    completedInjuryCount: records.filter(function (record) {
      return record.currentStatus === '完治';
    }).length,
    hospitalVisitCount: records.filter(function (record) {
      return record.hospitalVisited === 'はい';
    }).length,
    restingPlayerCount: uniquePlayerCount(records.filter(function (record) {
      return record.restStartDate &&
        (!record.restEndDate || record.restEndDate >= today);
    })),
    monthly: monthly,
    bodyParts: tallyDashboardValues_(records, 'bodyPart'),
    injuryTypes: tallyDashboardValues_(records, 'injuryName'),
    statuses: tallyDashboardValues_(records, 'currentStatus'),
    players: tallyDashboardPlayers_(records)
  };
  logAccess_(trainer.userId, 'admin_dashboard_view', '', 'success');
  return { ok: true, dashboard: dashboard };
}

function searchAdminInjuries(token, filters) {
  const trainer = requireManagementViewer_(token);
  const query = normalizeAdminSearchFilters_(filters);
  const nameCache = Object.create(null);
  const results = readInjuryRows_().map(function (item) {
    return item.record;
  }).filter(function (record) {
    return record.affectedIn2026;
  }).map(function (record) {
    if (!nameCache[record.playerId]) {
      nameCache[record.playerId] = getTrainerPlayerName_(record.playerId);
    }
    return {
      injuryId: record.injuryId,
      playerId: record.playerId,
      playerName: nameCache[record.playerId],
      injuryDate: record.injuryDate,
      injuryName: record.injuryName,
      bodyPart: record.bodyPart,
      currentStatus: record.currentStatus,
      hospitalVisited: record.hospitalVisited,
      restDays: record.restDays,
      recoveryDate: record.recoveryDate
    };
  }).filter(function (record) {
    return (!query.playerId || record.playerId.toLowerCase() === query.playerId) &&
      (!query.player || (
        record.playerName.toLowerCase().indexOf(query.player) !== -1 ||
        record.playerId.toLowerCase().indexOf(query.player) !== -1
      )) &&
      (!query.bodyPart || record.bodyPart === query.bodyPart) &&
      (!query.injuryName || record.injuryName.toLowerCase().indexOf(query.injuryName) !== -1) &&
      (!query.month || record.injuryDate.slice(0, 7) === query.month) &&
      (!query.currentStatus || record.currentStatus === query.currentStatus) &&
      (!query.hospitalVisited || record.hospitalVisited === query.hospitalVisited);
  }).sort(function (left, right) {
    return right.injuryDate.localeCompare(left.injuryDate);
  });

  logAccess_(trainer.userId, 'admin_injury_search', '', 'success');
  return { ok: true, totalCount: results.length, injuries: results };
}

function normalizeAdminSearchFilters_(filters) {
  if (filters !== undefined && filters !== null &&
      (typeof filters !== 'object' || Array.isArray(filters))) {
    throw new Error('検索条件を確認してください。');
  }
  const input = filters || {};
  const textFilter = function (field, limit) {
    const value = input[field] === undefined || input[field] === null
      ? ''
      : typeof input[field] === 'string' ? input[field].trim() : null;
    if (value === null || value.length > limit) {
      throw new Error('検索条件を確認してください。');
    }
    return value.toLowerCase();
  };
  const month = textFilter('month', 7);
  if (month && !/^2026-(?:0[1-9]|1[0-2])$/.test(month)) {
    throw new Error('発生年月の検索条件を確認してください。');
  }
  const hospitalVisited = textFilter('hospitalVisited', 10);
  if (hospitalVisited && hospitalVisited !== 'はい' && hospitalVisited !== 'いいえ') {
    throw new Error('受診有無の検索条件を確認してください。');
  }
  const playerId = textFilter('playerId', 64);
  if (playerId && !/^[a-z0-9._-]{1,64}$/.test(playerId)) {
    throw new Error('選手の検索条件を確認してください。');
  }
  return {
    player: textFilter('player', 100),
    playerId: playerId,
    bodyPart: textFilter('bodyPart', 40),
    injuryName: textFilter('injuryName', 100),
    month: month,
    currentStatus: textFilter('currentStatus', 100),
    hospitalVisited: hospitalVisited
  };
}

function tallyDashboardValues_(records, field) {
  const counts = Object.create(null);
  records.forEach(function (record) {
    const value = String(record[field] || '未入力');
    counts[value] = (counts[value] || 0) + 1;
  });
  return Object.keys(counts).map(function (label) {
    return { label: label, value: counts[label] };
  }).sort(function (left, right) {
    return right.value - left.value || left.label.localeCompare(right.label);
  });
}

function tallyDashboardPlayers_(records) {
  const counts = Object.create(null);
  const names = Object.create(null);
  records.forEach(function (record) {
    counts[record.playerId] = (counts[record.playerId] || 0) + 1;
  });
  Object.keys(counts).forEach(function (playerId) {
    names[playerId] = getTrainerPlayerName_(playerId);
  });
  return Object.keys(counts).map(function (playerId) {
    return {
      label: names[playerId],
      playerId: playerId,
      value: counts[playerId]
    };
  }).sort(function (left, right) {
    return right.value - left.value || left.label.localeCompare(right.label);
  });
}
