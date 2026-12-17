/**
 * SigmaScript Cloud Sync Backend (Google Apps Script Web App)
 *
 * Sheet schemas:
 *   Levels: ['uid', 'title', 'author', 'difficulty', 'postedAt', 'ratingSum', 'ratingCount', 'ratingsByUser', 'levelJson']
 *   Users:  ['nameKey', 'displayName', 'ownerToken', 'claimedAt']
 *   Saves:           ['nameKey', 'username', 'pin', 'ownerToken', 'updatedAt', 'saveJson']
 *   Banned:          ['nameKey', 'ownerToken', 'bannedAt', 'reason']
 *   Admins:          ['nameKey', 'grantedBy', 'grantedAt']
 *   DeletedAccounts: ['nameKey', 'originalUsername', 'deletedBy', 'deletedAt', 'pin', 'ownerToken', 'saveJson', 'wasAdmin']
 *   DeletedLevels:   ['uid', 'title', 'author', 'difficulty', 'postedAt', 'ratingSum', 'ratingCount', 'ratingsByUser', 'levelJson', 'deletedBy', 'deletedAt']
 *   AccountHistory:  ['nameKey', 'event', 'byAdmin', 'at', 'detail']
 *   AccountLocks:    ['nameKey', 'lockName', 'lockPin', 'lockedBy', 'lockedAt', 'chatBlocked']
 *   Presence:        ['nameKey', 'username', 'ownerToken', 'lastSeenAt']
 *   Messages:        ['msgId', 'convoKey', 'fromKey', 'fromUser', 'toKey', 'toUser', 'text', 'createdAt', 'readAt', 'notifDismissedAt', 'mediaJson']
 */

const MAX_CELL_CHARS_ = 49000;
const MAX_AURA_CAP_ = 100000000;
const AURA_ALERT_THRESHOLD_ = 50000;
const ADMIN_NAME_KEY_ = 'therealdevan';
const OWNER_ADMIN_TAB_PASSCODE_ = '343604can=admintab';
const VALID_RATED_DIFFS_ = ['Art', 'Easy', 'Medium', 'Hard', 'Extreme', 'Sigma Impossible'];

function normalizeDifficulty_(d) {
  const s = String(d || '').trim();
  for (let i = 0; i < VALID_RATED_DIFFS_.length; i++) {
    if (VALID_RATED_DIFFS_[i].toLowerCase() === s.toLowerCase()) return VALID_RATED_DIFFS_[i];
  }
  return 'Unrated';
}

function getLevelsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Levels');
  if (!sh) {
    sh = ss.insertSheet('Levels');
    sh.appendRow(['uid', 'title', 'author', 'difficulty', 'postedAt', 'ratingSum', 'ratingCount', 'ratingsByUser', 'levelJson']);
  }
  return sh;
}

function getUsersSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Users');
  if (!sh) {
    sh = ss.insertSheet('Users');
    sh.appendRow(['nameKey', 'displayName', 'ownerToken', 'claimedAt']);
  }
  return sh;
}

function getSavesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Saves');
  if (!sh) {
    sh = ss.insertSheet('Saves');
    sh.appendRow(['nameKey', 'username', 'pin', 'ownerToken', 'updatedAt', 'saveJson']);
  }
  return sh;
}

function getBannedSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Banned');
  if (!sh) {
    sh = ss.insertSheet('Banned');
    sh.appendRow(['nameKey', 'ownerToken', 'bannedAt', 'reason', 'displayName']);
  } else if (sh.getLastColumn() < 5) {
    sh.getRange(1, 5).setValue('displayName');
  }
  return sh;
}

function getAdminsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Admins');
  if (!sh) {
    sh = ss.insertSheet('Admins');
    sh.appendRow(['nameKey', 'grantedBy', 'grantedAt', 'role', 'tabPasscode']);
  } else {
    if (sh.getLastColumn() < 4) sh.getRange(1, 4).setValue('role');
    if (sh.getLastColumn() < 5) sh.getRange(1, 5).setValue('tabPasscode');
  }
  return sh;
}

function getDeletedAccountsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('DeletedAccounts');
  if (!sh) {
    sh = ss.insertSheet('DeletedAccounts');
    sh.appendRow(['nameKey', 'originalUsername', 'deletedBy', 'deletedAt', 'pin', 'ownerToken', 'saveJson', 'wasAdmin']);
  }
  return sh;
}

function getDeletedAccountsMap_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('DeletedAccounts');
  const map = {};
  if (!sh) return map;
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const nKey = normalizeName_(rows[i][0]);
    if (!nKey) continue;
    map[nKey] = {
      nameKey: nKey,
      originalUsername: String(rows[i][1] || nKey).trim(),
      deletedBy: String(rows[i][2] || '').trim(),
      deletedAt: Number(rows[i][3]) || 0,
      pin: String(rows[i][4] || '').trim(),
      ownerToken: String(rows[i][5] || '').trim(),
      saveJson: String(rows[i][6] || ''),
      wasAdmin: rows[i][7] === true || String(rows[i][7] || '').toLowerCase() === 'true'
    };
  }
  return map;
}

function getDeletedLevelsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('DeletedLevels');
  if (!sh) {
    sh = ss.insertSheet('DeletedLevels');
    sh.appendRow(['uid', 'title', 'author', 'difficulty', 'postedAt', 'ratingSum', 'ratingCount', 'ratingsByUser', 'levelJson', 'deletedBy', 'deletedAt']);
  }
  return sh;
}

function getAccountHistorySheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('AccountHistory');
  if (!sh) {
    sh = ss.insertSheet('AccountHistory');
    sh.appendRow(['nameKey', 'event', 'byAdmin', 'at', 'detail']);
  }
  return sh;
}

function getAccountLocksSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('AccountLocks');
  if (!sh) {
    sh = ss.insertSheet('AccountLocks');
    sh.appendRow(['nameKey', 'lockName', 'lockPin', 'lockedBy', 'lockedAt', 'chatBlocked', 'versusBlocked']);
  } else if (sh.getLastColumn() < 7) {
    sh.getRange(1, 7).setValue('versusBlocked');
  }
  return sh;
}

function getAccountLocksMap_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('AccountLocks');
  const map = {};
  if (!sh) return map;
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const nKey = normalizeName_(rows[i][0]);
    if (!nKey || nKey === ADMIN_NAME_KEY_) continue;
    const lockName = rows[i][1] === true || String(rows[i][1] || '').toLowerCase() === 'true';
    const lockPin = rows[i][2] === true || String(rows[i][2] || '').toLowerCase() === 'true';
    const chatBlocked = rows[i][5] === true || String(rows[i][5] || '').toLowerCase() === 'true';
    const versusBlocked = rows[i][6] === true || String(rows[i][6] || '').toLowerCase() === 'true';
    map[nKey] = {
      lockName: lockName,
      lockPin: lockPin,
      chatBlocked: chatBlocked,
      versusBlocked: versusBlocked,
      lockedBy: String(rows[i][3] || '').trim(),
      lockedAt: Number(rows[i][4]) || 0
    };
  }
  return map;
}

function isUserVersusBlocked_(userKey, locksMapOpt) {
  const k = normalizeName_(userKey);
  if (!k || k === ADMIN_NAME_KEY_) return false;
  const role = getAdminRole_(k);
  if (isUltimateAdminRole_(role)) return false;
  const map = locksMapOpt || getAccountLocksMap_();
  return !!(map[k] && map[k].versusBlocked);
}

function markVersusKicked_(matchId, targetKey) {
  if (!matchId || !targetKey) return;
  try {
    CacheService.getScriptCache().put('VERSUS_KICK_' + matchId + '_' + normalizeName_(targetKey), '1', 900);
  } catch (_) {}
}

function isForbiddenVersusLevel_(levelKey, levelTitle) {
  const lk = String(levelKey || '').trim().toLowerCase();
  if (lk.indexOf('coder:') === 0) {
    const idx = parseInt(lk.slice(6), 10);
    if (!isNaN(idx) && idx >= 67) return true;
  }
  const t = String(levelTitle || '').trim().toLowerCase();
  if (t.indexOf('ultimate exit') >= 0 || /^level\s*68\b/.test(t)) return true;
  return false;
}

function isVersusKicked_(matchId, targetKey) {
  if (!matchId || !targetKey) return false;
  try {
    return !!CacheService.getScriptCache().get('VERSUS_KICK_' + matchId + '_' + normalizeName_(targetKey));
  } catch (_) {
    return false;
  }
}

function getPresenceSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Presence');
  if (!sh) {
    sh = ss.insertSheet('Presence');
    sh.appendRow(['nameKey', 'username', 'ownerToken', 'lastSeenAt']);
  }
  return sh;
}

const PRESENCE_CACHE_KEY_ = 'LIVE_PRESENCE_V1';
const PRESENCE_SHEET_FLUSH_MS_ = 180000; // Flush to Presence sheet at most once every 3 minutes per player

function readLivePresenceCache_() {
  try {
    const raw = CacheService.getScriptCache().get(PRESENCE_CACHE_KEY_);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch (_) {}
  return {};
}

function writeLivePresenceCache_(map) {
  try {
    const raw = JSON.stringify(map || {});
    if (raw.length < 95000) {
      CacheService.getScriptCache().put(PRESENCE_CACHE_KEY_, raw, 300);
    }
  } catch (_) {}
}

function removePresenceCacheKey_(nameKey) {
  const nKey = normalizeName_(nameKey);
  if (!nKey) return;
  try {
    const liveMap = readLivePresenceCache_();
    if (liveMap[nKey]) {
      delete liveMap[nKey];
      writeLivePresenceCache_(liveMap);
    }
  } catch (_) {}
}

function getPresenceMap_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Presence');
  const map = {};
  if (sh) {
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const nKey = normalizeName_(rows[i][0]);
      if (!nKey) continue;
      const ts = Number(rows[i][3]) || 0;
      if (!map[nKey] || ts > map[nKey].lastSeenAt) {
        map[nKey] = {
          nameKey: nKey,
          username: String(rows[i][1] || '').trim(),
          ownerToken: String(rows[i][2] || '').trim(),
          lastSeenAt: ts
        };
      }
    }
  }
  const liveMap = readLivePresenceCache_();
  Object.keys(liveMap).forEach(function (k) {
    const item = liveMap[k];
    if (!item) return;
    const ts = Number(item.lastSeenAt) || 0;
    if (!map[k] || ts > map[k].lastSeenAt) {
      map[k] = {
        nameKey: k,
        username: String(item.username || (map[k] && map[k].username) || k).trim(),
        ownerToken: String(item.ownerToken || (map[k] && map[k].ownerToken) || '').trim(),
        lastSeenAt: ts
      };
    }
  });
  return map;
}

function touchPresence_(nameKey, username, ownerToken) {
  const nKey = normalizeName_(nameKey || username);
  if (!nKey) return;
  const now = Date.now();
  const disp = String(username || nKey).trim();
  const tok = String(ownerToken || '').trim();

  // Always update in-memory CacheService immediately (0 Google Sheet writes!)
  const liveMap = readLivePresenceCache_();
  const prev = liveMap[nKey] || null;
  const lastFlushed = Number(prev && prev.sheetSavedAt) || 0;
  const shouldFlushSheet = !lastFlushed || (now - lastFlushed) >= PRESENCE_SHEET_FLUSH_MS_;
  liveMap[nKey] = {
    nameKey: nKey,
    username: disp || (prev && prev.username) || nKey,
    ownerToken: tok || (prev && prev.ownerToken) || '',
    lastSeenAt: now,
    sheetSavedAt: shouldFlushSheet ? now : lastFlushed
  };
  writeLivePresenceCache_(liveMap);

  if (!shouldFlushSheet) return;

  // Flush to Presence sheet at most once every 3 minutes per player so Last Online persists
  const sh = getPresenceSheet_();
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (normalizeName_(rows[i][0]) === nKey) {
      sh.getRange(i + 1, 1, 1, 4).setValues([[
        nKey,
        String(disp || rows[i][1] || nKey).trim(),
        String(tok || rows[i][2] || '').trim(),
        now
      ]]);
      return;
    }
  }
  sh.appendRow([nKey, disp || nKey, tok, now]);
}

function getMessagesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Messages');
  if (!sh) {
    sh = ss.insertSheet('Messages');
    sh.appendRow(['msgId', 'convoKey', 'fromKey', 'fromUser', 'toKey', 'toUser', 'text', 'createdAt', 'readAt', 'notifDismissedAt', 'mediaJson']);
  }
  return sh;
}

function getMessagesRows_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Messages');
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const lastCol = Math.min(10, Math.max(9, sh.getLastColumn()));
  return sh.getRange(1, 1, lastRow, lastCol).getValues();
}

function makeConvoKey_(keyA, keyB) {
  const a = normalizeName_(keyA);
  const b = normalizeName_(keyB);
  return a <= b ? (a + '|' + b) : (b + '|' + a);
}

function countUnreadForUser_(nameKey) {
  const target = normalizeName_(nameKey);
  if (!target) return 0;
  const rows = getMessagesRows_();
  let cnt = 0;
  for (let i = 1; i < rows.length; i++) {
    if (normalizeName_(rows[i][4]) === target && !(Number(rows[i][8]) > 0)) {
      cnt++;
    }
  }
  return cnt;
}

function getGroupsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Groups');
  if (!sh) {
    sh = ss.insertSheet('Groups');
    sh.appendRow(['groupId', 'name', 'creatorKey', 'membersJson', 'createdAt', 'updatedAt', 'imageDataUrl', 'imageLocked', 'bannedJson']);
  } else {
    const lastCol = sh.getLastColumn();
    if (lastCol < 9) {
      if (lastCol < 7) sh.getRange(1, 7).setValue('imageDataUrl');
      if (lastCol < 8) sh.getRange(1, 8).setValue('imageLocked');
      if (lastCol < 9) sh.getRange(1, 9).setValue('bannedJson');
    }
  }
  return sh;
}

function getGroupsMap_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Groups');
  const map = {};
  if (!sh) return map;
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const gid = String(rows[i][0] || '').trim().toLowerCase();
    if (!gid) continue;
    let bannedMembers = [];
    try {
      const parsedB = JSON.parse(String(rows[i][8] || '[]'));
      if (Array.isArray(parsedB)) {
        const seenB = {};
        parsedB.forEach(function (m) {
          const k = normalizeName_(m);
          if (k && k !== ADMIN_NAME_KEY_ && !seenB[k]) { seenB[k] = true; bannedMembers.push(k); }
        });
      }
    } catch (_) { bannedMembers = []; }
    const bannedSet = {};
    bannedMembers.forEach(function (k) { bannedSet[k] = true; });

    let members = [];
    try {
      const parsed = JSON.parse(String(rows[i][3] || '[]'));
      if (Array.isArray(parsed)) {
        members = parsed.map(function (m) { return normalizeName_(m); }).filter(Boolean);
      }
    } catch (_) { members = []; }
    const creatorKey = normalizeName_(rows[i][2]);
    if (creatorKey && !bannedSet[creatorKey] && members.indexOf(creatorKey) < 0) members.unshift(creatorKey);
    const seen = {};
    const uniq = [];
    members.forEach(function (m) {
      if (!seen[m] && !bannedSet[m]) { seen[m] = true; uniq.push(m); }
    });
    const rawImg = String(rows[i][6] || '').trim();
    const imgUrl = rawImg.indexOf('data:image/') === 0 ? rawImg : '';
    const imgLocked = rows[i][7] === true || Number(rows[i][7]) === 1 || String(rows[i][7] || '').toLowerCase() === 'true';
    map[gid] = {
      rowNum: i + 1,
      groupId: gid,
      name: String(rows[i][1] || 'Group Chat').trim(),
      creatorKey: creatorKey,
      members: uniq,
      bannedMembers: bannedMembers,
      imageDataUrl: imgUrl,
      imageLocked: imgLocked,
      createdAt: Number(rows[i][4]) || 0,
      updatedAt: Number(rows[i][5]) || Number(rows[i][4]) || 0
    };
  }
  return map;
}

function getActivityEventsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('ActivityEvents');
  if (!sh) {
    sh = ss.insertSheet('ActivityEvents');
    sh.appendRow(['eventId', 'type', 'actorKey', 'actorUser', 'levelUid', 'levelTitle', 'suggestedDiff', 'levelId', 'createdAt', 'dismissedJson']);
  }
  return sh;
}

function appendActivityEvent_(type, actorKey, actorUser, levelUid, levelTitle, suggestedDiff, levelId) {
  const aKey = normalizeName_(actorKey);
  if (!aKey || !type) return '';
  const sh = getActivityEventsSheet_();
  const now = Date.now();
  const evId = 'act_' + now.toString(36) + '_' + Math.random().toString(36).slice(2, 7);
  sh.appendRow([
    evId,
    String(type || '').trim(),
    aKey,
    String(actorUser || aKey).trim().slice(0, 40),
    String(levelUid || '').trim(),
    String(levelTitle || 'Level').trim().slice(0, 80),
    String(suggestedDiff || '').trim().slice(0, 30),
    Number(levelId) || 0,
    now,
    '[]'
  ]);
  try {
    const lr = sh.getLastRow();
    if (lr > 350) {
      sh.deleteRows(2, 100);
    }
  } catch (_) {}
  return evId;
}

function getPendingFriendActivityForUser_(selfKey, friendKeys) {
  const target = normalizeName_(selfKey);
  if (!target || !Array.isArray(friendKeys) || friendKeys.length === 0) return [];
  const friendSet = {};
  let hasFriend = false;
  friendKeys.slice(0, 80).forEach(function (fk) {
    const k = normalizeName_(fk);
    if (k && k !== target) { friendSet[k] = true; hasFriend = true; }
  });
  if (!hasFriend) return [];

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('ActivityEvents');
  if (!sh) return [];
  const rows = sh.getDataRange().getValues();
  const cutoff = Date.now() - (7 * 24 * 60 * 60 * 1000);
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const evId = String(rows[i][0] || '').trim();
    if (!evId) continue;
    const createdAt = Number(rows[i][8]) || 0;
    if (createdAt < cutoff) continue;
    const actorKey = normalizeName_(rows[i][2]);
    if (!actorKey || !friendSet[actorKey]) continue;
    const dismissedList = parseGroupDismissedList_(rows[i][9]);
    if (dismissedList.indexOf(target) >= 0) continue;
    out.push({
      eventId: evId,
      type: String(rows[i][1] || '').trim(),
      actorKey: actorKey,
      actorUser: String(rows[i][3] || actorKey).trim(),
      levelUid: String(rows[i][4] || '').trim(),
      levelTitle: String(rows[i][5] || 'Level').trim(),
      suggestedDiff: String(rows[i][6] || '').trim(),
      levelId: Number(rows[i][7]) || 0,
      createdAt: createdAt
    });
  }
  out.sort(function (a, b) { return (b.createdAt || 0) - (a.createdAt || 0); });
  return out.slice(0, 20);
}

function getAdminLevelRequestsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('AdminLevelRequests');
  if (!sh) {
    sh = ss.insertSheet('AdminLevelRequests');
    sh.appendRow(['reqId', 'fromKey', 'fromUser', 'title', 'verifySig', 'status', 'createdAt', 'decidedBy', 'decidedAt', 'levelJson']);
  }
  return sh;
}

function getPendingAdminLevelRequests_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('AdminLevelRequests');
  const list = [];
  if (!sh) return list;
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const reqId = String(rows[i][0] || '').trim();
    const status = String(rows[i][5] || 'pending').trim().toLowerCase();
    if (!reqId || status !== 'pending') continue;
    let lv = null;
    try { lv = JSON.parse(String(rows[i][9] || 'null')); } catch (_) { lv = null; }
    if (!lv || !Array.isArray(lv.grid)) continue;
    list.push({
      reqId: reqId,
      fromKey: normalizeName_(rows[i][1]),
      fromUser: String(rows[i][2] || rows[i][1] || 'Player').trim(),
      title: String(rows[i][3] || lv.title || 'Custom Level').trim(),
      verifySig: String(rows[i][4] || '').trim(),
      status: 'pending',
      createdAt: Number(rows[i][6]) || 0,
      levelData: lv
    });
  }
  list.sort(function (a, b) { return (b.createdAt || 0) - (a.createdAt || 0); });
  return list;
}

function parseGroupDismissedList_(cellVal) {
  if (!cellVal) return [];
  const s = String(cellVal).trim();
  if (!s || s.charAt(0) !== '[') return [];
  try {
    const arr = JSON.parse(s);
    return Array.isArray(arr) ? arr.map(function (k) { return normalizeName_(k); }).filter(Boolean) : [];
  } catch (_) {
    return [];
  }
}

function getPendingNotificationsForUser_(nameKey) {
  const target = normalizeName_(nameKey);
  if (!target) return [];
  const rows = getMessagesRows_();
  const groupsMap = getGroupsMap_();
  const bannedMap = getBannedMap_();
  const deletedMap = getDeletedAccountsMap_();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const fk = normalizeName_(rows[i][2]);
    const tk = normalizeName_(rows[i][4]);
    if (fk && (bannedMap.byName[fk] || deletedMap[fk])) continue;
    const isGrp = tk.indexOf('grp_') === 0;
    if (isGrp) {
      const grp = groupsMap[tk];
      if (!grp || grp.bannedMembers.indexOf(target) >= 0 || grp.members.indexOf(target) < 0 || fk === target) continue;
      const dismissedList = parseGroupDismissedList_(rows[i][9]);
      if (dismissedList.indexOf(target) >= 0) continue;
      const msgId = String(rows[i][0] || '').trim();
      if (!msgId) continue;
      const senderName = String(rows[i][3] || rows[i][2] || 'Player').trim();
      out.push({
        msgId: msgId,
        fromKey: tk,
        fromUser: grp.name + ' (' + senderName + ')',
        isGroup: true,
        groupId: tk,
        groupName: grp.name,
        text: String(rows[i][6] || ''),
        createdAt: Number(rows[i][7]) || 0
      });
    } else {
      if (tk !== target) continue;
      const dismissedAt = Number(rows[i][9]) || 0;
      if (dismissedAt > 0) continue;
      const msgId = String(rows[i][0] || '').trim();
      if (!msgId) continue;
      out.push({
        msgId: msgId,
        fromKey: fk,
        fromUser: String(rows[i][3] || rows[i][2] || 'Player').trim(),
        text: String(rows[i][6] || ''),
        createdAt: Number(rows[i][7]) || 0
      });
    }
  }
  out.sort(function (a, b) { return (b.createdAt || 0) - (a.createdAt || 0); });
  return out.slice(0, 25);
}

function extractJsonPin_(rawJson) {
  if (!rawJson) return '';
  try {
    const sd = JSON.parse(String(rawJson));
    if (sd && sd.account && typeof sd.account.pin === 'string') {
      return sd.account.pin.trim();
    }
  } catch (_) {}
  return '';
}

function pinsMatch_(providedPin, colPin, rawJson) {
  const p = String(providedPin || '').trim();
  if (!p) return false;
  const cPin = String(colPin || '').trim();
  if (cPin && p === cPin) return true;
  const jPin = extractJsonPin_(rawJson);
  if (jPin && p === jPin) return true;
  return false;
}

function getVoiceChunksSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('VoiceChunks');
  if (!sh) {
    sh = ss.insertSheet('VoiceChunks');
    sh.appendRow(['voiceId', 'chunkIndex', 'totalChunks', 'data', 'createdAt']);
  }
  return sh;
}

function formatVoiceDurationText_(secs) {
  const s = Math.max(0, Math.round(Number(secs) || 0));
  const m = Math.floor(s / 60);
  const rem = s % 60;
  return m + ':' + (rem < 10 ? '0' : '') + rem;
}

// --- COLLAB & OTHER NOTIFICATIONS DATABASE ---
const COLLAB_ACTIVE_WINDOW_MS_ = 25000;

function getCollabsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Collabs');
  if (!sh) {
    sh = ss.insertSheet('Collabs');
    sh.appendRow(['collabId', 'title', 'ownerKey', 'ownerUser', 'membersJson', 'draftJson', 'version', 'activeEditorsJson', 'lastEditSummary', 'createdAt', 'updatedAt']);
  }
  return sh;
}

function getCollabEditsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('CollabEdits');
  if (!sh) {
    sh = ss.insertSheet('CollabEdits');
    sh.appendRow(['eventId', 'collabId', 'actorKey', 'actorUser', 'actionText', 'x', 'y', 'tileType', 'createdAt']);
  }
  return sh;
}

function getOtherNotificationsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('OtherNotifications');
  if (!sh) {
    sh = ss.insertSheet('OtherNotifications');
    sh.appendRow(['notifId', 'targetKey', 'category', 'title', 'body', 'actorKey', 'actorUser', 'metaJson', 'createdAt', 'dismissed']);
  }
  return sh;
}

const VERSUS_WAIT_TTL_MS_ = 15 * 60 * 1000;
const VERSUS_ACTIVE_TTL_MS_ = 30 * 60 * 1000;
const VERSUS_POST_WIN_GRACE_MS_ = 90 * 1000;
const VERSUS_COLS_ = 23;

function getVersusMatchesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('VersusMatches');
  const headers = [
    'matchId', 'levelKey', 'levelType', 'levelTitle', 'difficulty',
    'status', 'p1Key', 'p1User', 'p2Key', 'p2User',
    'createdAt', 'startedAt', 'winnerKey', 'winnerUser',
    'p1FinishMs', 'p2FinishMs', 'p1Aura', 'p2Aura', 'updatedAt',
    'mode', 'maxPlayers', 'roomName', 'playersJson'
  ];
  if (!sh) {
    sh = ss.insertSheet('VersusMatches');
    sh.appendRow(headers);
  } else if (sh.getLastColumn() < VERSUS_COLS_) {
    sh.getRange(1, 20, 1, 4).setValues([['mode', 'maxPlayers', 'roomName', 'playersJson']]);
  }
  return sh;
}

function normalizeVersusPlayers_(m) {
  let arr = [];
  if (Array.isArray(m.players)) {
    arr = m.players.filter(function (p) { return p && p.key; }).map(function (p) {
      return {
        key: normalizeName_(p.key),
        user: String(p.user || p.key || '').trim(),
        joinedAt: Number(p.joinedAt) || Number(m.createdAt) || 0,
        finishMs: Number(p.finishMs) || 0,
        rank: Number(p.rank) || 0,
        auraDelta: Number(p.auraDelta) || 0,
        auraApplied: !!p.auraApplied,
        forfeited: !!p.forfeited,
        kicked: !!p.kicked
      };
    });
  }
  if (arr.length === 0) {
    if (m.p1Key) {
      arr.push({
        key: m.p1Key,
        user: m.p1User || m.p1Key,
        joinedAt: Number(m.createdAt) || 0,
        finishMs: Number(m.p1FinishMs) || 0,
        rank: m.winnerKey && m.winnerKey === m.p1Key ? 1 : (Number(m.p1FinishMs) > 0 ? 2 : 0),
        auraDelta: Number(m.p1Aura) || 0,
        auraApplied: Number(m.p1Aura) !== 0,
        forfeited: false
      });
    }
    if (m.p2Key) {
      arr.push({
        key: m.p2Key,
        user: m.p2User || m.p2Key,
        joinedAt: Number(m.startedAt || m.createdAt) || 0,
        finishMs: Number(m.p2FinishMs) || 0,
        rank: m.winnerKey && m.winnerKey === m.p2Key ? 1 : (Number(m.p2FinishMs) > 0 ? 2 : 0),
        auraDelta: Number(m.p2Aura) || 0,
        auraApplied: Number(m.p2Aura) !== 0,
        forfeited: false
      });
    }
  }
  return arr;
}

function parseVersusRow_(row) {
  const modeRaw = String(row[19] || '').trim().toLowerCase();
  const mode = modeRaw === 'multiplayer' ? 'multiplayer' : '1v1';
  const rawMax = Number(row[20]);
  const maxPlayers = mode === 'multiplayer'
    ? Math.max(2, Math.min(10, isFinite(rawMax) && rawMax >= 2 ? Math.round(rawMax) : 10))
    : 2;
  let parsedPlayers = [];
  if (row[22]) {
    try {
      const p = JSON.parse(String(row[22]));
      if (Array.isArray(p)) parsedPlayers = p;
    } catch (_) {}
  }
  const m = {
    matchId: String(row[0] || '').trim(),
    levelKey: String(row[1] || '').trim(),
    levelType: String(row[2] || 'coder').trim(),
    levelTitle: String(row[3] || 'Level').trim(),
    difficulty: String(row[4] || 'Medium').trim(),
    status: String(row[5] || 'waiting').trim().toLowerCase(),
    p1Key: normalizeName_(row[6]),
    p1User: String(row[7] || row[6] || '').trim(),
    p2Key: normalizeName_(row[8]),
    p2User: String(row[9] || row[8] || '').trim(),
    createdAt: Number(row[10]) || 0,
    startedAt: Number(row[11]) || 0,
    winnerKey: normalizeName_(row[12]),
    winnerUser: String(row[13] || '').trim(),
    p1FinishMs: Number(row[14]) || 0,
    p2FinishMs: Number(row[15]) || 0,
    p1Aura: Number(row[16]) || 0,
    p2Aura: Number(row[17]) || 0,
    updatedAt: Number(row[18]) || 0,
    mode: mode,
    maxPlayers: maxPlayers,
    roomName: String(row[21] || '').trim(),
    players: parsedPlayers
  };
  m.players = normalizeVersusPlayers_(m);
  return m;
}

function serializeVersusRow_(m) {
  const players = normalizeVersusPlayers_(m);
  return [
    m.matchId, m.levelKey, m.levelType, m.levelTitle, m.difficulty,
    m.status, m.p1Key, m.p1User, m.p2Key || '', m.p2User || '',
    Number(m.createdAt) || 0, Number(m.startedAt) || 0,
    m.winnerKey || '', m.winnerUser || '',
    Number(m.p1FinishMs) || 0, Number(m.p2FinishMs) || 0,
    Number(m.p1Aura) || 0, Number(m.p2Aura) || 0,
    Number(m.updatedAt) || Date.now(),
    m.mode === 'multiplayer' ? 'multiplayer' : '1v1',
    m.mode === 'multiplayer' ? Math.max(2, Math.min(10, Number(m.maxPlayers) || 10)) : 2,
    String(m.roomName || '').trim().slice(0, 50),
    JSON.stringify(players)
  ];
}

function isVersusParticipant_(m, userKey) {
  const k = normalizeName_(userKey);
  if (!k || !m) return false;
  if (m.p1Key === k || m.p2Key === k) return true;
  if (Array.isArray(m.players)) {
    return m.players.some(function (p) { return p && normalizeName_(p.key) === k; });
  }
  return false;
}

function cacheVersusMatch_(m) {
  if (!m || !m.matchId) return;
  try {
    CacheService.getScriptCache().put('VERSUS_MATCH_' + m.matchId, JSON.stringify(m), 300);
  } catch (_) {}
}

function getCachedVersusMatch_(matchId) {
  if (!matchId) return null;
  try {
    const raw = CacheService.getScriptCache().get('VERSUS_MATCH_' + matchId);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && parsed.matchId === matchId) {
        parsed.players = normalizeVersusPlayers_(parsed);
        return parsed;
      }
    }
  } catch (_) {}
  return null;
}

function getVersusLive_(matchId) {
  if (!matchId) return {};
  try {
    const raw = CacheService.getScriptCache().get('VERSUS_LIVE_' + matchId);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch (_) {}
  return {};
}

function touchVersusLive_(matchId, slotOrKey, liveState, steps, nowTs) {
  if (!matchId || !slotOrKey) return {};
  const live = getVersusLive_(matchId);
  const st = String(liveState || 'coding').trim().slice(0, 20);
  const ts = nowTs || Date.now();
  if (slotOrKey === 'p1' || slotOrKey === 'p2') {
    live[slotOrKey + 'State'] = st;
    if (typeof steps === 'number' && isFinite(steps)) live[slotOrKey + 'Steps'] = Math.max(0, Math.round(steps));
    live[slotOrKey + 'SeenAt'] = ts;
  } else {
    if (!live.byKey || typeof live.byKey !== 'object') live.byKey = {};
    live.byKey[normalizeName_(slotOrKey)] = {
      state: st,
      steps: (typeof steps === 'number' && isFinite(steps)) ? Math.max(0, Math.round(steps)) : 0,
      seenAt: ts
    };
  }
  try {
    CacheService.getScriptCache().put('VERSUS_LIVE_' + matchId, JSON.stringify(live), 300);
  } catch (_) {}
  return live;
}

// Live Board Snapshot for Screen Spectating — STRICTLY NO CODE EVER STORED OR RETURNED!
function sanitizeVersusSnapshot_(raw, nowTs) {
  if (!raw || typeof raw !== 'object') return null;
  const facingRaw = String(raw.facing || 'right').trim().toLowerCase();
  const facing = (facingRaw === 'left' || facingRaw === 'up' || facingRaw === 'down') ? facingRaw : 'right';
  const stRaw = String(raw.st || 'coding').trim().toLowerCase();
  const st = (stRaw === 'running' || stRaw === 'failed' || stRaw === 'won') ? stRaw : 'coding';
  const keys = Array.isArray(raw.keys)
    ? raw.keys.slice(0, 40).map(function (k) { return String(k || '').slice(0, 12); })
    : [];
  const dG = Array.isArray(raw.dG)
    ? raw.dG.slice(0, 40).map(function (k) { return String(k || '').slice(0, 12); })
    : [];
  const dGob = Array.isArray(raw.dGob)
    ? raw.dGob.slice(0, 40).map(function (k) { return String(k || '').slice(0, 12); })
    : [];
  const bosses = Array.isArray(raw.bosses)
    ? raw.bosses.slice(0, 12).map(function (b) {
        if (!Array.isArray(b)) return [0, 0, 0, 3];
        return [
          Math.max(0, Math.min(200, Math.round(Number(b[0]) || 0))),
          Math.max(0, Math.min(200, Math.round(Number(b[1]) || 0))),
          Math.max(0, Math.min(999, Math.round(Number(b[2]) || 0))),
          Math.max(1, Math.min(999, Math.round(Number(b[3]) || 3)))
        ];
      })
    : [];
  return {
    x: Math.max(0, Math.min(200, Number(raw.x) || 0)),
    y: Math.max(0, Math.min(200, Number(raw.y) || 0)),
    facing: facing,
    st: st,
    steps: Math.max(0, Math.min(9999, Math.round(Number(raw.steps) || 0))),
    att: Math.max(0, Math.min(999, Math.round(Number(raw.att) || 0))),
    lines: Math.max(0, Math.min(999, Math.round(Number(raw.lines) || 0))),
    pct: Math.max(0, Math.min(100, Math.round(Number(raw.pct) || 0))),
    keys: keys,
    tKeys: Math.max(0, Math.min(99, Math.round(Number(raw.tKeys) || 0))),
    dG: dG,
    dGob: dGob,
    bosses: bosses,
    cp: raw.cp ? 1 : 0,
    imm: raw.imm ? 1 : 0,
    str: raw.str ? 1 : 0,
    eq: String(raw.eq || 'default').trim().slice(0, 24),
    col: String(raw.col || '#1ee3cf').trim().slice(0, 16),
    at: nowTs || Date.now()
  };
}

function getVersusSnaps_(matchId) {
  if (!matchId) return {};
  try {
    const raw = CacheService.getScriptCache().get('VERSUS_SNAPS_' + matchId);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch (_) {}
  return {};
}

function putVersusSnap_(matchId, playerKey, rawSnap, nowTs) {
  const k = normalizeName_(playerKey);
  if (!matchId || !k) return getVersusSnaps_(matchId);
  const snaps = getVersusSnaps_(matchId);
  const clean = sanitizeVersusSnapshot_(rawSnap, nowTs);
  if (clean) {
    snaps[k] = clean;
    try {
      const str = JSON.stringify(snaps);
      if (str.length < 90000) {
        CacheService.getScriptCache().put('VERSUS_SNAPS_' + matchId, str, 300);
      }
    } catch (_) {}
  }
  return snaps;
}

function applyVersusAuraDeltaOnServer_(targetKey, targetUser, delta) {
  const nKey = normalizeName_(targetKey);
  const amt = Math.round(Number(delta) || 0);
  if (!nKey || amt === 0) return { ok: true, prevAura: 0, newAura: 0, actualDelta: 0 };
  try {
    const savesSh = getSavesSheet_();
    const saveRows = savesSh.getDataRange().getValues();
    const idx = findSaveRowIndex_(saveRows, nKey, '');
    if (idx < 1 && amt < 0) {
      return { ok: true, prevAura: 0, newAura: 0, actualDelta: 0 };
    }
    let rUser = String(targetUser || nKey).trim() || nKey;
    let rPin = '';
    let rTok = 'vs_' + Date.now();
    let sd = null;
    if (idx >= 1) {
      rUser = String(saveRows[idx][1] || rUser).trim();
      rPin = String(saveRows[idx][2] || '').trim();
      rTok = String(saveRows[idx][3] || rTok).trim();
      try { sd = saveRows[idx][5] ? JSON.parse(saveRows[idx][5]) : null; } catch (_) { sd = null; }
    }
    if (!sd || typeof sd !== 'object') sd = buildStarterSaveData_(rUser, rTok, rPin);
    if (!sd.shop || typeof sd.shop !== 'object') sd.shop = { totalAura: 0, owned: ['default'], equipped: 'default' };
    if (!sd.progress || typeof sd.progress !== 'object') {
      sd.progress = { maxUnlockedIdx: 0, highestFloor: 1, hasMasterKey: false, ultimateExitCompleted: false };
    }
    const prevAura = Math.max(0, Math.min(MAX_AURA_CAP_, Math.round(Number(sd.shop.totalAura) || 0)));
    const nextAura = Math.max(0, Math.min(MAX_AURA_CAP_, prevAura + amt));
    const nowTs = Date.now();
    sd.shop.totalAura = nextAura;
    sd.adminSyncAt = nowTs;
    sd.savedAt = nowTs;
    const rawJson = JSON.stringify(sd);
    if (rawJson.length <= MAX_CELL_CHARS_) {
      if (idx >= 1) {
        savesSh.getRange(idx + 1, 1, 1, 6).setValues([[nKey, rUser, rPin, rTok, nowTs, rawJson]]);
      } else {
        savesSh.appendRow([nKey, rUser, rPin, rTok, nowTs, rawJson]);
      }
      writeAdminSyncMeta_(nKey, sd, 'aura');
      invalidatePublicPlayersCache_();
      if (nextAura - prevAura > AURA_ALERT_THRESHOLD_) {
        notifyUltimateAdminsAuraSpike_(nKey, rUser, prevAura, nextAura, nextAura - prevAura, 'versus');
      }
    }
    return { ok: true, prevAura: prevAura, newAura: nextAura, actualDelta: nextAura - prevAura };
  } catch (e) {
    return { ok: false, error: String(e && e.message || e), prevAura: 0, newAura: 0, actualDelta: 0 };
  }
}

function getVersusChatSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('VersusChat');
  if (!sh) {
    sh = ss.insertSheet('VersusChat');
    sh.appendRow(['msgId', 'matchId', 'channel', 'fromKey', 'fromUser', 'toKey', 'toUser', 'text', 'createdAt', 'mediaJson']);
  }
  return sh;
}

function getCachedVersusChat_(matchId) {
  if (!matchId) return null;
  try {
    const raw = CacheService.getScriptCache().get('VERSUS_CHAT_' + matchId);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (_) {}
  return null;
}

function cacheVersusChat_(matchId, msgs) {
  if (!matchId || !Array.isArray(msgs)) return;
  try {
    const trimmed = msgs.slice(-80);
    const str = JSON.stringify(trimmed);
    if (str.length < 90000) {
      CacheService.getScriptCache().put('VERSUS_CHAT_' + matchId, str, 300);
    }
  } catch (_) {}
}

function loadVersusChatMessages_(matchId) {
  const cached = getCachedVersusChat_(matchId);
  if (cached) return cached;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('VersusChat');
  const out = [];
  if (sh && sh.getLastRow() >= 2) {
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1] || '').trim() !== matchId) continue;
      let mediaObj = null;
      if (rows[i][9]) {
        try { mediaObj = JSON.parse(String(rows[i][9])); } catch (_) { mediaObj = null; }
      }
      out.push({
        msgId: String(rows[i][0] || '').trim(),
        matchId: matchId,
        channel: String(rows[i][2] || 'group').trim().toLowerCase() === 'dm' ? 'dm' : 'group',
        fromKey: normalizeName_(rows[i][3]),
        fromUser: String(rows[i][4] || rows[i][3] || '').trim(),
        toKey: normalizeName_(rows[i][5]),
        toUser: String(rows[i][6] || '').trim(),
        text: String(rows[i][7] || ''),
        createdAt: Number(rows[i][8]) || 0,
        media: mediaObj
      });
    }
  }
  cacheVersusChat_(matchId, out);
  return out;
}

function getVersusMatchStake_(m) {
  if (!m) return 0;
  const players = Array.isArray(m.players) ? m.players : [];
  for (let i = 0; i < players.length; i++) {
    if (Number(players[i].auraDelta) > 0) return Math.round(Number(players[i].auraDelta));
  }
  if (Number(m.p1Aura) > 0) return Math.round(Number(m.p1Aura));
  if (Number(m.p2Aura) > 0) return Math.round(Number(m.p2Aura));
  return 0;
}

function syncVersusLegacyAuraCols_(m) {
  if (!m || !Array.isArray(m.players)) return;
  const p1Obj = m.players.find(function (p) { return normalizeName_(p.key) === m.p1Key; });
  const p2Obj = m.players.find(function (p) { return normalizeName_(p.key) === m.p2Key; });
  if (p1Obj) m.p1Aura = Number(p1Obj.auraDelta) || 0;
  if (p2Obj) m.p2Aura = Number(p2Obj.auraDelta) || 0;
}

// Award 1st place winner immediately; settle losers according to mode:
// - 1v1 (2 players): loser immediately loses -winAura.
// - Multiplayer (3-10 players): ONLY 1st wins +winAura, ONLY last place (or anyone who gave up/left) loses -winAura,
//   and everyone in between gets 0 and loses 0!
function settleVersusAuraForMatch_(m, winnerKey, winAura) {
  const wKey = normalizeName_(winnerKey || (m && m.winnerKey));
  const stake = Math.max(0, Math.round(Number(winAura) || getVersusMatchStake_(m)));
  const settledMap = {};
  if (!m || !wKey || stake <= 0) return settledMap;
  if (!Array.isArray(m.players) || m.players.length === 0) {
    m.players = normalizeVersusPlayers_(m);
  }

  // 1. Always award +stake to 1st place winner once
  const winP = m.players.find(function (p) { return p && normalizeName_(p.key) === wKey; });
  if (winP && !winP.auraApplied) {
    const wRes = applyVersusAuraDeltaOnServer_(winP.key, winP.user, stake);
    winP.auraDelta = stake;
    winP.auraApplied = true;
    settledMap[normalizeName_(winP.key)] = { auraDelta: stake, actualDelta: wRes.actualDelta, newAura: wRes.newAura };
  }

  const isMulti3Plus = (m.mode === 'multiplayer' && m.players.length >= 3);
  if (!isMulti3Plus) {
    // 1v1 (or 2-player Multiplayer): the other player IS last place -> deduct -stake immediately
    for (let i = 0; i < m.players.length; i++) {
      const p = m.players[i];
      if (!p || !p.key || p.auraApplied || normalizeName_(p.key) === wKey) continue;
      const lRes = applyVersusAuraDeltaOnServer_(p.key, p.user, -stake);
      p.auraDelta = -stake;
      p.auraApplied = true;
      settledMap[normalizeName_(p.key)] = { auraDelta: -stake, actualDelta: lRes.actualDelta, newAura: lRes.newAura };
    }
    syncVersusLegacyAuraCols_(m);
    return settledMap;
  }

  // 2. Multiplayer (3-10 players):
  // Any player who gave up / left (forfeited) immediately loses -stake!
  const forfeitedList = m.players.filter(function (p) { return p && p.forfeited && normalizeName_(p.key) !== wKey; });
  forfeitedList.forEach(function (p) {
    if (!p.auraApplied) {
      const fRes = applyVersusAuraDeltaOnServer_(p.key, p.user, -stake);
      p.auraDelta = -stake;
      p.auraApplied = true;
      settledMap[normalizeName_(p.key)] = { auraDelta: -stake, actualDelta: fRes.actualDelta, newAura: fRes.newAura };
    }
  });

  const nonForfeited = m.players.filter(function (p) { return p && !p.forfeited; });
  const unfinished = nonForfeited.filter(function (p) { return (Number(p.finishMs) || 0) <= 0; });
  const finishedNonWin = nonForfeited.filter(function (p) { return (Number(p.finishMs) || 0) > 0 && normalizeName_(p.key) !== wKey; });

  if (forfeitedList.length > 0) {
    // Someone already forfeited (lost at the bottom!) -> every non-forfeited finisher after 1st is in between: 0 Aura!
    finishedNonWin.forEach(function (p) {
      if (!p.auraApplied) {
        p.auraDelta = 0;
        p.auraApplied = true;
        settledMap[normalizeName_(p.key)] = { auraDelta: 0, actualDelta: 0, newAura: null };
      }
    });
    if (m.status === 'finished') {
      unfinished.forEach(function (p) {
        if (!p.auraApplied) {
          p.auraDelta = 0;
          p.auraApplied = true;
          settledMap[normalizeName_(p.key)] = { auraDelta: 0, actualDelta: 0, newAura: null };
        }
      });
    }
  } else {
    // Nobody forfeited -> ONLY the single last person loses -stake; everyone between 1st and last gets 0 & loses 0!
    if (unfinished.length >= 2 && m.status !== 'finished') {
      // Every non-winner who already finished is guaranteed NOT last -> 0 Aura!
      finishedNonWin.forEach(function (p) {
        if (!p.auraApplied) {
          p.auraDelta = 0;
          p.auraApplied = true;
          settledMap[normalizeName_(p.key)] = { auraDelta: 0, actualDelta: 0, newAura: null };
        }
      });
    } else if (unfinished.length === 1) {
      // N-1 players finished -> every finished non-winner gets 0; the 1 remaining player IS LAST -> -stake!
      finishedNonWin.forEach(function (p) {
        if (!p.auraApplied) {
          p.auraDelta = 0;
          p.auraApplied = true;
          settledMap[normalizeName_(p.key)] = { auraDelta: 0, actualDelta: 0, newAura: null };
        }
      });
      const lastP = unfinished[0];
      if (lastP && !lastP.auraApplied) {
        const lRes = applyVersusAuraDeltaOnServer_(lastP.key, lastP.user, -stake);
        lastP.auraDelta = -stake;
        lastP.auraApplied = true;
        settledMap[normalizeName_(lastP.key)] = { auraDelta: -stake, actualDelta: lRes.actualDelta, newAura: lRes.newAura };
      }
    } else if (unfinished.length === 0) {
      // All N players completed -> highest rank is LAST (-stake), all others 2..(N-1) get 0!
      let lastP = null;
      finishedNonWin.forEach(function (p) {
        if (!lastP || (Number(p.rank) || 0) > (Number(lastP.rank) || 0)) lastP = p;
      });
      finishedNonWin.forEach(function (p) {
        if (p.auraApplied) return;
        if (lastP && p === lastP) {
          const lRes = applyVersusAuraDeltaOnServer_(p.key, p.user, -stake);
          p.auraDelta = -stake;
          p.auraApplied = true;
          settledMap[normalizeName_(p.key)] = { auraDelta: -stake, actualDelta: lRes.actualDelta, newAura: lRes.newAura };
        } else {
          p.auraDelta = 0;
          p.auraApplied = true;
          settledMap[normalizeName_(p.key)] = { auraDelta: 0, actualDelta: 0, newAura: null };
        }
      });
    } else if (m.status === 'finished' && unfinished.length >= 2) {
      // Post-win timeout with multiple unfinished: finished non-winners get 0; pick the last unfinished player to lose -stake
      finishedNonWin.forEach(function (p) {
        if (!p.auraApplied) {
          p.auraDelta = 0;
          p.auraApplied = true;
          settledMap[normalizeName_(p.key)] = { auraDelta: 0, actualDelta: 0, newAura: null };
        }
      });
      const lastP = unfinished[unfinished.length - 1];
      unfinished.forEach(function (p) {
        if (p.auraApplied) return;
        if (p === lastP) {
          const lRes = applyVersusAuraDeltaOnServer_(p.key, p.user, -stake);
          p.auraDelta = -stake;
          p.auraApplied = true;
          settledMap[normalizeName_(p.key)] = { auraDelta: -stake, actualDelta: lRes.actualDelta, newAura: lRes.newAura };
        } else {
          p.auraDelta = 0;
          p.auraApplied = true;
          settledMap[normalizeName_(p.key)] = { auraDelta: 0, actualDelta: 0, newAura: null };
        }
      });
    }
  }

  syncVersusLegacyAuraCols_(m);
  return settledMap;
}

function computeVersusAura_(difficulty, finishMs, isWinner) {
  const d = String(difficulty || 'Medium').trim().toLowerCase();
  let base = 600;
  if (d === 'sigma impossible') base = 5000;
  else if (d === 'extreme') base = 2500;
  else if (d === 'hard') base = 1200;
  else if (d === 'medium') base = 600;
  else if (d === 'easy') base = 300;
  else if (d === 'art' || d === 'unrated') base = 150;

  const ms = Math.max(1000, Number(finishMs) || 60000);
  let speedMult = 1.0;
  if (ms <= 15000) speedMult = 2.0;
  else if (ms <= 30000) speedMult = 1.6;
  else if (ms <= 60000) speedMult = 1.3;
  else if (ms <= 120000) speedMult = 1.15;
  const totalAura = Math.round(base * speedMult);
  return {
    baseAura: base,
    speedMult: speedMult,
    speedBonusPct: Math.round((speedMult - 1) * 100),
    totalAura: isWinner ? totalAura : -totalAura
  };
}

function collectFriendKeysForUser_(selfKey, extraClientFriends) {
  const sKey = normalizeName_(selfKey);
  if (!sKey) return [];
  const friendSet = {};
  if (Array.isArray(extraClientFriends)) {
    extraClientFriends.forEach(function (fk) {
      const k = normalizeName_(fk);
      if (k && k !== sKey) friendSet[k] = true;
    });
  }
  try {
    const rows = getSavesMetaRows_();
    for (let i = 0; i < rows.length; i++) {
      const uKey = normalizeName_(rows[i][0]);
      if (!uKey || uKey === sKey) continue;
      const rawJson = String(rows[i][5] || '');
      if (!rawJson || rawJson.toLowerCase().indexOf(sKey) < 0) continue;
      try {
        const sd = JSON.parse(rawJson);
        const fList = sd && sd.account && Array.isArray(sd.account.friends) ? sd.account.friends : [];
        if (fList.some(function (f) { return normalizeName_(f) === sKey; })) {
          friendSet[uKey] = true;
        }
      } catch (_) {}
    }
  } catch (_) {}
  return Object.keys(friendSet);
}

const GLOBE_ACTIVE_TTL_MS_ = 15 * 1000;

function sanitizeGlobeLevelKey_(raw) {
  return String(raw || '').trim().replace(/[^a-zA-Z0-9:_-]/g, '').slice(0, 80);
}

function getGlobeLevelMap_(levelKey) {
  const lk = sanitizeGlobeLevelKey_(levelKey);
  if (!lk) return {};
  try {
    const raw = CacheService.getScriptCache().get('GLOBE_LVL_' + lk);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch (_) {}
  return {};
}

function saveGlobeLevelMap_(levelKey, map) {
  const lk = sanitizeGlobeLevelKey_(levelKey);
  if (!lk) return;
  try {
    const str = JSON.stringify(map || {});
    if (str.length < 90000) {
      CacheService.getScriptCache().put('GLOBE_LVL_' + lk, str, 60);
    }
  } catch (_) {}
}

function pruneGlobeMap_(map, nowTs) {
  const pruned = {};
  const ts = nowTs || Date.now();
  const keys = Object.keys(map || {});
  // Cap at 40 active players per level to keep cache payload compact
  keys.sort(function (a, b) { return (Number(map[b] && map[b].at) || 0) - (Number(map[a] && map[a].at) || 0); });
  for (let i = 0; i < keys.length && i < 40; i++) {
    const k = keys[i];
    const item = map[k];
    if (!item || !item.key) continue;
    if ((ts - (Number(item.at) || 0)) <= GLOBE_ACTIVE_TTL_MS_) {
      pruned[k] = item;
    }
  }
  return pruned;
}

function sanitizeGlobeEntry_(selfKey, selfUser, body, nowTs) {
  const facingRaw = String(body.facing || 'right').trim().toLowerCase();
  const facing = (facingRaw === 'left' || facingRaw === 'up' || facingRaw === 'down') ? facingRaw : 'right';
  const stRaw = String(body.st || 'coding').trim().toLowerCase();
  const st = (stRaw === 'running' || stRaw === 'failed' || stRaw === 'won') ? stRaw : 'coding';
  const shareStats = body.shareStats !== false;
  return {
    key: selfKey,
    user: String(selfUser || selfKey).trim().slice(0, 32) || selfKey,
    x: Math.max(0, Math.min(200, Number(body.x) || 0)),
    y: Math.max(0, Math.min(200, Number(body.y) || 0)),
    facing: facing,
    jumpArc: Math.max(0, Math.min(1, Number(body.jumpArc) || 0)),
    st: st,
    move: String(body.move || '').trim().slice(0, 32),
    steps: Math.max(0, Math.min(9999, Math.round(Number(body.steps) || 0))),
    eq: String(body.eq || 'default').trim().slice(0, 24),
    col: String(body.col || '#1ee3cf').trim().slice(0, 16),
    bossSkin: String(body.bossSkin || 'boss_kid').trim().slice(0, 24),
    memeId: String(body.memeId || 'm1').trim().slice(0, 16),
    shareStats: shareStats,
    aura: shareStats ? Math.max(0, Math.round(Number(body.aura) || 0)) : null,
    level: shareStats ? Math.max(1, Math.min(68, Math.round(Number(body.level) || 1))) : null,
    at: nowTs || Date.now()
  };
}

function getCollabActiveCache_(collabId) {
  const cid = String(collabId || '').trim();
  if (!cid) return {};
  try {
    const raw = CacheService.getScriptCache().get('COLLAB_ACTIVE_' + cid);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch (_) {}
  return {};
}

function touchCollabActiveCache_(collabId, actorKey, actorUser, nowTs) {
  const cid = String(collabId || '').trim();
  const ak = normalizeName_(actorKey);
  if (!cid || !ak) return {};
  const ts = nowTs || Date.now();
  const map = getCollabActiveCache_(cid);
  map[ak] = { username: String(actorUser || ak).trim() || ak, at: ts };
  const pruned = {};
  Object.keys(map).forEach(function (k) {
    const item = map[k];
    if (item && (ts - (Number(item.at) || 0)) <= COLLAB_ACTIVE_WINDOW_MS_) {
      pruned[k] = item;
    }
  });
  try {
    CacheService.getScriptCache().put('COLLAB_ACTIVE_' + cid, JSON.stringify(pruned), 90);
  } catch (_) {}
  return pruned;
}

function parseCollabRow_(row, nowOpt) {
  const nowTs = nowOpt || Date.now();
  const collabId = String(row[0] || '').trim();
  const title = String(row[1] || 'Untitled Collab').trim() || 'Untitled Collab';
  const ownerKey = normalizeName_(row[2]);
  const ownerUser = String(row[3] || ownerKey).trim() || ownerKey;
  let members = [];
  try {
    const parsedM = row[4] ? JSON.parse(String(row[4])) : [];
    if (Array.isArray(parsedM)) {
      const seen = {};
      parsedM.forEach(function (m) {
        const mk = normalizeName_(typeof m === 'string' ? m : (m && (m.nameKey || m.username)));
        const mu = String(typeof m === 'string' ? m : ((m && m.username) || mk)).trim() || mk;
        if (mk && !seen[mk]) {
          seen[mk] = true;
          members.push({ nameKey: mk, username: mu });
        }
      });
    }
  } catch (_) {}
  if (ownerKey && !members.some(function (m) { return m.nameKey === ownerKey; })) {
    members.unshift({ nameKey: ownerKey, username: ownerUser });
  }
  const draftJson = String(row[5] || '');
  const version = Math.max(1, Number(row[6]) || 1);
  let activeMap = {};
  try {
    const rawA = row[7] ? JSON.parse(String(row[7])) : {};
    if (rawA && typeof rawA === 'object') activeMap = rawA;
  } catch (_) {}
  const cachedA = getCollabActiveCache_(collabId);
  Object.keys(cachedA).forEach(function (ck) {
    const cItem = cachedA[ck];
    const cAt = Number(cItem && cItem.at) || 0;
    const prevAt = Number(activeMap[ck] && activeMap[ck].at) || 0;
    if (cAt > prevAt) activeMap[ck] = cItem;
  });
  const activeEditors = [];
  const prunedActiveMap = {};
  Object.keys(activeMap).forEach(function (ak) {
    const item = activeMap[ak];
    const at = Number(item && item.at) || 0;
    if (at > 0 && (nowTs - at) <= COLLAB_ACTIVE_WINDOW_MS_) {
      const nk = normalizeName_(ak);
      const nu = String((item && item.username) || nk).trim() || nk;
      prunedActiveMap[nk] = { username: nu, at: at };
      activeEditors.push({ nameKey: nk, username: nu, at: at });
    }
  });
  return {
    collabId: collabId,
    title: title,
    ownerKey: ownerKey,
    ownerUser: ownerUser,
    members: members,
    draftJson: draftJson,
    version: version,
    activeMap: prunedActiveMap,
    activeEditors: activeEditors,
    lastEditSummary: String(row[8] || '').trim(),
    createdAt: Number(row[9]) || 0,
    updatedAt: Number(row[10]) || 0
  };
}

function findCollabRow_(sh, collabId) {
  const targetId = String(collabId || '').trim();
  if (!targetId) return null;
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === targetId) {
      return { rowIdx: i + 1, row: rows[i], parsed: parseCollabRow_(rows[i]) };
    }
  }
  return null;
}

function isCollabMember_(collabObj, userKey) {
  const nk = normalizeName_(userKey);
  if (!nk || !collabObj) return false;
  if (collabObj.ownerKey === nk) return true;
  return (collabObj.members || []).some(function (m) { return m.nameKey === nk; });
}

function pushOtherNotification_(targetKey, category, title, bodyText, actorKey, actorUser, metaObj, coalesceKey) {
  const tKey = normalizeName_(targetKey);
  if (!tKey) return '';
  const sh = getOtherNotificationsSheet_();
  const nowTs = Date.now();
  const meta = (metaObj && typeof metaObj === 'object') ? metaObj : {};
  if (coalesceKey) meta.coalesceKey = String(coalesceKey);

  // Coalesce rapid updates for the same undismissed notification within 10 minutes
  if (coalesceKey) {
    const lastRow = sh.getLastRow();
    if (lastRow >= 2) {
      const scanCount = Math.min(120, lastRow - 1);
      const startRow = lastRow - scanCount + 1;
      const rows = sh.getRange(startRow, 1, scanCount, 10).getValues();
      for (let i = rows.length - 1; i >= 0; i--) {
        const r = rows[i];
        const dismissed = String(r[9] || '').trim();
        if (dismissed === '1' || dismissed === 'true') continue;
        if (normalizeName_(r[1]) !== tKey) continue;
        if (String(r[2] || '').trim() !== String(category || 'other')) continue;
        const createdAt = Number(r[8]) || 0;
        if (nowTs - createdAt > 600000) continue;
        let oldMeta = {};
        try { oldMeta = r[7] ? JSON.parse(String(r[7])) : {}; } catch (_) {}
        if (oldMeta && oldMeta.coalesceKey === String(coalesceKey)) {
          const prevCount = Math.max(1, Number(oldMeta.editCount) || 1);
          meta.editCount = prevCount + 1;
          const sheetRow = startRow + i;
          sh.getRange(sheetRow, 4, 1, 6).setValues([[
            String(title || '').slice(0, 120),
            String(bodyText || '').slice(0, 400),
            normalizeName_(actorKey),
            String(actorUser || actorKey || '').slice(0, 60),
            JSON.stringify(meta),
            nowTs
          ]]);
          return String(r[0] || '');
        }
      }
    }
  }

  const notifId = 'on_' + nowTs.toString(36) + '_' + Math.random().toString(36).slice(2, 7);
  sh.appendRow([
    notifId,
    tKey,
    String(category || 'other').slice(0, 40),
    String(title || 'Notification').slice(0, 120),
    String(bodyText || '').slice(0, 400),
    normalizeName_(actorKey),
    String(actorUser || actorKey || '').slice(0, 60),
    JSON.stringify(meta),
    nowTs,
    '0'
  ]);
  // Light pruning if sheet grows large
  try {
    const total = sh.getLastRow();
    if (total > 800) {
      sh.deleteRows(2, total - 500);
    }
  } catch (_) {}
  return notifId;
}

function notifyUltimateAdminsAuraSpike_(targetKey, targetUser, prevAura, nextAura, deltaAura, sourceLabel) {
  const tKey = normalizeName_(targetKey);
  const delta = Math.round(Number(deltaAura) || 0);
  if (!tKey || delta <= AURA_ALERT_THRESHOLD_) return;
  try {
    const adminsMap = getAdminsMap_();
    // Ultimate Admins (including Owner) are exempt — no alert when an Ultimate Admin gains >50,000 Aura!
    if (isUltimateAdminRole_(getAdminRole_(tKey, adminsMap))) return;
    const dispUser = String(targetUser || tKey).trim() || tKey;
    const fmt = function (n) { return Math.max(0, Math.round(Number(n) || 0)).toLocaleString(); };
    const title = dispUser + ' gained +' + fmt(delta) + ' Aura at once!';
    const bodyText = 'Possible cheat check: ' + dispUser + ' jumped from ' + fmt(prevAura) + ' to ' + fmt(nextAura) + ' Aura (+' + fmt(delta) + ' Aura in one jump).';
    const meta = {
      targetKey: tKey,
      targetUser: dispUser,
      fromUser: dispUser,
      prevAura: Math.max(0, Math.round(Number(prevAura) || 0)),
      nextAura: Math.max(0, Math.round(Number(nextAura) || 0)),
      deltaAura: delta,
      source: String(sourceLabel || 'save')
    };
    const cKey = 'aura_spike_' + tKey + '_' + Math.floor(Date.now() / 60000);
    const recipients = new Set([ADMIN_NAME_KEY_]);
    Object.keys(adminsMap).forEach(function (ak) {
      const adm = adminsMap[ak];
      if (adm && isUltimateAdminRole_(adm.role)) recipients.add(ak);
    });
    recipients.forEach(function (admKey) {
      pushOtherNotification_(admKey, 'admin_aura_alert', title, bodyText, tKey, dispUser, meta, cKey);
    });
  } catch (_) {}
}

function getPendingOtherNotificationsForUser_(nameKey) {
  const nKey = normalizeName_(nameKey);
  if (!nKey) return [];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('OtherNotifications');
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const callerIsUltimate = isUltimateAdminRole_(getAdminRole_(nKey));
  const scanCount = Math.min(250, lastRow - 1);
  const startRow = lastRow - scanCount + 1;
  const rows = sh.getRange(startRow, 1, scanCount, 10).getValues();
  const out = [];
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (normalizeName_(r[1]) !== nKey) continue;
    const dism = String(r[9] || '').trim();
    if (dism === '1' || dism === 'true') continue;
    const cat = String(r[2] || 'other').trim();
    if ((cat === 'admin_chat_monitor' || cat === 'admin_aura_alert') && !callerIsUltimate) continue;
    let meta = {};
    try { meta = r[7] ? JSON.parse(String(r[7])) : {}; } catch (_) {}
    out.push({
      notifId: String(r[0] || '').trim(),
      category: cat,
      title: String(r[3] || 'Notification').trim(),
      body: String(r[4] || '').trim(),
      actorKey: normalizeName_(r[5]),
      actorUser: String(r[6] || '').trim(),
      meta: meta,
      createdAt: Number(r[8]) || 0
    });
    if (out.length >= 25) break;
  }
  return out;
}

function dismissOtherNotificationsForUser_(nameKey, notifId) {
  const nKey = normalizeName_(nameKey);
  if (!nKey) return 0;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('OtherNotifications');
  if (!sh) return 0;
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return 0;
  const rows = sh.getRange(2, 1, lastRow - 1, 10).getValues();
  let count = 0;
  for (let i = 0; i < rows.length; i++) {
    if (normalizeName_(rows[i][1]) !== nKey) continue;
    const dism = String(rows[i][9] || '').trim();
    if (dism === '1' || dism === 'true') continue;
    if (notifId === 'ALL' || String(rows[i][0] || '').trim() === String(notifId || '').trim()) {
      sh.getRange(i + 2, 10).setValue('1');
      count++;
    }
  }
  return count;
}

function getSavesMetaRows_() {
  const sh = getSavesSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  return sh.getRange(2, 1, lastRow - 1, 6).getValues();
}

function getCachedPublicPlayersMap_() {
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get('PUBLIC_PLAYERS_V1');
    if (cached) {
      const parsed = JSON.parse(cached);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch (_) {}
  const fresh = buildPublicPlayersMap_();
  try {
    const raw = JSON.stringify(fresh);
    if (raw.length < 95000) {
      CacheService.getScriptCache().put('PUBLIC_PLAYERS_V1', raw, 20);
    }
  } catch (_) {}
  return fresh;
}

function invalidatePublicPlayersCache_() {
  try {
    const cache = CacheService.getScriptCache();
    cache.remove('PUBLIC_PLAYERS_V1');
    cache.remove('LEADERBOARD_STATS_V1');
    cache.remove('LEADERBOARD_STATS_V2');
    cache.remove('LEADERBOARD_STATS_V3');
  } catch (_) {}
}

function getCachedLeaderboardStats_() {
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get('LEADERBOARD_STATS_V3');
    if (cached) {
      const parsed = JSON.parse(cached);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (_) {}
  const fresh = buildLeaderboardStats_();
  try {
    const raw = JSON.stringify(fresh);
    if (raw.length < 95000) {
      CacheService.getScriptCache().put('LEADERBOARD_STATS_V3', raw, 25);
    }
  } catch (_) {}
  return fresh;
}

function buildLeaderboardStats_() {
  const saveRows = getSavesSheet_().getDataRange().getValues();
  const userRows = getUsersSheet_().getDataRange().getValues();
  const allLevels = collectDeduplicatedLevels_();
  const adminsMap = getAdminsMap_();
  const deletedMap = getDeletedAccountsMap_();
  const presenceMap = getPresenceMap_();
  const bannedMap = getBannedMap_();
  const nowTs = Date.now();
  const ONLINE_WINDOW_MS = 90000;
  const byKey = {};

  function isExcluded_(nKey, tok, displayName) {
    if (!nKey) return true;
    if (deletedMap[nKey]) return true;
    if (isBanned_(nKey, tok || '', bannedMap).banned) return true;
    if (String(displayName || '').trim().toLowerCase() === 'deleted account') return true;
    return false;
  }

  function ensureEntry_(nKey, displayName, tok) {
    if (isExcluded_(nKey, tok, displayName)) return null;
    if (!byKey[nKey]) {
      byKey[nKey] = {
        nameKey: nKey,
        username: String(displayName || nKey).trim(),
        isOwnerAdmin: nKey === ADMIN_NAME_KEY_,
        isAdmin: false,
        adminRole: '',
        aura: 0,
        levelsBeaten: 0,
        achievements: 0,
        coderLevelsBeaten: 0,
        currentLevel: 1,
        levelsMadeCount: 0,
        ratedLevelsCount: 0,
        equipped: 'default',
        solidColor: '#1ee3cf',
        selectedBossSkin: 'boss_kid',
        selectedMemeId: 'm1',
        joinedAt: 0,
        isOnline: false,
        _bestSaveUpd: -1
      };
    } else if (displayName && (!byKey[nKey].username || byKey[nKey].username === nKey)) {
      byKey[nKey].username = String(displayName).trim();
    }
    return byKey[nKey];
  }

  for (let i = 1; i < saveRows.length; i++) {
    const rKey = normalizeName_(saveRows[i][0] || saveRows[i][1]);
    const rUser = String(saveRows[i][1] || '').trim();
    const rTok = String(saveRows[i][3] || '').trim();
    const rUpd = Number(saveRows[i][4]) || 0;
    const rJson = saveRows[i][5];
    if (isExcluded_(rKey, rTok, rUser)) {
      if (rKey) delete byKey[rKey];
      continue;
    }
    const rec = ensureEntry_(rKey, rUser || rKey, rTok);
    if (!rec) continue;
    if (rUpd > 0 && (!rec.joinedAt || rUpd < rec.joinedAt)) rec.joinedAt = rUpd;
    if (rUpd < rec._bestSaveUpd) continue;
    rec._bestSaveUpd = rUpd;
    if (rUser) rec.username = rUser;
    if (rJson) {
      try {
        const sd = JSON.parse(rJson);
        if (sd && typeof sd === 'object') {
          const prog = sd.progress || {};
          const shop = sd.shop || {};
          const ach = sd.achievements || {};
          const acc = sd.account || {};
          const accJoined = Number(acc.joinedAt) || 0;
          if (accJoined > 0 && (!rec.joinedAt || accJoined < rec.joinedAt)) rec.joinedAt = accJoined;
          const mu = Math.max(0, Number(prog.maxUnlockedIdx) || 0);
          let coderBeaten = Math.min(67, mu);
          if (prog.ultimateExitCompleted) coderBeaten = 68;
          else if (ach.citadelCompleted || prog.hasMasterKey) coderBeaten = Math.max(coderBeaten, 67);
          const beatenByDiff = (ach.beatenByDiff && typeof ach.beatenByDiff === 'object') ? ach.beatenByDiff : {};
          let diffSum = 0;
          Object.keys(beatenByDiff).forEach(function (dk) {
            diffSum += Math.max(0, Number(beatenByDiff[dk]) || 0);
          });
          const commBeaten = Math.max(0, Number(ach.beatenCommunityTotal) || 0);
          const coderTotal = Math.max(coderBeaten, Number(ach.beatenCoderTotal) || 0);
          const unlockedObj = (ach.unlocked && typeof ach.unlocked === 'object') ? ach.unlocked : {};
          let achCount = 0;
          Object.keys(unlockedObj).forEach(function (ak) {
            if (unlockedObj[ak]) achCount++;
          });
          rec.aura = Math.max(0, Math.min(MAX_AURA_CAP_, Math.round(Number(shop.totalAura) || 0)));
          rec.coderLevelsBeaten = coderBeaten;
          rec.levelsBeaten = Math.max(coderTotal + commBeaten, diffSum);
          rec.achievements = achCount;
          rec.currentLevel = Math.min(68, mu + 1);
          rec.levelsMadeCount = Math.max(rec.levelsMadeCount || 0, Number(ach.levelsMadeTotal) || 0);
          rec.equipped = String(shop.equipped || 'default');
          rec.solidColor = String(shop.solidColor || '#1ee3cf');
          rec.selectedBossSkin = String(shop.selectedBossSkin || 'boss_kid');
          rec.selectedMemeId = String(shop.selectedMemeId || 'm1');
        }
      } catch (_) {}
    }
  }

  for (let i = 1; i < userRows.length; i++) {
    const uKey = normalizeName_(userRows[i][0] || userRows[i][1]);
    const uDisp = String(userRows[i][1] || '').trim();
    const uAt = Number(userRows[i][3]) || 0;
    const rec = ensureEntry_(uKey, uDisp || uKey);
    if (!rec) continue;
    if (uAt > 0 && (!rec.joinedAt || uAt < rec.joinedAt)) rec.joinedAt = uAt;
  }

  const levelCountByAuthor = {};
  for (let i = 0; i < allLevels.length; i++) {
    const lv = allLevels[i];
    const aKey = normalizeName_(lv.author);
    const rec = ensureEntry_(aKey, lv.author);
    if (!rec) continue;
    levelCountByAuthor[aKey] = (levelCountByAuthor[aKey] || 0) + 1;
    if (lv.adminRated === true && String(lv.difficulty || 'Unrated') !== 'Unrated') {
      rec.ratedLevelsCount++;
    }
  }
  Object.keys(levelCountByAuthor).forEach(function (ak) {
    if (byKey[ak]) {
      byKey[ak].levelsMadeCount = Math.max(byKey[ak].levelsMadeCount || 0, levelCountByAuthor[ak]);
    }
  });

  const out = [];
  Object.keys(byKey).forEach(function (k) {
    const rec = byKey[k];
    if (isExcluded_(k, '', rec.username)) return;
    const pres = presenceMap[k];
    const lastSeenAt = Math.max(Number(pres && pres.lastSeenAt) || 0, Number(rec._bestSaveUpd) || 0);
    rec.isOnline = lastSeenAt > 0 && (nowTs - lastSeenAt) <= ONLINE_WINDOW_MS;
    const role = getAdminRole_(k, adminsMap);
    rec.isAdmin = !!role;
    rec.adminRole = role || '';
    delete rec._bestSaveUpd;
    out.push(rec);
  });
  return out;
}

function verifyChatSender_(nameKey, ownerToken, pin, adminUser, adminPin) {
  const nKey = normalizeName_(nameKey);
  if (!nKey) return { ok: false, error: 'no_username' };
  if (adminUser && adminPin) {
    const auth = verifyAdmin_(adminUser, adminPin);
    if (auth.ok) return { ok: true, isAdmin: true, isUltimateAdmin: !!auth.isUltimate, adminRole: auth.adminRole || '' };
  }
  const tok = String(ownerToken || '').trim();
  const p = String(pin || '').trim();
  const saveRows = getSavesMetaRows_();
  let matchedIdx = -1;
  for (let i = saveRows.length - 1; i >= 0; i--) {
    if (normalizeName_(saveRows[i][0] || saveRows[i][1]) === nKey) {
      if (matchedIdx < 0 || (Number(saveRows[i][4]) || 0) > (Number(saveRows[matchedIdx][4]) || 0)) {
        matchedIdx = i;
      }
      const existingPin = String(saveRows[i][2] || '').trim();
      const existingTok = String(saveRows[i][3] || '').trim();
      const rawJson = saveRows[i][5] || '';
      const hasStoredPin = !!(existingPin || extractJsonPin_(rawJson));
      if (hasStoredPin && p && pinsMatch_(p, existingPin, rawJson)) return { ok: true, isAdmin: false };
      if (existingTok && tok && tok === existingTok) return { ok: true, isAdmin: false };
    }
  }
  if (matchedIdx >= 0) {
    const existingPin = String(saveRows[matchedIdx][2] || '').trim();
    const existingTok = String(saveRows[matchedIdx][3] || '').trim();
    const rawJson = saveRows[matchedIdx][5] || '';
    const hasStoredPin = !!(existingPin || extractJsonPin_(rawJson));
    if (!hasStoredPin && !existingTok) return { ok: true, isAdmin: false };
    return { ok: false, error: 'auth_required' };
  }
  const userRows = getUsersSheet_().getDataRange().getValues();
  for (let i = 1; i < userRows.length; i++) {
    if (normalizeName_(userRows[i][0] || userRows[i][1]) === nKey) {
      const existingTok = String(userRows[i][2] || '').trim();
      if (!existingTok || !tok || existingTok === tok) return { ok: true, isAdmin: false };
      return { ok: false, error: 'auth_required' };
    }
  }
  return { ok: true, isAdmin: false };
}

function writeAdminSyncMeta_(targetKey, sd, kindOpt) {
  const k = normalizeName_(targetKey);
  if (!k || !sd || typeof sd !== 'object') return;
  try {
    const props = PropertiesService.getScriptProperties();
    const prevRaw = props.getProperty('ADMSYNC_' + k);
    let prev = null;
    try { prev = prevRaw ? JSON.parse(prevRaw) : null; } catch (_) { prev = null; }
    const prog = sd.progress || {};
    const shop = sd.shop || {};
    const ach = sd.achievements || {};
    const nowAt = Number(sd.adminSyncAt) || Date.now();
    const payload = (prev && typeof prev === 'object') ? Object.assign({}, prev) : {};
    payload.at = nowAt;
    payload.kind = kindOpt || 'all';
    if (!kindOpt || kindOpt === 'all' || kindOpt === 'aura') {
      payload.aura = Math.max(0, Math.min(MAX_AURA_CAP_, Math.round(Number(shop.totalAura) || 0)));
      payload.auraAt = nowAt;
    }
    if (!kindOpt || kindOpt === 'all' || kindOpt === 'level') {
      payload.maxUnlockedIdx = Math.max(0, Number(prog.maxUnlockedIdx) || 0);
      payload.highestFloor = Math.min(7, Math.max(1, Number(prog.highestFloor) || 1));
      payload.levelIdx = typeof sd.levelIdx === 'number' ? Math.max(0, Math.min(67, Math.round(sd.levelIdx))) : Math.max(0, Number(prog.maxUnlockedIdx) || 0);
      payload.hasMasterKey = !!prog.hasMasterKey;
      payload.ultimateExitCompleted = !!prog.ultimateExitCompleted;
      payload.levelAt = nowAt;
    }
    if (!kindOpt || kindOpt === 'all' || kindOpt === 'achievements') {
      const compactAch = {};
      const unlockedObj = (ach.unlocked && typeof ach.unlocked === 'object') ? ach.unlocked : {};
      Object.keys(unlockedObj).forEach(function (aid) {
        const entry = unlockedObj[aid];
        if (entry && typeof entry === 'object' && entry.grantedByAdmin) {
          compactAch[aid] = {
            title: String(entry.title || aid).slice(0, 80),
            desc: String(entry.desc || '').slice(0, 140),
            unlockedAt: Number(entry.unlockedAt) || Date.now(),
            grantedByAdmin: true
          };
        }
      });
      if (Object.keys(compactAch).length > 0) {
        payload.grantedAchievements = compactAch;
      } else {
        delete payload.grantedAchievements;
      }
      if (Array.isArray(ach.adminRevoked) && ach.adminRevoked.length > 0) {
        payload.revokedAchievements = ach.adminRevoked.slice(0, 150);
      } else {
        delete payload.revokedAchievements;
      }
      payload.achAt = nowAt;
    }
    const serialized = JSON.stringify(payload);
    if (serialized.length < 8500) {
      props.setProperty('ADMSYNC_' + k, serialized);
    } else {
      delete payload.grantedAchievements;
      props.setProperty('ADMSYNC_' + k, JSON.stringify(payload));
    }
  } catch (_) {}
}

function readAdminSyncMeta_(targetKey) {
  const k = normalizeName_(targetKey);
  if (!k) return null;
  try {
    const raw = PropertiesService.getScriptProperties().getProperty('ADMSYNC_' + k);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    return (parsed && typeof parsed === 'object' && Number(parsed.at) > 0) ? parsed : null;
  } catch (_) {
    return null;
  }
}

function isGlobalChatEnabled_() {
  try {
    return PropertiesService.getScriptProperties().getProperty('GLOBAL_CHAT_ENABLED') !== 'false';
  } catch (_) {
    return true;
  }
}

function setGlobalChatEnabled_(enabled) {
  const val = !!enabled;
  try {
    PropertiesService.getScriptProperties().setProperty('GLOBAL_CHAT_ENABLED', val ? 'true' : 'false');
  } catch (_) {}
  return val;
}

function buildPublicPlayersMap_() {
  const saveRows = getSavesSheet_().getDataRange().getValues();
  const userRows = getUsersSheet_().getDataRange().getValues();
  const allLevels = collectDeduplicatedLevels_();
  const adminsMap = getAdminsMap_();
  const deletedMap = getDeletedAccountsMap_();
  const presenceMap = getPresenceMap_();
  const bannedMap = getBannedMap_();
  const nowTs = Date.now();
  const ONLINE_WINDOW_MS = 90000;
  const byKey = {};

  function ensurePlayer_(nKey, displayName) {
    if (!nKey || deletedMap[nKey]) return null;
    if (isBanned_(nKey, '', bannedMap).banned) return null;
    if (!byKey[nKey]) {
      byKey[nKey] = {
        nameKey: nKey,
        username: String(displayName || nKey).trim(),
        isOwnerAdmin: nKey === ADMIN_NAME_KEY_,
        isAdmin: false,
        adminRole: '',
        aura: 0,
        currentLevel: 1,
        currentFloor: 1,
        levelsMadeCount: 0,
        shareStats: true,
        joinedAt: 0,
        shop: { equipped: 'default', solidColor: '#1ee3cf', solidHue: 174, selectedBossSkin: 'boss_kid', selectedMemeId: 'm1', customUploadDataUrl: '', customDrawDataUrl: '' },
        updatedAt: 0,
        lastSeenAt: 0,
        isOnline: false
      };
    } else if (displayName && (!byKey[nKey].username || byKey[nKey].username === nKey)) {
      byKey[nKey].username = String(displayName).trim();
    }
    return byKey[nKey];
  }

  for (let i = 1; i < saveRows.length; i++) {
    const rKey = normalizeName_(saveRows[i][0] || saveRows[i][1]);
    const rUser = String(saveRows[i][1] || '').trim();
    const rUpd = Number(saveRows[i][4]) || 0;
    const rJson = saveRows[i][5];
    const rec = ensurePlayer_(rKey, rUser || rKey);
    if (!rec) continue;
    if (rUser) rec.username = rUser;
    if (rUpd > rec.updatedAt) rec.updatedAt = rUpd;
    if (rUpd > 0 && (!rec.joinedAt || rUpd < rec.joinedAt)) rec.joinedAt = rUpd;
    if (rJson) {
      try {
        const sd = JSON.parse(rJson);
        if (sd && typeof sd === 'object') {
          const prog = sd.progress || {};
          const shop = sd.shop || {};
          const acc = sd.account || {};
          const accSettings = (acc.settings && typeof acc.settings === 'object') ? acc.settings : {};
          rec.shareStats = accSettings.shareStats !== false;
          const accJoined = Number(acc.joinedAt) || 0;
          if (accJoined > 0 && (!rec.joinedAt || accJoined < rec.joinedAt)) rec.joinedAt = accJoined;
          const mu = Math.max(0, Number(prog.maxUnlockedIdx) || 0);
          const lvlNum = Math.min(68, mu + 1);
          const flr = Math.min(7, Math.max(1, Number(prog.highestFloor) || (Math.floor((lvlNum - 1) / 10) + 1)));
          rec.aura = Math.max(0, Math.min(MAX_AURA_CAP_, Math.round(Number(shop.totalAura) || 0)));
          rec.currentLevel = lvlNum;
          rec.currentFloor = flr;
          rec.shop = {
            equipped: String(shop.equipped || 'default'),
            solidColor: String(shop.solidColor || '#1ee3cf'),
            solidHue: typeof shop.solidHue === 'number' ? shop.solidHue : 174,
            selectedBossSkin: String(shop.selectedBossSkin || 'boss_kid'),
            selectedMemeId: String(shop.selectedMemeId || 'm1'),
            customUploadDataUrl: String(shop.customUploadDataUrl || ''),
            customDrawDataUrl: String(shop.customDrawDataUrl || '')
          };
        }
      } catch (_) {}
    }
  }

  for (let i = 1; i < userRows.length; i++) {
    const uKey = normalizeName_(userRows[i][0] || userRows[i][1]);
    const uDisp = String(userRows[i][1] || '').trim();
    const uAt = Number(userRows[i][3]) || 0;
    const rec = ensurePlayer_(uKey, uDisp || uKey);
    if (!rec) continue;
    if (uDisp) rec.username = uDisp;
    if (!rec.updatedAt && uAt) rec.updatedAt = uAt;
    if (uAt > 0 && (!rec.joinedAt || uAt < rec.joinedAt)) rec.joinedAt = uAt;
  }

  for (let i = 0; i < allLevels.length; i++) {
    const lv = allLevels[i];
    const aKey = normalizeName_(lv.author);
    const rec = ensurePlayer_(aKey, lv.author);
    if (!rec) continue;
    rec.levelsMadeCount++;
    const pAt = Number(lv.postedAt) || 0;
    if (pAt > rec.updatedAt) rec.updatedAt = pAt;
    if (pAt > 0 && (!rec.joinedAt || pAt < rec.joinedAt)) rec.joinedAt = pAt;
  }

  Object.keys(presenceMap).forEach(function (pk) {
    const pres = presenceMap[pk];
    if (!pres) return;
    ensurePlayer_(pk, pres.username || pk);
  });

  Object.keys(byKey).forEach(function (k) {
    const rec = byKey[k];
    const pres = presenceMap[k];
    const lastSeenAt = Math.max(Number(pres && pres.lastSeenAt) || 0, Number(rec.updatedAt) || 0);
    const ban = isBanned_(k, '', bannedMap);
    const aRole = !ban.banned ? getAdminRole_(k, adminsMap) : '';
    rec.isAdmin = !!aRole;
    rec.adminRole = aRole;
    rec.lastSeenAt = lastSeenAt;
    rec.isOnline = lastSeenAt > 0 && (nowTs - lastSeenAt) <= ONLINE_WINDOW_MS;
    if (!rec.joinedAt && lastSeenAt > 0) rec.joinedAt = lastSeenAt;
    if (rec.shareStats === false) {
      rec.aura = null;
      rec.currentLevel = null;
      rec.currentFloor = null;
      rec.joinedAt = null;
    }
  });

  return byKey;
}

function logAccountHistory_(nameKey, event, byAdmin, detail) {
  const nKey = normalizeName_(nameKey);
  if (!nKey || !event) return;
  const sh = getAccountHistorySheet_();
  sh.appendRow([nKey, String(event), String(byAdmin || '').trim(), Date.now(), String(detail || '').trim()]);
}

function getAccountHistoryMap_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('AccountHistory');
  const map = {};
  if (!sh) return map;
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const nKey = normalizeName_(rows[i][0]);
    const ev = String(rows[i][1] || '').trim().toLowerCase();
    if (!nKey || !ev) continue;
    if (!map[nKey]) {
      map[nKey] = {
        hasBanned: false,
        hasUnbanned: false,
        hasDeleted: false,
        hasRestored: false,
        wasBannedAndUnbanned: false,
        wasDeletedAndRestored: false,
        events: []
      };
    }
    const h = map[nKey];
    if (ev === 'banned') h.hasBanned = true;
    if (ev === 'unbanned') { h.hasUnbanned = true; h.wasBannedAndUnbanned = true; }
    if (ev === 'deleted') h.hasDeleted = true;
    if (ev === 'restored') { h.hasRestored = true; h.wasDeletedAndRestored = true; }
    h.events.push({
      event: ev,
      byAdmin: String(rows[i][2] || '').trim(),
      at: Number(rows[i][3]) || 0,
      detail: String(rows[i][4] || '').trim()
    });
  }
  Object.keys(map).forEach(function (k) {
    map[k].events.sort(function (a, b) { return (b.at || 0) - (a.at || 0); });
    if (map[k].events.length > 8) map[k].events = map[k].events.slice(0, 8);
  });
  return map;
}

function getDeletedLevelsSummaries_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('DeletedLevels');
  if (!sh) return [];
  const rows = sh.getDataRange().getValues();
  const byUid = {};
  const order = [];
  for (let i = 1; i < rows.length; i++) {
    const uid = String(rows[i][0] || '').trim();
    if (!uid) continue;
    const item = {
      uid: uid,
      title: String(rows[i][1] || 'Untitled'),
      author: String(rows[i][2] || 'Player'),
      difficulty: String(rows[i][3] || 'Medium'),
      postedAt: Number(rows[i][4]) || 0,
      ratingSum: Number(rows[i][5]) || 0,
      ratingCount: Number(rows[i][6]) || 0,
      deletedBy: String(rows[i][9] || '').trim(),
      deletedAt: Number(rows[i][10]) || 0
    };
    if (!byUid[uid]) order.push(uid);
    byUid[uid] = item;
  }
  const list = order.map(function (u) { return byUid[u]; });
  list.sort(function (a, b) { return (b.deletedAt || 0) - (a.deletedAt || 0); });
  return list;
}

function archiveLevelRow_(rowVals, deletedBy) {
  if (!rowVals || !rowVals[0]) return;
  const uid = String(rowVals[0]);
  const delSh = getDeletedLevelsSheet_();
  const existing = delSh.getDataRange().getValues();
  for (let i = existing.length - 1; i >= 1; i--) {
    if (String(existing[i][0]) === uid) {
      delSh.deleteRow(i + 1);
    }
  }
  delSh.appendRow([
    uid,
    String(rowVals[1] || 'Untitled'),
    String(rowVals[2] || 'Player'),
    String(rowVals[3] || 'Medium'),
    Number(rowVals[4]) || Date.now(),
    Number(rowVals[5]) || 0,
    Number(rowVals[6]) || 0,
    String(rowVals[7] || '{}'),
    String(rowVals[8] || ''),
    String(deletedBy || '').trim(),
    Date.now()
  ]);
}

function removeDeletedAccountRecord_(nameKey) {
  const nKey = normalizeName_(nameKey);
  if (!nKey) return;
  const sh = getDeletedAccountsSheet_();
  const rows = sh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (normalizeName_(rows[i][0]) === nKey) {
      sh.deleteRow(i + 1);
    }
  }
}

function getAdminsMap_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Admins');
  const map = {};
  map[ADMIN_NAME_KEY_] = {
    nameKey: ADMIN_NAME_KEY_,
    grantedBy: 'system',
    grantedAt: 0,
    isOwner: true,
    role: 'owner',
    tabPasscode: OWNER_ADMIN_TAB_PASSCODE_
  };
  if (!sh) return map;
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const nKey = normalizeName_(rows[i][0]);
    if (!nKey) continue;
    const rawRole = String(rows[i][3] || '').trim().toLowerCase();
    const role = nKey === ADMIN_NAME_KEY_ ? 'owner' : (rawRole === 'basic' ? 'basic' : 'ultimate');
    const rawPass = String(rows[i][4] || '').trim();
    map[nKey] = {
      nameKey: nKey,
      grantedBy: String(rows[i][1] || '').trim(),
      grantedAt: Number(rows[i][2]) || 0,
      isOwner: nKey === ADMIN_NAME_KEY_,
      role: role,
      tabPasscode: nKey === ADMIN_NAME_KEY_ ? (rawPass || OWNER_ADMIN_TAB_PASSCODE_) : (role === 'ultimate' ? rawPass : '')
    };
  }
  return map;
}

function getExpectedAdminTabPasscode_(nameKey, adminsMapOpt) {
  const nKey = normalizeName_(nameKey);
  if (!nKey) return '';
  const map = adminsMapOpt || getAdminsMap_();
  const entry = map[nKey];
  if (nKey === ADMIN_NAME_KEY_) {
    return (entry && entry.tabPasscode) ? String(entry.tabPasscode) : OWNER_ADMIN_TAB_PASSCODE_;
  }
  const role = (entry && entry.role) ? entry.role : '';
  if (role !== 'ultimate') return '';
  return (entry && entry.tabPasscode) ? String(entry.tabPasscode) : OWNER_ADMIN_TAB_PASSCODE_;
}

function getAdminRole_(nameKey, adminsMapOpt) {
  const nKey = normalizeName_(nameKey);
  if (!nKey) return '';
  if (nKey === ADMIN_NAME_KEY_) return 'owner';
  const map = adminsMapOpt || getAdminsMap_();
  return (map[nKey] && map[nKey].role) ? map[nKey].role : '';
}

function isUltimateAdminRole_(role) {
  return role === 'owner' || role === 'ultimate';
}

function isAdminUserKey_(nameKey, adminsMapOpt) {
  return !!getAdminRole_(nameKey, adminsMapOpt);
}

function normalizeName_(s) {
  return String(s || '').trim().replace(/\s+/g, ' ').toLowerCase();
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getBannedMap_() {
  const sh = getBannedSheet_();
  const rows = sh.getDataRange().getValues();
  const byName = {};
  const byToken = {};
  for (let i = 1; i < rows.length; i++) {
    const nKey = normalizeName_(rows[i][0]);
    const tok = String(rows[i][1] || '').trim();
    const bannedAt = Number(rows[i][2]) || 0;
    const reason = String(rows[i][3] || 'Banned by Admin').trim() || 'Banned by Admin';
    const displayName = String(rows[i][4] || rows[i][0] || '').trim() || nKey;
    if (nKey && nKey !== ADMIN_NAME_KEY_) {
      byName[nKey] = { nameKey: nKey, ownerToken: tok, bannedAt: bannedAt, reason: reason, displayName: displayName };
    }
    if (tok) {
      byToken[tok] = { nameKey: nKey, ownerToken: tok, bannedAt: bannedAt, reason: reason, displayName: displayName };
    }
  }
  return { byName: byName, byToken: byToken };
}

function purgeBannedUserTraces_(targetKey, optsOpt) {
  const opts = optsOpt || {};
  const preserveDeletedAccountRow = !!opts.preserveDeletedAccountRow;
  const preserveArchivedLevels = !!opts.preserveArchivedLevels;
  const nKey = normalizeName_(targetKey);
  const stats = {
    deletedLevels: 0,
    deletedMessages: 0,
    cleanedGroups: 0,
    deletedCollabs: 0,
    deletedSaves: 0
  };
  if (!nKey || nKey === ADMIN_NAME_KEY_) return stats;
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Levels: delete every level authored by this user & scrub their ratings from other levels
  try {
    const lvlSh = ss.getSheetByName('Levels');
    if (lvlSh && lvlSh.getLastRow() >= 2) {
      const rows = lvlSh.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        const aKey = normalizeName_(rows[i][2]);
        if (aKey === nKey) {
          lvlSh.deleteRow(i + 1);
          stats.deletedLevels++;
          continue;
        }
        const rawMap = String(rows[i][7] || '').trim();
        if (rawMap && rawMap.toLowerCase().indexOf(nKey) >= 0) {
          try {
            const rMap = JSON.parse(rawMap);
            if (rMap && typeof rMap === 'object') {
              let touched = false;
              Object.keys(rMap).forEach(function (rk) {
                if (normalizeName_(rk) === nKey) {
                  delete rMap[rk];
                  touched = true;
                }
              });
              if (touched) {
                const vals = Object.keys(rMap).map(function (k) { return Number(rMap[k]); }).filter(function (v) { return v >= 1 && v <= 5; });
                const newSum = vals.reduce(function (a, b) { return a + b; }, 0);
                lvlSh.getRange(i + 1, 6, 1, 3).setValues([[newSum, vals.length, JSON.stringify(rMap)]]);
              }
            }
          } catch (_) {}
        }
      }
    }
  } catch (_) {}

  // 2. DeletedLevels: remove any archived levels authored by this user (unless preserving archive for deleted account restore)
  if (!preserveArchivedLevels) {
    try {
      const delLvlSh = ss.getSheetByName('DeletedLevels');
      if (delLvlSh && delLvlSh.getLastRow() >= 2) {
        const rows = delLvlSh.getDataRange().getValues();
        for (let i = rows.length - 1; i >= 1; i--) {
          if (normalizeName_(rows[i][2]) === nKey) {
            delLvlSh.deleteRow(i + 1);
          }
        }
      }
    } catch (_) {}
  }

  // 3. Saves: delete this user's cloud saves & remove them from other players' friends lists
  try {
    const saveSh = ss.getSheetByName('Saves');
    if (saveSh && saveSh.getLastRow() >= 2) {
      const rows = saveSh.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        const rKey = normalizeName_(rows[i][0] || rows[i][1]);
        if (rKey === nKey) {
          saveSh.deleteRow(i + 1);
          stats.deletedSaves++;
          continue;
        }
        const rawJson = String(rows[i][5] || '');
        if (rawJson && rawJson.toLowerCase().indexOf(nKey) >= 0) {
          try {
            const sd = JSON.parse(rawJson);
            if (sd && sd.account && Array.isArray(sd.account.friends)) {
              const beforeLen = sd.account.friends.length;
              sd.account.friends = sd.account.friends.filter(function (fk) { return normalizeName_(fk) !== nKey; });
              if (sd.account.friends.length !== beforeLen) {
                const nextJson = JSON.stringify(sd);
                if (nextJson.length <= MAX_CELL_CHARS_) {
                  saveSh.getRange(i + 1, 6).setValue(nextJson);
                }
              }
            }
          } catch (_) {}
        }
      }
    }
  } catch (_) {}

  // 4. Users, Admins, AccountLocks, Presence, DeletedAccounts, ActivityEvents, AdminLevelRequests
  const simpleDeletes = [
    { sheet: 'Users', cols: [0, 1] },
    { sheet: 'Admins', cols: [0] },
    { sheet: 'AccountLocks', cols: [0] },
    { sheet: 'Presence', cols: [0, 1] },
    { sheet: 'ActivityEvents', cols: [2] },
    { sheet: 'AdminLevelRequests', cols: [1] }
  ];
  if (!preserveDeletedAccountRow) {
    simpleDeletes.push({ sheet: 'DeletedAccounts', cols: [0] });
  }
  simpleDeletes.forEach(function (cfg) {
    try {
      const sh = ss.getSheetByName(cfg.sheet);
      if (!sh || sh.getLastRow() < 2) return;
      const rows = sh.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        const matched = cfg.cols.some(function (cIdx) {
          return normalizeName_(rows[i][cIdx]) === nKey;
        });
        if (matched) sh.deleteRow(i + 1);
      }
    } catch (_) {}
  });

  // 5. Groups: remove banned user from every group chat (delete group if empty)
  const deletedGroupIds = {};
  try {
    const gSh = ss.getSheetByName('Groups');
    if (gSh && gSh.getLastRow() >= 2) {
      const rows = gSh.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        const gid = String(rows[i][0] || '').trim().toLowerCase();
        const creatorKey = normalizeName_(rows[i][2]);
        let members = [];
        try {
          const parsedM = JSON.parse(String(rows[i][3] || '[]'));
          if (Array.isArray(parsedM)) members = parsedM.map(function (m) { return normalizeName_(m); }).filter(Boolean);
        } catch (_) {}
        let bannedM = [];
        try {
          const parsedB = JSON.parse(String(rows[i][8] || '[]'));
          if (Array.isArray(parsedB)) bannedM = parsedB.map(function (m) { return normalizeName_(m); }).filter(Boolean);
        } catch (_) {}
        const hadMember = members.indexOf(nKey) >= 0;
        const hadBanned = bannedM.indexOf(nKey) >= 0;
        const wasCreator = creatorKey === nKey;
        if (!hadMember && !hadBanned && !wasCreator) continue;

        const nextMembers = members.filter(function (m) { return m !== nKey; });
        const nextBanned = bannedM.filter(function (m) { return m !== nKey; });
        stats.cleanedGroups++;
        if (nextMembers.length === 0) {
          if (gid) deletedGroupIds[gid] = true;
          gSh.deleteRow(i + 1);
        } else {
          if (wasCreator) gSh.getRange(i + 1, 3).setValue(nextMembers[0]);
          gSh.getRange(i + 1, 4).setValue(JSON.stringify(nextMembers));
          gSh.getRange(i + 1, 6).setValue(Date.now());
          if (gSh.getLastColumn() >= 9) {
            gSh.getRange(i + 1, 9).setValue(JSON.stringify(nextBanned));
          }
        }
      }
    }
  } catch (_) {}

  // 6. Messages & VoiceChunks: delete all DMs with this user, all messages they sent in groups, and messages of deleted empty groups
  const deletedVoiceIds = {};
  try {
    const msgSh = ss.getSheetByName('Messages');
    if (msgSh && msgSh.getLastRow() >= 2) {
      const rows = msgSh.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        const fk = normalizeName_(rows[i][2]);
        const tk = normalizeName_(rows[i][4]);
        const shouldDel = (fk === nKey) || (tk === nKey) || (tk && deletedGroupIds[tk]);
        if (shouldDel) {
          const mediaRaw = String(rows[i][10] || '').trim();
          if (mediaRaw && mediaRaw.indexOf('voiceId') >= 0) {
            try {
              const mObj = JSON.parse(mediaRaw);
              if (mObj && mObj.voiceId) deletedVoiceIds[String(mObj.voiceId).trim()] = true;
            } catch (_) {}
          }
          msgSh.deleteRow(i + 1);
          stats.deletedMessages++;
        }
      }
    }
    const vIds = Object.keys(deletedVoiceIds);
    if (vIds.length > 0) {
      const vSh = ss.getSheetByName('VoiceChunks');
      if (vSh && vSh.getLastRow() >= 2) {
        const vRows = vSh.getDataRange().getValues();
        for (let i = vRows.length - 1; i >= 1; i--) {
          if (deletedVoiceIds[String(vRows[i][0] || '').trim()]) {
            vSh.deleteRow(i + 1);
          }
        }
      }
    }
  } catch (_) {}

  // 7b. VersusMatches & VersusChat: cancel any waiting/active matches & scrub VersusChat for banned/deleted user
  try {
    const vSh = ss.getSheetByName('VersusMatches');
    if (vSh && vSh.getLastRow() >= 2) {
      const vRows = vSh.getDataRange().getValues();
      for (let i = vRows.length - 1; i >= 1; i--) {
        const p1k = normalizeName_(vRows[i][6]);
        const p2k = normalizeName_(vRows[i][8]);
        const pj = String(vRows[i][22] || '').toLowerCase();
        if (p1k === nKey || p2k === nKey || (pj && pj.indexOf('"' + nKey + '"') >= 0)) {
          vSh.deleteRow(i + 1);
        }
      }
    }
    const vcSh = ss.getSheetByName('VersusChat');
    if (vcSh && vcSh.getLastRow() >= 2) {
      const vcRows = vcSh.getDataRange().getValues();
      for (let i = vcRows.length - 1; i >= 1; i--) {
        if (normalizeName_(vcRows[i][3]) === nKey || normalizeName_(vcRows[i][5]) === nKey) {
          vcSh.deleteRow(i + 1);
        }
      }
    }
  } catch (_) {}

  // 7. Collabs & CollabEdits: delete collabs they own, remove them from other collabs, delete their edit events
  const deletedCollabIds = {};
  try {
    const cSh = ss.getSheetByName('Collabs');
    if (cSh && cSh.getLastRow() >= 2) {
      const rows = cSh.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        const cid = String(rows[i][0] || '').trim();
        const ownerKey = normalizeName_(rows[i][2]);
        if (ownerKey === nKey) {
          if (cid) deletedCollabIds[cid] = true;
          cSh.deleteRow(i + 1);
          stats.deletedCollabs++;
          continue;
        }
        let changedC = false;
        let members = [];
        try {
          const parsedM = rows[i][4] ? JSON.parse(String(rows[i][4])) : [];
          if (Array.isArray(parsedM)) {
            members = parsedM.filter(function (m) {
              const mk = normalizeName_(typeof m === 'string' ? m : (m && (m.nameKey || m.username)));
              if (mk === nKey) { changedC = true; return false; }
              return true;
            });
          }
        } catch (_) {}
        let activeMap = {};
        try {
          const parsedA = rows[i][7] ? JSON.parse(String(rows[i][7])) : {};
          if (parsedA && typeof parsedA === 'object') {
            activeMap = parsedA;
            Object.keys(activeMap).forEach(function (ak) {
              if (normalizeName_(ak) === nKey) { delete activeMap[ak]; changedC = true; }
            });
          }
        } catch (_) {}
        if (changedC) {
          cSh.getRange(i + 1, 5).setValue(JSON.stringify(members));
          cSh.getRange(i + 1, 8).setValue(JSON.stringify(activeMap));
        }
      }
    }
    const ceSh = ss.getSheetByName('CollabEdits');
    if (ceSh && ceSh.getLastRow() >= 2) {
      const eRows = ceSh.getDataRange().getValues();
      for (let i = eRows.length - 1; i >= 1; i--) {
        const cid = String(eRows[i][1] || '').trim();
        const aKey = normalizeName_(eRows[i][2]);
        if (deletedCollabIds[cid] || aKey === nKey) {
          ceSh.deleteRow(i + 1);
        }
      }
    }
  } catch (_) {}

  // 8. OtherNotifications: delete all notifications sent to or triggered by this user
  try {
    const oSh = ss.getSheetByName('OtherNotifications');
    if (oSh && oSh.getLastRow() >= 2) {
      const rows = oSh.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        if (normalizeName_(rows[i][1]) === nKey || normalizeName_(rows[i][5]) === nKey) {
          oSh.deleteRow(i + 1);
        }
      }
    }
  } catch (_) {}

  // 9. Clear ScriptProperties admin sync marker, live presence cache & caches
  try {
    PropertiesService.getScriptProperties().deleteProperty('ADMSYNC_' + nKey);
  } catch (_) {}
  removePresenceCacheKey_(nKey);
  invalidatePublicPlayersCache_();
  return stats;
}

function isBanned_(nameKey, ownerToken, bannedMapOpt) {
  const nKey = normalizeName_(nameKey);
  if (nKey === ADMIN_NAME_KEY_) return { banned: false, reason: '' };
  const tok = String(ownerToken || '').trim();
  const map = bannedMapOpt || getBannedMap_();
  if (nKey && map.byName[nKey]) {
    return { banned: true, reason: map.byName[nKey].reason, bannedAt: map.byName[nKey].bannedAt };
  }
  if (!nKey && tok && map.byToken[tok]) {
    return { banned: true, reason: map.byToken[tok].reason, bannedAt: map.byToken[tok].bannedAt };
  }
  return { banned: false, reason: '' };
}

function verifyAdmin_(adminUser, adminPin, requireUltimate) {
  const uKey = normalizeName_(adminUser);
  const role = getAdminRole_(uKey);
  if (!role) {
    return { ok: false, error: 'unauthorized' };
  }
  if (uKey !== ADMIN_NAME_KEY_) {
    const ban = isBanned_(uKey, '');
    if (ban.banned) return { ok: false, error: 'banned', reason: ban.reason };
  }
  const rows = getSavesMetaRows_();
  let bestIdx = -1;
  let bestUpd = -1;
  for (let i = rows.length - 1; i >= 0; i--) {
    if (normalizeName_(rows[i][0]) === uKey) {
      const upd = Number(rows[i][4]) || 0;
      if (bestIdx < 0 || upd > bestUpd) {
        bestIdx = i;
        bestUpd = upd;
      }
    }
  }
  const found = bestIdx >= 0;
  const storedPin = found ? String(rows[bestIdx][2] || '').trim() : '';
  const storedJson = found ? (rows[bestIdx][5] || '') : '';
  const hasAnyPin = !!(storedPin || extractJsonPin_(storedJson));
  if (!found || !hasAnyPin) {
    return { ok: false, error: 'admin_pin_not_set' };
  }
  const providedPin = String(adminPin || '').trim();
  if (!providedPin || !pinsMatch_(providedPin, storedPin, storedJson)) {
    return { ok: false, error: 'unauthorized' };
  }
  const isUltimate = isUltimateAdminRole_(role);
  if (requireUltimate && !isUltimate) {
    return { ok: false, error: 'ultimate_admin_required' };
  }
  return { ok: true, adminKey: uKey, adminRole: role, isUltimate: isUltimate };
}

function buildStarterSaveData_(username, ownerToken, pin) {
  return {
    savedAt: Date.now(),
    progress: { maxUnlockedIdx: 0, highestFloor: 1, hasMasterKey: false, ultimateExitCompleted: false },
    shop: {
      totalAura: 0,
      owned: ['default'],
      equipped: 'default',
      solidColor: '#1ee3cf',
      solidHue: 174,
      selectedBossSkin: 'boss_kid',
      selectedMemeId: 'm1',
      customUploadDataUrl: '',
      customDrawDataUrl: ''
    },
    account: {
      username: String(username || '').trim(),
      ownerToken: String(ownerToken || '').trim() || ('adm_' + Date.now()),
      pin: String(pin || '').trim()
    },
    achievements: {
      unlocked: {},
      beatenBosses: [],
      beatenByDiff: { Art: 0, Easy: 0, Medium: 0, Hard: 0, Extreme: 0, 'Sigma Impossible': 0 },
      levelsMadeTotal: 0,
      levelsRatedTotal: 0,
      citadelCompleted: false
    },
    levelIdx: 0,
    code: ''
  };
}

function collectDeduplicatedLevels_() {
  const sh = getLevelsSheet_();
  const rows = sh.getDataRange().getValues();
  const bannedMap = getBannedMap_();
  const deletedMap = getDeletedAccountsMap_();
  const byUid = {};
  const order = [];
  for (let i = 1; i < rows.length; i++) {
    const [uid, title, author, difficulty, postedAt, ratingSum, ratingCount, ratingsByUser, levelJson] = rows[i];
    if (!uid || !levelJson) continue;
    const authorKey = normalizeName_(author);
    if (authorKey && (bannedMap.byName[authorKey] || deletedMap[authorKey])) continue;
    try {
      const obj = JSON.parse(levelJson);
      const uidStr = String(uid);
      obj.uid = uidStr;
      obj.title = String(title || obj.title || 'Untitled');
      obj.author = String(author || obj.author || 'Player');
      const isAdminRated = obj.adminRated === true;
      const rawSuggested = String(obj.requestedDifficulty || obj.difficulty || difficulty || 'Medium').trim();
      obj.requestedDifficulty = (rawSuggested && rawSuggested.toLowerCase() !== 'unrated') ? rawSuggested : 'Medium';
      if (isAdminRated) {
        const ratedDiff = normalizeDifficulty_(difficulty || obj.difficulty);
        obj.difficulty = ratedDiff;
        obj.adminRated = ratedDiff !== 'Unrated';
      } else {
        obj.difficulty = 'Unrated';
        obj.adminRated = false;
      }
      obj.postedAt = Number(postedAt) || obj.postedAt || Date.now();
      let rowMap = {};
      try { rowMap = JSON.parse(ratingsByUser || '{}') || {}; } catch (_) { rowMap = {}; }

      if (!byUid[uidStr]) {
        obj.ratingsByUser = {};
        Object.keys(rowMap).forEach(function (k) {
          const v = Number(rowMap[k]);
          if (v >= 1 && v <= 5) obj.ratingsByUser[normalizeName_(k)] = v;
        });
        const vals = Object.values(obj.ratingsByUser);
        if (vals.length > 0) {
          obj.ratingSum = vals.reduce(function (a, b) { return a + b; }, 0);
          obj.ratingCount = vals.length;
        } else {
          obj.ratingSum = Number(ratingSum) || 0;
          obj.ratingCount = Number(ratingCount) || 0;
        }
        byUid[uidStr] = obj;
        order.push(uidStr);
      } else {
        const existing = byUid[uidStr];
        Object.keys(rowMap).forEach(function (k) {
          const v = Number(rowMap[k]);
          if (v >= 1 && v <= 5) existing.ratingsByUser[normalizeName_(k)] = v;
        });
        const vals = Object.values(existing.ratingsByUser);
        if (vals.length > 0) {
          existing.ratingSum = vals.reduce(function (a, b) { return a + b; }, 0);
          existing.ratingCount = vals.length;
        } else {
          existing.ratingSum = Math.max(Number(existing.ratingSum) || 0, Number(ratingSum) || 0);
          existing.ratingCount = Math.max(Number(existing.ratingCount) || 0, Number(ratingCount) || 0);
        }
      }
    } catch (_) {}
  }
  return order.map(function (u) { return byUid[u]; });
}

function findSaveRowIndex_(rows, targetNameKey, targetOwnerToken) {
  const nKey = normalizeName_(targetNameKey);
  const tok = String(targetOwnerToken || '').trim();
  let byName = -1;
  let byToken = -1;
  for (let i = 1; i < rows.length; i++) {
    const rKey = normalizeName_(rows[i][0]);
    const rTok = String(rows[i][3] || '').trim();
    if (nKey && rKey === nKey) byName = i;
    if (tok && rTok === tok) byToken = i;
  }
  return byName >= 1 ? byName : byToken;
}

function doGet(e) {
  try {
    const p = (e && e.parameter) ? e.parameter : {};

    if (p.action === 'ping') {
      return jsonOut_({
        ok: true,
        version: '2.44',
        actions: [
          'list', 'loadProgress', 'checkAdmin', 'verifyAdminTabPasscode', 'getLeaderboardStats', 'post', 'rate', 'renameLevel', 'delete', 'claimUsername', 'saveProgress', 'heartbeat', 'recordLevelBeaten',
          'createGroupChat', 'updateGroupChat', 'submitLevelToAdmins', 'uploadVoiceChunk', 'getVoiceAudio',
          'createOrInviteCollab', 'listMyCollabs', 'getCollab', 'pollCollab', 'pushCollabEdit', 'deleteCollab', 'adminListCollabs', 'adminClaimCollab', 'dismissOtherNotification',
          'versusLobby', 'versusQueue', 'versusCreateRoom', 'versusJoinRoom', 'versusStartRoom', 'versusKickPlayer', 'versusPoll', 'versusFinish', 'versusCancel', 'versusChatSend', 'versusChatList', 'adminCloseVersusRoom',
          'globeSync', 'globeInspect',
          'adminList', 'adminListGroups', 'adminUpdateGroupImage', 'adminGroupBan', 'adminLoginAs', 'adminSetPin', 'adminSetIcon', 'adminAddAura', 'adminSetLevel', 'adminGiveAchievement', 'adminSetGlobalChat', 'adminDecideLevelRequest', 'adminDeleteGroupChat', 'adminBan', 'adminUnbanAll',
          'adminSetAdmin', 'adminDeleteAccount', 'adminRestoreAccount', 'adminRestoreLevel', 'adminRateDifficulty', 'adminRenameLevel',
          'adminRenameUser', 'adminSetLocks'
        ]
      });
    }

    if (p.action === 'getLeaderboardStats') {
      return jsonOut_({
        ok: true,
        serverTime: Date.now(),
        players: getCachedLeaderboardStats_()
      });
    }

    if (p.action === 'checkAdmin') {
      const nKey = normalizeName_(p.nameKey);
      const bannedMap = getBannedMap_();
      const ban = isBanned_(nKey, '', bannedMap);
      const role = !ban.banned ? getAdminRole_(nKey) : '';
      return jsonOut_({
        ok: true,
        isAdmin: !!role,
        adminRole: role,
        isUltimateAdmin: isUltimateAdminRole_(role),
        isOwnerAdmin: nKey === ADMIN_NAME_KEY_
      });
    }

    if (p.action === 'loadProgress') {
      return handleLoadProgress_(p);
    }

    const levels = collectDeduplicatedLevels_();
    const playersMapL = getCachedPublicPlayersMap_();
    const authorStats = {};
    levels.forEach(function (lv) {
      const aKey = normalizeName_(lv && lv.author);
      if (!aKey || authorStats[aKey]) return;
      const pl = playersMapL[aKey];
      if (pl) {
        authorStats[aKey] = {
          shareStats: pl.shareStats !== false,
          aura: pl.shareStats !== false ? (Number(pl.aura) || 0) : null,
          currentLevel: pl.shareStats !== false ? (Number(pl.currentLevel) || 1) : null,
          joinedAt: pl.shareStats !== false ? (Number(pl.joinedAt) || 0) : null
        };
      }
    });
    return jsonOut_({ ok: true, levels: levels, authorStats: authorStats });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'server_error', message: String(err && err.message || err) });
  }
}

function handleLoadProgress_(p) {
  const sh = getSavesSheet_();
  const rows = sh.getDataRange().getValues();
  const nKey = normalizeName_(p.nameKey || p.username);
  const pin = String(p.pin || '').trim();
  const tok = String(p.ownerToken || '').trim();
  const bannedMap = getBannedMap_();
  const adminsMap = getAdminsMap_();
  const locksMap = getAccountLocksMap_();

  const preBan = isBanned_(nKey, tok, bannedMap);
  if (preBan.banned) {
    return jsonOut_({ ok: false, error: 'banned', reason: preBan.reason });
  }

  // Find latest matching row for nKey (by highest updatedAt, then bottom-most row) to avoid stale duplicate-row PIN mismatches!
  let matchedByName = [];
  let matchedByTok = -1;
  let matchedByTokUpd = -1;
  for (let i = rows.length - 1; i >= 1; i--) {
    const rKey = normalizeName_(rows[i][0]);
    const rTok = String(rows[i][3] || '').trim();
    const rUpd = Number(rows[i][4]) || 0;
    const rJson = rows[i][5];
    if (!rJson) continue;
    if (nKey && rKey === nKey) {
      matchedByName.push({ idx: i, upd: rUpd });
    } else if (!nKey && tok && rTok === tok) {
      if (matchedByTok < 0 || rUpd > matchedByTokUpd) {
        matchedByTok = i;
        matchedByTokUpd = rUpd;
      }
    }
  }

  if (nKey && matchedByName.length > 0) {
    matchedByName.sort(function (a, b) {
      if (b.upd !== a.upd) return b.upd - a.upd;
      return b.idx - a.idx;
    });
    const bestRowIdx = matchedByName[0].idx;
    const rKey = normalizeName_(rows[bestRowIdx][0]);
    const rUser = String(rows[bestRowIdx][1] || '').trim();
    const rPin = String(rows[bestRowIdx][2] || '').trim();
    const rTok = String(rows[bestRowIdx][3] || '').trim();
    const rJson = rows[bestRowIdx][5];
    const rowBan = isBanned_(rKey, rTok, bannedMap);
    if (rowBan.banned) {
      return jsonOut_({ ok: false, error: 'banned', reason: rowBan.reason });
    }
    const hasAnyPin = !!(rPin || extractJsonPin_(rJson));
    if (hasAnyPin) {
      let pinOk = !!(pin && (pinsMatch_(pin, rPin, rJson) || matchedByName.some(function (m) {
        return pinsMatch_(pin, String(rows[m.idx][2] || '').trim(), rows[m.idx][5]);
      })));
      if (!pinOk && pin) {
        try {
          pinOk = matchedByName.some(function (m) {
            const dispPin = String(sh.getRange(m.idx + 1, 3).getDisplayValue() || '').trim();
            return dispPin && dispPin === pin;
          });
        } catch (_) {}
      }
      const autoRestoreOk = !pin && tok && (rTok === tok || matchedByName.some(function (m) {
        return String(rows[m.idx][3] || '').trim() === tok;
      }));
      if (!pinOk && !autoRestoreOk) {
        return jsonOut_({ ok: false, error: 'wrong_pin' });
      }
      if (pinOk && rPin !== pin) {
        try { sh.getRange(bestRowIdx + 1, 3).setNumberFormat('@').setValue(pin); } catch (_) {}
      }
    }
    const lk = locksMap[rKey] || { lockName: false, lockPin: false, chatBlocked: false };
    const rRole = getAdminRole_(rKey, adminsMap);
    try {
      return jsonOut_({
        ok: true,
        username: rUser,
        ownerToken: rTok,
        isAdmin: !!rRole,
        adminRole: rRole,
        isUltimateAdmin: isUltimateAdminRole_(rRole),
        isOwnerAdmin: rKey === ADMIN_NAME_KEY_,
        lockName: !!lk.lockName,
        lockPin: !!lk.lockPin,
        chatBlocked: rKey !== ADMIN_NAME_KEY_ && !!lk.chatBlocked,
        versusBlocked: rKey !== ADMIN_NAME_KEY_ && !!lk.versusBlocked,
        chatEnabled: isGlobalChatEnabled_(),
        serverTime: Date.now(),
        unreadMessages: countUnreadForUser_(rKey),
        notifications: getPendingNotificationsForUser_(rKey),
        otherNotifications: getPendingOtherNotificationsForUser_(rKey),
        saveData: JSON.parse(rJson)
      });
    } catch (_) {
      return jsonOut_({ ok: false, error: 'corrupt_save' });
    }
  } else if (!nKey && matchedByTok >= 1) {
    const i = matchedByTok;
    const rKey = normalizeName_(rows[i][0]);
    const rUser = String(rows[i][1] || '').trim();
    const rTok = String(rows[i][3] || '').trim();
    const rJson = rows[i][5];
    const rowBan = isBanned_(rKey, rTok, bannedMap);
    if (rowBan.banned) {
      return jsonOut_({ ok: false, error: 'banned', reason: rowBan.reason });
    }
    const lk = locksMap[rKey] || { lockName: false, lockPin: false, chatBlocked: false };
    const rRole = getAdminRole_(rKey, adminsMap);
    try {
      return jsonOut_({
        ok: true,
        username: rUser,
        ownerToken: rTok,
        isAdmin: !!rRole,
        adminRole: rRole,
        isUltimateAdmin: isUltimateAdminRole_(rRole),
        isOwnerAdmin: rKey === ADMIN_NAME_KEY_,
        lockName: !!lk.lockName,
        lockPin: !!lk.lockPin,
        chatBlocked: rKey !== ADMIN_NAME_KEY_ && !!lk.chatBlocked,
        versusBlocked: rKey !== ADMIN_NAME_KEY_ && !!lk.versusBlocked,
        chatEnabled: isGlobalChatEnabled_(),
        serverTime: Date.now(),
        unreadMessages: countUnreadForUser_(rKey),
        notifications: getPendingNotificationsForUser_(rKey),
        otherNotifications: getPendingOtherNotificationsForUser_(rKey),
        saveData: JSON.parse(rJson)
      });
    } catch (_) {
      return jsonOut_({ ok: false, error: 'corrupt_save' });
    }
  }
  if (nKey) {
    const delMap = getDeletedAccountsMap_();
    if (delMap[nKey]) {
      return jsonOut_({ ok: false, error: 'deleted_account' });
    }
  }
  return jsonOut_({ ok: false, error: 'not_found' });
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (_) {
    return jsonOut_({ ok: false, error: 'invalid_json' });
  }
  try {
    if (body.action === 'loadProgress') {
      return handleLoadProgress_(body);
    }
  } catch (lpErr) {
    return jsonOut_({ ok: false, error: 'server_error', message: String(lpErr && lpErr.message || lpErr) });
  }

  // =========================================================================
  // FAST LOCK-FREE CHAT READ PATH & LOW-LOCK SEND PATH (v2.14)
  // =========================================================================
  try {
    if (body.action === 'getLeaderboardStats') {
      return jsonOut_({
        ok: true,
        serverTime: Date.now(),
        players: getCachedLeaderboardStats_()
      });
    }
    if (body.action === 'searchPlayers') {
      const q = String(body.query || '').trim().toLowerCase();
      const playersMap = getCachedPublicPlayersMap_();
      let list = Object.keys(playersMap).map(function (k) { return playersMap[k]; });
      if (q) {
        list = list.filter(function (p) {
          return String(p.username || '').toLowerCase().indexOf(q) >= 0 ||
                 String(p.nameKey || '').toLowerCase().indexOf(q) >= 0;
        });
      }
      list.sort(function (a, b) {
        if (a.isOnline !== b.isOnline) return a.isOnline ? -1 : 1;
        if (a.isOwnerAdmin !== b.isOwnerAdmin) return a.isOwnerAdmin ? -1 : 1;
        if ((b.aura || 0) !== (a.aura || 0)) return (b.aura || 0) - (a.aura || 0);
        return String(a.username || '').localeCompare(String(b.username || ''));
      });
      return jsonOut_({
        ok: true,
        serverTime: Date.now(),
        players: list
      });
    }

    if (body.action === 'listConversations') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);

      const playersMap = getCachedPublicPlayersMap_();
      const groupsMap = getGroupsMap_();
      const bannedMapC = getBannedMap_();
      const deletedMapC = getDeletedAccountsMap_();
      const rows = getMessagesRows_();
      const convoMap = {};
      let totalUnread = 0;

      // Seed every group chat this user belongs to (or ALL group chats for Ultimate/Owner Admin moderation panel)
      const includeAllGroups = !!(idCheck.isUltimateAdmin && body.includeAllGroups);
      Object.keys(groupsMap).forEach(function (gid) {
        const g = groupsMap[gid];
        if (!g) return;
        const cleanMembers = g.members.filter(function (mk) { return !bannedMapC.byName[mk] && !deletedMapC[mk]; });
        const cleanBanned = g.bannedMembers.filter(function (mk) { return !bannedMapC.byName[mk] && !deletedMapC[mk]; });
        if (!includeAllGroups && (cleanBanned.indexOf(selfKey) >= 0 || cleanMembers.indexOf(selfKey) < 0)) return;
        const memberNames = cleanMembers.map(function (mk) {
          return (playersMap[mk] && playersMap[mk].username) || mk;
        });
        const bannedMemberNames = cleanBanned.map(function (mk) {
          return (playersMap[mk] && playersMap[mk].username) || mk;
        });
        convoMap[gid] = {
          convoKey: gid,
          peerKey: gid,
          peerUser: g.name,
          isGroup: true,
          groupId: gid,
          groupCreatorKey: g.creatorKey,
          groupMembers: cleanMembers,
          groupMemberNames: memberNames,
          groupBannedMembers: cleanBanned,
          groupBannedMemberNames: bannedMemberNames,
          groupImage: g.imageDataUrl || '',
          groupImageLocked: !!g.imageLocked,
          peerOnline: cleanMembers.some(function (mk) { return mk !== selfKey && playersMap[mk] && playersMap[mk].isOnline; }),
          peerLastSeenAt: 0,
          peerShop: null,
          peerIsAdmin: false,
          peerIsOwnerAdmin: false,
          peerAura: 0,
          peerLevel: 1,
          peerFloor: 1,
          peerLevelsMade: 0,
          lastText: '',
          lastFromKey: '',
          lastFromUser: '',
          lastAt: g.updatedAt || g.createdAt || 0,
          unreadCount: 0
        };
      });

      for (let i = 1; i < rows.length; i++) {
        const fk = normalizeName_(rows[i][2]);
        const fu = String(rows[i][3] || fk).trim();
        const tk = normalizeName_(rows[i][4]);
        const tu = String(rows[i][5] || tk).trim();
        const text = String(rows[i][6] || '');
        const createdAt = Number(rows[i][7]) || 0;
        const readAt = Number(rows[i][8]) || 0;

        if (tk.indexOf('grp_') === 0) {
          if (fk && (bannedMapC.byName[fk] || deletedMapC[fk])) continue;
          const entryG = convoMap[tk];
          if (!entryG) continue;
          if (createdAt >= entryG.lastAt) {
            entryG.lastAt = createdAt;
            entryG.lastText = text;
            entryG.lastFromKey = fk;
            entryG.lastFromUser = fu;
          }
          continue;
        }

        if (fk !== selfKey && tk !== selfKey) continue;

        const peerKey = fk === selfKey ? tk : fk;
        const peerFallback = fk === selfKey ? tu : fu;
        if (!peerKey || peerKey === selfKey) continue;
        if (bannedMapC.byName[peerKey] || deletedMapC[peerKey]) continue;

        if (!convoMap[peerKey]) {
          const p = playersMap[peerKey];
          convoMap[peerKey] = {
            convoKey: makeConvoKey_(selfKey, peerKey),
            peerKey: peerKey,
            peerUser: (p && p.username) || peerFallback || peerKey,
            isGroup: false,
            peerOnline: !!(p && p.isOnline),
            peerLastSeenAt: (p && p.lastSeenAt) || 0,
            peerShop: (p && p.shop) || null,
            peerIsAdmin: !!(p && p.isAdmin),
            peerAdminRole: (p && p.adminRole) || '',
            peerIsOwnerAdmin: !!(p && p.isOwnerAdmin),
            peerAura: (p && p.aura) || 0,
            peerLevel: (p && p.currentLevel) || 1,
            peerFloor: (p && p.currentFloor) || 1,
            peerLevelsMade: (p && p.levelsMadeCount) || 0,
            lastText: '',
            lastFromKey: '',
            lastAt: 0,
            unreadCount: 0
          };
        }
        const entry = convoMap[peerKey];
        if (createdAt >= entry.lastAt) {
          entry.lastAt = createdAt;
          entry.lastText = text;
          entry.lastFromKey = fk;
        }
        if (tk === selfKey && !(readAt > 0)) {
          entry.unreadCount++;
          totalUnread++;
        }
      }

      const convos = Object.keys(convoMap).map(function (k) { return convoMap[k]; });
      convos.sort(function (a, b) { return (b.lastAt || 0) - (a.lastAt || 0); });
      return jsonOut_({
        ok: true,
        serverTime: Date.now(),
        chatEnabled: isGlobalChatEnabled_(),
        totalUnread: totalUnread,
        conversations: convos
      });
    }

    if (body.action === 'getChatMessages') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const peerKey = normalizeName_(body.peerKey || body.peerUsername);
      if (!peerKey || peerKey === selfKey) return jsonOut_({ ok: false, error: 'invalid_peer' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);

      const isGroup = peerKey.indexOf('grp_') === 0;
      let groupObj = null;
      if (isGroup) {
        const gMap = getGroupsMap_();
        const g = gMap[peerKey];
        if (!g) return jsonOut_({ ok: false, error: 'group_not_found' });
        if (!idCheck.isUltimateAdmin) {
          if (g.bannedMembers.indexOf(selfKey) >= 0) return jsonOut_({ ok: false, error: 'group_banned' });
          if (g.members.indexOf(selfKey) < 0) return jsonOut_({ ok: false, error: 'forbidden' });
        }
        const pMapG = getCachedPublicPlayersMap_();
        groupObj = {
          groupId: g.groupId,
          name: g.name,
          creatorKey: g.creatorKey,
          members: g.members,
          memberNames: g.members.map(function (mk) { return (pMapG[mk] && pMapG[mk].username) || mk; }),
          bannedMembers: g.bannedMembers,
          bannedMemberNames: g.bannedMembers.map(function (mk) { return (pMapG[mk] && pMapG[mk].username) || mk; }),
          imageDataUrl: g.imageDataUrl || '',
          imageLocked: !!g.imageLocked
        };
      }

      const targetConvo = isGroup ? peerKey : makeConvoKey_(selfKey, peerKey);
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const msgSh = ss.getSheetByName('Messages');
      const messages = [];
      const markRead = !isGroup && !!body.markRead;
      const now = Date.now();
      let needBatchReadWrite = false;
      let readColVals = null;

      if (msgSh) {
        const rows = msgSh.getDataRange().getValues();
        if (markRead && rows.length > 1) {
          readColVals = [];
          for (let i = 1; i < rows.length; i++) readColVals.push([rows[i][8]]);
        }
        for (let i = 1; i < rows.length; i++) {
          const ck = String(rows[i][1] || '').trim().toLowerCase();
          const fk = normalizeName_(rows[i][2]);
          const tk = normalizeName_(rows[i][4]);
          if (isGroup) {
            if (ck !== targetConvo && tk !== targetConvo) continue;
          } else {
            if (ck !== targetConvo && makeConvoKey_(fk, tk) !== targetConvo) continue;
          }
          let readAt = Number(rows[i][8]) || 0;
          if (markRead && tk === selfKey && !(readAt > 0)) {
            readAt = now;
            if (readColVals) readColVals[i - 1][0] = now;
            needBatchReadWrite = true;
          }
          let mediaObj = null;
          if (rows[i][10]) {
            try {
              const parsedM = JSON.parse(String(rows[i][10]));
              if (parsedM && (
                (parsedM.type === 'image' && typeof parsedM.dataUrl === 'string') ||
                (parsedM.type === 'audio' && (typeof parsedM.dataUrl === 'string' || typeof parsedM.voiceId === 'string')) ||
                (parsedM.type === 'level' && parsedM.levelData && typeof parsedM.levelData === 'object')
              )) {
                mediaObj = parsedM;
              }
            } catch (_) {}
          }
          messages.push({
            msgId: String(rows[i][0] || ''),
            convoKey: targetConvo,
            fromKey: fk,
            fromUser: String(rows[i][3] || fk).trim(),
            toKey: tk,
            toUser: String(rows[i][5] || tk).trim(),
            text: String(rows[i][6] || ''),
            createdAt: Number(rows[i][7]) || 0,
            readAt: readAt,
            media: mediaObj
          });
        }
        if (needBatchReadWrite && readColVals && readColVals.length > 0) {
          const rLock = LockService.getScriptLock();
          try {
            if (rLock.tryLock(750)) {
              msgSh.getRange(2, 9, readColVals.length, 1).setValues(readColVals);
            }
          } catch (_) {
          } finally {
            try { rLock.releaseLock(); } catch (_) {}
          }
        }
      }
      messages.sort(function (a, b) { return (a.createdAt || 0) - (b.createdAt || 0); });

      let peer = null;
      if (!isGroup && body.includePeer) {
        const playersMap = getCachedPublicPlayersMap_();
        peer = playersMap[peerKey] || null;
      }
      const locksMap = getAccountLocksMap_();
      const selfLock = locksMap[selfKey] || { chatBlocked: false };
      const peerLock = !isGroup ? (locksMap[peerKey] || { chatBlocked: false }) : { chatBlocked: false };
      return jsonOut_({
        ok: true,
        serverTime: Date.now(),
        convoKey: targetConvo,
        chatEnabled: isGlobalChatEnabled_(),
        selfChatBlocked: selfKey !== ADMIN_NAME_KEY_ && !!selfLock.chatBlocked,
        peerChatBlocked: !isGroup && peerKey !== ADMIN_NAME_KEY_ && !!peerLock.chatBlocked,
        peer: peer,
        group: groupObj,
        totalCount: messages.length,
        messages: messages
      });
    }

    if (body.action === 'uploadVoiceChunk') {
      const selfKey = normalizeName_(body.nameKey || body.username || body.fromKey);
      if (!selfKey) return jsonOut_({ ok: false, error: 'no_username' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);
      const voiceId = String(body.voiceId || '').trim();
      const chunkIndex = Math.max(0, Math.floor(Number(body.chunkIndex) || 0));
      const totalChunks = Math.max(1, Math.min(250, Math.floor(Number(body.totalChunks) || 1)));
      const chunkData = String(body.data || '');
      if (!voiceId || voiceId.indexOf('v_') !== 0 || !chunkData || chunkData.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'invalid_chunk' });
      }
      const vSh = getVoiceChunksSheet_();
      vSh.appendRow([voiceId, chunkIndex, totalChunks, chunkData, Date.now()]);
      return jsonOut_({ ok: true, voiceId: voiceId, chunkIndex: chunkIndex });
    }

    if (body.action === 'getVoiceAudio') {
      const voiceId = String(body.voiceId || '').trim();
      if (!voiceId || voiceId.indexOf('v_') !== 0) return jsonOut_({ ok: false, error: 'invalid_voice_id' });
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const vSh = ss.getSheetByName('VoiceChunks');
      if (!vSh) return jsonOut_({ ok: false, error: 'not_found' });
      const vRows = vSh.getDataRange().getValues();
      const parts = {};
      let expected = 0;
      for (let i = 1; i < vRows.length; i++) {
        if (String(vRows[i][0] || '').trim() === voiceId) {
          const ci = Number(vRows[i][1]) || 0;
          expected = Math.max(expected, Number(vRows[i][2]) || 0);
          parts[ci] = String(vRows[i][3] || '');
        }
      }
      const keys = Object.keys(parts).map(Number).sort(function (a, b) { return a - b; });
      if (keys.length === 0) return jsonOut_({ ok: false, error: 'not_found' });
      const fullDataUrl = keys.map(function (k) { return parts[k]; }).join('');
      return jsonOut_({ ok: true, voiceId: voiceId, chunks: keys.length, expected: expected, dataUrl: fullDataUrl });
    }

    if (body.action === 'sendMessage') {
      const fromKey = normalizeName_(body.fromKey || body.fromUser);
      const fromUser = String(body.fromUser || fromKey).trim().replace(/\s+/g, ' ');
      const toKey = normalizeName_(body.toKey || body.toUser);
      const toUser = String(body.toUser || toKey).trim().replace(/\s+/g, ' ');
      let text = String(body.text || '').trim().slice(0, 500);

      let mediaObj = null;
      let mediaJson = '';
      if (body.media && typeof body.media === 'object') {
        const mType = String(body.media.type || '').trim();
        const mUrl = String(body.media.dataUrl || '').trim();
        if (mType === 'image' && mUrl.indexOf('data:image/') === 0) {
          mediaObj = { type: 'image', dataUrl: mUrl };
        } else if (mType === 'audio' && mUrl.indexOf('data:audio/') === 0) {
          mediaObj = { type: 'audio', dataUrl: mUrl, durationSec: Math.max(0, Math.min(36000, Number(body.media.durationSec) || 0)) };
        } else if (mType === 'audio' && typeof body.media.voiceId === 'string' && body.media.voiceId.indexOf('v_') === 0) {
          mediaObj = {
            type: 'audio',
            voiceId: String(body.media.voiceId).trim(),
            totalChunks: Math.max(1, Math.floor(Number(body.media.totalChunks) || 1)),
            durationSec: Math.max(0, Math.min(36000, Number(body.media.durationSec) || 0))
          };
        } else if (mType === 'level' && body.media.levelData && typeof body.media.levelData === 'object' && Array.isArray(body.media.levelData.grid)) {
          const lvMode = String(body.media.mode || 'share').trim();
          mediaObj = {
            type: 'level',
            mode: (lvMode === 'verify' || lvMode === 'verified') ? lvMode : 'share',
            levelData: body.media.levelData,
            verifySig: String(body.media.verifySig || '').trim(),
            verifiedBy: String(body.media.verifiedBy || '').trim()
          };
        } else if (mType === 'collab' && body.media.collabId) {
          mediaObj = {
            type: 'collab',
            collabId: String(body.media.collabId || '').trim(),
            title: String(body.media.title || 'Collab Level').trim().slice(0, 80),
            ownerUser: String(body.media.ownerUser || fromUser).trim().slice(0, 40),
            summary: String(body.media.summary || '').trim().slice(0, 140)
          };
        } else {
          return jsonOut_({ ok: false, error: 'invalid_media' });
        }
        mediaJson = JSON.stringify(mediaObj);
        if (mediaJson.length > MAX_CELL_CHARS_) {
          return jsonOut_({ ok: false, error: 'media_too_large' });
        }
      }

      if (!fromKey) return jsonOut_({ ok: false, error: 'no_username' });
      if (!toKey || toKey === fromKey) return jsonOut_({ ok: false, error: 'invalid_peer' });
      if (!text && !mediaObj) return jsonOut_({ ok: false, error: 'empty_message' });
      if (!text && mediaObj) {
        if (mediaObj.type === 'image') text = '📷 Photo';
        else if (mediaObj.type === 'audio') {
          const secs = Math.round(mediaObj.durationSec || 0);
          text = secs > 0 ? ('🎤 Voice message (' + formatVoiceDurationText_(secs) + ')') : '🎤 Voice message';
        } else if (mediaObj.type === 'level') {
          const lvTitle = String((mediaObj.levelData && mediaObj.levelData.title) || 'Custom Level').trim();
          if (mediaObj.mode === 'verify') text = '🎮 Verify my level: ' + lvTitle;
          else if (mediaObj.mode === 'verified') text = '✅ Verified level: ' + lvTitle;
          else text = '🗺️ Level: ' + lvTitle;
        } else if (mediaObj.type === 'collab') {
          text = '🤝 Collab invite: ' + String(mediaObj.title || 'Collab Level');
        }
      }

      const idCheck = verifyChatSender_(fromKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);

      if (!idCheck.isAdmin) {
        if (!isGlobalChatEnabled_()) {
          return jsonOut_({ ok: false, error: 'chat_disabled' });
        }
        const ban = isBanned_(fromKey, body.ownerToken);
        if (ban.banned) return jsonOut_({ ok: false, error: 'banned', reason: ban.reason });
        const lkMap = getAccountLocksMap_();
        if (lkMap[fromKey] && lkMap[fromKey].chatBlocked) {
          return jsonOut_({ ok: false, error: 'chat_blocked' });
        }
      }

      const isGroupTarget = toKey.indexOf('grp_') === 0;
      let resolvedToUser = toUser;
      let grpSend = null;
      if (isGroupTarget) {
        const gMapSend = getGroupsMap_();
        grpSend = gMapSend[toKey];
        if (!grpSend) return jsonOut_({ ok: false, error: 'group_not_found' });
        if (!idCheck.isUltimateAdmin) {
          if (grpSend.bannedMembers.indexOf(fromKey) >= 0) {
            return jsonOut_({ ok: false, error: 'group_banned' });
          }
          if (grpSend.members.indexOf(fromKey) < 0) {
            return jsonOut_({ ok: false, error: 'forbidden' });
          }
        }
        resolvedToUser = grpSend.name;
      }

      const msgId = 'm_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 7);
      const convoKey = isGroupTarget ? toKey : makeConvoKey_(fromKey, toKey);
      const createdAt = Date.now();
      // Lock-free atomic appendRow with automatic transient retry (never returns 'busy')
      let appendErr = null;
      for (let attempt = 0; attempt < 3; attempt++) {
        try {
          const msgSh = getMessagesSheet_();
          if (mediaJson && msgSh.getLastColumn() < 11) {
            msgSh.getRange(1, 11).setValue('mediaJson');
          }
          msgSh.appendRow([msgId, convoKey, fromKey, fromUser, toKey, resolvedToUser, text, createdAt, 0, isGroupTarget ? '[]' : 0, mediaJson]);
          appendErr = null;
          break;
        } catch (eApp) {
          appendErr = eApp;
          Utilities.sleep(150 * (attempt + 1));
        }
      }
      if (appendErr) {
        return jsonOut_({ ok: false, error: 'server_error', message: String(appendErr && appendErr.message || appendErr) });
      }

      // Notify every Ultimate Admin whenever anyone texts anybody else (DM or Group Chat) for chat safety monitoring!
      try {
        const adminsMapM = getAdminsMap_();
        const monitorTitle = isGroupTarget
          ? (fromUser + ' texted group "' + resolvedToUser + '"')
          : (fromUser + ' texted ' + resolvedToUser);
        const monitorMeta = {
          msgId: msgId,
          fromKey: fromKey,
          fromUser: fromUser,
          toKey: toKey,
          toUser: resolvedToUser,
          isGroup: isGroupTarget,
          groupId: isGroupTarget ? toKey : ''
        };
        Object.keys(adminsMapM).forEach(function (admKey) {
          const adm = adminsMapM[admKey];
          if (!adm || !isUltimateAdminRole_(adm.role)) return;
          if (admKey === fromKey) return;
          if (!isGroupTarget && admKey === toKey) return;
          if (isGroupTarget && grpSend && Array.isArray(grpSend.members) && grpSend.members.indexOf(admKey) >= 0) return;
          addOtherNotification_(admKey, 'admin_chat_monitor', monitorTitle, text, fromKey, fromUser, monitorMeta);
        });
      } catch (_) {}

      return jsonOut_({
        ok: true,
        serverTime: createdAt,
        message: {
          msgId: msgId,
          convoKey: convoKey,
          fromKey: fromKey,
          fromUser: fromUser,
          toKey: toKey,
          toUser: resolvedToUser,
          text: text,
          createdAt: createdAt,
          readAt: 0,
          media: mediaObj
        }
      });
    }

    if (body.action === 'heartbeat') {
      const nKey = normalizeName_(body.nameKey || body.username);
      const uname = String(body.username || '').trim();
      const tok = String(body.ownerToken || '').trim();
      const adminsMap = getAdminsMap_();
      const locksMap = getAccountLocksMap_();
      const hbBannedMap = getBannedMap_();

      let resolvedKey = nKey;
      let resolvedUser = uname;
      if (tok && nKey) {
        const savesRows = getSavesMetaRows_();
        let foundByKey = false;
        let foundByTok = null;
        for (let i = 0; i < savesRows.length; i++) {
          const rKey = normalizeName_(savesRows[i][0]);
          const rTok = String(savesRows[i][3] || '').trim();
          if (rKey === nKey) foundByKey = true;
          if (rTok === tok && rKey) foundByTok = { key: rKey, user: String(savesRows[i][1] || rKey).trim() };
        }
        if (!foundByKey && foundByTok) {
          resolvedKey = foundByTok.key;
          resolvedUser = foundByTok.user;
        }
      }

      if (resolvedKey) {
        try { touchPresence_(resolvedKey, resolvedUser || resolvedKey, tok); } catch (_) {}
      }
      const ban = isBanned_(resolvedKey, tok, hbBannedMap);
      const lk = (resolvedKey && locksMap[resolvedKey]) || { lockName: false, lockPin: false, chatBlocked: false };
      const clientAdminSyncAt = Number(body.lastAdminSyncAt) || 0;
      const pendingSync = resolvedKey ? readAdminSyncMeta_(resolvedKey) : null;
      const adminSync = (pendingSync && Number(pendingSync.at) > clientAdminSyncAt) ? pendingSync : null;
      const hbRole = !ban.banned ? getAdminRole_(resolvedKey, adminsMap) : '';
      const onlineFriends = [];
      if (Array.isArray(body.friendKeys) && body.friendKeys.length > 0) {
        const presMap = getPresenceMap_();
        const nowHb = Date.now();
        const ONLINE_WINDOW_MS = 90000;
        const seenFk = {};
        body.friendKeys.slice(0, 60).forEach(function (rawFk) {
          const fk = normalizeName_(rawFk);
          if (!fk || fk === resolvedKey || seenFk[fk]) return;
          seenFk[fk] = true;
          const pr = presMap[fk];
          const ls = Number(pr && pr.lastSeenAt) || 0;
          if (ls > 0 && (nowHb - ls) <= ONLINE_WINDOW_MS) {
            onlineFriends.push({
              nameKey: fk,
              username: (pr && pr.username) || fk,
              lastSeenAt: ls
            });
          }
        });
      }
      return jsonOut_({
        ok: true,
        serverTime: Date.now(),
        username: resolvedUser,
        nameKey: resolvedKey,
        isAdmin: !!hbRole,
        adminRole: hbRole,
        isUltimateAdmin: isUltimateAdminRole_(hbRole),
        banned: !!ban.banned,
        banReason: ban.reason || '',
        lockName: resolvedKey !== ADMIN_NAME_KEY_ && !!lk.lockName,
        lockPin: resolvedKey !== ADMIN_NAME_KEY_ && !!lk.lockPin,
        chatBlocked: resolvedKey !== ADMIN_NAME_KEY_ && !!lk.chatBlocked,
        versusBlocked: resolvedKey !== ADMIN_NAME_KEY_ && !!lk.versusBlocked,
        chatEnabled: isGlobalChatEnabled_(),
        adminSync: adminSync,
        onlineFriends: onlineFriends,
        friendActivities: (resolvedKey && Array.isArray(body.friendKeys) && body.friendKeys.length > 0) ? getPendingFriendActivityForUser_(resolvedKey, body.friendKeys) : [],
        unreadMessages: resolvedKey ? countUnreadForUser_(resolvedKey) : 0,
        notifications: resolvedKey ? getPendingNotificationsForUser_(resolvedKey) : [],
        otherNotifications: resolvedKey ? getPendingOtherNotificationsForUser_(resolvedKey) : []
      });
    }

    // --- LIVE COLLAB & OTHER NOTIFICATIONS API (Fast-path) ---
    if (body.action === 'dismissOtherNotification') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      if (!selfKey) return jsonOut_({ ok: false, error: 'no_username' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);
      const targetId = String(body.notifId || '').trim();
      if (!targetId) return jsonOut_({ ok: false, error: 'invalid_notif_id' });
      const dismissed = dismissOtherNotificationsForUser_(selfKey, targetId);
      return jsonOut_({ ok: true, dismissed: dismissed });
    }

    if (body.action === 'createOrInviteCollab') {
      const fromKey = normalizeName_(body.fromKey || body.nameKey || body.username);
      const fromUser = String(body.fromUser || body.username || fromKey).trim().replace(/\s+/g, ' ');
      if (!fromKey) return jsonOut_({ ok: false, error: 'no_username' });
      const idCheck = verifyChatSender_(fromKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);
      if (!idCheck.isAdmin) {
        const ban = isBanned_(fromKey, body.ownerToken);
        if (ban.banned) return jsonOut_({ ok: false, error: 'banned', reason: ban.reason });
      }

      const toKey = normalizeName_(body.toKey || body.toUser);
      const toUser = String(body.toUser || toKey).trim().replace(/\s+/g, ' ');
      if (!toKey || toKey === fromKey) return jsonOut_({ ok: false, error: 'invalid_peer' });

      const draftStr = typeof body.draftJson === 'string' ? body.draftJson : JSON.stringify(body.draft || {});
      if (draftStr.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'draft_too_large' });
      }
      const title = String(body.title || 'Collab Level').trim().slice(0, 60) || 'Collab Level';
      const note = String(body.note || '').trim().slice(0, 200);
      const summary = String(body.summary || '').trim().slice(0, 140);
      const nowTs = Date.now();
      const sh = getCollabsSheet_();

      let collabId = String(body.collabId || '').trim();
      let collabOut = null;
      if (collabId) {
        const found = findCollabRow_(sh, collabId);
        if (!found) return jsonOut_({ ok: false, error: 'not_found' });
        const c = found.parsed;
        if (!idCheck.isAdmin && !isCollabMember_(c, fromKey)) {
          return jsonOut_({ ok: false, error: 'forbidden' });
        }
        const members = c.members.slice();
        if (!members.some(function (m) { return m.nameKey === toKey; })) {
          members.push({ nameKey: toKey, username: toUser });
        }
        const nextVer = c.version + 1;
        const activeMap = c.activeMap || {};
        activeMap[fromKey] = { username: fromUser, at: nowTs };
        const finalDraft = (draftStr && draftStr.length > 4) ? draftStr : c.draftJson;
        const finalTitle = title || c.title;
        sh.getRange(found.rowIdx, 2, 1, 10).setValues([[
          finalTitle,
          c.ownerKey,
          c.ownerUser,
          JSON.stringify(members),
          finalDraft,
          nextVer,
          JSON.stringify(activeMap),
          fromUser + ' invited ' + toUser,
          c.createdAt || nowTs,
          nowTs
        ]]);
        collabOut = {
          collabId: collabId,
          title: finalTitle,
          ownerKey: c.ownerKey,
          ownerUser: c.ownerUser,
          members: members,
          version: nextVer,
          activeEditors: Object.keys(activeMap).map(function (k) { return { nameKey: k, username: activeMap[k].username, at: activeMap[k].at }; }),
          lastEditSummary: fromUser + ' invited ' + toUser,
          createdAt: c.createdAt || nowTs,
          updatedAt: nowTs
        };
      } else {
        collabId = 'col_' + nowTs.toString(36) + '_' + Math.random().toString(36).slice(2, 7);
        const members = [
          { nameKey: fromKey, username: fromUser },
          { nameKey: toKey, username: toUser }
        ];
        const activeMap = {};
        activeMap[fromKey] = { username: fromUser, at: nowTs };
        sh.appendRow([
          collabId,
          title,
          fromKey,
          fromUser,
          JSON.stringify(members),
          draftStr,
          1,
          JSON.stringify(activeMap),
          fromUser + ' started this collab with ' + toUser,
          nowTs,
          nowTs
        ]);
        collabOut = {
          collabId: collabId,
          title: title,
          ownerKey: fromKey,
          ownerUser: fromUser,
          members: members,
          version: 1,
          activeEditors: [{ nameKey: fromKey, username: fromUser, at: nowTs }],
          lastEditSummary: fromUser + ' started this collab with ' + toUser,
          createdAt: nowTs,
          updatedAt: nowTs
        };
      }

      // Send a Chat card to the invited player so they can click straight into the Collab from Chat too
      try {
        const msgId = 'm_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 7);
        const convoKey = makeConvoKey_(fromKey, toKey);
        const chatMedia = {
          type: 'collab',
          collabId: collabId,
          title: collabOut.title,
          ownerUser: collabOut.ownerUser,
          summary: summary
        };
        const chatText = note ? ('🤝 Collab "' + collabOut.title + '": ' + note) : ('🤝 Work on my collab level "' + collabOut.title + '" with me!');
        const msgSh = getMessagesSheet_();
        if (msgSh.getLastColumn() < 11) msgSh.getRange(1, 11).setValue('mediaJson');
        msgSh.appendRow([msgId, convoKey, fromKey, fromUser, toKey, toUser, chatText, nowTs, 0, 0, JSON.stringify(chatMedia)]);
      } catch (_) {}

      // Also push an "Other" notification for the invited player
      try {
        pushOtherNotification_(
          toKey,
          'collab_invite',
          '🤝 Collab Invite: ' + collabOut.title,
          fromUser + ' sent you "' + collabOut.title + '" to work on together!' + (note ? (' "' + note + '"') : ''),
          fromKey,
          fromUser,
          { collabId: collabId, collabTitle: collabOut.title, ownerUser: collabOut.ownerUser },
          'invite:' + collabId + ':' + toKey
        );
      } catch (_) {}

      return jsonOut_({ ok: true, serverTime: nowTs, collab: collabOut });
    }

    if (body.action === 'listMyCollabs') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      if (!selfKey) return jsonOut_({ ok: false, error: 'no_username' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sh = ss.getSheetByName('Collabs');
      const nowTs = Date.now();
      const list = [];
      if (sh && sh.getLastRow() >= 2) {
        const rows = sh.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          const c = parseCollabRow_(rows[i], nowTs);
          if (!c.collabId) continue;
          if (!isCollabMember_(c, selfKey)) continue;
          list.push({
            collabId: c.collabId,
            title: c.title,
            ownerKey: c.ownerKey,
            ownerUser: c.ownerUser,
            isOwner: c.ownerKey === selfKey,
            members: c.members,
            version: c.version,
            activeEditors: c.activeEditors,
            lastEditSummary: c.lastEditSummary,
            createdAt: c.createdAt,
            updatedAt: c.updatedAt
          });
        }
      }
      list.sort(function (a, b) { return (b.updatedAt || 0) - (a.updatedAt || 0); });
      return jsonOut_({ ok: true, serverTime: nowTs, collabs: list });
    }

    if (body.action === 'getCollab') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const selfUser = String(body.username || selfKey).trim().replace(/\s+/g, ' ');
      const collabId = String(body.collabId || '').trim();
      if (!collabId) return jsonOut_({ ok: false, error: 'invalid_collab_id' });
      let isAdm = false;
      if (body.adminUser && body.adminPin) {
        const aCheck = verifyAdmin_(body.adminUser, body.adminPin, false);
        if (aCheck.ok) isAdm = true;
      }
      if (!isAdm) {
        if (!selfKey) return jsonOut_({ ok: false, error: 'no_username' });
        const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
        if (!idCheck.ok) return jsonOut_(idCheck);
        if (idCheck.isAdmin) isAdm = true;
      }
      const sh = getCollabsSheet_();
      const found = findCollabRow_(sh, collabId);
      if (!found) return jsonOut_({ ok: false, error: 'not_found' });
      const c = found.parsed;
      const actorKey = selfKey || normalizeName_(body.adminUser);
      const actorUser = selfUser || String(body.adminUser || actorKey).trim();
      if (!isAdm && !isCollabMember_(c, actorKey)) {
        return jsonOut_({ ok: false, error: 'forbidden' });
      }
      const nowTs = Date.now();
      const activeMap = c.activeMap || {};
      const wasActiveBefore = !!(activeMap[actorKey] && (nowTs - Number(activeMap[actorKey].at || 0)) <= COLLAB_ACTIVE_WINDOW_MS_);
      const mergedActive = touchCollabActiveCache_(collabId, actorKey, actorUser, nowTs);
      Object.keys(mergedActive).forEach(function (k) { activeMap[k] = mergedActive[k]; });

      // Notify owner & other collaborators when someone starts working on the collab!
      if (!wasActiveBefore && !body.silentJoin) {
        const recipients = {};
        if (c.ownerKey && c.ownerKey !== actorKey) recipients[c.ownerKey] = true;
        (c.members || []).forEach(function (m) {
          if (m.nameKey && m.nameKey !== actorKey) recipients[m.nameKey] = true;
        });
        Object.keys(recipients).forEach(function (rk) {
          try {
            pushOtherNotification_(
              rk,
              'collab_working',
              '🤝 Working on "' + c.title + '"',
              actorUser + ' is working on your collab "' + c.title + '" right now!',
              actorKey,
              actorUser,
              { collabId: c.collabId, collabTitle: c.title },
              'work:' + c.collabId + ':' + actorKey
            );
          } catch (_) {}
        });
      }

      // Find latest eventId cursor for this collab so subsequent pollCollab only fetches new edits
      let latestEventId = '';
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const eSh = ss.getSheetByName('CollabEdits');
      if (eSh && eSh.getLastRow() >= 2) {
        const lastR = eSh.getLastRow();
        const scanN = Math.min(100, lastR - 1);
        const eRows = eSh.getRange(lastR - scanN + 1, 1, scanN, 9).getValues();
        for (let i = eRows.length - 1; i >= 0; i--) {
          if (String(eRows[i][1] || '').trim() === collabId) {
            latestEventId = String(eRows[i][0] || '').trim();
            break;
          }
        }
      }

      const activeList = Object.keys(activeMap).map(function (k) {
        return { nameKey: k, username: activeMap[k].username, at: activeMap[k].at };
      });
      return jsonOut_({
        ok: true,
        serverTime: nowTs,
        lastEventId: latestEventId,
        collab: {
          collabId: c.collabId,
          title: c.title,
          ownerKey: c.ownerKey,
          ownerUser: c.ownerUser,
          isOwner: c.ownerKey === actorKey,
          canDelete: c.ownerKey === actorKey || isAdm,
          members: c.members,
          draftJson: c.draftJson,
          version: c.version,
          activeEditors: activeList,
          lastEditSummary: c.lastEditSummary,
          createdAt: c.createdAt,
          updatedAt: c.updatedAt
        }
      });
    }

    if (body.action === 'pollCollab') {
      const selfKey = normalizeName_(body.nameKey || body.username || body.adminUser);
      const selfUser = String(body.username || body.adminUser || selfKey).trim().replace(/\s+/g, ' ');
      const collabId = String(body.collabId || '').trim();
      const sinceVer = Number(body.sinceVersion) || 0;
      const sinceEventId = String(body.sinceEventId || '').trim();
      if (!collabId || !selfKey) return jsonOut_({ ok: false, error: 'invalid_request' });

      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sh = ss.getSheetByName('Collabs');
      if (!sh) return jsonOut_({ ok: true, deleted: true });
      const found = findCollabRow_(sh, collabId);
      if (!found) return jsonOut_({ ok: true, deleted: true });
      const c = found.parsed;
      const isAdm = isAdminUserKey_(selfKey);
      if (!isAdm && !isCollabMember_(c, selfKey)) {
        return jsonOut_({ ok: false, error: 'forbidden' });
      }

      const nowTs = Date.now();
      const activeMap = c.activeMap || {};
      // Keep live collab presence in CacheService (0 Google Sheet writes per poll!)
      const mergedActive = touchCollabActiveCache_(collabId, selfKey, selfUser, nowTs);
      Object.keys(mergedActive).forEach(function (k) { activeMap[k] = mergedActive[k]; });

      const newEvents = [];
      let latestEventId = sinceEventId;
      const eSh = ss.getSheetByName('CollabEdits');
      if (eSh && eSh.getLastRow() >= 2) {
        const lastR = eSh.getLastRow();
        const scanN = Math.min(80, lastR - 1);
        const eRows = eSh.getRange(lastR - scanN + 1, 1, scanN, 9).getValues();
        let passedCursor = !sinceEventId;
        let foundCursor = false;
        if (sinceEventId) {
          for (let j = 0; j < eRows.length; j++) {
            if (String(eRows[j][0] || '').trim() === sinceEventId) {
              foundCursor = true;
              break;
            }
          }
        }
        for (let i = 0; i < eRows.length; i++) {
          const r = eRows[i];
          const eid = String(r[0] || '').trim();
          if (sinceEventId && foundCursor) {
            if (!passedCursor) {
              if (eid === sinceEventId) passedCursor = true;
              continue;
            }
          } else if (sinceEventId && !foundCursor) {
            // Cursor fell off window — only return very recent events (< 6 seconds old)
            if (nowTs - (Number(r[8]) || 0) > 6000) continue;
          }
          if (String(r[1] || '').trim() !== collabId) continue;
          const evAt = Number(r[8]) || 0;
          if (!sinceEventId && nowTs - evAt > 6000) continue;
          latestEventId = eid;
          newEvents.push({
            eventId: eid,
            actorKey: normalizeName_(r[2]),
            actorUser: String(r[3] || '').trim(),
            actionText: String(r[4] || '').trim(),
            x: Number(r[5]),
            y: Number(r[6]),
            tileType: String(r[7] || '').trim(),
            createdAt: evAt
          });
        }
      }

      const activeList = Object.keys(activeMap).map(function (k) {
        return { nameKey: k, username: activeMap[k].username, at: activeMap[k].at };
      });
      return jsonOut_({
        ok: true,
        deleted: false,
        serverTime: nowTs,
        version: c.version,
        title: c.title,
        ownerKey: c.ownerKey,
        ownerUser: c.ownerUser,
        isOwner: c.ownerKey === selfKey,
        canDelete: c.ownerKey === selfKey || isAdm,
        members: c.members,
        activeEditors: activeList,
        lastEditSummary: c.lastEditSummary,
        draftJson: (c.version > sinceVer) ? c.draftJson : null,
        lastEventId: latestEventId,
        events: newEvents
      });
    }

    if (body.action === 'pushCollabEdit') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const selfUser = String(body.username || selfKey).trim().replace(/\s+/g, ' ');
      const collabId = String(body.collabId || '').trim();
      if (!collabId || !selfKey) return jsonOut_({ ok: false, error: 'invalid_request' });

      let isAdm = false;
      if (body.adminUser && body.adminPin) {
        const aCheck = verifyAdmin_(body.adminUser, body.adminPin, false);
        if (aCheck.ok) isAdm = true;
      }
      if (!isAdm) {
        const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
        if (!idCheck.ok) return jsonOut_(idCheck);
        if (idCheck.isAdmin) isAdm = true;
      }

      const draftStr = typeof body.draftJson === 'string' ? body.draftJson : JSON.stringify(body.draft || {});
      if (!draftStr || draftStr.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'draft_too_large' });
      }

      const sh = getCollabsSheet_();
      const found = findCollabRow_(sh, collabId);
      if (!found) return jsonOut_({ ok: false, error: 'not_found' });
      const c = found.parsed;
      if (!isAdm && !isCollabMember_(c, selfKey)) {
        return jsonOut_({ ok: false, error: 'forbidden' });
      }

      const nowTs = Date.now();
      const nextVer = c.version + 1;
      const nextTitle = String(body.title || c.title || 'Collab Level').trim().slice(0, 60) || c.title;
      const activeMap = c.activeMap || {};
      activeMap[selfKey] = { username: selfUser, at: nowTs };

      const rawEvents = Array.isArray(body.events) ? body.events.slice(-25) : [];
      const eSh = getCollabEditsSheet_();
      let lastEventId = '';
      let lastActionDesc = 'edited the level';
      const rowsToAppend = [];
      rawEvents.forEach(function (ev, idx) {
        if (!ev || typeof ev !== 'object') return;
        const eid = 'ce_' + nowTs.toString(36) + '_' + idx + '_' + Math.random().toString(36).slice(2, 5);
        const actText = String(ev.actionText || 'edited a tile').trim().slice(0, 80);
        const ex = isFinite(Number(ev.x)) ? Math.round(Number(ev.x)) : 0;
        const ey = isFinite(Number(ev.y)) ? Math.round(Number(ev.y)) : 0;
        const tType = String(ev.tileType || '').trim().slice(0, 30);
        rowsToAppend.push([eid, collabId, selfKey, selfUser, actText, ex, ey, tType, nowTs]);
        lastEventId = eid;
        lastActionDesc = actText;
      });
      if (rowsToAppend.length > 0) {
        const startRow = eSh.getLastRow() + 1;
        eSh.getRange(startRow, 1, rowsToAppend.length, 9).setValues(rowsToAppend);
        try {
          const totalE = eSh.getLastRow();
          if (totalE > 500) {
            eSh.deleteRows(2, totalE - 300);
          }
        } catch (_) {}
      }

      const summaryLine = selfUser + ' ' + lastActionDesc;
      sh.getRange(found.rowIdx, 2, 1, 10).setValues([[
        nextTitle,
        c.ownerKey,
        c.ownerUser,
        JSON.stringify(c.members),
        draftStr,
        nextVer,
        JSON.stringify(activeMap),
        summaryLine,
        c.createdAt || nowTs,
        nowTs
      ]]);

      // Notify owner & collaborators of what was added (coalesced into 1 tidy notification per actor+collab!)
      const recipients = {};
      if (c.ownerKey && c.ownerKey !== selfKey) recipients[c.ownerKey] = true;
      (c.members || []).forEach(function (m) {
        if (m.nameKey && m.nameKey !== selfKey) recipients[m.nameKey] = true;
      });
      Object.keys(recipients).forEach(function (rk) {
        try {
          pushOtherNotification_(
            rk,
            'collab_edit',
            '🤝 Collab Update: ' + nextTitle,
            selfUser + ' is working on "' + nextTitle + '" — ' + lastActionDesc + '!',
            selfKey,
            selfUser,
            { collabId: collabId, collabTitle: nextTitle, lastAction: lastActionDesc },
            'edit:' + collabId + ':' + selfKey
          );
        } catch (_) {}
      });

      const activeList = Object.keys(activeMap).map(function (k) {
        return { nameKey: k, username: activeMap[k].username, at: activeMap[k].at };
      });
      return jsonOut_({
        ok: true,
        serverTime: nowTs,
        version: nextVer,
        lastEventId: lastEventId,
        activeEditors: activeList,
        lastEditSummary: summaryLine
      });
    }

    if (body.action === 'deleteCollab') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const collabId = String(body.collabId || '').trim();
      if (!collabId) return jsonOut_({ ok: false, error: 'invalid_collab_id' });
      let isAdm = false;
      if (body.adminUser && body.adminPin) {
        const aCheck = verifyAdmin_(body.adminUser, body.adminPin, false);
        if (aCheck.ok) isAdm = true;
      }
      if (!isAdm) {
        if (!selfKey) return jsonOut_({ ok: false, error: 'no_username' });
        const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
        if (!idCheck.ok) return jsonOut_(idCheck);
        if (idCheck.isAdmin) isAdm = true;
      }
      const sh = getCollabsSheet_();
      const found = findCollabRow_(sh, collabId);
      if (!found) return jsonOut_({ ok: false, error: 'not_found' });
      const c = found.parsed;
      if (!isAdm && c.ownerKey !== selfKey) {
        return jsonOut_({ ok: false, error: 'owner_only' });
      }
      sh.deleteRow(found.rowIdx);
      try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const eSh = ss.getSheetByName('CollabEdits');
        if (eSh && eSh.getLastRow() >= 2) {
          const eRows = eSh.getDataRange().getValues();
          for (let i = eRows.length - 1; i >= 1; i--) {
            if (String(eRows[i][1] || '').trim() === collabId) {
              eSh.deleteRow(i + 1);
            }
          }
        }
      } catch (_) {}
      return jsonOut_({ ok: true, deleted: true, collabId: collabId });
    }

    // ==================== VERSUS & MULTIPLAYER MODE (1v1 + 2–10 PLAYERS) ====================
    if (body.action === 'versusLobby') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const nowTs = Date.now();
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sh = ss.getSheetByName('VersusMatches');
      const waiting = [];
      const rooms = [];
      const activeRooms = [];
      const recent = [];
      let myMatch = null;
      let wins = 0;
      let losses = 0;
      let auraEarned = 0;
      const callerIsUlt = isUltimateAdminRole_(getAdminRole_(selfKey));
      const versusBlocked = isUserVersusBlocked_(selfKey);

      if (sh && sh.getLastRow() >= 2) {
        const rows = sh.getDataRange().getValues();
        for (let i = rows.length - 1; i >= 1; i--) {
          const m = parseVersusRow_(rows[i]);
          if (!m.matchId) continue;
          const inMatch = !!(selfKey && isVersusParticipant_(m, selfKey));
          if (m.status === 'waiting') {
            if ((nowTs - (m.updatedAt || m.createdAt)) > VERSUS_WAIT_TTL_MS_) continue;
            if (m.mode === 'multiplayer') {
              rooms.push({
                matchId: m.matchId,
                mode: 'multiplayer',
                roomName: m.roomName || (m.p1User + "'s Room"),
                maxPlayers: m.maxPlayers,
                levelKey: m.levelKey,
                levelType: m.levelType,
                levelTitle: m.levelTitle,
                difficulty: m.difficulty,
                p1Key: m.p1Key,
                p1User: m.p1User,
                players: m.players,
                createdAt: m.createdAt,
                isHost: !!(selfKey && m.p1Key === selfKey),
                isJoined: inMatch
              });
            } else {
              waiting.push({
                matchId: m.matchId,
                mode: '1v1',
                levelKey: m.levelKey,
                levelType: m.levelType,
                levelTitle: m.levelTitle,
                difficulty: m.difficulty,
                p1Key: m.p1Key,
                p1User: m.p1User,
                createdAt: m.createdAt,
                isMine: !!(selfKey && m.p1Key === selfKey)
              });
            }
            if (inMatch && !myMatch) myMatch = m;
          } else if (m.status === 'active') {
            if ((nowTs - (m.startedAt || m.updatedAt || m.createdAt)) > VERSUS_ACTIVE_TTL_MS_) continue;
            if (callerIsUlt) {
              activeRooms.push({
                matchId: m.matchId,
                mode: m.mode,
                roomName: m.roomName || (m.mode === 'multiplayer' ? (m.p1User + "'s Room") : (m.p1User + ' vs ' + m.p2User)),
                maxPlayers: m.maxPlayers,
                levelTitle: m.levelTitle,
                difficulty: m.difficulty,
                p1Key: m.p1Key,
                p1User: m.p1User,
                players: m.players,
                startedAt: m.startedAt
              });
            }
            const myEntry = inMatch ? m.players.find(function (p) { return p.key === selfKey; }) : null;
            if (inMatch && !(myEntry && myEntry.forfeited) && !myMatch) {
              myMatch = m;
            }
          } else if (m.status === 'finished') {
            if (recent.length < 15) recent.push(m);
            if (inMatch) {
              if (m.winnerKey === selfKey) wins++;
              else if (m.winnerKey) losses++;
              const meP = m.players.find(function (p) { return p.key === selfKey; });
              if (meP) auraEarned += (Number(meP.auraDelta) || 0);
              else auraEarned += (m.p1Key === selfKey ? (m.p1Aura || 0) : (m.p2Aura || 0));
            }
          }
        }
      }
      return jsonOut_({
        ok: true,
        waiting: waiting,
        rooms: rooms,
        activeRooms: activeRooms,
        myMatch: myMatch,
        recent: recent,
        versusBlocked: versusBlocked,
        myStats: { wins: wins, losses: losses, auraEarned: auraEarned },
        serverTime: nowTs
      });
    }

    if (body.action === 'versusQueue') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const selfUser = String(body.username || body.nameKey || '').trim();
      if (!selfKey) return jsonOut_({ ok: false, error: 'no_username' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);
      if (!idCheck.isAdmin && isBanned_(selfKey, String(body.ownerToken || '').trim()).banned) {
        return jsonOut_({ ok: false, error: 'banned' });
      }
      if (isUserVersusBlocked_(selfKey)) {
        return jsonOut_({ ok: false, error: 'versus_banned', message: 'You have been banned from Versus Mode by an Ultimate Admin.' });
      }

      const levelKey = String(body.levelKey || '').trim().slice(0, 80);
      const levelType = String(body.levelType || 'coder').trim().toLowerCase() === 'community' ? 'community' : 'coder';
      const levelTitle = String(body.levelTitle || 'Level').trim().slice(0, 80);
      const difficulty = String(body.difficulty || 'Medium').trim().slice(0, 30);
      const targetMatchId = String(body.targetMatchId || '').trim();
      if (!levelKey && !targetMatchId) return jsonOut_({ ok: false, error: 'missing_level' });
      if (levelKey && isForbiddenVersusLevel_(levelKey, levelTitle)) {
        return jsonOut_({ ok: false, error: 'level_not_allowed' });
      }

      const lock = LockService.getScriptLock();
      lock.waitLock(6000);
      try {
        const sh = getVersusMatchesSheet_();
        const nowTs = Date.now();
        const rows = sh.getLastRow() >= 2 ? sh.getDataRange().getValues() : [];

        let joinRowIdx = -1;
        let joinMatch = null;
        const myOldWaitingRows = [];

        for (let i = 1; i < rows.length; i++) {
          const m = parseVersusRow_(rows[i]);
          if (!m.matchId || m.status !== 'waiting') continue;
          if (m.mode === 'multiplayer') continue;
          const fresh = (nowTs - (m.updatedAt || m.createdAt)) <= VERSUS_WAIT_TTL_MS_;
          if (m.p1Key === selfKey) {
            myOldWaitingRows.push({ rowIdx: i + 1, match: m });
            continue;
          }
          if (!fresh) continue;
          if (targetMatchId && m.matchId === targetMatchId) {
            joinRowIdx = i + 1;
            joinMatch = m;
            break;
          }
          if (!targetMatchId && levelKey && m.levelKey === levelKey && joinRowIdx < 0) {
            joinRowIdx = i + 1;
            joinMatch = m;
          }
        }

        // Cancel any previous waiting 1v1 entries by this player
        for (let k = 0; k < myOldWaitingRows.length; k++) {
          const old = myOldWaitingRows[k];
          old.match.status = 'cancelled';
          old.match.updatedAt = nowTs;
          sh.getRange(old.rowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(old.match)]);
          cacheVersusMatch_(old.match);
        }

        if (joinRowIdx >= 2 && joinMatch) {
          // MATCH FOUND! Pair them atomically with a synced 3.5s countdown
          joinMatch.status = 'active';
          joinMatch.p2Key = selfKey;
          joinMatch.p2User = selfUser || selfKey;
          joinMatch.startedAt = nowTs + 3500;
          joinMatch.updatedAt = nowTs;
          joinMatch.players = [
            { key: joinMatch.p1Key, user: joinMatch.p1User, joinedAt: joinMatch.createdAt, finishMs: 0, rank: 0, auraDelta: 0, auraApplied: false, forfeited: false },
            { key: selfKey, user: selfUser || selfKey, joinedAt: nowTs, finishMs: 0, rank: 0, auraDelta: 0, auraApplied: false, forfeited: false }
          ];
          sh.getRange(joinRowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(joinMatch)]);
          cacheVersusMatch_(joinMatch);
          touchVersusLive_(joinMatch.matchId, 'p1', 'coding', 0, nowTs);
          touchVersusLive_(joinMatch.matchId, 'p2', 'coding', 0, nowTs);
          touchVersusLive_(joinMatch.matchId, joinMatch.p1Key, 'coding', 0, nowTs);
          touchVersusLive_(joinMatch.matchId, selfKey, 'coding', 0, nowTs);
          return jsonOut_({ ok: true, matched: true, match: joinMatch, serverTime: nowTs });
        }

        if (targetMatchId && !levelKey) {
          return jsonOut_({ ok: false, error: 'match_unavailable' });
        }

        // No opponent waiting yet -> create a new waiting 1v1 match in VersusMatches
        const matchId = 'vs_' + nowTs.toString(36) + '_' + Math.random().toString(36).slice(2, 6);
        const newMatch = {
          matchId: matchId,
          mode: '1v1',
          maxPlayers: 2,
          roomName: '',
          levelKey: levelKey,
          levelType: levelType,
          levelTitle: levelTitle,
          difficulty: difficulty,
          status: 'waiting',
          p1Key: selfKey,
          p1User: selfUser || selfKey,
          p2Key: '',
          p2User: '',
          createdAt: nowTs,
          startedAt: 0,
          winnerKey: '',
          winnerUser: '',
          p1FinishMs: 0,
          p2FinishMs: 0,
          p1Aura: 0,
          p2Aura: 0,
          updatedAt: nowTs,
          players: [{ key: selfKey, user: selfUser || selfKey, joinedAt: nowTs, finishMs: 0, rank: 0, auraDelta: 0, auraApplied: false, forfeited: false }]
        };
        sh.appendRow(serializeVersusRow_(newMatch));
        cacheVersusMatch_(newMatch);

        try {
          const totalV = sh.getLastRow();
          if (totalV > 400) sh.deleteRows(2, totalV - 250);
        } catch (_) {}

        let notifiedFriends = 0;
        try {
          const fKeys = collectFriendKeysForUser_(selfKey, body.friendKeys);
          fKeys.forEach(function (fk) {
            pushOtherNotification_(
              fk,
              'versus_waiting',
              (selfUser || selfKey) + ' wants to race in Versus!',
              'Level: ' + levelTitle + ' (' + difficulty + ') — Click Join Race to race them!',
              selfKey,
              selfUser || selfKey,
              {
                matchId: matchId,
                mode: '1v1',
                levelKey: levelKey,
                levelType: levelType,
                levelTitle: levelTitle,
                difficulty: difficulty
              },
              'versus_' + selfKey
            );
            notifiedFriends++;
          });
        } catch (_) {}

        return jsonOut_({
          ok: true,
          matched: false,
          match: newMatch,
          notifiedFriends: notifiedFriends,
          serverTime: nowTs
        });
      } finally {
        try { lock.releaseLock(); } catch (_) {}
      }
    }

    if (body.action === 'versusCreateRoom') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const selfUser = String(body.username || body.nameKey || '').trim();
      if (!selfKey) return jsonOut_({ ok: false, error: 'no_username' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);
      if (!idCheck.isAdmin && isBanned_(selfKey, String(body.ownerToken || '').trim()).banned) {
        return jsonOut_({ ok: false, error: 'banned' });
      }
      if (isUserVersusBlocked_(selfKey)) {
        return jsonOut_({ ok: false, error: 'versus_banned', message: 'You have been banned from Versus Mode by an Ultimate Admin.' });
      }

      const levelKey = String(body.levelKey || '').trim().slice(0, 80);
      const levelType = String(body.levelType || 'coder').trim().toLowerCase() === 'community' ? 'community' : 'coder';
      const levelTitle = String(body.levelTitle || 'Level').trim().slice(0, 80);
      const difficulty = String(body.difficulty || 'Medium').trim().slice(0, 30);
      const maxPlayers = Math.max(2, Math.min(10, Math.round(Number(body.maxPlayers) || 10)));
      const roomName = String(body.roomName || '').trim().slice(0, 50) || ((selfUser || selfKey) + "'s Group Race");
      if (!levelKey) return jsonOut_({ ok: false, error: 'missing_level' });
      if (isForbiddenVersusLevel_(levelKey, levelTitle)) {
        return jsonOut_({ ok: false, error: 'level_not_allowed' });
      }

      const lock = LockService.getScriptLock();
      lock.waitLock(6000);
      try {
        const sh = getVersusMatchesSheet_();
        const nowTs = Date.now();
        const rows = sh.getLastRow() >= 2 ? sh.getDataRange().getValues() : [];

        // Remove caller from any old waiting match/room they hosted or joined
        for (let i = 1; i < rows.length; i++) {
          const old = parseVersusRow_(rows[i]);
          if (!old.matchId || old.status !== 'waiting') continue;
          if (!isVersusParticipant_(old, selfKey)) continue;
          old.players = old.players.filter(function (p) { return p.key !== selfKey; });
          if (old.players.length === 0) {
            old.status = 'cancelled';
          } else if (old.p1Key === selfKey) {
            old.p1Key = old.players[0].key;
            old.p1User = old.players[0].user;
          }
          old.updatedAt = nowTs;
          sh.getRange(i + 1, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(old)]);
          cacheVersusMatch_(old);
        }

        const matchId = 'mp_' + nowTs.toString(36) + '_' + Math.random().toString(36).slice(2, 6);
        const newRoom = {
          matchId: matchId,
          mode: 'multiplayer',
          maxPlayers: maxPlayers,
          roomName: roomName,
          levelKey: levelKey,
          levelType: levelType,
          levelTitle: levelTitle,
          difficulty: difficulty,
          status: 'waiting',
          p1Key: selfKey,
          p1User: selfUser || selfKey,
          p2Key: '',
          p2User: '',
          createdAt: nowTs,
          startedAt: 0,
          winnerKey: '',
          winnerUser: '',
          p1FinishMs: 0,
          p2FinishMs: 0,
          p1Aura: 0,
          p2Aura: 0,
          updatedAt: nowTs,
          players: [{ key: selfKey, user: selfUser || selfKey, joinedAt: nowTs, finishMs: 0, rank: 0, auraDelta: 0, auraApplied: false, forfeited: false }]
        };
        sh.appendRow(serializeVersusRow_(newRoom));
        cacheVersusMatch_(newRoom);

        let notifiedFriends = 0;
        try {
          const fKeys = collectFriendKeysForUser_(selfKey, body.friendKeys);
          fKeys.forEach(function (fk) {
            pushOtherNotification_(
              fk,
              'versus_waiting',
              '👥 ' + (selfUser || selfKey) + ' opened a Multiplayer Race (' + maxPlayers + 'P)!',
              roomName + ' · ' + levelTitle + ' (' + difficulty + ') — Click Join Room!',
              selfKey,
              selfUser || selfKey,
              {
                matchId: matchId,
                mode: 'multiplayer',
                roomName: roomName,
                maxPlayers: maxPlayers,
                levelKey: levelKey,
                levelType: levelType,
                levelTitle: levelTitle,
                difficulty: difficulty
              },
              'versus_mp_' + selfKey
            );
            notifiedFriends++;
          });
        } catch (_) {}

        return jsonOut_({ ok: true, match: newRoom, notifiedFriends: notifiedFriends, serverTime: nowTs });
      } finally {
        try { lock.releaseLock(); } catch (_) {}
      }
    }

    if (body.action === 'versusJoinRoom') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const selfUser = String(body.username || body.nameKey || '').trim();
      const matchId = String(body.matchId || body.targetMatchId || '').trim();
      if (!selfKey || !matchId) return jsonOut_({ ok: false, error: 'invalid_request' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);
      if (!idCheck.isAdmin && isBanned_(selfKey, String(body.ownerToken || '').trim()).banned) {
        return jsonOut_({ ok: false, error: 'banned' });
      }
      if (isUserVersusBlocked_(selfKey)) {
        return jsonOut_({ ok: false, error: 'versus_banned', message: 'You have been banned from Versus Mode by an Ultimate Admin.' });
      }

      const lock = LockService.getScriptLock();
      lock.waitLock(6000);
      try {
        const sh = getVersusMatchesSheet_();
        const nowTs = Date.now();
        const rows = sh.getLastRow() >= 2 ? sh.getDataRange().getValues() : [];
        let rowIdx = -1;
        let m = null;
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][0] || '').trim() === matchId) {
            rowIdx = i + 1;
            m = parseVersusRow_(rows[i]);
            break;
          }
        }
        if (!m || rowIdx < 2 || m.mode !== 'multiplayer') return jsonOut_({ ok: false, error: 'room_not_found' });
        if (m.status !== 'waiting') return jsonOut_({ ok: false, error: 'room_already_started' });
        if ((nowTs - (m.updatedAt || m.createdAt)) > VERSUS_WAIT_TTL_MS_) {
          return jsonOut_({ ok: false, error: 'room_expired' });
        }

        const alreadyIn = m.players.some(function (p) { return p.key === selfKey; });
        if (!alreadyIn) {
          if (isVersusKicked_(matchId, selfKey)) {
            return jsonOut_({ ok: false, error: 'kicked_from_room' });
          }
          if (m.players.length >= m.maxPlayers) {
            return jsonOut_({ ok: false, error: 'room_full' });
          }
          m.players.push({
            key: selfKey,
            user: selfUser || selfKey,
            joinedAt: nowTs,
            finishMs: 0,
            rank: 0,
            auraDelta: 0,
            auraApplied: false,
            forfeited: false
          });
          if (!m.p2Key && m.players.length >= 2) {
            m.p2Key = m.players[1].key;
            m.p2User = m.players[1].user;
          }
        }
        let autoStarted = false;
        if (m.players.length >= m.maxPlayers) {
          m.status = 'active';
          m.startedAt = nowTs + 3500;
          autoStarted = true;
          m.players.forEach(function (p) { touchVersusLive_(m.matchId, p.key, 'coding', 0, nowTs); });
        }
        m.updatedAt = nowTs;
        sh.getRange(rowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(m)]);
        cacheVersusMatch_(m);
        return jsonOut_({ ok: true, match: m, started: autoStarted, serverTime: nowTs });
      } finally {
        try { lock.releaseLock(); } catch (_) {}
      }
    }

    if (body.action === 'versusStartRoom') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const matchId = String(body.matchId || '').trim();
      if (!selfKey || !matchId) return jsonOut_({ ok: false, error: 'invalid_request' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);

      if (isUserVersusBlocked_(selfKey)) {
        return jsonOut_({ ok: false, error: 'versus_banned', message: 'You have been banned from Versus Mode by an Ultimate Admin.' });
      }

      const lock = LockService.getScriptLock();
      lock.waitLock(6000);
      try {
        const sh = getVersusMatchesSheet_();
        const nowTs = Date.now();
        const rows = sh.getLastRow() >= 2 ? sh.getDataRange().getValues() : [];
        let rowIdx = -1;
        let m = null;
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][0] || '').trim() === matchId) {
            rowIdx = i + 1;
            m = parseVersusRow_(rows[i]);
            break;
          }
        }
        if (!m || rowIdx < 2 || m.mode !== 'multiplayer') return jsonOut_({ ok: false, error: 'room_not_found' });
        if (m.p1Key !== selfKey) return jsonOut_({ ok: false, error: 'host_only' });
        if (m.status !== 'waiting') return jsonOut_({ ok: true, match: m, started: m.status === 'active', serverTime: nowTs });
        if (m.players.length < 2) return jsonOut_({ ok: false, error: 'need_more_players' });

        m.status = 'active';
        m.startedAt = nowTs + 3500;
        m.updatedAt = nowTs;
        sh.getRange(rowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(m)]);
        cacheVersusMatch_(m);
        m.players.forEach(function (p) { touchVersusLive_(m.matchId, p.key, 'coding', 0, nowTs); });
        return jsonOut_({ ok: true, match: m, started: true, serverTime: nowTs });
      } finally {
        try { lock.releaseLock(); } catch (_) {}
      }
    }

    if (body.action === 'versusKickPlayer') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const selfUser = String(body.username || body.nameKey || '').trim();
      const matchId = String(body.matchId || '').trim();
      const targetKey = normalizeName_(body.targetKey || body.targetUsername);
      if (!selfKey || !matchId || !targetKey) return jsonOut_({ ok: false, error: 'invalid_request' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);

      const lock = LockService.getScriptLock();
      lock.waitLock(6000);
      try {
        const sh = getVersusMatchesSheet_();
        const nowTs = Date.now();
        const rows = sh.getLastRow() >= 2 ? sh.getDataRange().getValues() : [];
        let rowIdx = -1;
        let m = null;
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][0] || '').trim() === matchId) {
            rowIdx = i + 1;
            m = parseVersusRow_(rows[i]);
            break;
          }
        }
        if (!m || rowIdx < 2 || m.mode !== 'multiplayer') return jsonOut_({ ok: false, error: 'room_not_found' });
        const callerIsUlt = isUltimateAdminRole_(getAdminRole_(selfKey));
        if (m.p1Key !== selfKey && !callerIsUlt) return jsonOut_({ ok: false, error: 'host_only' });
        if (targetKey === m.p1Key) return jsonOut_({ ok: false, error: 'cannot_kick_host' });
        if (targetKey === selfKey) return jsonOut_({ ok: false, error: 'cannot_kick_self' });

        const targetP = m.players.find(function (p) { return p && normalizeName_(p.key) === targetKey; });
        if (!targetP) return jsonOut_({ ok: false, error: 'player_not_in_room' });

        markVersusKicked_(matchId, targetKey);
        if (m.status === 'waiting') {
          m.players = m.players.filter(function (p) { return normalizeName_(p.key) !== targetKey; });
          if (m.p2Key === targetKey) {
            m.p2Key = m.players.length >= 2 ? m.players[1].key : '';
            m.p2User = m.players.length >= 2 ? m.players[1].user : '';
          }
        } else if (m.status === 'active') {
          // Remove from active racing cleanly (kicked by host — no Aura penalty!)
          targetP.forfeited = true;
          targetP.kicked = true;
          targetP.auraApplied = true;
          targetP.auraDelta = 0;
          const remaining = m.players.filter(function (p) { return !p.forfeited && (Number(p.finishMs) || 0) <= 0; });
          if (remaining.length === 0) {
            m.status = 'finished';
            if (m.winnerKey) settleVersusAuraForMatch_(m, m.winnerKey, getVersusMatchStake_(m));
          }
        }
        m.updatedAt = nowTs;
        sh.getRange(rowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(m)]);
        cacheVersusMatch_(m);

        try {
          pushOtherNotification_(
            targetKey,
            'versus_kicked',
            '👢 Kicked from Multiplayer Room',
            (selfUser || selfKey) + ' kicked you out of "' + (m.roomName || m.levelTitle) + '".',
            selfKey,
            selfUser || selfKey,
            { matchId: matchId, roomName: m.roomName || m.levelTitle },
            'vkick_' + matchId + '_' + targetKey
          );
        } catch (_) {}

        return jsonOut_({ ok: true, kickedKey: targetKey, match: m, serverTime: nowTs });
      } finally {
        try { lock.releaseLock(); } catch (_) {}
      }
    }

    if (body.action === 'adminCloseVersusRoom') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);
      const matchId = String(body.matchId || '').trim();
      if (!matchId) return jsonOut_({ ok: false, error: 'missing_match_id' });

      const lock = LockService.getScriptLock();
      lock.waitLock(6000);
      try {
        const sh = getVersusMatchesSheet_();
        const nowTs = Date.now();
        const rows = sh.getLastRow() >= 2 ? sh.getDataRange().getValues() : [];
        let rowIdx = -1;
        let m = null;
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][0] || '').trim() === matchId) {
            rowIdx = i + 1;
            m = parseVersusRow_(rows[i]);
            break;
          }
        }
        if (!m || rowIdx < 2) return jsonOut_({ ok: false, error: 'room_not_found' });
        m.status = 'cancelled';
        m.updatedAt = nowTs;
        sh.getRange(rowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(m)]);
        cacheVersusMatch_(m);

        const admName = String(body.adminUser || auth.adminKey || 'Ultimate Admin').trim();
        (m.players || []).forEach(function (p) {
          if (!p || !p.key) return;
          try {
            pushOtherNotification_(
              p.key,
              'versus_closed',
              '🛡️ Versus Room Closed by Admin',
              admName + ' closed "' + (m.roomName || m.levelTitle) + '".',
              auth.adminKey || normalizeName_(admName),
              admName,
              { matchId: matchId, roomName: m.roomName || m.levelTitle },
              'vclose_' + matchId + '_' + p.key
            );
          } catch (_) {}
        });

        return jsonOut_({ ok: true, closed: true, matchId: matchId, match: m, serverTime: nowTs });
      } finally {
        try { lock.releaseLock(); } catch (_) {}
      }
    }

    if (body.action === 'versusPoll') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const matchId = String(body.matchId || '').trim();
      if (!matchId) return jsonOut_({ ok: false, error: 'missing_match_id' });
      const nowTs = Date.now();
      let m = getCachedVersusMatch_(matchId);
      let rowIdx = -1;
      if (!m) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sh = ss.getSheetByName('VersusMatches');
        if (sh && sh.getLastRow() >= 2) {
          const rows = sh.getDataRange().getValues();
          for (let i = rows.length - 1; i >= 1; i--) {
            if (String(rows[i][0] || '').trim() === matchId) {
              rowIdx = i + 1;
              m = parseVersusRow_(rows[i]);
              cacheVersusMatch_(m);
              break;
            }
          }
        }
      }
      if (!m) return jsonOut_({ ok: false, error: 'not_found' });

      // Auto-finalize multiplayer match if winner finished > 90s ago
      if (m.mode === 'multiplayer' && m.status === 'active' && m.winnerKey && m.updatedAt > 0 && (nowTs - m.updatedAt) > VERSUS_POST_WIN_GRACE_MS_) {
        try {
          const sh = getVersusMatchesSheet_();
          if (rowIdx < 2) {
            const rows = sh.getDataRange().getValues();
            for (let i = rows.length - 1; i >= 1; i--) {
              if (String(rows[i][0] || '').trim() === matchId) { rowIdx = i + 1; break; }
            }
          }
          if (rowIdx >= 2) {
            m.status = 'finished';
            settleVersusAuraForMatch_(m, m.winnerKey, getVersusMatchStake_(m));
            m.updatedAt = nowTs;
            sh.getRange(rowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(m)]);
            cacheVersusMatch_(m);
          }
        } catch (_) {}
      }

      let live = getVersusLive_(matchId);
      let snaps = getVersusSnaps_(matchId);
      if (selfKey && m.status === 'active' && isVersusParticipant_(m, selfKey)) {
        const slot = m.p1Key === selfKey ? 'p1' : (m.p2Key === selfKey ? 'p2' : '');
        if (slot) {
          live = touchVersusLive_(matchId, slot, body.liveState || 'coding', Number(body.steps) || 0, nowTs);
        }
        live = touchVersusLive_(matchId, selfKey, body.liveState || 'coding', Number(body.steps) || 0, nowTs);
        if (body.snapshot && typeof body.snapshot === 'object') {
          snaps = putVersusSnap_(matchId, selfKey, body.snapshot, nowTs);
        }
      }
      const myPlayer = selfKey ? m.players.find(function (p) { return p.key === selfKey; }) : null;
      return jsonOut_({
        ok: true,
        match: m,
        live: live,
        snaps: snaps,
        myAuraDelta: myPlayer ? (Number(myPlayer.auraDelta) || 0) : 0,
        auraApplied: !!(myPlayer && myPlayer.auraApplied),
        serverTime: nowTs
      });
    }

    if (body.action === 'versusFinish') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const selfUser = String(body.username || body.nameKey || '').trim();
      const matchId = String(body.matchId || '').trim();
      if (!selfKey || !matchId) return jsonOut_({ ok: false, error: 'invalid_request' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);

      const lock = LockService.getScriptLock();
      lock.waitLock(6000);
      try {
        const sh = getVersusMatchesSheet_();
        const rows = sh.getLastRow() >= 2 ? sh.getDataRange().getValues() : [];
        let rowIdx = -1;
        let m = null;
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][0] || '').trim() === matchId) {
            rowIdx = i + 1;
            m = parseVersusRow_(rows[i]);
            break;
          }
        }
        if (!m || rowIdx < 2) return jsonOut_({ ok: false, error: 'not_found' });
        if (!isVersusParticipant_(m, selfKey)) return jsonOut_({ ok: false, error: 'not_participant' });

        const nowTs = Date.now();
        let meP = m.players.find(function (p) { return p.key === selfKey; });
        if (!meP) {
          meP = { key: selfKey, user: selfUser || selfKey, joinedAt: m.createdAt, finishMs: 0, rank: 0, auraDelta: 0, auraApplied: false, forfeited: false };
          m.players.push(meP);
        }

        if (meP.finishMs > 0) {
          const isWinPrev = m.winnerKey === selfKey;
          const rPrev = computeVersusAura_(m.difficulty, meP.finishMs, true);
          return jsonOut_({
            ok: true,
            match: m,
            isWinner: isWinPrev,
            rank: meP.rank || (isWinPrev ? 1 : 2),
            alreadyAwarded: true,
            auraDelta: meP.auraDelta,
            auraAwarded: meP.auraDelta,
            baseAura: rPrev.baseAura,
            speedBonusPct: isWinPrev ? rPrev.speedBonusPct : 0,
            finishMs: meP.finishMs,
            serverTime: nowTs
          });
        }

        const rawMs = Number(body.finishMs);
        const fallbackMs = m.startedAt > 0 ? Math.max(500, nowTs - m.startedAt) : 10000;
        const elapsedMs = (isFinite(rawMs) && rawMs >= 500 && rawMs <= 3600000) ? Math.round(rawMs) : fallbackMs;

        const finishedCount = m.players.filter(function (p) { return p.finishMs > 0; }).length;
        const myRank = finishedCount + 1;
        const isWinner = !m.winnerKey;

        meP.finishMs = elapsedMs;
        meP.rank = myRank;
        if (m.p1Key === selfKey) m.p1FinishMs = elapsedMs;
        else if (m.p2Key === selfKey) m.p2FinishMs = elapsedMs;

        let winReward = computeVersusAura_(m.difficulty, elapsedMs, true);
        let settledMap = {};

        if (isWinner) {
          m.winnerKey = selfKey;
          m.winnerUser = selfUser || selfKey;
          if (m.mode !== 'multiplayer') {
            m.status = 'finished';
          }
        }

        if (m.mode === 'multiplayer') {
          const stillRacing = m.players.filter(function (p) { return !p.forfeited && p.finishMs <= 0; });
          if (stillRacing.length === 0) {
            m.status = 'finished';
          }
        }

        // Always run incremental settlement so 1st gets +winAura, middle finishers get 0, and ONLY last place loses -winAura!
        const stakeToUse = isWinner ? winReward.totalAura : getVersusMatchStake_(m);
        if (m.winnerKey && stakeToUse > 0) {
          settledMap = settleVersusAuraForMatch_(m, m.winnerKey, stakeToUse);
        }

        m.updatedAt = nowTs;
        sh.getRange(rowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(m)]);
        cacheVersusMatch_(m);

        const slot = m.p1Key === selfKey ? 'p1' : (m.p2Key === selfKey ? 'p2' : '');
        if (slot) touchVersusLive_(matchId, slot, 'finished', Number(body.steps) || 0, nowTs);
        touchVersusLive_(matchId, selfKey, 'finished', Number(body.steps) || 0, nowTs);
        if (body.snapshot && typeof body.snapshot === 'object') {
          putVersusSnap_(matchId, selfKey, body.snapshot, nowTs);
        }

        const mySettled = settledMap[selfKey] || null;
        return jsonOut_({
          ok: true,
          match: m,
          isWinner: isWinner,
          rank: myRank,
          alreadyAwarded: false,
          auraDelta: meP.auraDelta,
          auraAwarded: meP.auraDelta,
          myNewAura: mySettled ? mySettled.newAura : null,
          baseAura: winReward.baseAura,
          speedBonusPct: isWinner ? winReward.speedBonusPct : 0,
          finishMs: elapsedMs,
          serverTime: nowTs
        });
      } finally {
        try { lock.releaseLock(); } catch (_) {}
      }
    }

    if (body.action === 'versusCancel') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const matchId = String(body.matchId || '').trim();
      if (!selfKey || !matchId) return jsonOut_({ ok: false, error: 'invalid_request' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);

      const lock = LockService.getScriptLock();
      lock.waitLock(6000);
      try {
        const sh = getVersusMatchesSheet_();
        const rows = sh.getLastRow() >= 2 ? sh.getDataRange().getValues() : [];
        let rowIdx = -1;
        let m = null;
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][0] || '').trim() === matchId) {
            rowIdx = i + 1;
            m = parseVersusRow_(rows[i]);
            break;
          }
        }
        if (!m || rowIdx < 2) return jsonOut_({ ok: true, cancelled: true });
        const nowTs = Date.now();

        if (m.status === 'waiting') {
          if (m.mode === 'multiplayer') {
            m.players = m.players.filter(function (p) { return p.key !== selfKey; });
            if (m.players.length === 0) {
              m.status = 'cancelled';
            } else if (m.p1Key === selfKey) {
              m.p1Key = m.players[0].key;
              m.p1User = m.players[0].user;
            }
            m.updatedAt = nowTs;
            sh.getRange(rowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(m)]);
            cacheVersusMatch_(m);
            return jsonOut_({ ok: true, cancelled: true, match: m });
          }
          if (m.p1Key === selfKey) {
            m.status = 'cancelled';
            m.updatedAt = nowTs;
            sh.getRange(rowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(m)]);
            cacheVersusMatch_(m);
            return jsonOut_({ ok: true, cancelled: true, match: m });
          }
        }

        if (m.status === 'active' && isVersusParticipant_(m, selfKey)) {
          const meP = m.players.find(function (p) { return p.key === selfKey; });
          if (meP) meP.forfeited = true;

          if (m.mode === 'multiplayer') {
            const activeRemaining = m.players.filter(function (p) { return !p.forfeited; });
            const racingRemaining = activeRemaining.filter(function (p) { return p.finishMs <= 0; });
            let settledMp = {};
            if (!m.winnerKey && activeRemaining.length === 1) {
              const lastStanding = activeRemaining[0];
              m.winnerKey = lastStanding.key;
              m.winnerUser = lastStanding.user;
              lastStanding.rank = 1;
              const winReward = computeVersusAura_(m.difficulty, 60000, true).totalAura;
              m.status = 'finished';
              settledMp = settleVersusAuraForMatch_(m, lastStanding.key, winReward);
            } else if (activeRemaining.length === 0 || (m.winnerKey && racingRemaining.length === 0)) {
              m.status = 'finished';
              if (m.winnerKey) settledMp = settleVersusAuraForMatch_(m, m.winnerKey, getVersusMatchStake_(m));
            } else if (m.winnerKey) {
              // Forfeiting after 1st already finished immediately applies loser penalty to quitter!
              settledMp = settleVersusAuraForMatch_(m, m.winnerKey, getVersusMatchStake_(m));
            }
            m.updatedAt = nowTs;
            sh.getRange(rowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(m)]);
            cacheVersusMatch_(m);
            const updatedMe = m.players.find(function (p) { return p.key === selfKey; });
            const mySet = settledMp[selfKey] || null;
            return jsonOut_({
              ok: true,
              forfeited: true,
              auraDelta: updatedMe ? (Number(updatedMe.auraDelta) || 0) : 0,
              myNewAura: mySet ? mySet.newAura : null,
              match: m
            });
          } else {
            // 1v1 Forfeit: opponent wins +winReward, quitter loses -winReward!
            const oppIsP1 = m.p2Key === selfKey;
            const winKey = oppIsP1 ? m.p1Key : m.p2Key;
            const winUser = oppIsP1 ? m.p1User : m.p2User;
            m.status = 'finished';
            m.winnerKey = winKey;
            m.winnerUser = winUser;
            const winReward = computeVersusAura_(m.difficulty, 60000, true).totalAura;
            const settled = settleVersusAuraForMatch_(m, winKey, winReward);
            m.updatedAt = nowTs;
            sh.getRange(rowIdx, 1, 1, VERSUS_COLS_).setValues([serializeVersusRow_(m)]);
            cacheVersusMatch_(m);
            const mySettled = settled[selfKey] || null;
            return jsonOut_({
              ok: true,
              forfeited: true,
              auraDelta: -winReward,
              myNewAura: mySettled ? mySettled.newAura : null,
              match: m
            });
          }
        }
        return jsonOut_({ ok: true, match: m });
      } finally {
        try { lock.releaseLock(); } catch (_) {}
      }
    }

    // ==================== VERSUS CHAT (MATCH GROUP + MATCH-ONLY DMS) ====================
    if (body.action === 'versusChatSend') {
      const fromKey = normalizeName_(body.nameKey || body.username);
      const fromUser = String(body.username || body.nameKey || '').trim().replace(/\s+/g, ' ');
      const matchId = String(body.matchId || '').trim();
      if (!fromKey || !matchId) return jsonOut_({ ok: false, error: 'invalid_request' });
      const idCheck = verifyChatSender_(fromKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);
      if (!idCheck.isAdmin) {
        if (!isGlobalChatEnabled_()) return jsonOut_({ ok: false, error: 'chat_disabled' });
        const ban = isBanned_(fromKey, String(body.ownerToken || '').trim());
        if (ban.banned) return jsonOut_({ ok: false, error: 'banned', reason: ban.reason });
        const locks = getAccountLocksMap_();
        if (locks[fromKey] && locks[fromKey].chatBlocked) return jsonOut_({ ok: false, error: 'chat_blocked' });
        if (locks[fromKey] && locks[fromKey].versusBlocked) return jsonOut_({ ok: false, error: 'versus_banned' });
      }

      // Load match and STRICTLY verify sender is playing in this match!
      let m = getCachedVersusMatch_(matchId);
      if (!m) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const vSh = ss.getSheetByName('VersusMatches');
        if (vSh && vSh.getLastRow() >= 2) {
          const vRows = vSh.getDataRange().getValues();
          for (let i = vRows.length - 1; i >= 1; i--) {
            if (String(vRows[i][0] || '').trim() === matchId) {
              m = parseVersusRow_(vRows[i]);
              cacheVersusMatch_(m);
              break;
            }
          }
        }
      }
      if (!m) return jsonOut_({ ok: false, error: 'match_not_found' });
      if (!isVersusParticipant_(m, fromKey)) return jsonOut_({ ok: false, error: 'not_in_match' });

      const channel = String(body.channel || 'group').trim().toLowerCase() === 'dm' ? 'dm' : 'group';
      let toKey = '';
      let toUser = 'Match Group';
      if (channel === 'dm') {
        toKey = normalizeName_(body.toKey || body.toUser);
        if (!toKey || toKey === fromKey) return jsonOut_({ ok: false, error: 'invalid_recipient' });
        const targetP = (m.players || []).find(function (p) { return p && normalizeName_(p.key) === toKey; });
        if (!targetP) return jsonOut_({ ok: false, error: 'recipient_not_in_match' });
        toUser = targetP.user || toKey;
      }

      const text = String(body.text || '').trim().slice(0, 1000);
      let mediaObj = null;
      let mediaJson = '';
      if (body.media && typeof body.media === 'object') {
        const mt = String(body.media.type || '').trim().toLowerCase();
        if (mt === 'image' && typeof body.media.dataUrl === 'string' && body.media.dataUrl.indexOf('data:image/') === 0) {
          if (body.media.dataUrl.length <= MAX_CELL_CHARS_ - 200) {
            mediaObj = { type: 'image', dataUrl: body.media.dataUrl };
            mediaJson = JSON.stringify(mediaObj);
          }
        } else if (mt === 'audio' && body.media.voiceId) {
          mediaObj = {
            type: 'audio',
            voiceId: String(body.media.voiceId).trim().slice(0, 64),
            totalChunks: Math.max(1, Math.min(200, Math.round(Number(body.media.totalChunks) || 1))),
            durationSec: Math.max(0, Math.min(3600, Math.round(Number(body.media.durationSec) || 0)))
          };
          mediaJson = JSON.stringify(mediaObj);
        }
      }
      if (!text && !mediaObj) return jsonOut_({ ok: false, error: 'empty_message' });

      const nowTs = Date.now();
      const msgId = 'vcm_' + nowTs.toString(36) + '_' + Math.random().toString(36).slice(2, 7);
      const vcSh = getVersusChatSheet_();
      vcSh.appendRow([msgId, matchId, channel, fromKey, fromUser || fromKey, toKey, toUser, text, nowTs, mediaJson]);
      try {
        const totalVc = vcSh.getLastRow();
        if (totalVc > 600) vcSh.deleteRows(2, totalVc - 400);
      } catch (_) {}

      const msgObj = {
        msgId: msgId,
        matchId: matchId,
        channel: channel,
        fromKey: fromKey,
        fromUser: fromUser || fromKey,
        toKey: toKey,
        toUser: toUser,
        text: text,
        createdAt: nowTs,
        media: mediaObj
      };
      const existing = loadVersusChatMessages_(matchId);
      if (!existing.some(function (x) { return x && x.msgId === msgId; })) {
        existing.push(msgObj);
      }
      cacheVersusChat_(matchId, existing);

      // Push explicit "Versus Chat" notification to recipient(s) in the match!
      const previewText = text || (mediaObj && mediaObj.type === 'image' ? '📷 Sent a photo' : (mediaObj && mediaObj.type === 'audio' ? ('🎤 Voice message (' + formatVoiceDurationText_(mediaObj.durationSec) + ')') : 'Sent a message'));
      const recipients = channel === 'dm'
        ? [toKey]
        : (m.players || []).map(function (p) { return normalizeName_(p.key); }).filter(function (k) { return k && k !== fromKey; });
      recipients.forEach(function (rk) {
        try {
          pushOtherNotification_(
            rk,
            'versus_chat',
            channel === 'group' ? (fromUser + ' in Versus Chat (Group)') : (fromUser + ' in Versus Chat (Private)'),
            previewText,
            fromKey,
            fromUser || fromKey,
            {
              matchId: matchId,
              channel: channel,
              fromKey: fromKey,
              fromUser: fromUser || fromKey,
              toKey: toKey,
              toUser: toUser,
              levelTitle: m.levelTitle || 'Versus Race',
              roomName: m.roomName || ''
            },
            'vchat_' + matchId + '_' + msgId
          );
        } catch (_) {}
      });

      // Notify Ultimate Admins for safety monitoring
      try {
        const adminsMapV = getAdminsMap_();
        Object.keys(adminsMapV).forEach(function (admKey) {
          const adm = adminsMapV[admKey];
          if (!adm || !isUltimateAdminRole_(adm.role)) return;
          if (admKey === fromKey || recipients.indexOf(admKey) >= 0) return;
          addOtherNotification_(
            admKey,
            'admin_chat_monitor',
            fromUser + ' texted ' + (channel === 'group' ? ('Versus Match "' + (m.roomName || m.levelTitle) + '"') : toUser) + ' (Versus Chat)',
            previewText,
            fromKey,
            fromUser || fromKey,
            { msgId: msgId, fromKey: fromKey, fromUser: fromUser || fromKey, toKey: toKey || matchId, toUser: channel === 'group' ? ('Versus: ' + (m.roomName || m.levelTitle)) : toUser, isGroup: channel === 'group' }
          );
        });
      } catch (_) {}

      return jsonOut_({ ok: true, message: msgObj, serverTime: nowTs });
    }

    if (body.action === 'versusChatList') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const matchId = String(body.matchId || '').trim();
      if (!selfKey || !matchId) return jsonOut_({ ok: false, error: 'invalid_request' });

      let m = getCachedVersusMatch_(matchId);
      if (!m) {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const vSh = ss.getSheetByName('VersusMatches');
        if (vSh && vSh.getLastRow() >= 2) {
          const vRows = vSh.getDataRange().getValues();
          for (let i = vRows.length - 1; i >= 1; i--) {
            if (String(vRows[i][0] || '').trim() === matchId) {
              m = parseVersusRow_(vRows[i]);
              cacheVersusMatch_(m);
              break;
            }
          }
        }
      }
      if (!m) return jsonOut_({ ok: false, error: 'match_not_found' });
      const isAdm = isAdminUserKey_(selfKey);
      if (!isAdm && !isVersusParticipant_(m, selfKey)) return jsonOut_({ ok: false, error: 'not_in_match' });

      const all = loadVersusChatMessages_(matchId);
      const visible = all.filter(function (msg) {
        if (!msg) return false;
        if (msg.channel === 'group') return true;
        return msg.fromKey === selfKey || msg.toKey === selfKey;
      });
      return jsonOut_({ ok: true, messages: visible, serverTime: Date.now() });
    }

    // ==================== GLOBE MODE (LIVE TRANSPARENT GHOSTS PER LEVEL) ====================
    if (body.action === 'globeSync') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const selfUser = String(body.username || body.nameKey || '').trim();
      const levelKey = sanitizeGlobeLevelKey_(body.levelKey);
      if (!levelKey) return jsonOut_({ ok: false, error: 'missing_level_key' });
      const nowTs = Date.now();

      // If caller switched levels, also remove them from their previous level cleanly
      const prevLevelKey = sanitizeGlobeLevelKey_(body.prevLevelKey);
      if (selfKey && prevLevelKey && prevLevelKey !== levelKey) {
        try {
          const prevMap = pruneGlobeMap_(getGlobeLevelMap_(prevLevelKey), nowTs);
          if (prevMap[selfKey]) {
            delete prevMap[selfKey];
            saveGlobeLevelMap_(prevLevelKey, prevMap);
          }
        } catch (_) {}
      }

      const map = pruneGlobeMap_(getGlobeLevelMap_(levelKey), nowTs);
      if (selfKey) {
        if (body.leaving) {
          delete map[selfKey];
        } else {
          map[selfKey] = sanitizeGlobeEntry_(selfKey, selfUser, body, nowTs);
        }
        saveGlobeLevelMap_(levelKey, map);
      }

      const players = Object.keys(map).map(function (k) { return map[k]; });
      players.sort(function (a, b) {
        if (a.key === selfKey) return -1;
        if (b.key === selfKey) return 1;
        return (b.at || 0) - (a.at || 0);
      });
      return jsonOut_({ ok: true, levelKey: levelKey, players: players, serverTime: nowTs });
    }

    if (body.action === 'globeInspect') {
      const targetKey = normalizeName_(body.targetKey || body.targetUsername);
      if (!targetKey) return jsonOut_({ ok: false, error: 'missing_target' });
      const nowTs = Date.now();
      const pubMap = getCachedPublicPlayersMap_();
      const pub = pubMap[targetKey] || null;
      const lbList = getCachedLeaderboardStats_();
      const lb = lbList.find(function (p) { return p && normalizeName_(p.nameKey) === targetKey; }) || null;
      const shareStats = !(pub && pub.shareStats === false);
      const profile = {
        nameKey: targetKey,
        username: (pub && pub.username) || (lb && lb.username) || targetKey,
        isAdmin: !!(pub ? pub.isAdmin : (lb && lb.isAdmin)),
        adminRole: (pub && pub.adminRole) || (lb && lb.adminRole) || '',
        isOnline: !!(pub ? pub.isOnline : (lb && lb.isOnline)),
        shareStats: shareStats,
        equipped: (lb && lb.equipped) || (pub && pub.equipped) || 'default',
        solidColor: (lb && lb.solidColor) || (pub && pub.solidColor) || '#1ee3cf',
        selectedBossSkin: (lb && lb.selectedBossSkin) || 'boss_kid',
        selectedMemeId: (lb && lb.selectedMemeId) || 'm1',
        aura: shareStats ? (lb ? lb.aura : (pub && typeof pub.aura === 'number' ? pub.aura : 0)) : null,
        currentLevel: shareStats ? (lb ? lb.currentLevel : (pub && pub.currentLevel ? pub.currentLevel : 1)) : null,
        coderLevelsBeaten: shareStats ? (lb ? lb.coderLevelsBeaten : 0) : null,
        levelsBeaten: shareStats ? (lb ? lb.levelsBeaten : 0) : null,
        achievements: shareStats ? (lb ? lb.achievements : 0) : null,
        levelsMadeCount: shareStats ? (lb ? lb.levelsMadeCount : 0) : null,
        ratedLevelsCount: shareStats ? (lb ? lb.ratedLevelsCount : 0) : null,
        joinedAt: shareStats ? ((pub && pub.joinedAt) || (lb && lb.joinedAt) || 0) : null
      };
      return jsonOut_({ ok: true, profile: profile, serverTime: nowTs });
    }

    if (body.action === 'adminListCollabs') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, false);
      if (!auth.ok) return jsonOut_(auth);
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sh = ss.getSheetByName('Collabs');
      const nowTs = Date.now();
      const list = [];
      if (sh && sh.getLastRow() >= 2) {
        const rows = sh.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
          const c = parseCollabRow_(rows[i], nowTs);
          if (!c.collabId) continue;
          list.push({
            collabId: c.collabId,
            title: c.title,
            ownerKey: c.ownerKey,
            ownerUser: c.ownerUser,
            members: c.members,
            version: c.version,
            activeEditors: c.activeEditors,
            lastEditSummary: c.lastEditSummary,
            createdAt: c.createdAt,
            updatedAt: c.updatedAt
          });
        }
      }
      list.sort(function (a, b) { return (b.updatedAt || 0) - (a.updatedAt || 0); });
      return jsonOut_({ ok: true, serverTime: nowTs, collabs: list });
    }

    if (body.action === 'adminClaimCollab') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, false);
      if (!auth.ok) return jsonOut_(auth);
      const collabId = String(body.collabId || '').trim();
      if (!collabId) return jsonOut_({ ok: false, error: 'invalid_collab_id' });
      const sh = getCollabsSheet_();
      const found = findCollabRow_(sh, collabId);
      if (!found) return jsonOut_({ ok: false, error: 'not_found' });
      const c = found.parsed;
      const newOwnerKey = normalizeName_(body.adminUser);
      const newOwnerUser = String(body.adminUser || newOwnerKey).trim();
      const prevOwnerKey = c.ownerKey;
      const members = c.members.slice();
      if (!members.some(function (m) { return m.nameKey === newOwnerKey; })) {
        members.unshift({ nameKey: newOwnerKey, username: newOwnerUser });
      }
      const nowTs = Date.now();
      const summaryLine = newOwnerUser + ' took ownership of this collab';
      sh.getRange(found.rowIdx, 3, 1, 9).setValues([[
        newOwnerKey,
        newOwnerUser,
        JSON.stringify(members),
        c.draftJson,
        c.version + 1,
        JSON.stringify(c.activeMap || {}),
        summaryLine,
        c.createdAt || nowTs,
        nowTs
      ]]);
      if (prevOwnerKey && prevOwnerKey !== newOwnerKey) {
        try {
          pushOtherNotification_(
            prevOwnerKey,
            'collab_ownership',
            '👑 Collab Ownership Changed',
            newOwnerUser + ' (Admin) took ownership of collab "' + c.title + '".',
            newOwnerKey,
            newOwnerUser,
            { collabId: c.collabId, collabTitle: c.title },
            'owner:' + c.collabId
          );
        } catch (_) {}
      }
      return jsonOut_({
        ok: true,
        collabId: c.collabId,
        ownerKey: newOwnerKey,
        ownerUser: newOwnerUser,
        members: members
      });
    }

    if (body.action === 'recordLevelBeaten') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const selfUser = String(body.username || selfKey).trim().replace(/\s+/g, ' ');
      if (!selfKey) return jsonOut_({ ok: false, error: 'no_username' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);

      const lvUid = String(body.levelUid || '').trim();
      if (lvUid === 'ed_temp_test') return jsonOut_({ ok: true, skipped: true });
      const lvTitle = String(body.levelTitle || 'Level').trim().slice(0, 80);
      const lvDiff = String(body.levelDiff || '').trim().slice(0, 30);
      const lvId = Number(body.levelId) || 0;
      const evId = appendActivityEvent_('level_beaten', selfKey, selfUser, lvUid, lvTitle, lvDiff, lvId);
      return jsonOut_({ ok: true, eventId: evId });
    }

    if (body.action === 'dismissNotification') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const targetMsgId = String(body.msgId || '').trim();
      if (!targetMsgId) return jsonOut_({ ok: false, error: 'invalid_msg_id' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);

      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const msgSh = ss.getSheetByName('Messages');
      let dismissedCount = 0;
      if (msgSh) {
        const rows = msgSh.getDataRange().getValues();
        const now = Date.now();
        if (rows.length > 0 && String(rows[0][9] || '').trim() !== 'notifDismissedAt') {
          msgSh.getRange(1, 10).setValue('notifDismissedAt');
        }
        if (rows.length > 1) {
          const colVals = [];
          const gMapDis = getGroupsMap_();
          for (let i = 1; i < rows.length; i++) {
            const tk = normalizeName_(rows[i][4]);
            const rowId = String(rows[i][0] || '').trim();
            if (tk.indexOf('grp_') === 0) {
              const g = gMapDis[tk];
              const isMem = g && g.members.indexOf(selfKey) >= 0;
              if (isMem && (targetMsgId === 'ALL' || rowId === targetMsgId)) {
                const listD = parseGroupDismissedList_(rows[i][9]);
                if (listD.indexOf(selfKey) < 0) {
                  listD.push(selfKey);
                  colVals.push([JSON.stringify(listD)]);
                  dismissedCount++;
                } else {
                  colVals.push([rows[i][9] || '[]']);
                }
              } else {
                colVals.push([rows[i][9] || '']);
              }
            } else {
              const already = Number(rows[i][9]) || 0;
              if (tk === selfKey && !(already > 0) && (targetMsgId === 'ALL' || rowId === targetMsgId)) {
                colVals.push([now]);
                dismissedCount++;
              } else {
                colVals.push([rows[i][9] || '']);
              }
            }
          }
          if (dismissedCount > 0) {
            msgSh.getRange(2, 10, colVals.length, 1).setValues(colVals);
          }
        }
      }
      if (targetMsgId === 'ALL' || targetMsgId.indexOf('act_') === 0) {
        const actSh = ss.getSheetByName('ActivityEvents');
        if (actSh) {
          const aRows = actSh.getDataRange().getValues();
          if (aRows.length > 1) {
            const aColVals = [];
            let aChanged = false;
            for (let i = 1; i < aRows.length; i++) {
              const evId = String(aRows[i][0] || '').trim();
              let curVal = aRows[i][9];
              if (evId && (targetMsgId === 'ALL' || evId === targetMsgId)) {
                const listA = parseGroupDismissedList_(curVal);
                if (listA.indexOf(selfKey) < 0) {
                  listA.push(selfKey);
                  curVal = JSON.stringify(listA);
                  aChanged = true;
                  dismissedCount++;
                }
              }
              aColVals.push([curVal]);
            }
            if (aChanged) {
              const aLock = LockService.getScriptLock();
              try {
                if (aLock.tryLock(3000)) {
                  actSh.getRange(2, 10, aColVals.length, 1).setValues(aColVals);
                }
              } catch (_) {
              } finally {
                try { aLock.releaseLock(); } catch (_) {}
              }
            }
          }
        }
      }
      return jsonOut_({ ok: true, dismissedId: targetMsgId, dismissedCount: dismissedCount });
    }

    if (body.action === 'createGroupChat') {
      const creatorKey = normalizeName_(body.nameKey || body.username);
      const creatorUser = String(body.username || creatorKey).trim().replace(/\s+/g, ' ');
      if (!creatorKey) return jsonOut_({ ok: false, error: 'no_username' });
      const idCheck = verifyChatSender_(creatorKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);

      if (!idCheck.isAdmin) {
        if (!isGlobalChatEnabled_()) return jsonOut_({ ok: false, error: 'chat_disabled' });
        const ban = isBanned_(creatorKey, body.ownerToken);
        if (ban.banned) return jsonOut_({ ok: false, error: 'banned', reason: ban.reason });
        const lkMap = getAccountLocksMap_();
        if (lkMap[creatorKey] && lkMap[creatorKey].chatBlocked) return jsonOut_({ ok: false, error: 'chat_blocked' });
      }

      const grpName = String(body.groupName || body.name || '').trim().replace(/\s+/g, ' ').slice(0, 40);
      if (!grpName) return jsonOut_({ ok: false, error: 'invalid_group_name' });
      const rawMembers = Array.isArray(body.memberKeys) ? body.memberKeys : [];
      const seenM = {};
      const members = [creatorKey];
      seenM[creatorKey] = true;
      rawMembers.forEach(function (mk) {
        const k = normalizeName_(mk);
        if (k && !seenM[k]) { seenM[k] = true; members.push(k); }
      });
      if (members.length < 2) return jsonOut_({ ok: false, error: 'need_members' });

      let initImg = '';
      if (typeof body.imageDataUrl === 'string' && body.imageDataUrl.trim()) {
        const rawImg = body.imageDataUrl.trim();
        if (rawImg.indexOf('data:image/') !== 0) return jsonOut_({ ok: false, error: 'invalid_image' });
        if (rawImg.length > MAX_CELL_CHARS_) return jsonOut_({ ok: false, error: 'image_too_large' });
        initImg = rawImg;
      }

      const now = Date.now();
      const groupId = 'grp_' + now.toString(36) + '_' + Math.random().toString(36).slice(2, 6);
      const gSh = getGroupsSheet_();
      gSh.appendRow([groupId, grpName, creatorKey, JSON.stringify(members), now, now, initImg, 0, '[]']);

      const welcomeId = 'm_' + now.toString(36) + '_' + Math.random().toString(36).slice(2, 7);
      const msgSh = getMessagesSheet_();
      msgSh.appendRow([welcomeId, groupId, creatorKey, creatorUser, groupId, grpName, 'Created group chat "' + grpName + '"!', now, 0, '[]', '']);

      const pMapC = getCachedPublicPlayersMap_();
      const memberNames = members.map(function (mk) { return (pMapC[mk] && pMapC[mk].username) || mk; });
      return jsonOut_({
        ok: true,
        serverTime: now,
        group: {
          groupId: groupId,
          name: grpName,
          creatorKey: creatorKey,
          members: members,
          memberNames: memberNames,
          bannedMembers: [],
          bannedMemberNames: [],
          imageDataUrl: initImg,
          imageLocked: false,
          createdAt: now
        }
      });
    }

    if (body.action === 'updateGroupChat') {
      const selfKey = normalizeName_(body.nameKey || body.username);
      const groupId = String(body.groupId || '').trim().toLowerCase();
      if (!selfKey || groupId.indexOf('grp_') !== 0) return jsonOut_({ ok: false, error: 'invalid_group' });
      const idCheck = verifyChatSender_(selfKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);

      const gMap = getGroupsMap_();
      const g = gMap[groupId];
      if (!g) return jsonOut_({ ok: false, error: 'group_not_found' });
      if (!idCheck.isUltimateAdmin) {
        if (g.bannedMembers.indexOf(selfKey) >= 0) return jsonOut_({ ok: false, error: 'group_banned' });
        if (g.members.indexOf(selfKey) < 0) return jsonOut_({ ok: false, error: 'forbidden' });
      }

      const hasImgUpdate = typeof body.imageDataUrl === 'string';
      let nextImg = g.imageDataUrl || '';
      if (hasImgUpdate) {
        if (g.imageLocked && !idCheck.isUltimateAdmin) {
          return jsonOut_({ ok: false, error: 'image_locked' });
        }
        const trimmedImg = body.imageDataUrl.trim();
        if (trimmedImg) {
          if (trimmedImg.indexOf('data:image/') !== 0) return jsonOut_({ ok: false, error: 'invalid_image' });
          if (trimmedImg.length > MAX_CELL_CHARS_) return jsonOut_({ ok: false, error: 'image_too_large' });
          nextImg = trimmedImg;
        } else {
          nextImg = '';
        }
      }

      const nextName = String(body.groupName || body.name || g.name).trim().replace(/\s+/g, ' ').slice(0, 40) || g.name;
      const nextMembers = g.members.slice();
      const bannedSetU = {};
      g.bannedMembers.forEach(function (bk) { bannedSetU[bk] = true; });
      if (Array.isArray(body.addMembers)) {
        body.addMembers.forEach(function (mk) {
          const k = normalizeName_(mk);
          if (k && !bannedSetU[k] && nextMembers.indexOf(k) < 0) nextMembers.push(k);
        });
      }
      const now = Date.now();
      const gSh = getGroupsSheet_();
      gSh.getRange(g.rowNum, 2).setValue(nextName);
      gSh.getRange(g.rowNum, 4).setValue(JSON.stringify(nextMembers));
      gSh.getRange(g.rowNum, 6).setValue(now);
      if (hasImgUpdate) {
        gSh.getRange(g.rowNum, 7).setValue(nextImg);
      }

      const pMapU = getCachedPublicPlayersMap_();
      const memberNames = nextMembers.map(function (mk) { return (pMapU[mk] && pMapU[mk].username) || mk; });
      const bannedMemberNames = g.bannedMembers.map(function (mk) { return (pMapU[mk] && pMapU[mk].username) || mk; });
      return jsonOut_({
        ok: true,
        group: {
          groupId: groupId,
          name: nextName,
          creatorKey: g.creatorKey,
          members: nextMembers,
          memberNames: memberNames,
          bannedMembers: g.bannedMembers,
          bannedMemberNames: bannedMemberNames,
          imageDataUrl: nextImg,
          imageLocked: !!g.imageLocked,
          updatedAt: now
        }
      });
    }

    if (body.action === 'adminListGroups') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const playersMap = getCachedPublicPlayersMap_();
      const groupsMap = getGroupsMap_();
      const msgRows = getMessagesRows_();
      const statsByGid = {};
      for (let i = 1; i < msgRows.length; i++) {
        const ck = String(msgRows[i][1] || '').trim().toLowerCase();
        const tk = normalizeName_(msgRows[i][4]);
        const gid = tk.indexOf('grp_') === 0 ? tk : (ck.indexOf('grp_') === 0 ? ck : '');
        if (!gid || !groupsMap[gid]) continue;
        if (!statsByGid[gid]) statsByGid[gid] = { count: 0, lastAt: 0, lastText: '', lastFromUser: '' };
        const st = statsByGid[gid];
        st.count++;
        const ts = Number(msgRows[i][7]) || 0;
        if (ts >= st.lastAt) {
          st.lastAt = ts;
          st.lastText = String(msgRows[i][6] || '');
          st.lastFromUser = String(msgRows[i][3] || msgRows[i][2] || '').trim();
        }
      }

      const groups = Object.keys(groupsMap).map(function (gid) {
        const g = groupsMap[gid];
        const st = statsByGid[gid] || { count: 0, lastAt: 0, lastText: '', lastFromUser: '' };
        return {
          groupId: g.groupId,
          name: g.name,
          creatorKey: g.creatorKey,
          creatorUser: (playersMap[g.creatorKey] && playersMap[g.creatorKey].username) || g.creatorKey,
          members: g.members,
          memberNames: g.members.map(function (mk) { return (playersMap[mk] && playersMap[mk].username) || mk; }),
          bannedMembers: g.bannedMembers,
          bannedMemberNames: g.bannedMembers.map(function (mk) { return (playersMap[mk] && playersMap[mk].username) || mk; }),
          imageDataUrl: g.imageDataUrl || '',
          imageLocked: !!g.imageLocked,
          createdAt: g.createdAt || 0,
          updatedAt: g.updatedAt || g.createdAt || 0,
          messageCount: st.count,
          lastAt: Math.max(st.lastAt || 0, g.updatedAt || g.createdAt || 0),
          lastText: st.lastText || '',
          lastFromUser: st.lastFromUser || ''
        };
      });
      groups.sort(function (a, b) { return (b.lastAt || 0) - (a.lastAt || 0); });
      return jsonOut_({ ok: true, serverTime: Date.now(), groups: groups });
    }

    if (body.action === 'adminUpdateGroupImage') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);
      const groupId = String(body.groupId || '').trim().toLowerCase();
      if (groupId.indexOf('grp_') !== 0) return jsonOut_({ ok: false, error: 'invalid_group' });

      const gMap = getGroupsMap_();
      const g = gMap[groupId];
      if (!g) return jsonOut_({ ok: false, error: 'group_not_found' });

      const hasImg = typeof body.imageDataUrl === 'string';
      const hasLock = typeof body.imageLocked === 'boolean';
      let nextImg = g.imageDataUrl || '';
      if (hasImg) {
        const rawImg = body.imageDataUrl.trim();
        if (rawImg) {
          if (rawImg.indexOf('data:image/') !== 0) return jsonOut_({ ok: false, error: 'invalid_image' });
          if (rawImg.length > MAX_CELL_CHARS_) return jsonOut_({ ok: false, error: 'image_too_large' });
          nextImg = rawImg;
        } else {
          nextImg = '';
        }
      }
      const nextLocked = hasLock ? !!body.imageLocked : !!g.imageLocked;
      const now = Date.now();
      const gSh = getGroupsSheet_();
      if (hasImg) gSh.getRange(g.rowNum, 7).setValue(nextImg);
      if (hasLock) gSh.getRange(g.rowNum, 8).setValue(nextLocked ? 1 : 0);
      gSh.getRange(g.rowNum, 6).setValue(now);

      const pMapI = getCachedPublicPlayersMap_();
      return jsonOut_({
        ok: true,
        group: {
          groupId: g.groupId,
          name: g.name,
          creatorKey: g.creatorKey,
          members: g.members,
          memberNames: g.members.map(function (mk) { return (pMapI[mk] && pMapI[mk].username) || mk; }),
          bannedMembers: g.bannedMembers,
          bannedMemberNames: g.bannedMembers.map(function (mk) { return (pMapI[mk] && pMapI[mk].username) || mk; }),
          imageDataUrl: nextImg,
          imageLocked: nextLocked,
          updatedAt: now
        }
      });
    }

    if (body.action === 'adminGroupBan') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);
      const groupId = String(body.groupId || '').trim().toLowerCase();
      const targetKey = normalizeName_(body.targetKey || body.username);
      const shouldBan = !!body.banned;
      if (groupId.indexOf('grp_') !== 0) return jsonOut_({ ok: false, error: 'invalid_group' });
      if (!targetKey) return jsonOut_({ ok: false, error: 'no_target' });
      if (shouldBan && targetKey === ADMIN_NAME_KEY_) return jsonOut_({ ok: false, error: 'cannot_ban_owner' });

      const gMap = getGroupsMap_();
      const g = gMap[groupId];
      if (!g) return jsonOut_({ ok: false, error: 'group_not_found' });

      let nextMembers = g.members.slice();
      let nextBanned = g.bannedMembers.slice();
      if (shouldBan) {
        nextMembers = nextMembers.filter(function (m) { return m !== targetKey; });
        if (nextBanned.indexOf(targetKey) < 0) nextBanned.push(targetKey);
      } else {
        nextBanned = nextBanned.filter(function (m) { return m !== targetKey; });
        if (body.readd !== false && nextMembers.indexOf(targetKey) < 0) nextMembers.push(targetKey);
      }

      const now = Date.now();
      const gSh = getGroupsSheet_();
      gSh.getRange(g.rowNum, 4).setValue(JSON.stringify(nextMembers));
      gSh.getRange(g.rowNum, 6).setValue(now);
      gSh.getRange(g.rowNum, 9).setValue(JSON.stringify(nextBanned));

      const pMapB = getCachedPublicPlayersMap_();
      return jsonOut_({
        ok: true,
        banned: shouldBan,
        targetKey: targetKey,
        group: {
          groupId: g.groupId,
          name: g.name,
          creatorKey: g.creatorKey,
          members: nextMembers,
          memberNames: nextMembers.map(function (mk) { return (pMapB[mk] && pMapB[mk].username) || mk; }),
          bannedMembers: nextBanned,
          bannedMemberNames: nextBanned.map(function (mk) { return (pMapB[mk] && pMapB[mk].username) || mk; }),
          imageDataUrl: g.imageDataUrl || '',
          imageLocked: !!g.imageLocked,
          updatedAt: now
        }
      });
    }

    if (body.action === 'adminDeleteGroupChat') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);
      const groupId = String(body.groupId || '').trim().toLowerCase();
      if (groupId.indexOf('grp_') !== 0) return jsonOut_({ ok: false, error: 'invalid_group' });

      const dLock = LockService.getScriptLock();
      try {
        dLock.waitLock(15000);
      } catch (_) {
        return jsonOut_({ ok: false, error: 'busy' });
      }
      try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const gSh = ss.getSheetByName('Groups');
        let deletedName = '';
        let foundGroup = false;
        if (gSh) {
          const gRows = gSh.getDataRange().getValues();
          for (let i = gRows.length - 1; i >= 1; i--) {
            if (String(gRows[i][0] || '').trim().toLowerCase() === groupId) {
              deletedName = String(gRows[i][1] || 'Group Chat').trim();
              gSh.deleteRow(i + 1);
              foundGroup = true;
            }
          }
        }
        if (!foundGroup) return jsonOut_({ ok: false, error: 'group_not_found' });

        let deletedMessages = 0;
        const msgSh = ss.getSheetByName('Messages');
        if (msgSh) {
          const mRows = msgSh.getDataRange().getValues();
          for (let i = mRows.length - 1; i >= 1; i--) {
            const ck = String(mRows[i][1] || '').trim().toLowerCase();
            const tk = normalizeName_(mRows[i][4]);
            if (ck === groupId || tk === groupId) {
              msgSh.deleteRow(i + 1);
              deletedMessages++;
            }
          }
        }
        return jsonOut_({ ok: true, groupId: groupId, deletedName: deletedName, deletedMessages: deletedMessages });
      } finally {
        try { dLock.releaseLock(); } catch (_) {}
      }
    }

    if (body.action === 'submitLevelToAdmins') {
      const fromKey = normalizeName_(body.fromKey || body.nameKey || body.username);
      const fromUser = String(body.fromUser || body.username || fromKey).trim().replace(/\s+/g, ' ');
      const lv = body.levelData;
      if (!fromKey) return jsonOut_({ ok: false, error: 'no_username' });
      if (!lv || typeof lv !== 'object' || !Array.isArray(lv.grid)) {
        return jsonOut_({ ok: false, error: 'invalid_level' });
      }
      const idCheck = verifyChatSender_(fromKey, body.ownerToken, body.pin, body.adminUser, body.adminPin);
      if (!idCheck.ok) return jsonOut_(idCheck);
      if (!idCheck.isAdmin) {
        const ban = isBanned_(fromKey, body.ownerToken);
        if (ban.banned) return jsonOut_({ ok: false, error: 'banned', reason: ban.reason });
      }

      const lvTitle = String(lv.title || 'Custom Level').trim().slice(0, 60);
      const verifySig = String(body.verifySig || '').trim();
      const note = String(body.note || '').trim().slice(0, 160);
      const levelJson = JSON.stringify(lv);
      const mediaObj = {
        type: 'level',
        mode: 'verify',
        levelData: lv,
        verifySig: verifySig,
        verifiedBy: ''
      };
      const mediaJson = JSON.stringify(mediaObj);
      if (levelJson.length > MAX_CELL_CHARS_ || mediaJson.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'media_too_large' });
      }

      const now = Date.now();
      const reqId = 'req_' + now.toString(36) + '_' + Math.random().toString(36).slice(2, 6);
      const reqSh = getAdminLevelRequestsSheet_();
      reqSh.appendRow([reqId, fromKey, fromUser, lvTitle, verifySig, 'pending', now, '', 0, levelJson]);

      // Notify EVERY SINGLE ADMIN (Owner Admin + all promoted Admins) in Chat too!
      const adminsMap = getAdminsMap_();
      const playersMap = getCachedPublicPlayersMap_();
      const adminKeys = [ADMIN_NAME_KEY_];
      Object.keys(adminsMap).forEach(function (ak) {
        const k = normalizeName_(ak);
        if (k && adminKeys.indexOf(k) < 0) adminKeys.push(k);
      });

      const msgSh = getMessagesSheet_();
      if (msgSh.getLastColumn() < 11) {
        msgSh.getRange(1, 11).setValue('mediaJson');
      }
      const msgText = note || ('🎮 Sent to Admin for approval: ' + lvTitle);
      let sentCount = 0;
      adminKeys.forEach(function (ak, idx) {
        if (!ak || ak === fromKey) return;
        const aDisp = (playersMap[ak] && playersMap[ak].username) || (ak === ADMIN_NAME_KEY_ ? 'TheRealDevan' : ak);
        const mid = 'm_' + (now + idx).toString(36) + '_' + Math.random().toString(36).slice(2, 7);
        msgSh.appendRow([mid, makeConvoKey_(fromKey, ak), fromKey, fromUser, ak, aDisp, msgText, now + idx, 0, 0, mediaJson]);
        sentCount++;
      });

      return jsonOut_({ ok: true, reqId: reqId, adminsNotified: Math.max(sentCount, adminKeys.length) });
    }

    if (body.action === 'adminDecideLevelRequest') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin);
      if (!auth.ok) return jsonOut_(auth);
      const reqId = String(body.reqId || '').trim();
      const decision = String(body.decision || '').trim();
      if (!reqId || (decision !== 'approve' && decision !== 'self_verify')) {
        return jsonOut_({ ok: false, error: 'invalid_request' });
      }

      const reqSh = getAdminLevelRequestsSheet_();
      const rows = reqSh.getDataRange().getValues();
      const adminKey = auth.adminKey || normalizeName_(body.adminUser);
      const adminDisp = String(body.adminUser || adminKey || 'Admin').trim();
      const now = Date.now();

      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim() === reqId) {
          const fromKey = normalizeName_(rows[i][1]);
          const fromUser = String(rows[i][2] || fromKey).trim();
          const lvTitle = String(rows[i][3] || 'Custom Level').trim();
          const verifySig = String(rows[i][4] || '').trim();
          let lv = null;
          try { lv = JSON.parse(String(rows[i][9] || 'null')); } catch (_) { lv = null; }

          const nextStatus = decision === 'approve' ? 'approved' : 'rejected';
          reqSh.getRange(i + 1, 6, 1, 4).setValues([[nextStatus, rows[i][6], adminDisp, now]]);

          if (fromKey && fromKey !== adminKey) {
            const msgSh = getMessagesSheet_();
            if (msgSh.getLastColumn() < 11) msgSh.getRange(1, 11).setValue('mediaJson');
            const mid = 'm_' + now.toString(36) + '_' + Math.random().toString(36).slice(2, 7);
            if (decision === 'approve' && lv) {
              const replyMedia = {
                type: 'level',
                mode: 'verified',
                levelData: lv,
                verifySig: verifySig,
                verifiedBy: 'Admin (' + adminDisp + ')'
              };
              const replyText = '✅ Admin approved "' + lvTitle + '" to post! Click the level card to open it verified in The Editor and click "Post Level"!';
              msgSh.appendRow([mid, makeConvoKey_(adminKey, fromKey), adminKey, adminDisp, fromKey, fromUser, replyText, now, 0, 0, JSON.stringify(replyMedia)]);
            } else {
              const replyText = '🔒 Admin decision for "' + lvTitle + '": Please verify (beat) this level yourself in "Test in Coder" before posting!';
              msgSh.appendRow([mid, makeConvoKey_(adminKey, fromKey), adminKey, adminDisp, fromKey, fromUser, replyText, now, 0, 0, '']);
            }
          }
          return jsonOut_({ ok: true, reqId: reqId, decision: decision, fromKey: fromKey, title: lvTitle });
        }
      }
      return jsonOut_({ ok: false, error: 'not_found' });
    }

    if (body.action === 'adminSetGlobalChat') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);
      const nextEnabled = setGlobalChatEnabled_(!!body.enabled);
      return jsonOut_({ ok: true, chatEnabled: nextEnabled });
    }
  } catch (fastErr) {
    return jsonOut_({ ok: false, error: 'server_error', message: String(fastErr && fastErr.message || fastErr) });
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
  } catch (_) {
    return jsonOut_({ ok: false, error: 'busy' });
  }

  try {
    const bannedMap = getBannedMap_();

    // =========================================================================
    // ADMIN ENDPOINTS (Server-verified against TheRealDevan's stored PIN)
    // =========================================================================
    if (body.action === 'verifyAdminTabPasscode') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin);
      if (!auth.ok) return jsonOut_(auth);
      if (!auth.isUltimate) {
        return jsonOut_({ ok: true, unlocked: true, required: false, adminRole: auth.adminRole });
      }
      const expected = getExpectedAdminTabPasscode_(auth.adminKey);
      const provided = String(body.tabPasscode || body.adminTabPasscode || '');
      if (provided && provided === expected) {
        return jsonOut_({ ok: true, unlocked: true, required: true, adminRole: auth.adminRole });
      }
      return jsonOut_({ ok: false, error: 'invalid_tab_passcode' });
    }

    if (body.action === 'adminList') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin);
      if (!auth.ok) return jsonOut_(auth);
      if (auth.isUltimate) {
        const expectedTabPass = getExpectedAdminTabPasscode_(auth.adminKey);
        const providedTabPass = String(body.adminTabPasscode || body.tabPasscode || '');
        if (!providedTabPass || providedTabPass !== expectedTabPass) {
          return jsonOut_({ ok: false, error: 'tab_passcode_required' });
        }
      }

      const savesSh = getSavesSheet_();
      const usersSh = getUsersSheet_();
      const saveRows = savesSh.getDataRange().getValues();
      const userRows = usersSh.getDataRange().getValues();
      const allLevels = collectDeduplicatedLevels_();
      const adminsMap = getAdminsMap_();
      const historyMap = getAccountHistoryMap_();
      const locksMap = getAccountLocksMap_();
      const presenceMap = getPresenceMap_();
      const nowTs = Date.now();
      const ONLINE_WINDOW_MS = 90000;

      const includePins = !!auth.isUltimate;
      const byKey = {};
      const tokenToKey = {};

      function ensureUser_(nKey, displayName, ownerToken) {
        if (!nKey) return null;
        if (!byKey[nKey]) {
          byKey[nKey] = {
            nameKey: nKey,
            username: String(displayName || nKey).trim(),
            pin: '',
            hasPin: false,
            ownerToken: String(ownerToken || '').trim(),
            hasCloudSave: false,
            updatedAt: 0,
            claimedAt: 0,
            banned: false,
            banReason: '',
            aura: 0,
            currentLevel: 1,
            currentFloor: 1,
            citadelBeaten: 0,
            playerLevelsBeaten: 0,
            totalLevelsBeaten: 0,
            achievementsCount: 0,
            unlockedAchievementIds: [],
            levelsMadeCount: 0,
            levelsMade: [],
            shop: {
              equipped: 'default',
              solidColor: '#1ee3cf',
              solidHue: 174,
              selectedBossSkin: 'boss_kid',
              selectedMemeId: 'm1',
              customUploadDataUrl: '',
              customDrawDataUrl: ''
            }
          };
        }
        const rec = byKey[nKey];
        if (displayName && (!rec.username || rec.username === rec.nameKey)) {
          rec.username = String(displayName).trim();
        }
        if (ownerToken && !rec.ownerToken) {
          rec.ownerToken = String(ownerToken).trim();
        }
        if (rec.ownerToken) tokenToKey[rec.ownerToken] = nKey;
        return rec;
      }

      // 1. Saves rows (richest source of truth)
      for (let i = 1; i < saveRows.length; i++) {
        const rKey = normalizeName_(saveRows[i][0] || saveRows[i][1]);
        const rUser = String(saveRows[i][1] || '').trim();
        const rPin = String(saveRows[i][2] || '').trim();
        const rTok = String(saveRows[i][3] || '').trim();
        const rUpd = Number(saveRows[i][4]) || 0;
        const rJson = saveRows[i][5];
        if (!rKey) continue;
        const key = rKey;

        const rec = ensureUser_(key, rUser || key, rTok);
        rec.hasCloudSave = true;
        if (rUser) rec.username = rUser;
        if (rPin) {
          rec.hasPin = true;
          if (includePins) rec.pin = rPin;
        }
        if (rTok) { rec.ownerToken = rTok; tokenToKey[rTok] = key; }
        if (rUpd > rec.updatedAt) rec.updatedAt = rUpd;

        if (rJson) {
          try {
            const sd = JSON.parse(rJson);
            if (sd && typeof sd === 'object') {
              const prog = sd.progress || {};
              const shop = sd.shop || {};
              const ach = sd.achievements || {};
              const mu = Math.max(0, Number(prog.maxUnlockedIdx) || 0);
              const lvlNum = Math.min(68, mu + 1);
              const flr = Math.min(7, Math.max(1, Number(prog.highestFloor) || (Math.floor((lvlNum - 1) / 10) + 1)));
              const citadelBeaten = prog.ultimateExitCompleted
                ? 68
                : (ach.citadelCompleted ? Math.max(67, mu) : mu);

              let playerBeaten = 0;
              if (ach.beatenByDiff && typeof ach.beatenByDiff === 'object') {
                Object.keys(ach.beatenByDiff).forEach(function (k) {
                  playerBeaten += Math.max(0, Number(ach.beatenByDiff[k]) || 0);
                });
              }

              rec.aura = Math.max(0, Math.min(MAX_AURA_CAP_, Math.round(Number(shop.totalAura) || 0)));
              rec.currentLevel = lvlNum;
              rec.currentFloor = flr;
              rec.citadelBeaten = citadelBeaten;
              rec.playerLevelsBeaten = playerBeaten;
              rec.totalLevelsBeaten = citadelBeaten + playerBeaten;
              const unlockedAchObj = (ach.unlocked && typeof ach.unlocked === 'object') ? ach.unlocked : {};
              rec.unlockedAchievementIds = Object.keys(unlockedAchObj);
              rec.achievementsCount = rec.unlockedAchievementIds.length;
              const compactUnlocked = {};
              rec.unlockedAchievementIds.forEach(function (aid) {
                const it = unlockedAchObj[aid];
                if (it && typeof it === 'object') {
                  compactUnlocked[aid] = { title: String(it.title || aid), desc: String(it.desc || '') };
                }
              });
              rec.unlockedAchievements = compactUnlocked;
              rec.shop = {
                equipped: String(shop.equipped || 'default'),
                solidColor: String(shop.solidColor || '#1ee3cf'),
                solidHue: typeof shop.solidHue === 'number' ? shop.solidHue : 174,
                selectedBossSkin: String(shop.selectedBossSkin || 'boss_kid'),
                selectedMemeId: String(shop.selectedMemeId || 'm1'),
                customUploadDataUrl: String(shop.customUploadDataUrl || ''),
                customDrawDataUrl: String(shop.customDrawDataUrl || '')
              };
              if (sd.account && sd.account.pin) {
                rec.hasPin = true;
                if (includePins && !rec.pin) {
                  rec.pin = String(sd.account.pin).trim();
                }
              }
            }
          } catch (_) {}
        }
      }

      // 2. Users rows (claimed usernames that may not have saved yet)
      for (let i = 1; i < userRows.length; i++) {
        const uKey = normalizeName_(userRows[i][0] || userRows[i][1]);
        const uDisp = String(userRows[i][1] || '').trim();
        const uTok = String(userRows[i][2] || '').trim();
        const uAt = Number(userRows[i][3]) || 0;
        if (!uKey) continue;
        const rec = ensureUser_(uKey, uDisp || uKey, uTok);
        if (uDisp) rec.username = uDisp;
        if (uAt > rec.claimedAt) rec.claimedAt = uAt;
        if (!rec.updatedAt && uAt) rec.updatedAt = uAt;
      }

      // 3. Levels (attach levels made to their authors & capture authors without Saves/Users rows)
      const levelSummaries = [];
      for (let i = 0; i < allLevels.length; i++) {
        const lv = allLevels[i];
        const summary = {
          uid: String(lv.uid),
          title: String(lv.title || 'Untitled'),
          author: String(lv.author || 'Player'),
          difficulty: String(lv.difficulty || 'Unrated'),
          requestedDifficulty: String(lv.requestedDifficulty || 'Medium'),
          adminRated: !!lv.adminRated,
          adminRatedBy: String(lv.adminRatedBy || ''),
          postedAt: Number(lv.postedAt) || 0,
          ratingSum: Number(lv.ratingSum) || 0,
          ratingCount: Number(lv.ratingCount) || 0
        };
        levelSummaries.push(summary);
        const aKey = normalizeName_(lv.author);
        if (aKey) {
          const rec = ensureUser_(aKey, lv.author, '');
          rec.levelsMade.push(summary);
          rec.levelsMadeCount = rec.levelsMade.length;
          if ((Number(lv.postedAt) || 0) > rec.updatedAt) {
            rec.updatedAt = Number(lv.postedAt) || rec.updatedAt;
          }
        }
      }

      // 4. Attach ban statuses (also surface any banned keys not yet in other tabs)
      Object.keys(bannedMap.byName).forEach(function (bKey) {
        const bInfo = bannedMap.byName[bKey];
        if (!byKey[bKey]) {
          ensureUser_(bKey, (bInfo && bInfo.displayName) || bKey, bInfo ? bInfo.ownerToken : '');
        } else if (bInfo && bInfo.displayName && (!byKey[bKey].username || byKey[bKey].username === bKey)) {
          byKey[bKey].username = bInfo.displayName;
        }
      });

      const pendingRequests = getPendingAdminLevelRequests_();
      const pendingByUser = {};
      pendingRequests.forEach(function (req) {
        if (!req.fromKey) return;
        if (!pendingByUser[req.fromKey]) pendingByUser[req.fromKey] = [];
        pendingByUser[req.fromKey].push(req);
      });

      const usersList = Object.keys(byKey).map(function (k) {
        const rec = byKey[k];
        const ban = isBanned_(rec.nameKey, rec.ownerToken, bannedMap);
        const lk = locksMap[rec.nameKey] || { lockName: false, lockPin: false, chatBlocked: false };
        const pres = presenceMap[rec.nameKey];
        const lastSeenAt = Math.max(Number(pres && pres.lastSeenAt) || 0, Number(rec.updatedAt) || 0);
        rec.banned = !!ban.banned;
        rec.banReason = ban.reason || '';
        rec.bannedAt = ban.bannedAt || 0;
        rec.isOwnerAdmin = rec.nameKey === ADMIN_NAME_KEY_;
        rec.adminRole = !rec.banned ? getAdminRole_(rec.nameKey, adminsMap) : '';
        rec.isAdmin = !!rec.adminRole;
        if (includePins && rec.adminRole === 'ultimate' && !rec.isOwnerAdmin) {
          const admInfo = adminsMap[rec.nameKey];
          rec.adminTabPasscode = (admInfo && admInfo.tabPasscode) ? String(admInfo.tabPasscode) : '';
          rec.hasTabPasscode = !!rec.adminTabPasscode;
        } else {
          rec.adminTabPasscode = '';
          rec.hasTabPasscode = false;
        }
        rec.lockName = !rec.isOwnerAdmin && !!lk.lockName;
        rec.lockPin = !rec.isOwnerAdmin && !!lk.lockPin;
        rec.chatBlocked = !rec.isOwnerAdmin && !!lk.chatBlocked;
        rec.versusBlocked = !rec.isOwnerAdmin && !!lk.versusBlocked;
        rec.lastSeenAt = lastSeenAt;
        rec.isOnline = lastSeenAt > 0 && (nowTs - lastSeenAt) <= ONLINE_WINDOW_MS;
        rec.deleted = false;
        rec.history = historyMap[rec.nameKey] || { wasBannedAndUnbanned: false, wasDeletedAndRestored: false, events: [] };
        rec.levelsMade.sort(function (a, b) { return (b.postedAt || 0) - (a.postedAt || 0); });
        rec.pendingLevelRequests = pendingByUser[rec.nameKey] || [];
        return rec;
      });

      // 5. Append Deleted Accounts that no longer have active data
      const deletedMap = getDeletedAccountsMap_();
      Object.keys(deletedMap).forEach(function (dKey) {
        if (!byKey[dKey]) {
          const d = deletedMap[dKey];
          usersList.push({
            nameKey: dKey,
            username: 'Deleted Account',
            originalUsername: d.originalUsername || dKey,
            deleted: true,
            deletedAt: d.deletedAt || 0,
            deletedBy: d.deletedBy || '',
            hasPin: false,
            ownerToken: '',
            hasCloudSave: false,
            updatedAt: d.deletedAt || 0,
            banned: false,
            banReason: '',
            isOwnerAdmin: false,
            isAdmin: false,
            history: historyMap[dKey] || { wasBannedAndUnbanned: false, wasDeletedAndRestored: false, events: [] },
            aura: 0,
            currentLevel: 1,
            currentFloor: 1,
            citadelBeaten: 0,
            playerLevelsBeaten: 0,
            totalLevelsBeaten: 0,
            achievementsCount: 0,
            unlockedAchievementIds: [],
            levelsMadeCount: 0,
            levelsMade: [],
            shop: { equipped: 'default', solidColor: '#1ee3cf', solidHue: 174, selectedBossSkin: 'boss_kid', selectedMemeId: 'm1', customUploadDataUrl: '' }
          });
        }
      });

      usersList.sort(function (a, b) {
        if (a.deleted !== b.deleted) return a.deleted ? 1 : -1;
        if (a.isOwnerAdmin) return -1;
        if (b.isOwnerAdmin) return 1;
        if (a.isOnline !== b.isOnline) return a.isOnline ? -1 : 1;
        if (a.isAdmin !== b.isAdmin) return a.isAdmin ? -1 : 1;
        if (a.banned !== b.banned) return a.banned ? -1 : 1;
        if ((b.lastSeenAt || b.updatedAt || 0) !== (a.lastSeenAt || a.updatedAt || 0)) {
          return (b.lastSeenAt || b.updatedAt || 0) - (a.lastSeenAt || a.updatedAt || 0);
        }
        return a.username.localeCompare(b.username);
      });

      levelSummaries.sort(function (a, b) { return (b.postedAt || 0) - (a.postedAt || 0); });
      const deletedLevels = getDeletedLevelsSummaries_();

      return jsonOut_({
        ok: true,
        serverTime: nowTs,
        chatEnabled: isGlobalChatEnabled_(),
        callerAdminRole: auth.adminRole,
        callerIsUltimate: !!auth.isUltimate,
        users: usersList,
        levels: levelSummaries,
        deletedLevels: deletedLevels
      });
    }

    if (body.action === 'adminLoginAs') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetKey = normalizeName_(body.targetNameKey);
      const targetTok = String(body.targetOwnerToken || '').trim();
      const targetUsername = String(body.targetUsername || '').trim();

      const savesSh = getSavesSheet_();
      const saveRows = savesSh.getDataRange().getValues();
      const idx = findSaveRowIndex_(saveRows, targetKey, targetTok);
      if (idx >= 1) {
        const rUser = String(saveRows[idx][1] || targetUsername || targetKey).trim();
        const rPin = String(saveRows[idx][2] || '').trim();
        const rTok = String(saveRows[idx][3] || targetTok || ('adm_' + Date.now())).trim();
        const rJson = saveRows[idx][5];
        let sd = null;
        try { sd = rJson ? JSON.parse(rJson) : null; } catch (_) { sd = null; }
        if (!sd || typeof sd !== 'object') sd = buildStarterSaveData_(rUser, rTok, '');
        if (sd.account && typeof sd.account === 'object') {
          sd.account.pin = '';
        }
        const rKeyNorm = normalizeName_(rUser);
        const targetRole = getAdminRole_(rKeyNorm);
        return jsonOut_({
          ok: true,
          username: rUser,
          nameKey: rKeyNorm,
          pin: '',
          ownerToken: rTok,
          isAdmin: !!targetRole,
          adminRole: targetRole,
          hasCloudSave: true,
          saveData: sd
        });
      }

      // Check Users sheet for displayName/ownerToken
      let uName = targetUsername || targetKey;
      let uTok = targetTok;
      const usersSh = getUsersSheet_();
      const userRows = usersSh.getDataRange().getValues();
      for (let i = 1; i < userRows.length; i++) {
        if (normalizeName_(userRows[i][0]) === targetKey) {
          if (userRows[i][1]) uName = String(userRows[i][1]).trim();
          if (userRows[i][2]) uTok = String(userRows[i][2]).trim();
          break;
        }
      }
      if (!uTok) uTok = 'adm_' + Date.now();
      const uKeyNorm = normalizeName_(uName);
      const uRole = getAdminRole_(uKeyNorm);
      return jsonOut_({
        ok: true,
        username: uName,
        nameKey: uKeyNorm,
        pin: '',
        ownerToken: uTok,
        isAdmin: !!uRole,
        adminRole: uRole,
        hasCloudSave: false,
        saveData: buildStarterSaveData_(uName, uTok, '')
      });
    }

    if (body.action === 'adminSetPin') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetKey = normalizeName_(body.targetNameKey || body.targetUsername);
      const targetUser = String(body.targetUsername || body.targetNameKey || '').trim();
      const targetTok = String(body.targetOwnerToken || '').trim();
      const newPin = String(body.newPin || '').trim();
      if (!targetKey) return jsonOut_({ ok: false, error: 'invalid_target' });
      if (isAdminUserKey_(targetKey) && !newPin) {
        return jsonOut_({ ok: false, error: 'admin_pin_required' });
      }

      const savesSh = getSavesSheet_();
      const saveRows = savesSh.getDataRange().getValues();
      const idx = findSaveRowIndex_(saveRows, targetKey, targetTok);
      if (idx >= 1) {
        const rUser = String(saveRows[idx][1] || targetUser || targetKey).trim();
        const rTok = String(saveRows[idx][3] || targetTok || ('adm_' + Date.now())).trim();
        let sd = null;
        try { sd = saveRows[idx][5] ? JSON.parse(saveRows[idx][5]) : null; } catch (_) { sd = null; }
        if (!sd || typeof sd !== 'object') sd = buildStarterSaveData_(rUser, rTok, newPin);
        if (!sd.account || typeof sd.account !== 'object') sd.account = {};
        sd.account.username = rUser;
        sd.account.ownerToken = rTok;
        sd.account.pin = newPin;
        sd.savedAt = Date.now();
        const rawJson = JSON.stringify(sd);
        if (rawJson.length > MAX_CELL_CHARS_) return jsonOut_({ ok: false, error: 'payload_too_large' });
        savesSh.getRange(idx + 1, 3).setNumberFormat('@');
        savesSh.getRange(idx + 1, 1, 1, 6).setValues([[targetKey, rUser, newPin, rTok, Date.now(), rawJson]]);
        // Sync any duplicate rows for this same username so PIN stays 100% consistent
        for (let di = 1; di < saveRows.length; di++) {
          if (di !== idx && normalizeName_(saveRows[di][0]) === targetKey) {
            savesSh.getRange(di + 1, 3).setNumberFormat('@').setValue(newPin);
          }
        }
        return jsonOut_({ ok: true, pin: newPin });
      }

      const tok = targetTok || ('adm_' + Date.now());
      const sd = buildStarterSaveData_(targetUser || targetKey, tok, newPin);
      savesSh.appendRow([targetKey, targetUser || targetKey, newPin, tok, Date.now(), JSON.stringify(sd)]);
      return jsonOut_({ ok: true, pin: newPin });
    }

    if (body.action === 'adminSetIcon') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetKey = normalizeName_(body.targetNameKey || body.targetUsername);
      const targetUser = String(body.targetUsername || body.targetNameKey || '').trim();
      const targetTok = String(body.targetOwnerToken || '').trim();
      const patch = body.shopPatch;
      if (!targetKey || !patch || typeof patch !== 'object') {
        return jsonOut_({ ok: false, error: 'invalid_target' });
      }

      const savesSh = getSavesSheet_();
      const saveRows = savesSh.getDataRange().getValues();
      const idx = findSaveRowIndex_(saveRows, targetKey, targetTok);
      let rUser = targetUser || targetKey;
      let rPin = '';
      let rTok = targetTok || ('adm_' + Date.now());
      let sd = null;

      if (idx >= 1) {
        rUser = String(saveRows[idx][1] || rUser).trim();
        rPin = String(saveRows[idx][2] || '').trim();
        rTok = String(saveRows[idx][3] || rTok).trim();
        try { sd = saveRows[idx][5] ? JSON.parse(saveRows[idx][5]) : null; } catch (_) { sd = null; }
      }
      if (!sd || typeof sd !== 'object') sd = buildStarterSaveData_(rUser, rTok, rPin);
      if (!sd.shop || typeof sd.shop !== 'object') sd.shop = { totalAura: 0, owned: ['default'], equipped: 'default' };
      if (!Array.isArray(sd.shop.owned)) sd.shop.owned = ['default'];

      if (patch.equipped) {
        sd.shop.equipped = String(patch.equipped);
        if (sd.shop.owned.indexOf(sd.shop.equipped) < 0) {
          sd.shop.owned.push(sd.shop.equipped);
        }
      }
      if (typeof patch.solidColor === 'string' && patch.solidColor) sd.shop.solidColor = patch.solidColor;
      if (typeof patch.solidHue === 'number') sd.shop.solidHue = patch.solidHue;
      if (typeof patch.selectedBossSkin === 'string' && patch.selectedBossSkin) sd.shop.selectedBossSkin = patch.selectedBossSkin;
      if (typeof patch.selectedMemeId === 'string' && patch.selectedMemeId) sd.shop.selectedMemeId = patch.selectedMemeId;
      if (typeof patch.customUploadDataUrl === 'string') sd.shop.customUploadDataUrl = patch.customUploadDataUrl;
      if (typeof patch.customDrawDataUrl === 'string') sd.shop.customDrawDataUrl = patch.customDrawDataUrl;
      sd.savedAt = Date.now();

      const rawJson = JSON.stringify(sd);
      if (rawJson.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'payload_too_large' });
      }
      if (idx >= 1) {
        savesSh.getRange(idx + 1, 1, 1, 6).setValues([[targetKey, rUser, rPin, rTok, Date.now(), rawJson]]);
      } else {
        savesSh.appendRow([targetKey, rUser, rPin, rTok, Date.now(), rawJson]);
      }
      return jsonOut_({ ok: true, shop: sd.shop });
    }

    if (body.action === 'adminAddAura') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetKey = normalizeName_(body.targetNameKey || body.targetUsername);
      const targetUser = String(body.targetUsername || body.targetNameKey || '').trim();
      const targetTok = String(body.targetOwnerToken || '').trim();
      const rawAmount = Number(body.amount);
      if (!targetKey || !isFinite(rawAmount)) {
        return jsonOut_({ ok: false, error: 'invalid_amount' });
      }
      const addAmount = Math.round(rawAmount);
      if (addAmount === 0) {
        return jsonOut_({ ok: false, error: 'zero_amount' });
      }

      const savesSh = getSavesSheet_();
      const saveRows = savesSh.getDataRange().getValues();
      const idx = findSaveRowIndex_(saveRows, targetKey, targetTok);
      let rUser = targetUser || targetKey;
      let rPin = '';
      let rTok = targetTok || ('adm_' + Date.now());
      let sd = null;

      if (idx >= 1) {
        rUser = String(saveRows[idx][1] || rUser).trim();
        rPin = String(saveRows[idx][2] || '').trim();
        rTok = String(saveRows[idx][3] || rTok).trim();
        try { sd = saveRows[idx][5] ? JSON.parse(saveRows[idx][5]) : null; } catch (_) { sd = null; }
      }
      if (!sd || typeof sd !== 'object') sd = buildStarterSaveData_(rUser, rTok, rPin);
      if (!sd.shop || typeof sd.shop !== 'object') sd.shop = { totalAura: 0, owned: ['default'], equipped: 'default' };
      if (!sd.progress || typeof sd.progress !== 'object') {
        sd.progress = { maxUnlockedIdx: 0, highestFloor: 1, hasMasterKey: false, ultimateExitCompleted: false };
      }

      const prevAura = Math.max(0, Math.min(MAX_AURA_CAP_, Math.round(Number(sd.shop.totalAura) || 0)));
      const nextAura = Math.max(0, Math.min(MAX_AURA_CAP_, prevAura + addAmount));
      const nowTs = Date.now();
      sd.shop.totalAura = nextAura;
      sd.adminSyncAt = nowTs;
      sd.savedAt = nowTs;

      const rawJson = JSON.stringify(sd);
      if (rawJson.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'payload_too_large' });
      }
      if (idx >= 1) {
        savesSh.getRange(idx + 1, 1, 1, 6).setValues([[targetKey, rUser, rPin, rTok, nowTs, rawJson]]);
      } else {
        savesSh.appendRow([targetKey, rUser, rPin, rTok, nowTs, rawJson]);
      }
      writeAdminSyncMeta_(targetKey, sd, 'aura');
      invalidatePublicPlayersCache_();
      return jsonOut_({ ok: true, aura: nextAura, added: addAmount, adminSyncAt: nowTs });
    }

    if (body.action === 'adminSetLevel') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetKey = normalizeName_(body.targetNameKey || body.targetUsername);
      const targetUser = String(body.targetUsername || body.targetNameKey || '').trim();
      const targetTok = String(body.targetOwnerToken || '').trim();
      const rawLevel = Math.round(Number(body.level));
      if (!targetKey || !isFinite(rawLevel) || rawLevel < 1 || rawLevel > 68) {
        return jsonOut_({ ok: false, error: 'invalid_level' });
      }

      const savesSh = getSavesSheet_();
      const saveRows = savesSh.getDataRange().getValues();
      const idx = findSaveRowIndex_(saveRows, targetKey, targetTok);
      let rUser = targetUser || targetKey;
      let rPin = '';
      let rTok = targetTok || ('adm_' + Date.now());
      let sd = null;

      if (idx >= 1) {
        rUser = String(saveRows[idx][1] || rUser).trim();
        rPin = String(saveRows[idx][2] || '').trim();
        rTok = String(saveRows[idx][3] || rTok).trim();
        try { sd = saveRows[idx][5] ? JSON.parse(saveRows[idx][5]) : null; } catch (_) { sd = null; }
      }
      if (!sd || typeof sd !== 'object') sd = buildStarterSaveData_(rUser, rTok, rPin);
      if (!sd.shop || typeof sd.shop !== 'object') sd.shop = { totalAura: 0, owned: ['default'], equipped: 'default' };
      if (!sd.progress || typeof sd.progress !== 'object') {
        sd.progress = { maxUnlockedIdx: 0, highestFloor: 1, hasMasterKey: false, ultimateExitCompleted: false };
      }

      const targetIdx = rawLevel - 1;
      const targetFloor = Math.min(7, Math.floor(targetIdx / 10) + 1);
      const nowTs = Date.now();
      sd.progress.maxUnlockedIdx = targetIdx;
      sd.progress.highestFloor = targetFloor;
      if (rawLevel >= 68) {
        sd.progress.hasMasterKey = true;
        sd.progress.ultimateExitCompleted = false;
      } else {
        sd.progress.ultimateExitCompleted = false;
      }
      sd.levelIdx = targetIdx;
      sd.adminSyncAt = nowTs;
      sd.savedAt = nowTs;

      const rawJson = JSON.stringify(sd);
      if (rawJson.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'payload_too_large' });
      }
      if (idx >= 1) {
        savesSh.getRange(idx + 1, 1, 1, 6).setValues([[targetKey, rUser, rPin, rTok, nowTs, rawJson]]);
      } else {
        savesSh.appendRow([targetKey, rUser, rPin, rTok, nowTs, rawJson]);
      }
      writeAdminSyncMeta_(targetKey, sd, 'level');
      invalidatePublicPlayersCache_();
      return jsonOut_({
        ok: true,
        currentLevel: rawLevel,
        currentFloor: targetFloor,
        maxUnlockedIdx: targetIdx,
        hasMasterKey: !!sd.progress.hasMasterKey,
        ultimateExitCompleted: !!sd.progress.ultimateExitCompleted,
        adminSyncAt: nowTs
      });
    }

    if (body.action === 'adminGiveAchievement') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetKey = normalizeName_(body.targetNameKey || body.targetUsername);
      const targetUser = String(body.targetUsername || body.targetNameKey || '').trim();
      const targetTok = String(body.targetOwnerToken || '').trim();
      const mode = String(body.mode || 'add').toLowerCase() === 'remove' ? 'remove' : 'add';
      const rawList = Array.isArray(body.achievements)
        ? body.achievements
        : (body.achievement && typeof body.achievement === 'object' ? [body.achievement] : []);
      if (!targetKey || rawList.length === 0) {
        return jsonOut_({ ok: false, error: 'invalid_achievements' });
      }

      const savesSh = getSavesSheet_();
      const saveRows = savesSh.getDataRange().getValues();
      const idx = findSaveRowIndex_(saveRows, targetKey, targetTok);
      let rUser = targetUser || targetKey;
      let rPin = '';
      let rTok = targetTok || ('adm_' + Date.now());
      let sd = null;

      if (idx >= 1) {
        rUser = String(saveRows[idx][1] || rUser).trim();
        rPin = String(saveRows[idx][2] || '').trim();
        rTok = String(saveRows[idx][3] || rTok).trim();
        try { sd = saveRows[idx][5] ? JSON.parse(saveRows[idx][5]) : null; } catch (_) { sd = null; }
      }
      if (!sd || typeof sd !== 'object') sd = buildStarterSaveData_(rUser, rTok, rPin);
      if (!sd.achievements || typeof sd.achievements !== 'object') {
        sd.achievements = { unlocked: {}, beatenBosses: [], beatenByDiff: {}, levelsMadeTotal: 0, levelsRatedTotal: 0, citadelCompleted: false, adminRevoked: [] };
      }
      if (!sd.achievements.unlocked || typeof sd.achievements.unlocked !== 'object') {
        sd.achievements.unlocked = {};
      }
      if (!Array.isArray(sd.achievements.beatenBosses)) sd.achievements.beatenBosses = [];
      if (!Array.isArray(sd.achievements.adminRevoked)) sd.achievements.adminRevoked = [];
      const revokedSet = new Set(sd.achievements.adminRevoked.map(String));

      const nowTs = Date.now();
      let addedCount = 0;
      let removedCount = 0;
      const addedList = [];
      const removedIds = [];

      for (let i = 0; i < rawList.length && i < 200; i++) {
        const item = rawList[i];
        if (!item) continue;
        const aid = typeof item === 'string'
          ? String(item).trim().slice(0, 80)
          : String(item.id || '').trim().slice(0, 80);
        if (!aid) continue;

        if (mode === 'remove') {
          if (sd.achievements.unlocked[aid]) {
            delete sd.achievements.unlocked[aid];
            removedCount++;
            removedIds.push(aid);
          }
          // Clean underlying progress flag if resetting a boss/citadel/rate achievement
          const bossMatch = /^boss_(\d+)$/.exec(aid);
          if (bossMatch) {
            const bLvl = Number(bossMatch[1]);
            sd.achievements.beatenBosses = sd.achievements.beatenBosses.filter(function (x) { return Number(x) !== bLvl; });
          } else if (aid === 'citadel_complete') {
            sd.achievements.citadelCompleted = false;
          } else if (aid === 'rate_1') {
            sd.achievements.levelsRatedTotal = 0;
          }
          revokedSet.add(aid);
        } else {
          const atitle = String((item && item.title) || aid).trim().slice(0, 100);
          const adesc = String((item && item.desc) || 'Granted for free by Ultimate Admin.').trim().slice(0, 180);
          revokedSet.delete(aid);
          if (!sd.achievements.unlocked[aid]) {
            sd.achievements.unlocked[aid] = {
              title: atitle,
              desc: adesc,
              unlockedAt: nowTs,
              grantedByAdmin: true
            };
            addedCount++;
            addedList.push({ id: aid, title: atitle, desc: adesc, unlockedAt: nowTs, grantedByAdmin: true });
          }
        }
      }

      sd.achievements.adminRevoked = Array.from(revokedSet);
      sd.adminSyncAt = nowTs;
      sd.savedAt = nowTs;

      const rawJson = JSON.stringify(sd);
      if (rawJson.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'payload_too_large' });
      }
      if (idx >= 1) {
        savesSh.getRange(idx + 1, 1, 1, 6).setValues([[targetKey, rUser, rPin, rTok, nowTs, rawJson]]);
      } else {
        savesSh.appendRow([targetKey, rUser, rPin, rTok, nowTs, rawJson]);
      }
      writeAdminSyncMeta_(targetKey, sd, 'achievements');
      invalidatePublicPlayersCache_();
      const allIds = Object.keys(sd.achievements.unlocked);
      return jsonOut_({
        ok: true,
        mode: mode,
        addedCount: addedCount,
        removedCount: removedCount,
        added: addedList,
        removedIds: removedIds,
        unlockedCount: allIds.length,
        unlockedIds: allIds,
        unlockedMap: sd.achievements.unlocked,
        adminRevoked: sd.achievements.adminRevoked,
        adminSyncAt: nowTs
      });
    }

    if (body.action === 'adminBan') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetKey = normalizeName_(body.targetNameKey || body.targetUsername);
      const targetDisplay = String(body.targetUsername || body.targetNameKey || targetKey).trim() || targetKey;
      const targetTok = String(body.targetOwnerToken || '').trim();
      const shouldBan = !!body.ban;
      const reason = String(body.reason || 'Banned by Admin').trim() || 'Banned by Admin';

      if (!targetKey && !targetTok) return jsonOut_({ ok: false, error: 'invalid_target' });
      if (targetKey === ADMIN_NAME_KEY_) return jsonOut_({ ok: false, error: 'cannot_ban_admin' });

      const banSh = getBannedSheet_();
      const rows = banSh.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        const rKey = normalizeName_(rows[i][0]);
        if (targetKey && rKey === targetKey) {
          banSh.deleteRow(i + 1);
        }
      }
      let purged = null;
      if (shouldBan) {
        banSh.appendRow([targetKey, '', Date.now(), reason, targetDisplay]);
        logAccountHistory_(targetKey, 'banned', auth.adminKey || normalizeName_(body.adminUser), reason);
        // Permanently erase EVERY trace of this user: levels, chat messages, groups, collabs, saves, presence, ratings, notifications
        purged = purgeBannedUserTraces_(targetKey);
      } else {
        logAccountHistory_(targetKey, 'unbanned', auth.adminKey || normalizeName_(body.adminUser), '');
        invalidatePublicPlayersCache_();
      }
      return jsonOut_({ ok: true, banned: shouldBan, purged: purged });
    }

    if (body.action === 'adminSetAdmin') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetKey = normalizeName_(body.targetNameKey || body.targetUsername);
      let nextRole = '';
      if (typeof body.adminRole === 'string') {
        const rr = body.adminRole.trim().toLowerCase();
        if (rr === 'basic' || rr === 'ultimate') nextRole = rr;
      } else if (body.isAdmin) {
        nextRole = 'ultimate';
      }
      if (!targetKey) return jsonOut_({ ok: false, error: 'invalid_target' });
      if (targetKey === ADMIN_NAME_KEY_ && !nextRole) {
        return jsonOut_({ ok: false, error: 'cannot_demote_owner' });
      }

      const admSh = getAdminsSheet_();
      const admRows = admSh.getDataRange().getValues();
      let existingTabPass = '';
      for (let i = admRows.length - 1; i >= 1; i--) {
        if (normalizeName_(admRows[i][0]) === targetKey) {
          if (!existingTabPass && admRows[i][4]) existingTabPass = String(admRows[i][4]).trim();
          admSh.deleteRow(i + 1);
        }
      }
      const providedTabPass = (typeof body.tabPasscode === 'string') ? body.tabPasscode.trim() : '';
      const finalTabPass = nextRole === 'ultimate' ? (providedTabPass || existingTabPass) : '';
      if (nextRole && targetKey !== ADMIN_NAME_KEY_) {
        admSh.appendRow([targetKey, auth.adminKey || normalizeName_(body.adminUser), Date.now(), nextRole, finalTabPass]);
      }
      invalidatePublicPlayersCache_();
      const finalRole = targetKey === ADMIN_NAME_KEY_ ? 'owner' : nextRole;
      return jsonOut_({
        ok: true,
        isAdmin: !!finalRole,
        adminRole: finalRole,
        adminTabPasscode: finalRole === 'ultimate' ? finalTabPass : '',
        hasTabPasscode: finalRole === 'ultimate' && !!finalTabPass
      });
    }

    if (body.action === 'adminDeleteAccount') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetKey = normalizeName_(body.targetNameKey || body.targetUsername);
      const targetUser = String(body.targetUsername || body.targetNameKey || '').trim();
      const targetTok = String(body.targetOwnerToken || '').trim();
      if (!targetKey) return jsonOut_({ ok: false, error: 'invalid_target' });
      if (targetKey === ADMIN_NAME_KEY_) return jsonOut_({ ok: false, error: 'cannot_delete_owner' });

      // 1. Archive & Delete from Saves (match strictly by nameKey so sibling accounts on the same device are never affected)
      let archivedPin = '';
      let archivedToken = targetTok;
      let archivedSaveJson = '';
      let archivedDisplayName = targetUser || targetKey;
      let wasAdmin = false;

      const savesSh = getSavesSheet_();
      const saveRows = savesSh.getDataRange().getValues();
      for (let i = saveRows.length - 1; i >= 1; i--) {
        const rKey = normalizeName_(saveRows[i][0] || saveRows[i][1]);
        if (rKey === targetKey) {
          if (!archivedDisplayName && saveRows[i][1]) archivedDisplayName = String(saveRows[i][1]).trim();
          if (!archivedPin && saveRows[i][2]) archivedPin = String(saveRows[i][2]).trim();
          if (!archivedToken && saveRows[i][3]) archivedToken = String(saveRows[i][3]).trim();
          if (!archivedSaveJson && saveRows[i][5]) archivedSaveJson = String(saveRows[i][5]);
          savesSh.deleteRow(i + 1);
        }
      }

      // 2. Delete from Users (match strictly by nameKey)
      const usersSh = getUsersSheet_();
      const userRows = usersSh.getDataRange().getValues();
      for (let i = userRows.length - 1; i >= 1; i--) {
        const rKey = normalizeName_(userRows[i][0] || userRows[i][1]);
        if (rKey === targetKey) {
          if ((!archivedDisplayName || archivedDisplayName === targetKey) && userRows[i][1]) {
            archivedDisplayName = String(userRows[i][1]).trim();
          }
          if (!archivedToken && userRows[i][2]) archivedToken = String(userRows[i][2]).trim();
          usersSh.deleteRow(i + 1);
        }
      }

      // 3. Delete from Admins
      const admSh = getAdminsSheet_();
      const admRows = admSh.getDataRange().getValues();
      for (let i = admRows.length - 1; i >= 1; i--) {
        if (normalizeName_(admRows[i][0]) === targetKey) {
          const rRole = String(admRows[i][3] || '').trim().toLowerCase();
          wasAdmin = rRole === 'basic' ? 'basic' : 'ultimate';
          admSh.deleteRow(i + 1);
        }
      }

      // 4. Delete from Banned (match strictly by nameKey)
      const banSh = getBannedSheet_();
      const banRows = banSh.getDataRange().getValues();
      for (let i = banRows.length - 1; i >= 1; i--) {
        const rKey = normalizeName_(banRows[i][0]);
        if (rKey === targetKey) {
          banSh.deleteRow(i + 1);
        }
      }

      // 5. Archive & Delete all Levels authored by this account
      const levelsSh = getLevelsSheet_();
      const levelRows = levelsSh.getDataRange().getValues();
      let deletedLevelsCount = 0;
      for (let i = levelRows.length - 1; i >= 1; i--) {
        const rowAuthor = normalizeName_(levelRows[i][2]);
        if (rowAuthor === targetKey) {
          archiveLevelRow_(levelRows[i], auth.adminKey || normalizeName_(body.adminUser));
          levelsSh.deleteRow(i + 1);
          deletedLevelsCount++;
        }
      }

      // 6. Record in DeletedAccounts with full backup so Admin can restore it anytime
      const delSh = getDeletedAccountsSheet_();
      const delRows = delSh.getDataRange().getValues();
      for (let i = delRows.length - 1; i >= 1; i--) {
        if (normalizeName_(delRows[i][0]) === targetKey) {
          delSh.deleteRow(i + 1);
        }
      }
      delSh.appendRow([
        targetKey,
        archivedDisplayName || targetKey,
        auth.adminKey || normalizeName_(body.adminUser),
        Date.now(),
        archivedPin,
        archivedToken,
        archivedSaveJson,
        wasAdmin
      ]);
      logAccountHistory_(targetKey, 'deleted', auth.adminKey || normalizeName_(body.adminUser), deletedLevelsCount ? (deletedLevelsCount + ' levels archived') : '');

      // 7. Purge EVERY remaining trace (chat messages, voice chunks, groups, friends lists, collabs, ratings, presence, notifications, stats cache)
      const purged = purgeBannedUserTraces_(targetKey, { preserveDeletedAccountRow: true, preserveArchivedLevels: true });

      return jsonOut_({ ok: true, deletedLevelsCount: deletedLevelsCount, purged: purged });
    }

    if (body.action === 'adminRestoreAccount') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetKey = normalizeName_(body.targetNameKey || body.targetUsername);
      if (!targetKey) return jsonOut_({ ok: false, error: 'invalid_target' });

      const delSh = getDeletedAccountsSheet_();
      const delRows = delSh.getDataRange().getValues();
      let foundIdx = -1;
      for (let i = delRows.length - 1; i >= 1; i--) {
        if (normalizeName_(delRows[i][0]) === targetKey) {
          foundIdx = i;
          break;
        }
      }
      if (foundIdx < 1) return jsonOut_({ ok: false, error: 'not_found' });

      const rec = delRows[foundIdx];
      const origUser = String(rec[1] || targetKey).trim();
      const origPin = String(rec[4] || '').trim();
      const origTok = String(rec[5] || '').trim() || ('restored_' + Date.now());
      const origSaveJson = String(rec[6] || '');
      const wasAdminRaw = String(rec[7] || '').trim().toLowerCase();
      const restoredAdminRole = (wasAdminRaw === 'basic') ? 'basic' : ((rec[7] === true || wasAdminRaw === 'true' || wasAdminRaw === 'ultimate') ? 'ultimate' : '');

      // 1. Restore to Users if not already present
      const usersSh = getUsersSheet_();
      const userRows = usersSh.getDataRange().getValues();
      let hasUserRow = false;
      for (let i = 1; i < userRows.length; i++) {
        if (normalizeName_(userRows[i][0]) === targetKey) { hasUserRow = true; break; }
      }
      if (!hasUserRow) {
        usersSh.appendRow([targetKey, origUser, origTok, Date.now()]);
      }

      // 2. Restore to Saves if we have archived saveJson (or pin) and no existing row
      const savesSh = getSavesSheet_();
      const saveRows = savesSh.getDataRange().getValues();
      let hasSaveRow = false;
      for (let i = 1; i < saveRows.length; i++) {
        if (normalizeName_(saveRows[i][0]) === targetKey) { hasSaveRow = true; break; }
      }
      if (!hasSaveRow && (origSaveJson || origPin)) {
        const jsonToWrite = origSaveJson || JSON.stringify(buildStarterSaveData_(origUser, origTok, origPin));
        savesSh.appendRow([targetKey, origUser, origPin, origTok, Date.now(), jsonToWrite]);
      }

      // 3. Restore Admin role if they were previously an Admin
      if (restoredAdminRole && targetKey !== ADMIN_NAME_KEY_) {
        const admSh = getAdminsSheet_();
        const admRows = admSh.getDataRange().getValues();
        let hasAdm = false;
        for (let i = 1; i < admRows.length; i++) {
          if (normalizeName_(admRows[i][0]) === targetKey) { hasAdm = true; break; }
        }
        if (!hasAdm) admSh.appendRow([targetKey, auth.adminKey || normalizeName_(body.adminUser), Date.now(), restoredAdminRole]);
      }

      // 4. Restore any archived levels authored by this account
      const delLvlSh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DeletedLevels');
      let restoredLevelsCount = 0;
      if (delLvlSh) {
        const dlRows = delLvlSh.getDataRange().getValues();
        const levelsSh = getLevelsSheet_();
        const liveRows = levelsSh.getDataRange().getValues();
        const liveUids = {};
        for (let i = 1; i < liveRows.length; i++) {
          if (liveRows[i][0]) liveUids[String(liveRows[i][0])] = true;
        }
        for (let i = dlRows.length - 1; i >= 1; i--) {
          if (normalizeName_(dlRows[i][2]) === targetKey) {
            const uid = String(dlRows[i][0]);
            if (uid && !liveUids[uid] && dlRows[i][8]) {
              levelsSh.appendRow([
                uid, dlRows[i][1], dlRows[i][2], dlRows[i][3],
                dlRows[i][4], dlRows[i][5], dlRows[i][6], dlRows[i][7], dlRows[i][8]
              ]);
              liveUids[uid] = true;
              restoredLevelsCount++;
            }
            delLvlSh.deleteRow(i + 1);
          }
        }
      }

      // 5. Remove from DeletedAccounts
      removeDeletedAccountRecord_(targetKey);
      logAccountHistory_(targetKey, 'restored', auth.adminKey || normalizeName_(body.adminUser), restoredLevelsCount ? (restoredLevelsCount + ' levels restored') : '');
      invalidatePublicPlayersCache_();
      return jsonOut_({ ok: true, username: origUser, restoredLevelsCount: restoredLevelsCount });
    }

    if (body.action === 'adminRestoreLevel' && body.uid) {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetUid = String(body.uid);
      const delLvlSh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DeletedLevels');
      if (!delLvlSh) return jsonOut_({ ok: false, error: 'not_found' });
      const dlRows = delLvlSh.getDataRange().getValues();
      let foundIdx = -1;
      for (let i = dlRows.length - 1; i >= 1; i--) {
        if (String(dlRows[i][0]) === targetUid) {
          foundIdx = i;
          break;
        }
      }
      if (foundIdx < 1) return jsonOut_({ ok: false, error: 'not_found' });

      const row = dlRows[foundIdx];
      const levelsSh = getLevelsSheet_();
      const liveRows = levelsSh.getDataRange().getValues();
      let alreadyLive = false;
      for (let i = 1; i < liveRows.length; i++) {
        if (String(liveRows[i][0]) === targetUid) { alreadyLive = true; break; }
      }
      if (!alreadyLive) {
        levelsSh.appendRow([
          String(row[0]), row[1], row[2], row[3], row[4], row[5], row[6], row[7], row[8]
        ]);
      }
      for (let i = dlRows.length - 1; i >= 1; i--) {
        if (String(dlRows[i][0]) === targetUid) {
          delLvlSh.deleteRow(i + 1);
        }
      }
      return jsonOut_({
        ok: true,
        level: {
          uid: String(row[0]),
          title: String(row[1] || 'Untitled'),
          author: String(row[2] || 'Player'),
          difficulty: String(row[3] || 'Medium')
        }
      });
    }

    if (body.action === 'adminUnbanAll') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const banSh = getBannedSheet_();
      const rows = banSh.getDataRange().getValues();
      let unbannedCount = 0;
      const actor = auth.adminKey || normalizeName_(body.adminUser);
      for (let i = rows.length - 1; i >= 1; i--) {
        const bKey = normalizeName_(rows[i][0]);
        if (bKey) logAccountHistory_(bKey, 'unbanned', actor, 'Unbanned all');
        banSh.deleteRow(i + 1);
        unbannedCount++;
      }
      invalidatePublicPlayersCache_();
      return jsonOut_({ ok: true, unbannedCount: unbannedCount });
    }

    if (body.action === 'adminRateDifficulty' && body.uid) {
      const auth = verifyAdmin_(body.adminUser, body.adminPin);
      if (!auth.ok) return jsonOut_(auth);

      const targetUid = String(body.uid);
      const chosenDiff = normalizeDifficulty_(body.difficulty);
      const isRated = chosenDiff !== 'Unrated';
      const levelsSh = getLevelsSheet_();
      const rows = levelsSh.getDataRange().getValues();
      let updatedAny = false;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === targetUid) {
          let obj = {};
          try { obj = JSON.parse(rows[i][8] || '{}') || {}; } catch (_) { obj = {}; }
          if (!obj.requestedDifficulty) {
            const prev = String(rows[i][3] || obj.difficulty || 'Medium');
            obj.requestedDifficulty = prev.toLowerCase() !== 'unrated' ? prev : 'Medium';
          }
          obj.difficulty = chosenDiff;
          obj.adminRated = isRated;
          obj.adminRatedBy = isRated ? (auth.adminKey || normalizeName_(body.adminUser)) : '';
          obj.adminRatedAt = isRated ? Date.now() : 0;
          const updatedJson = JSON.stringify(obj);
          if (updatedJson.length > MAX_CELL_CHARS_) {
            return jsonOut_({ ok: false, error: 'payload_too_large' });
          }
          levelsSh.getRange(i + 1, 4).setValue(chosenDiff);
          levelsSh.getRange(i + 1, 9).setValue(updatedJson);
          updatedAny = true;
        }
      }
      if (!updatedAny) return jsonOut_({ ok: false, error: 'not_found' });
      invalidatePublicPlayersCache_();
      return jsonOut_({
        ok: true,
        uid: targetUid,
        difficulty: chosenDiff,
        adminRated: isRated,
        adminRatedBy: isRated ? (auth.adminKey || normalizeName_(body.adminUser)) : ''
      });
    }

    if (body.action === 'adminRenameLevel' && body.uid) {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetUid = String(body.uid).trim();
      const newTitle = String(body.newTitle || '').trim().replace(/\s+/g, ' ').slice(0, 60);
      if (!targetUid || !newTitle) {
        return jsonOut_({ ok: false, error: 'invalid_title' });
      }
      const levelsSh = getLevelsSheet_();
      const rows = levelsSh.getDataRange().getValues();
      let updatedAny = false;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === targetUid) {
          let obj = {};
          try { obj = JSON.parse(rows[i][8] || '{}') || {}; } catch (_) { obj = {}; }
          obj.title = newTitle;
          const updatedJson = JSON.stringify(obj);
          if (updatedJson.length > MAX_CELL_CHARS_) {
            return jsonOut_({ ok: false, error: 'payload_too_large' });
          }
          levelsSh.getRange(i + 1, 2).setValue(newTitle);
          levelsSh.getRange(i + 1, 9).setValue(updatedJson);
          updatedAny = true;
        }
      }
      if (!updatedAny) return jsonOut_({ ok: false, error: 'not_found' });
      invalidatePublicPlayersCache_();
      return jsonOut_({ ok: true, uid: targetUid, title: newTitle });
    }

    if (body.action === 'adminRenameUser') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const oldKey = normalizeName_(body.targetNameKey || body.targetUsername);
      const newName = String(body.newUsername || '').trim().replace(/\s+/g, ' ');
      const newKey = normalizeName_(newName);
      if (!oldKey || !newKey || !newName) return jsonOut_({ ok: false, error: 'invalid_target' });
      if (oldKey === ADMIN_NAME_KEY_) return jsonOut_({ ok: false, error: 'cannot_rename_owner' });
      if (newKey === ADMIN_NAME_KEY_) return jsonOut_({ ok: false, error: 'taken' });

      // Check collision if key actually changed (case-only change is always allowed!)
      if (newKey !== oldKey) {
        const savesCheck = getSavesSheet_().getDataRange().getValues();
        for (let i = 1; i < savesCheck.length; i++) {
          if (normalizeName_(savesCheck[i][0]) === newKey) return jsonOut_({ ok: false, error: 'taken' });
        }
        const usersCheck = getUsersSheet_().getDataRange().getValues();
        for (let i = 1; i < usersCheck.length; i++) {
          if (normalizeName_(usersCheck[i][0]) === newKey) return jsonOut_({ ok: false, error: 'taken' });
        }
      }

      // 1. Update Saves
      const savesSh = getSavesSheet_();
      const saveRows = savesSh.getDataRange().getValues();
      let updatedSave = false;
      for (let i = 1; i < saveRows.length; i++) {
        if (normalizeName_(saveRows[i][0] || saveRows[i][1]) === oldKey) {
          let sd = null;
          try { sd = saveRows[i][5] ? JSON.parse(saveRows[i][5]) : null; } catch (_) { sd = null; }
          if (sd && typeof sd === 'object') {
            if (!sd.account || typeof sd.account !== 'object') sd.account = {};
            sd.account.username = newName;
            const rawJson = JSON.stringify(sd);
            if (rawJson.length <= MAX_CELL_CHARS_) {
              savesSh.getRange(i + 1, 6).setValue(rawJson);
            }
          }
          savesSh.getRange(i + 1, 1, 1, 2).setValues([[newKey, newName]]);
          updatedSave = true;
        }
      }

      // 2. Update Users
      const usersSh = getUsersSheet_();
      const userRows = usersSh.getDataRange().getValues();
      let updatedUser = false;
      for (let i = 1; i < userRows.length; i++) {
        if (normalizeName_(userRows[i][0] || userRows[i][1]) === oldKey) {
          usersSh.getRange(i + 1, 1, 1, 2).setValues([[newKey, newName]]);
          updatedUser = true;
        }
      }
      if (!updatedUser && !updatedSave) {
        usersSh.appendRow([newKey, newName, String(body.targetOwnerToken || ('ren_' + Date.now())), Date.now()]);
      }

      // 3. Update Levels authored by oldKey
      const levelsSh = getLevelsSheet_();
      const lvRows = levelsSh.getDataRange().getValues();
      for (let i = 1; i < lvRows.length; i++) {
        if (normalizeName_(lvRows[i][2]) === oldKey) {
          levelsSh.getRange(i + 1, 3).setValue(newName);
          try {
            const obj = JSON.parse(lvRows[i][8] || '{}');
            if (obj && typeof obj === 'object') {
              obj.author = newName;
              const str = JSON.stringify(obj);
              if (str.length <= MAX_CELL_CHARS_) levelsSh.getRange(i + 1, 9).setValue(str);
            }
          } catch (_) {}
        }
      }

      // 4. Update Admins, Banned, AccountLocks, Presence, AccountHistory
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      ['Admins', 'Banned', 'AccountLocks', 'AccountHistory'].forEach(function (tabName) {
        const tsh = ss.getSheetByName(tabName);
        if (!tsh) return;
        const trows = tsh.getDataRange().getValues();
        for (let i = 1; i < trows.length; i++) {
          if (normalizeName_(trows[i][0]) === oldKey) {
            tsh.getRange(i + 1, 1).setValue(newKey);
          }
        }
      });
      const presSh = ss.getSheetByName('Presence');
      if (presSh) {
        const prows = presSh.getDataRange().getValues();
        for (let i = 1; i < prows.length; i++) {
          if (normalizeName_(prows[i][0]) === oldKey) {
            presSh.getRange(i + 1, 1, 1, 2).setValues([[newKey, newName]]);
          }
        }
      }
      const msgSh = ss.getSheetByName('Messages');
      if (msgSh) {
        const mrows = msgSh.getDataRange().getValues();
        for (let i = 1; i < mrows.length; i++) {
          const fk = normalizeName_(mrows[i][2]);
          const tk = normalizeName_(mrows[i][4]);
          if (fk === oldKey || tk === oldKey) {
            const nextFk = fk === oldKey ? newKey : fk;
            const nextFu = fk === oldKey ? newName : String(mrows[i][3] || '');
            const nextTk = tk === oldKey ? newKey : tk;
            const nextTu = tk === oldKey ? newName : String(mrows[i][5] || '');
            const nextConvo = makeConvoKey_(nextFk, nextTk);
            msgSh.getRange(i + 1, 2, 1, 5).setValues([[nextConvo, nextFk, nextFu, nextTk, nextTu]]);
          }
        }
      }
      removeDeletedAccountRecord_(newKey);
      invalidatePublicPlayersCache_();
      return jsonOut_({ ok: true, nameKey: newKey, username: newName });
    }

    if (body.action === 'adminSetLocks') {
      const auth = verifyAdmin_(body.adminUser, body.adminPin, true);
      if (!auth.ok) return jsonOut_(auth);

      const targetKey = normalizeName_(body.targetNameKey || body.targetUsername);
      if (!targetKey) return jsonOut_({ ok: false, error: 'invalid_target' });
      if (targetKey === ADMIN_NAME_KEY_) return jsonOut_({ ok: false, error: 'cannot_lock_owner' });

      const curLocks = getAccountLocksMap_()[targetKey] || { lockName: false, lockPin: false, chatBlocked: false, versusBlocked: false };
      const lockName = (typeof body.lockName === 'boolean') ? body.lockName : !!curLocks.lockName;
      const lockPin = (typeof body.lockPin === 'boolean') ? body.lockPin : !!curLocks.lockPin;
      const chatBlocked = (typeof body.chatBlocked === 'boolean') ? body.chatBlocked : !!curLocks.chatBlocked;
      const versusBlocked = (typeof body.versusBlocked === 'boolean') ? body.versusBlocked : !!curLocks.versusBlocked;
      const lkSh = getAccountLocksSheet_();
      const rows = lkSh.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        if (normalizeName_(rows[i][0]) === targetKey) {
          lkSh.deleteRow(i + 1);
        }
      }
      if (lockName || lockPin || chatBlocked || versusBlocked) {
        lkSh.appendRow([targetKey, lockName, lockPin, auth.adminKey || normalizeName_(body.adminUser), Date.now(), chatBlocked, versusBlocked]);
      }
      return jsonOut_({ ok: true, lockName: lockName, lockPin: lockPin, chatBlocked: chatBlocked, versusBlocked: versusBlocked });
    }

    // Note: searchPlayers, listConversations, getChatMessages, sendMessage, heartbeat, and dismissNotification are handled lock-free in the fast path above.

    // =========================================================================
    // STANDARD PLAYER ENDPOINTS (With Ban Enforcement)
    // =========================================================================
    if (body.action === 'claimUsername') {
      const sh = getUsersSheet_();
      const nameKey = normalizeName_(body.nameKey || body.displayName);
      const displayName = String(body.displayName || '').trim().replace(/\s+/g, ' ');
      const oldKey = normalizeName_(body.oldNameKey);
      const ownerToken = String(body.ownerToken || '').trim();
      if (!nameKey || !ownerToken) return jsonOut_({ ok: false, error: 'invalid' });

      const banA = isBanned_(nameKey, ownerToken, bannedMap);
      if (banA.banned) return jsonOut_({ ok: false, error: 'banned', reason: banA.reason });
      if (oldKey) {
        const banB = isBanned_(oldKey, ownerToken, bannedMap);
        if (banB.banned) return jsonOut_({ ok: false, error: 'banned', reason: banB.reason });
        if (oldKey !== nameKey) {
          const lkMap = getAccountLocksMap_();
          if (lkMap[oldKey] && lkMap[oldKey].lockName) {
            return jsonOut_({ ok: false, error: 'name_locked' });
          }
        }
      }

      const rows = sh.getDataRange().getValues();
      let existingRow = -1;
      let oldRow = -1;
      for (let i = 1; i < rows.length; i++) {
        const rowKey = normalizeName_(rows[i][0]);
        const rowTok = String(rows[i][2] || '').trim();
        if (rowKey === nameKey) {
          if (rowTok && rowTok !== ownerToken) return jsonOut_({ ok: false, error: 'taken' });
          existingRow = i + 1;
        }
        if (oldKey && rowKey === oldKey && rowTok === ownerToken) oldRow = i + 1;
      }

      const savesSh = getSavesSheet_();
      const saveRows = savesSh.getDataRange().getValues();
      for (let i = 1; i < saveRows.length; i++) {
        const sKey = normalizeName_(saveRows[i][0]);
        const sTok = String(saveRows[i][3] || '').trim();
        if (sKey === nameKey && sTok && sTok !== ownerToken) {
          return jsonOut_({ ok: false, error: 'taken' });
        }
      }

      if (existingRow > 0) {
        sh.getRange(existingRow, 1, 1, 4).setValues([[nameKey, displayName, ownerToken, Date.now()]]);
      } else {
        sh.appendRow([nameKey, displayName, ownerToken, Date.now()]);
      }
      if (oldKey && oldKey !== nameKey && oldRow < 0) {
        sh.appendRow([oldKey, oldKey, ownerToken, Date.now()]);
      }
      removeDeletedAccountRecord_(nameKey);
      touchPresence_(nameKey, displayName || nameKey, ownerToken);
      return jsonOut_({ ok: true });
    }

    if (body.action === 'saveProgress' && body.saveData) {
      const sh = getSavesSheet_();
      const nKey = normalizeName_(body.nameKey || body.username);
      const uname = String(body.username || '').trim();
      const pin = String(body.pin || '').trim();
      const tok = String(body.ownerToken || '').trim();
      const adminOverride = !!(body.adminUser && verifyAdmin_(body.adminUser, body.adminPin, true).ok);
      const locksMap = getAccountLocksMap_();

      if (!adminOverride) {
        const banCheck = isBanned_(nKey, tok, bannedMap);
        if (banCheck.banned) return jsonOut_({ ok: false, error: 'banned', reason: banCheck.reason });
      }

      let syncedAdminAt = Number((body.saveData && body.saveData.adminSyncAt) || (body.saveData && body.saveData.account && body.saveData.account.lastAdminSyncAt) || 0);
      if (!adminOverride && nKey) {
        const admSync = readAdminSyncMeta_(nKey);
        const clientProgAt = Number((body.saveData && body.saveData.lastProgressAt) || (body.saveData && body.saveData.progress && body.saveData.progress.updatedAt) || 0);
        const clientShopAt = Number((body.saveData && body.saveData.shop && body.saveData.shop.updatedAt) || 0);
        if (admSync && Number(admSync.at) > syncedAdminAt) {
          if (!body.saveData.shop || typeof body.saveData.shop !== 'object') body.saveData.shop = {};
          if (!body.saveData.progress || typeof body.saveData.progress !== 'object') body.saveData.progress = {};
          const auraAt = Number(admSync.auraAt) || (admSync.kind === 'aura' || admSync.kind === 'all' ? Number(admSync.at) : 0);
          const levelAt = Number(admSync.levelAt) || (admSync.kind === 'level' || admSync.kind === 'all' ? Number(admSync.at) : 0);
          const achAt = Number(admSync.achAt) || (admSync.kind === 'achievements' || admSync.kind === 'all' ? Number(admSync.at) : 0);
          if (typeof admSync.aura === 'number' && auraAt > syncedAdminAt && auraAt > clientShopAt) {
            body.saveData.shop.totalAura = admSync.aura;
          }
          if (typeof admSync.maxUnlockedIdx === 'number' && levelAt > syncedAdminAt && levelAt > clientProgAt) {
            body.saveData.progress.maxUnlockedIdx = admSync.maxUnlockedIdx;
            if (typeof admSync.highestFloor === 'number') body.saveData.progress.highestFloor = admSync.highestFloor;
            if (typeof admSync.hasMasterKey === 'boolean') body.saveData.progress.hasMasterKey = admSync.hasMasterKey;
            if (typeof admSync.ultimateExitCompleted === 'boolean') body.saveData.progress.ultimateExitCompleted = admSync.ultimateExitCompleted;
            if (typeof admSync.levelIdx === 'number') body.saveData.levelIdx = admSync.levelIdx;
          }
          if (achAt > syncedAdminAt && admSync.grantedAchievements && typeof admSync.grantedAchievements === 'object') {
            if (!body.saveData.achievements || typeof body.saveData.achievements !== 'object') {
              body.saveData.achievements = { unlocked: {}, adminRevoked: [] };
            }
            if (!body.saveData.achievements.unlocked || typeof body.saveData.achievements.unlocked !== 'object') {
              body.saveData.achievements.unlocked = {};
            }
            Object.keys(admSync.grantedAchievements).forEach(function (aid) {
              if (!body.saveData.achievements.unlocked[aid]) {
                body.saveData.achievements.unlocked[aid] = admSync.grantedAchievements[aid];
              }
            });
          }
          if (achAt > syncedAdminAt && Array.isArray(admSync.revokedAchievements) && admSync.revokedAchievements.length > 0) {
            if (!body.saveData.achievements || typeof body.saveData.achievements !== 'object') {
              body.saveData.achievements = { unlocked: {}, adminRevoked: [] };
            }
            if (!body.saveData.achievements.unlocked || typeof body.saveData.achievements.unlocked !== 'object') {
              body.saveData.achievements.unlocked = {};
            }
            const revSet = new Set(Array.isArray(body.saveData.achievements.adminRevoked) ? body.saveData.achievements.adminRevoked : []);
            admSync.revokedAchievements.forEach(function (aid) {
              delete body.saveData.achievements.unlocked[aid];
              revSet.add(aid);
            });
            body.saveData.achievements.adminRevoked = Array.from(revSet);
          }
          syncedAdminAt = Number(admSync.at);
          body.saveData.adminSyncAt = syncedAdminAt;
        }
      }

      // If client trimmed customDraw/customUpload images to fit cell limit, preserve existing stored image if it fits
      let finalSaveData = body.saveData;
      const rows = sh.getDataRange().getValues();
      let rowByName = -1;
      let rowByToken = -1;
      for (let i = 1; i < rows.length; i++) {
        const rKey = normalizeName_(rows[i][0]);
        const rTok = String(rows[i][3] || '').trim();
        if (nKey && rKey === nKey) rowByName = i;
        if (tok && rTok === tok) rowByToken = i;
      }

      if (finalSaveData && finalSaveData._trimmedCustomImages && (rowByName >= 1 || rowByToken >= 1)) {
        try {
          const prevRowIdx = rowByName >= 1 ? rowByName : rowByToken;
          const prevObj = rows[prevRowIdx][5] ? JSON.parse(rows[prevRowIdx][5]) : null;
          if (prevObj && prevObj.shop && finalSaveData.shop) {
            if (!finalSaveData.shop.customDrawDataUrl && prevObj.shop.customDrawDataUrl) {
              finalSaveData.shop.customDrawDataUrl = prevObj.shop.customDrawDataUrl;
              if (JSON.stringify(finalSaveData).length > MAX_CELL_CHARS_) {
                finalSaveData.shop.customDrawDataUrl = '';
              }
            }
            if (!finalSaveData.shop.customUploadDataUrl && prevObj.shop.customUploadDataUrl) {
              finalSaveData.shop.customUploadDataUrl = prevObj.shop.customUploadDataUrl;
              if (JSON.stringify(finalSaveData).length > MAX_CELL_CHARS_) {
                finalSaveData.shop.customUploadDataUrl = '';
              }
            }
          }
          delete finalSaveData._trimmedCustomImages;
        } catch (_) {}
      }

      // Enforce 100,000,000 max Aura cap on incoming saves & detect >50,000 Aura jumps in one shot
      if (finalSaveData && finalSaveData.shop && typeof finalSaveData.shop === 'object') {
        finalSaveData.shop.totalAura = Math.max(0, Math.min(MAX_AURA_CAP_, Math.round(Number(finalSaveData.shop.totalAura) || 0)));
      }
      let prevSavedAuraForAlert = 0;
      const prevRowIdxForAlert = rowByName >= 1 ? rowByName : (rowByToken >= 1 ? rowByToken : -1);
      if (prevRowIdxForAlert >= 1 && rows[prevRowIdxForAlert][5]) {
        try {
          const prevObjA = JSON.parse(rows[prevRowIdxForAlert][5]);
          if (prevObjA && prevObjA.shop) {
            prevSavedAuraForAlert = Math.max(0, Math.min(MAX_AURA_CAP_, Math.round(Number(prevObjA.shop.totalAura) || 0)));
          }
        } catch (_) {}
      }
      const nextSavedAuraForAlert = (finalSaveData && finalSaveData.shop) ? Math.max(0, Math.round(Number(finalSaveData.shop.totalAura) || 0)) : 0;

      const rawJson = JSON.stringify(finalSaveData);
      if (rawJson.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'payload_too_large' });
      }

      if (rowByName >= 1) {
        const existingPin = String(rows[rowByName][2] || '').trim();
        const existingTok = String(rows[rowByName][3] || '').trim();
        const existingJson = rows[rowByName][5] || '';
        const hasExistingPin = !!(existingPin || extractJsonPin_(existingJson));
        if (!adminOverride) {
          const lk = locksMap[nKey];
          if (lk && lk.lockPin && ((hasExistingPin && pin && !pinsMatch_(pin, existingPin, existingJson)) || (!hasExistingPin && pin))) {
            return jsonOut_({ ok: false, error: 'pin_locked' });
          }
          if (existingTok && tok && existingTok !== tok) {
            if (!hasExistingPin || !pinsMatch_(pin, existingPin, existingJson)) {
              return jsonOut_({ ok: false, error: 'wrong_pin' });
            }
          }
        }
        const keepPin = pin || extractJsonPin_(existingJson) || existingPin;
        const keepTok = existingTok || tok;
        sh.getRange(rowByName + 1, 3).setNumberFormat('@');
        sh.getRange(rowByName + 1, 1, 1, 6).setValues([[nKey, uname || rows[rowByName][1], keepPin, keepTok, Date.now(), rawJson]]);
        // Remove any stale older duplicate rows for the same nameKey so login always hits one clean row
        for (let di = rows.length - 1; di >= 1; di--) {
          if (di !== rowByName && normalizeName_(rows[di][0]) === nKey) {
            try { sh.deleteRow(di + 1); } catch (_) {}
          }
        }
        if (!adminOverride && nextSavedAuraForAlert - prevSavedAuraForAlert > AURA_ALERT_THRESHOLD_) {
          notifyUltimateAdminsAuraSpike_(nKey, uname || rows[rowByName][1], prevSavedAuraForAlert, nextSavedAuraForAlert, nextSavedAuraForAlert - prevSavedAuraForAlert, 'save');
        }
        if (nKey && !adminOverride) touchPresence_(nKey, uname || rows[rowByName][1], keepTok);
        invalidatePublicPlayersCache_();
        const outGrants = (body.saveData && body.saveData.achievements && body.saveData.achievements.unlocked) ? body.saveData.achievements.unlocked : null;
        const outRevoked = (body.saveData && body.saveData.achievements && Array.isArray(body.saveData.achievements.adminRevoked)) ? body.saveData.achievements.adminRevoked : null;
        return jsonOut_({ ok: true, adminSyncAt: syncedAdminAt, syncedAchievements: outGrants, syncedRevokedAchievements: outRevoked });
      }

      if (rowByToken >= 1) {
        const existingKey = normalizeName_(rows[rowByToken][0]);
        const existingPin = String(rows[rowByToken][2] || '').trim();
        const existingJsonT = rows[rowByToken][5] || '';
        const hasExistingPinT = !!(existingPin || extractJsonPin_(existingJsonT));
        if (!adminOverride && existingKey) {
          const lk = locksMap[existingKey];
          if (lk && lk.lockName && nKey && nKey !== existingKey) {
            return jsonOut_({ ok: false, error: 'name_locked' });
          }
          if (lk && lk.lockPin && ((hasExistingPinT && pin && !pinsMatch_(pin, existingPin, existingJsonT)) || (!hasExistingPinT && pin))) {
            return jsonOut_({ ok: false, error: 'pin_locked' });
          }
        }
        const keepPin = pin || extractJsonPin_(existingJsonT) || existingPin;
        sh.getRange(rowByToken + 1, 3).setNumberFormat('@');
        sh.getRange(rowByToken + 1, 1, 1, 6).setValues([[nKey || existingKey, uname || rows[rowByToken][1], keepPin, tok, Date.now(), rawJson]]);
        if (!adminOverride && nextSavedAuraForAlert - prevSavedAuraForAlert > AURA_ALERT_THRESHOLD_) {
          notifyUltimateAdminsAuraSpike_(nKey || existingKey, uname || rows[rowByToken][1], prevSavedAuraForAlert, nextSavedAuraForAlert, nextSavedAuraForAlert - prevSavedAuraForAlert, 'save');
        }
        if ((nKey || existingKey) && !adminOverride) touchPresence_(nKey || existingKey, uname || rows[rowByToken][1], tok);
        invalidatePublicPlayersCache_();
        return jsonOut_({ ok: true });
      }

      const nextRowNum = sh.getLastRow() + 1;
      sh.getRange(nextRowNum, 3).setNumberFormat('@');
      sh.getRange(nextRowNum, 1, 1, 6).setValues([[nKey, uname, pin, tok, Date.now(), rawJson]]);
      if (nKey) {
        removeDeletedAccountRecord_(nKey);
        if (!adminOverride && nextSavedAuraForAlert > AURA_ALERT_THRESHOLD_) {
          notifyUltimateAdminsAuraSpike_(nKey, uname || nKey, 0, nextSavedAuraForAlert, nextSavedAuraForAlert, 'new_save');
        }
        if (!adminOverride) touchPresence_(nKey, uname || nKey, tok);
      }
      invalidatePublicPlayersCache_();
      return jsonOut_({ ok: true });
    }

    const sh = getLevelsSheet_();

    if (body.action === 'post' && body.level && body.level.uid) {
      const lv = body.level;
      let adminAuth = (body.adminUser && body.adminPin) ? verifyAdmin_(body.adminUser, body.adminPin) : { ok: false };
      let adminOverride = !!(adminAuth && adminAuth.ok);
      let adminRaterKey = adminOverride ? (adminAuth.adminKey || normalizeName_(body.adminUser)) : '';

      // Server-verified ownerToken fallback so Basic & Ultimate Admins ALWAYS auto-rate even if local adminPin wasn't sent
      if (!adminOverride) {
        const posterTok = String(body.ownerToken || '').trim();
        const candidateKeys = [];
        const k1 = normalizeName_(body.adminUser);
        const k2 = normalizeName_(lv.author);
        if (k1) candidateKeys.push(k1);
        if (k2 && k2 !== k1) candidateKeys.push(k2);
        if (posterTok && candidateKeys.length > 0) {
          const adminsMapNow = getAdminsMap_();
          for (let ci = 0; ci < candidateKeys.length; ci++) {
            const cKey = candidateKeys[ci];
            const cRole = getAdminRole_(cKey, adminsMapNow);
            if (!cRole) continue;
            if (cKey !== ADMIN_NAME_KEY_ && isBanned_(cKey, posterTok, bannedMap).banned) continue;
            // Confirm posterTok actually belongs to this admin in Saves or Users
            let tokenVerified = false;
            const saveMeta = getSavesMetaRows_();
            for (let si = saveMeta.length - 1; si >= 0; si--) {
              if (normalizeName_(saveMeta[si][0]) === cKey && String(saveMeta[si][3] || '').trim() === posterTok) {
                tokenVerified = true;
                break;
              }
            }
            if (!tokenVerified) {
              const uSh = getUsersSheet_();
              const uRows = uSh.getDataRange().getValues();
              for (let ui = uRows.length - 1; ui >= 1; ui--) {
                if (normalizeName_(uRows[ui][0]) === cKey && String(uRows[ui][2] || '').trim() === posterTok) {
                  tokenVerified = true;
                  break;
                }
              }
            }
            if (tokenVerified) {
              adminOverride = true;
              adminRaterKey = cKey;
              break;
            }
          }
        }
      }

      if (!adminOverride) {
        const banCheck = isBanned_(normalizeName_(lv.author), String(body.ownerToken || '').trim(), bannedMap);
        if (banCheck.banned) return jsonOut_({ ok: false, error: 'banned', reason: banCheck.reason });
      }
      const rawSuggested = String(lv.requestedDifficulty || lv.difficulty || 'Medium').trim();
      const normSuggested = normalizeDifficulty_(rawSuggested);
      lv.requestedDifficulty = (normSuggested && normSuggested !== 'Unrated') ? normSuggested : 'Medium';
      if (adminOverride) {
        lv.difficulty = lv.requestedDifficulty;
        lv.adminRated = true;
        lv.adminRatedBy = adminRaterKey || normalizeName_(body.adminUser || lv.author);
        lv.adminRatedAt = Date.now();
      } else {
        lv.difficulty = 'Unrated';
        lv.adminRated = false;
      }
      const uid = String(lv.uid);
      const rows = sh.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === uid) {
          // Preserve existing Admin rating if a non-admin updates an already-rated level
          if (!adminOverride) {
            try {
              const existingObj = JSON.parse(rows[i][8] || '{}') || {};
              if (existingObj.adminRated === true) {
                lv.difficulty = normalizeDifficulty_(rows[i][3] || existingObj.difficulty);
                lv.adminRated = lv.difficulty !== 'Unrated';
                lv.adminRatedBy = existingObj.adminRatedBy || '';
                lv.adminRatedAt = existingObj.adminRatedAt || 0;
              }
            } catch (_) {}
          }
          const lvJsonUpd = JSON.stringify(lv);
          if (lvJsonUpd.length > MAX_CELL_CHARS_) {
            return jsonOut_({ ok: false, error: 'payload_too_large' });
          }
          sh.getRange(i + 1, 1, 1, 9).setValues([[
            uid,
            String(lv.title || 'Untitled'),
            String(lv.author || 'Player'),
            String(lv.difficulty || 'Unrated'),
            Number(lv.postedAt) || Number(rows[i][4]) || Date.now(),
            Number(rows[i][5]) || 0,
            Number(rows[i][6]) || 0,
            String(rows[i][7] || '{}'),
            lvJsonUpd
          ]]);
          invalidatePublicPlayersCache_();
          return jsonOut_({
            ok: true,
            updated: true,
            difficulty: String(lv.difficulty || 'Unrated'),
            adminRated: !!lv.adminRated,
            adminRatedBy: String(lv.adminRatedBy || '')
          });
        }
      }
      const lvJson = JSON.stringify(lv);
      if (lvJson.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'payload_too_large' });
      }
      sh.appendRow([
        uid,
        String(lv.title || 'Untitled'),
        String(lv.author || 'Player'),
        String(lv.difficulty || 'Unrated'),
        Number(lv.postedAt) || Date.now(),
        0,
        0,
        '{}',
        lvJson
      ]);
      invalidatePublicPlayersCache_();
      try {
        appendActivityEvent_(
          'level_made',
          normalizeName_(lv.author),
          String(lv.author || 'Player'),
          uid,
          String(lv.title || 'Untitled'),
          String(lv.requestedDifficulty || 'Medium'),
          0
        );
      } catch (_) {}
      return jsonOut_({
        ok: true,
        difficulty: String(lv.difficulty || 'Unrated'),
        adminRated: !!lv.adminRated,
        adminRatedBy: String(lv.adminRatedBy || '')
      });
    }

    if (body.action === 'rate' && body.uid) {
      const voter = normalizeName_(body.voterKey || 'guest') || 'guest';
      const banCheck = isBanned_(voter, String(body.ownerToken || '').trim(), bannedMap);
      if (banCheck.banned) return jsonOut_({ ok: false, error: 'banned', reason: banCheck.reason });

      const rows = sh.getDataRange().getValues();
      const stars = Math.max(1, Math.min(5, Math.round(Number(body.stars) || 5)));
      const targetUid = String(body.uid);
      const matchingRowNums = [];
      const mergedMap = {};

      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === targetUid) {
          matchingRowNums.push(i + 1);
          let rowMap = {};
          try { rowMap = JSON.parse(rows[i][7] || '{}') || {}; } catch (_) { rowMap = {}; }
          Object.keys(rowMap).forEach(function (k) {
            const v = Number(rowMap[k]);
            if (v >= 1 && v <= 5) mergedMap[normalizeName_(k)] = v;
          });
        }
      }

      if (matchingRowNums.length > 0) {
        mergedMap[voter] = stars;
        const vals = Object.values(mergedMap).map(Number).filter(function (n) { return n >= 1 && n <= 5; });
        const sum = vals.reduce(function (a, b) { return a + b; }, 0);
        const count = vals.length;
        const keepRowNum = matchingRowNums[0];
        sh.getRange(keepRowNum, 6, 1, 3).setValues([[sum, count, JSON.stringify(mergedMap)]]);
        for (let d = matchingRowNums.length - 1; d >= 1; d--) {
          sh.deleteRow(matchingRowNums[d]);
        }
        return jsonOut_({ ok: true, ratingSum: sum, ratingCount: count, ratingsByUser: mergedMap });
      }
      return jsonOut_({ ok: false, error: 'not_found' });
    }

    if (body.action === 'delete' && body.uid) {
      const rows = sh.getDataRange().getValues();
      const reqAuthor = normalizeName_(body.author);
      const isAdmin = !!(body.adminUser && verifyAdmin_(body.adminUser, body.adminPin, true).ok);
      const deletedBy = isAdmin ? normalizeName_(body.adminUser) : reqAuthor;
      let deletedAny = false;
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0]) === String(body.uid)) {
          const rowAuthor = normalizeName_(rows[i][2]);
          if (!isAdmin && rowAuthor && reqAuthor !== rowAuthor) {
            return jsonOut_({ ok: false, error: 'forbidden' });
          }
          if (!deletedAny) archiveLevelRow_(rows[i], deletedBy);
          sh.deleteRow(i + 1);
          deletedAny = true;
        }
      }
      if (deletedAny) return jsonOut_({ ok: true });
      return jsonOut_({ ok: false, error: 'not_found' });
    }

    if (body.action === 'renameLevel' && body.uid) {
      const targetUid = String(body.uid).trim();
      const newTitle = String(body.newTitle || '').trim().replace(/\s+/g, ' ').slice(0, 60);
      if (!targetUid || !newTitle) return jsonOut_({ ok: false, error: 'invalid_title' });

      const reqAuthor = normalizeName_(body.author || body.username || body.nameKey);
      const tok = String(body.ownerToken || '').trim();
      const isAdmin = !!(body.adminUser && verifyAdmin_(body.adminUser, body.adminPin, true).ok);
      if (!isAdmin) {
        if (!reqAuthor) return jsonOut_({ ok: false, error: 'forbidden' });
        const banCheck = isBanned_(reqAuthor, tok, bannedMap);
        if (banCheck.banned) return jsonOut_({ ok: false, error: 'banned', reason: banCheck.reason });
        const idCheck = verifyChatSender_(reqAuthor, tok, body.pin, body.adminUser, body.adminPin);
        if (!idCheck.ok) return jsonOut_(idCheck);
      }

      const rows = sh.getDataRange().getValues();
      let updatedAny = false;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === targetUid) {
          const rowAuthor = normalizeName_(rows[i][2]);
          if (!isAdmin && rowAuthor && reqAuthor !== rowAuthor) {
            return jsonOut_({ ok: false, error: 'forbidden' });
          }
          let obj = {};
          try { obj = JSON.parse(rows[i][8] || '{}') || {}; } catch (_) { obj = {}; }
          obj.title = newTitle;
          const updatedJson = JSON.stringify(obj);
          if (updatedJson.length > MAX_CELL_CHARS_) {
            return jsonOut_({ ok: false, error: 'payload_too_large' });
          }
          sh.getRange(i + 1, 2).setValue(newTitle);
          sh.getRange(i + 1, 9).setValue(updatedJson);
          updatedAny = true;
        }
      }
      if (!updatedAny) return jsonOut_({ ok: false, error: 'not_found' });
      invalidatePublicPlayersCache_();
      return jsonOut_({ ok: true, uid: targetUid, title: newTitle });
    }

    return jsonOut_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'server_error', message: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
