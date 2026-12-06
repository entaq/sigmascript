/**
 * SigmaScript Cloud Sync Backend (Google Apps Script Web App)
 *
 * Sheet schemas:
 *   Levels: ['uid', 'title', 'author', 'difficulty', 'postedAt', 'ratingSum', 'ratingCount', 'ratingsByUser', 'levelJson']
 *   Users:  ['nameKey', 'displayName', 'ownerToken', 'claimedAt']
 *   Saves:  ['nameKey', 'username', 'pin', 'ownerToken', 'updatedAt', 'saveJson']
 */

const MAX_CELL_CHARS_ = 49000;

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

function normalizeName_(s) {
  return String(s || '').trim().replace(/\s+/g, ' ').toLowerCase();
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const p = (e && e.parameter) ? e.parameter : {};

    if (p.action === 'ping') {
      return jsonOut_({
        ok: true,
        version: '2.2',
        actions: ['list', 'loadProgress', 'post', 'rate', 'delete', 'claimUsername', 'saveProgress']
      });
    }

    if (p.action === 'loadProgress') {
      const sh = getSavesSheet_();
      const rows = sh.getDataRange().getValues();
      const nKey = normalizeName_(p.nameKey);
      const pin = String(p.pin || '').trim();
      const tok = String(p.ownerToken || '').trim();
      for (let i = 1; i < rows.length; i++) {
        const rKey = normalizeName_(rows[i][0]);
        const rUser = String(rows[i][1] || '').trim();
        const rPin = String(rows[i][2] || '').trim();
        const rTok = String(rows[i][3] || '').trim();
        const rJson = rows[i][5];
        if (!rJson) continue;
        if (nKey && rKey === nKey) {
          if (rPin) {
            const pinOk = pin && rPin === pin;
            const autoRestoreOk = !pin && tok && rTok === tok;
            if (!pinOk && !autoRestoreOk) {
              return jsonOut_({ ok: false, error: 'wrong_pin' });
            }
          }
          try {
            return jsonOut_({ ok: true, username: rUser, ownerToken: rTok, saveData: JSON.parse(rJson) });
          } catch (_) {
            return jsonOut_({ ok: false, error: 'corrupt_save' });
          }
        } else if (!nKey && tok && rTok === tok) {
          try {
            return jsonOut_({ ok: true, username: rUser, ownerToken: rTok, saveData: JSON.parse(rJson) });
          } catch (_) {
            return jsonOut_({ ok: false, error: 'corrupt_save' });
          }
        }
      }
      return jsonOut_({ ok: false, error: 'not_found' });
    }

    const sh = getLevelsSheet_();
    const rows = sh.getDataRange().getValues();
    const byUid = {};
    const order = [];
    for (let i = 1; i < rows.length; i++) {
      const [uid, title, author, difficulty, postedAt, ratingSum, ratingCount, ratingsByUser, levelJson] = rows[i];
      if (!uid || !levelJson) continue;
      try {
        const obj = JSON.parse(levelJson);
        const uidStr = String(uid);
        obj.uid = uidStr;
        obj.title = String(title || obj.title || 'Untitled');
        obj.author = String(author || obj.author || 'Player');
        obj.difficulty = String(difficulty || obj.difficulty || 'Medium');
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
          // Merge ratings from any duplicate rows so votes are never lost or overwritten by 0-vote duplicates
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
    const levels = order.map(function (u) { return byUid[u]; });
    return jsonOut_({ ok: true, levels: levels });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'server_error', message: String(err && err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (_) {
    return jsonOut_({ ok: false, error: 'busy' });
  }

  try {
    let body;
    try {
      body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    } catch (_) {
      return jsonOut_({ ok: false, error: 'invalid_json' });
    }

    if (body.action === 'claimUsername') {
      const sh = getUsersSheet_();
      const nameKey = normalizeName_(body.nameKey || body.displayName);
      const displayName = String(body.displayName || '').trim().replace(/\s+/g, ' ');
      const oldKey = normalizeName_(body.oldNameKey);
      const ownerToken = String(body.ownerToken || '').trim();
      if (!nameKey || !ownerToken) return jsonOut_({ ok: false, error: 'invalid' });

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

      // Also check Saves sheet so claimed cloud-saved usernames cannot be taken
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
      // Keep oldKey reserved under ownerToken if present (no-op if oldRow already exists)
      if (oldKey && oldKey !== nameKey && oldRow < 0) {
        sh.appendRow([oldKey, oldKey, ownerToken, Date.now()]);
      }
      return jsonOut_({ ok: true });
    }

    if (body.action === 'saveProgress' && body.saveData) {
      const sh = getSavesSheet_();
      const nKey = normalizeName_(body.nameKey || body.username);
      const uname = String(body.username || '').trim();
      const pin = String(body.pin || '').trim();
      const tok = String(body.ownerToken || '').trim();
      const rawJson = JSON.stringify(body.saveData);
      if (rawJson.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'payload_too_large' });
      }

      const rows = sh.getDataRange().getValues();
      let rowByName = -1;
      let rowByToken = -1;
      for (let i = 1; i < rows.length; i++) {
        const rKey = normalizeName_(rows[i][0]);
        const rTok = String(rows[i][3] || '').trim();
        if (nKey && rKey === nKey) rowByName = i;
        if (tok && rTok === tok) rowByToken = i;
      }

      if (rowByName >= 1) {
        const existingPin = String(rows[rowByName][2] || '').trim();
        const existingTok = String(rows[rowByName][3] || '').trim();
        if (existingTok && tok && existingTok !== tok) {
          if (!existingPin || existingPin !== pin) {
            return jsonOut_({ ok: false, error: 'wrong_pin' });
          }
        }
        const keepPin = pin || existingPin;
        const keepTok = existingTok || tok;
        sh.getRange(rowByName + 1, 1, 1, 6).setValues([[nKey, uname || rows[rowByName][1], keepPin, keepTok, Date.now(), rawJson]]);
        return jsonOut_({ ok: true });
      }

      if (rowByToken >= 1) {
        const existingKey = normalizeName_(rows[rowByToken][0]);
        const existingPin = String(rows[rowByToken][2] || '').trim();
        const keepPin = pin || existingPin;
        sh.getRange(rowByToken + 1, 1, 1, 6).setValues([[nKey || existingKey, uname || rows[rowByToken][1], keepPin, tok, Date.now(), rawJson]]);
        return jsonOut_({ ok: true });
      }

      sh.appendRow([nKey, uname, pin, tok, Date.now(), rawJson]);
      return jsonOut_({ ok: true });
    }

    const sh = getLevelsSheet_();

    if (body.action === 'post' && body.level && body.level.uid) {
      const lv = body.level;
      const lvJson = JSON.stringify(lv);
      if (lvJson.length > MAX_CELL_CHARS_) {
        return jsonOut_({ ok: false, error: 'payload_too_large' });
      }
      const uid = String(lv.uid);
      const rows = sh.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === uid) {
          sh.getRange(i + 1, 1, 1, 9).setValues([[
            uid,
            String(lv.title || 'Untitled'),
            String(lv.author || 'Player'),
            String(lv.difficulty || 'Medium'),
            Number(lv.postedAt) || Number(rows[i][4]) || Date.now(),
            Number(rows[i][5]) || 0,
            Number(rows[i][6]) || 0,
            String(rows[i][7] || '{}'),
            lvJson
          ]]);
          return jsonOut_({ ok: true, updated: true });
        }
      }
      sh.appendRow([
        uid,
        String(lv.title || 'Untitled'),
        String(lv.author || 'Player'),
        String(lv.difficulty || 'Medium'),
        Number(lv.postedAt) || Date.now(),
        0,
        0,
        '{}',
        lvJson
      ]);
      return jsonOut_({ ok: true });
    }

    if (body.action === 'rate' && body.uid) {
      const rows = sh.getDataRange().getValues();
      const voter = normalizeName_(body.voterKey || 'guest') || 'guest';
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
        // Remove any duplicate rows for this uid (bottom-up so row numbers stay valid)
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
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0]) === String(body.uid)) {
          const rowAuthor = normalizeName_(rows[i][2]);
          if (rowAuthor && reqAuthor !== rowAuthor) return jsonOut_({ ok: false, error: 'forbidden' });
          sh.deleteRow(i + 1);
          return jsonOut_({ ok: true });
        }
      }
      return jsonOut_({ ok: false, error: 'not_found' });
    }

    return jsonOut_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'server_error', message: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
