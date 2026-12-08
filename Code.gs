/**
 * May Flowers — Google Apps Script Backend & Self-Hosted Web App
 * ------------------------------------------------------------
 * Attach this script to a Google Sheet (Extensions -> Apps Script):
 *   1. Paste this file into Code.gs
 *   2. Add an HTML file named "index" (index.html) and paste the standalone index.html
 *   3. Deploy -> New deployment -> Web app:
 *        - Execute as: Me
 *        - Who has access: Anyone within [Your Organization] (or Anyone)
 *   4. Open the Web App URL directly to play, OR paste the /exec URL into Sheet Sync.
 *
 * Three tabs are auto-created on first request:
 *   1. Gardens     (userKey | gardenJson | streakJson | updatedAt)
 *   2. Album       (id | imageDataUrl | plantCount | speciesJson | tulips | daffodils | pinkRoses | totalScore | createdAt)
 *   3. Leaderboard (userKey | displayName | longestStreak | currentStreak | highScore | updatedAt)
 */

// ============================================================================
// SEASON SWITCHOVER SETTINGS (Automatic End-of-Month Transition)
// ============================================================================
// Automatically switches from index.html to construction.html on or after
// CONSTRUCTION_START_DATE (YYYY-MM-DD in your script timezone).
//   - Change CONSTRUCTION_START_DATE anytime to adjust the switchover date.
//   - Set FORCE_CONSTRUCTION_PAGE = true to switch to construction.html right away.
//   - Tip: Add ?page=construction or ?page=garden to your /exec URL to preview either page!
var FORCE_CONSTRUCTION_PAGE = false;
var CONSTRUCTION_START_DATE = '2026-12-01';

var SHEET_GARDENS = 'Gardens';
var SHEET_ALBUM = 'Album';
var SHEET_LEADERBOARD = 'Leaderboard';

function ensureSheets_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var gardens = ss.getSheetByName(SHEET_GARDENS);
  if (!gardens) {
    gardens = ss.insertSheet(SHEET_GARDENS);
    gardens.appendRow(['userKey', 'gardenJson', 'streakJson', 'updatedAt']);
    gardens.setFrozenRows(1);
  }

  var album = ss.getSheetByName(SHEET_ALBUM);
  if (!album) {
    album = ss.insertSheet(SHEET_ALBUM);
    album.appendRow([
      'id',
      'imageDataUrl',
      'plantCount',
      'speciesJson',
      'tulips',
      'daffodils',
      'pinkRoses',
      'totalScore',
      'createdAt',
    ]);
    album.setFrozenRows(1);
  }

  var leaderboard = ss.getSheetByName(SHEET_LEADERBOARD);
  if (!leaderboard) {
    leaderboard = ss.insertSheet(SHEET_LEADERBOARD);
    leaderboard.appendRow([
      'userKey',
      'displayName',
      'longestStreak',
      'currentStreak',
      'highScore',
      'updatedAt',
    ]);
    leaderboard.setFrozenRows(1);
  }

  return { gardens: gardens, album: album, leaderboard: leaderboard };
}

function jsonOut_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function resolveUserKey_(providedKey) {
  var email = '';
  try {
    email = Session.getActiveUser().getEmail() || '';
  } catch (err) {
    email = '';
  }
  if (email) {
    // Hash email so userKey is stable without exposing raw PII in sheets
    var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, email);
    return Utilities.base64EncodeWebSafe(digest).slice(0, 24);
  }
  return String(providedKey || 'gardener').slice(0, 64);
}

function resolveDefaultDisplayName_(providedName) {
  var cleanProvided = String(providedName || '').trim().slice(0, 32);
  if (cleanProvided) return cleanProvided;
  var email = '';
  try {
    email = Session.getActiveUser().getEmail() || '';
  } catch (err) {
    email = '';
  }
  if (email && email.indexOf('@') > 0) {
    return email.split('@')[0].slice(0, 32);
  }
  return 'Gardener';
}

function upsertLeaderboard_(sheets, userKey, patch) {
  var rows = sheets.leaderboard.getDataRange().getValues();
  var now = Date.now();
  var foundIdx = -1;
  var curName = '';
  var curLongest = 0;
  var curCurrent = 0;
  var curHigh = 0;

  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === userKey) {
      foundIdx = i + 1;
      curName = String(rows[i][1] || '');
      curLongest = Number(rows[i][2]) || 0;
      curCurrent = Number(rows[i][3]) || 0;
      curHigh = Number(rows[i][4]) || 0;
      break;
    }
  }

  var cleanPatchName = patch.displayName ? String(patch.displayName).trim().slice(0, 32) : '';
  var isGenericPatch = !cleanPatchName || cleanPatchName === 'Gardener' || cleanPatchName === 'You';
  var isGenericCur = !curName || curName === 'Gardener' || curName === 'You';

  var nextName = !isGenericPatch
    ? cleanPatchName
    : !isGenericCur
      ? curName
      : resolveDefaultDisplayName_('');
  if (!nextName) nextName = 'Gardener';

  var nextLongest = Math.max(curLongest, Number(patch.longestStreak) || 0);
  var nextCurrent =
    patch.currentStreak !== undefined ? Math.max(0, Number(patch.currentStreak) || 0) : curCurrent;
  var nextHigh = Math.max(curHigh, Number(patch.highScore) || 0);

  if (foundIdx > 0) {
    sheets.leaderboard
      .getRange(foundIdx, 2, 1, 5)
      .setValues([[nextName, nextLongest, nextCurrent, nextHigh, now]]);
  } else {
    sheets.leaderboard.appendRow([userKey, nextName, nextLongest, nextCurrent, nextHigh, now]);
  }
}

function readLeaderboard_(sheets, selfKey) {
  var map = {};
  var lbRows = sheets.leaderboard.getDataRange().getValues();
  for (var i = 1; i < lbRows.length; i++) {
    var r = lbRows[i];
    var key = String(r[0] || '');
    if (!key) continue;
    map[key] = {
      userKey: key,
      displayName: String(r[1] || 'Gardener'),
      longestStreak: Number(r[2]) || 0,
      currentStreak: Number(r[3]) || 0,
      highScore: Number(r[4]) || 0,
      updatedAt: Number(r[5]) || Date.now(),
      isSelf: key === selfKey,
    };
  }

  // Merge any existing Gardens rows that haven't written a Leaderboard entry yet
  var gRows = sheets.gardens.getDataRange().getValues();
  for (var j = 1; j < gRows.length; j++) {
    var gKey = String(gRows[j][0] || '');
    if (!gKey) continue;
    var streak = {};
    try {
      streak = JSON.parse(gRows[j][2] || '{}') || {};
    } catch (e) {
      streak = {};
    }
    var gLongest = Math.max(Number(streak.longestStreak) || 0, Number(streak.currentStreak) || 0);
    var gCurrent = Number(streak.currentStreak) || 0;
    if (!map[gKey]) {
      map[gKey] = {
        userKey: gKey,
        displayName: gKey === selfKey ? resolveDefaultDisplayName_('') : 'Gardener',
        longestStreak: gLongest,
        currentStreak: gCurrent,
        highScore: 0,
        updatedAt: Number(gRows[j][3]) || Date.now(),
        isSelf: gKey === selfKey,
      };
    } else if (gLongest > map[gKey].longestStreak) {
      map[gKey].longestStreak = gLongest;
      map[gKey].currentStreak = Math.max(map[gKey].currentStreak, gCurrent);
    }
  }

  var list = [];
  for (var k in map) {
    if (Object.prototype.hasOwnProperty.call(map, k)) {
      list.push(map[k]);
    }
  }
  return list;
}

function buildProfile_(sheets, selfKey) {
  var list = readLeaderboard_(sheets, selfKey);
  for (var i = 0; i < list.length; i++) {
    if (list[i].userKey === selfKey) {
      return {
        userKey: selfKey,
        displayName: list[i].displayName,
        highScore: list[i].highScore,
      };
    }
  }
  return {
    userKey: selfKey,
    displayName: resolveDefaultDisplayName_(''),
    highScore: 0,
  };
}

function readGarden_(sheets, userKey) {
  var rows = sheets.gardens.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === userKey) {
      var plants = [];
      var streak = null;
      try {
        plants = JSON.parse(rows[i][1] || '[]');
      } catch (e) {
        plants = [];
      }
      try {
        streak = JSON.parse(rows[i][2] || 'null');
      } catch (e2) {
        streak = null;
      }
      return {
        plants: plants,
        streak: streak,
        updatedAt: Number(rows[i][3]) || Date.now(),
      };
    }
  }
  return null;
}

function readAlbum_(sheets) {
  var rows = sheets.album.getDataRange().getValues();
  var items = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    var speciesList = [];
    try {
      speciesList = JSON.parse(r[3] || '[]');
    } catch (e) {
      speciesList = [];
    }
    var tulips = Number(r[4]) || 0;
    var daffodils = Number(r[5]) || 0;
    var pinkRoses = Number(r[6]) || 0;
    var totalScore = tulips * 1 + daffodils * 3 + pinkRoses * 6;
    items.push({
      id: String(r[0]),
      imageDataUrl: String(r[1] || ''),
      plantCount: Number(r[2]) || 0,
      speciesList: speciesList,
      likes: {
        tulip: tulips,
        daffodil: daffodils,
        pink_rose: pinkRoses,
      },
      totalScore: totalScore,
      createdAt: Number(r[8]) || Date.now(),
    });
  }
  return rankAlbumEntries_(items);
}

/**
 * Top 3 highest-scoring arrangements first, followed by remaining entries
 * sorted strictly by most recent.
 */
function rankAlbumEntries_(entries) {
  var byScore = entries.slice().sort(function (a, b) {
    if (b.totalScore !== a.totalScore) return b.totalScore - a.totalScore;
    return b.createdAt - a.createdAt;
  });
  var top3 = byScore.slice(0, 3);
  var topIds = {};
  top3.forEach(function (item) {
    topIds[item.id] = true;
  });
  var rest = entries
    .filter(function (item) {
      return !topIds[item.id];
    })
    .sort(function (a, b) {
      return b.createdAt - a.createdAt;
    });
  return top3.concat(rest);
}

function saveGardenCore_(body) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var userKey = resolveUserKey_(body.userKey);
    var plantsJson = JSON.stringify(body.plants || []);
    var streakJson = JSON.stringify(body.streak || {});
    var now = Date.now();
    var rows = sheets.gardens.getDataRange().getValues();
    var updated = false;

    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === userKey) {
        sheets.gardens.getRange(i + 1, 2, 1, 3).setValues([[plantsJson, streakJson, now]]);
        updated = true;
        break;
      }
    }
    if (!updated) {
      sheets.gardens.appendRow([userKey, plantsJson, streakJson, now]);
    }
    var streakObj = body.streak || {};
    var streakLongest = Math.max(
      Number(streakObj.longestStreak) || 0,
      Number(streakObj.currentStreak) || 0,
    );
    upsertLeaderboard_(sheets, userKey, {
      displayName: body.displayName || '',
      longestStreak: streakLongest,
      currentStreak: Number(streakObj.currentStreak) || 0,
    });
    return {
      ok: true,
      updatedAt: now,
      leaderboard: readLeaderboard_(sheets, userKey),
    };
  } finally {
    lock.releaseLock();
  }
}

function saveScoreCore_(body) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var userKey = resolveUserKey_(body.userKey);
    var score = Math.max(0, Math.floor(Number(body.score) || 0));
    upsertLeaderboard_(sheets, userKey, {
      displayName: body.displayName || '',
      highScore: score,
    });
    return {
      ok: true,
      leaderboard: readLeaderboard_(sheets, userKey),
      profile: buildProfile_(sheets, userKey),
    };
  } finally {
    lock.releaseLock();
  }
}

function updateProfileCore_(body) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var userKey = resolveUserKey_(body.userKey);
    var name = resolveDefaultDisplayName_(body.displayName);
    upsertLeaderboard_(sheets, userKey, { displayName: name });
    return {
      ok: true,
      leaderboard: readLeaderboard_(sheets, userKey),
      profile: buildProfile_(sheets, userKey),
    };
  } finally {
    lock.releaseLock();
  }
}

function submitSnapshotCore_(body) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var id = String(body.id || ('snap_' + Date.now()));
    var imageDataUrl = String(body.imageDataUrl || '');
    if (imageDataUrl.length > 49500) {
      return { ok: false, error: 'Snapshot exceeds Google Sheets 50k cell limit.' };
    }
    var plantCount = Number(body.plantCount) || 0;
    var speciesJson = JSON.stringify(body.speciesList || []);
    var createdAt = Number(body.createdAt) || Date.now();

    sheets.album.appendRow([
      id,
      imageDataUrl,
      plantCount,
      speciesJson,
      0,
      0,
      0,
      0,
      createdAt,
    ]);

    return { ok: true, album: readAlbum_(sheets) };
  } finally {
    lock.releaseLock();
  }
}

function likeSnapshotCore_(body) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var snapId = String(body.snapshotId || '');
    var likeType = String(body.likeType || '');
    var delta = Number(body.delta) === -1 ? -1 : 1;

    var colMap = {
      tulip: 5,
      daffodil: 6,
      pink_rose: 7,
    };
    var targetCol = colMap[likeType];
    if (!targetCol) {
      return { ok: false, error: 'Invalid likeType' };
    }

    var rows = sheets.album.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === snapId) {
        var currentVal = Number(rows[i][targetCol - 1]) || 0;
        var nextVal = Math.max(0, currentVal + delta);
        sheets.album.getRange(i + 1, targetCol).setValue(nextVal);

        var tulips = targetCol === 5 ? nextVal : Number(rows[i][4]) || 0;
        var daffodils = targetCol === 6 ? nextVal : Number(rows[i][5]) || 0;
        var pinkRoses = targetCol === 7 ? nextVal : Number(rows[i][6]) || 0;
        var totalScore = tulips * 1 + daffodils * 3 + pinkRoses * 6;
        sheets.album.getRange(i + 1, 8).setValue(totalScore);
        break;
      }
    }

    return { ok: true, album: readAlbum_(sheets) };
  } finally {
    lock.releaseLock();
  }
}

// ---------- Direct google.script.run endpoints (when hosted via HtmlService) ----------

function gasGetState(providedKey) {
  var sheets = ensureSheets_();
  var userKey = resolveUserKey_(providedKey);
  return {
    ok: true,
    garden: readGarden_(sheets, userKey),
    album: readAlbum_(sheets),
    leaderboard: readLeaderboard_(sheets, userKey),
    profile: buildProfile_(sheets, userKey),
  };
}

function gasSaveGarden(payload) {
  return saveGardenCore_(payload || {});
}

function gasSubmitSnapshot(payload) {
  return submitSnapshotCore_(payload || {});
}

function gasToggleLike(payload) {
  return likeSnapshotCore_(payload || {});
}

function gasGetLeaderboard(providedKey) {
  var sheets = ensureSheets_();
  var userKey = resolveUserKey_(providedKey);
  return {
    ok: true,
    leaderboard: readLeaderboard_(sheets, userKey),
    profile: buildProfile_(sheets, userKey),
  };
}

function gasSaveScore(payload) {
  return saveScoreCore_(payload || {});
}

function gasUpdateProfile(payload) {
  return updateProfileCore_(payload || {});
}

// ---------- HTTP Web App endpoints (HtmlService + external JSON API) ----------

function serveHtmlIndex_() {
  var candidates = ['index', 'Index', 'index.html', 'Index.html', 'index.html.html'];
  for (var i = 0; i < candidates.length; i++) {
    try {
      return HtmlService.createHtmlOutputFromFile(candidates[i])
        .setTitle('May Flowers — Office Garden Planner & Album')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    } catch (err) {
      // try next candidate filename
    }
  }
  return HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;padding:24px;max-width:560px;line-height:1.5">' +
      '<h2>May Flowers Setup Incomplete</h2>' +
      '<p>No saved HTML file named <code>index</code> (<code>index.html</code>) was found in this Apps Script project.</p>' +
      '<p>In Apps Script, click <strong>+ &rarr; HTML</strong>, name the file <code>index</code>, paste the copied <strong>index.html</strong>, press <strong>Ctrl+S / Cmd+S</strong> to save, and redeploy.</p>' +
    '</div>'
  ).setTitle('May Flowers — Setup Needed');
}

function getScriptDateString_() {
  var tz = Session.getScriptTimeZone() || 'America/Los_Angeles';
  return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
}

function isConstructionMode_(e) {
  var params = (e && e.parameter) || {};
  var pageOverride = String(params.page || params.preview || '').toLowerCase();
  if (pageOverride === 'construction') return true;
  if (pageOverride === 'garden' || pageOverride === 'index') return false;
  if (FORCE_CONSTRUCTION_PAGE) return true;
  if (!CONSTRUCTION_START_DATE) return false;
  return getScriptDateString_() >= String(CONSTRUCTION_START_DATE);
}

function serveHtmlConstruction_() {
  var candidates = ['construction', 'Construction', 'construction.html', 'Construction.html'];
  for (var i = 0; i < candidates.length; i++) {
    try {
      return HtmlService.createHtmlOutputFromFile(candidates[i])
        .setTitle('May Flowers — Changing Seasons')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    } catch (err) {
      // try next candidate filename
    }
  }
  return HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;padding:24px;max-width:560px;line-height:1.5">' +
      '<h2>Construction Page Not Found</h2>' +
      '<p>In Apps Script, click <strong>+ &rarr; HTML</strong>, name the file <code>construction</code> (<code>construction.html</code>), paste the copied <strong>construction.html</strong>, press <strong>Ctrl+S / Cmd+S</strong> to save, and redeploy.</p>' +
    '</div>'
  ).setTitle('May Flowers — Changing Seasons');
}

function doGet(e) {
  var params = (e && e.parameter) || {};
  var action = params.action || '';

  if (!action) {
    return isConstructionMode_(e) ? serveHtmlConstruction_() : serveHtmlIndex_();
  }

  var sheets = ensureSheets_();

  if (action === 'ping') {
    return jsonOut_({ ok: true, service: 'CottageBed' });
  }

  if (action === 'getState') {
    var userKey = resolveUserKey_(params.userKey);
    return jsonOut_({
      ok: true,
      garden: readGarden_(sheets, userKey),
      album: readAlbum_(sheets),
      leaderboard: readLeaderboard_(sheets, userKey),
      profile: buildProfile_(sheets, userKey),
    });
  }

  if (action === 'getAlbum') {
    return jsonOut_({
      ok: true,
      album: readAlbum_(sheets),
    });
  }

  if (action === 'getLeaderboard') {
    var lbKey = resolveUserKey_(params.userKey);
    return jsonOut_({
      ok: true,
      leaderboard: readLeaderboard_(sheets, lbKey),
      profile: buildProfile_(sheets, lbKey),
    });
  }

  return jsonOut_({ ok: false, error: 'Unknown GET action: ' + action });
}

function doPost(e) {
  var raw = (e && e.postData && e.postData.contents) || '{}';
  var body = JSON.parse(raw);
  var action = body.action || '';

  if (action === 'saveGarden') {
    return jsonOut_(saveGardenCore_(body));
  }

  if (action === 'submitSnapshot') {
    return jsonOut_(submitSnapshotCore_(body));
  }

  if (action === 'likeSnapshot') {
    return jsonOut_(likeSnapshotCore_(body));
  }

  if (action === 'saveScore') {
    return jsonOut_(saveScoreCore_(body));
  }

  if (action === 'updateProfile') {
    return jsonOut_(updateProfileCore_(body));
  }

  return jsonOut_({ ok: false, error: 'Unknown POST action: ' + action });
}
