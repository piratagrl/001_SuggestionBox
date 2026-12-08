/**
 * CardBox — Google Apps Script Backend (Bound to Google Spreadsheet)
 *
 * Setup:
 * 1. Open your Google Spreadsheet -> Extensions -> Apps Script.
 * 2. Paste this file as Code.gs.
 * 3. Create an HTML file named "Index" and paste the contents of apps-script/Index.html.
 * 4. Deploy -> New deployment -> Web app (Execute as: User accessing the web app, or Me;
 *    note: "User accessing the web app" lets Session.getActiveUser().getEmail() capture
 *    each employee's Google email automatically within your Workspace domain).
 */

var SCHEDULE_SHEET_NAME = 'AppSchedule';
var SUGGESTIONS_SHEET_NAME = 'Suggestions';
var VOTES_SHEET_NAME = 'Votes';

// Admin emails that can view Trends & Sentiment and Release Schedule.
// The Google Spreadsheet owner is also granted admin access automatically.
var ADMIN_EMAILS = ['reathb@google.com'];

var DEFAULT_APP_CODES = [
  '202611_Autumn Harvest Bingo',
  '202612_ClickHereForCheer_2026',
  '202701_NYE I Spy',
  '202702_ERT Mardi Gras',
  '202703_ERT Spring Egg Hunt',
  '202704_Grilled Cheese Day April 12 2027',
  '202705_Cottage Garden',
  '202706_Quick Fish River',
  '202707_Summer Carnival',
  '202708_Back to school 90s style',
  '202709_Pirates',
  '202710_Haunted House',
  '202711_Friendsgiving',
  '202712_Gift Gizmo',
];

var DEFAULT_RELEASE_DATE_OVERRIDES = {
  '202701_nye-i-spy': '2026-12-31',
};

var NEW_APP_IDEA_OPTION = {
  id: 'idea-for-new-app',
  name: 'Idea for new app',
  code: 'IDEA_NEW_APP',
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('CardBox — ERT Energizers Suggestion Box')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getCurrentUserEmail_() {
  try {
    return (Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  } catch (e) {
    return '';
  }
}

function isAdminUser_() {
  var email = getCurrentUserEmail_();
  if (!email) return false;
  for (var i = 0; i < ADMIN_EMAILS.length; i++) {
    if (ADMIN_EMAILS[i].toLowerCase().trim() === email) return true;
  }
  try {
    var owner = getSpreadsheet_().getOwner();
    if (owner && (owner.getEmail() || '').toLowerCase().trim() === email) {
      return true;
    }
  } catch (e) {}
  return false;
}

function requireAdmin_() {
  if (!isAdminUser_()) {
    throw new Error('Unauthorized: Admin access required.');
  }
}

function getSession() {
  var email = getCurrentUserEmail_();
  return {
    isAdmin: isAdminUser_(),
    userEmail: email || null,
  };
}

function toDateOnlyString_(date) {
  var tz = Session.getScriptTimeZone() || 'UTC';
  return Utilities.formatDate(date, tz, 'yyyy-MM-dd');
}

function isValidDateString_(dateStr) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) return false;
  var parts = dateStr.split('-');
  var y = Number(parts[0]);
  var m = Number(parts[1]);
  var d = Number(parts[2]);
  var dt = new Date(Date.UTC(y, m - 1, d));
  return (
    dt.getUTCFullYear() === y &&
    dt.getUTCMonth() === m - 1 &&
    dt.getUTCDate() === d
  );
}

function normalizeSheetDate_(val) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return toDateOnlyString_(val);
  }
  var str = String(val || '').trim().slice(0, 10);
  return isValidDateString_(str) ? str : '';
}

function parseAppCode_(rawLine) {
  var trimmed = String(rawLine || '').trim();
  if (!trimmed) return null;

  var codePart = trimmed;
  var explicitDate = null;
  var pipeMatch = trimmed.match(/^(.+?)\s*[|,]\s*(\d{4}-\d{2}-\d{2})$/);
  if (pipeMatch && isValidDateString_(pipeMatch[2])) {
    codePart = pipeMatch[1].trim();
    explicitDate = pipeMatch[2];
  }

  var match = codePart.match(/^(\d{4})(\d{2})[_\-\s]+(.+)$/);
  if (!match) return null;

  var codeYear = Number(match[1]);
  var codeMonth = Number(match[2]);
  var rawName = match[3].trim();
  if (!codeYear || codeMonth < 1 || codeMonth > 12 || !rawName) return null;

  var mm = codeMonth < 10 ? '0' + codeMonth : String(codeMonth);
  var slug = rawName
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-|-$/g, '');
  var id = codeYear + mm + '_' + slug;

  var releaseDate =
    explicitDate || DEFAULT_RELEASE_DATE_OVERRIDES[id] || (codeYear + '-' + mm + '-01');
  var dateParts = releaseDate.split('-');

  return {
    id: id,
    code: codeYear + mm + '_' + rawName,
    name: rawName,
    releaseYear: Number(dateParts[0]),
    releaseMonth: Number(dateParts[1]),
    releaseDate: releaseDate,
  };
}

function ensureSheets_() {
  var ss = getSpreadsheet_();

  var scheduleSheet = ss.getSheetByName(SCHEDULE_SHEET_NAME);
  if (!scheduleSheet) {
    scheduleSheet = ss.insertSheet(SCHEDULE_SHEET_NAME);
    scheduleSheet.appendRow(['Code', 'App Name', 'Release Date', 'ID', 'Year', 'Month']);
    scheduleSheet.getRange(1, 1, 1, 6).setFontWeight('bold');
    for (var i = 0; i < DEFAULT_APP_CODES.length; i++) {
      var parsed = parseAppCode_(DEFAULT_APP_CODES[i]);
      if (parsed) {
        scheduleSheet.appendRow([
          parsed.code,
          parsed.name,
          parsed.releaseDate,
          parsed.id,
          parsed.releaseYear,
          parsed.releaseMonth,
        ]);
      }
    }
  }

  var suggestionsSheet = ss.getSheetByName(SUGGESTIONS_SHEET_NAME);
  if (!suggestionsSheet) {
    suggestionsSheet = ss.insertSheet(SUGGESTIONS_SHEET_NAME);
    suggestionsSheet.appendRow([
      'ID',
      'CreatedAt',
      'AppId',
      'AppName',
      'AppCode',
      'Rating',
      'WentWell',
      'ToImprove',
      'IsAnonymous',
      'AuthorName',
      'AuthorEmail',
      'SentimentScore',
      'SentimentLabel',
      'Themes',
      'Status',
      'VoteCount',
    ]);
    suggestionsSheet.getRange(1, 1, 1, 16).setFontWeight('bold');
  }

  var votesSheet = ss.getSheetByName(VOTES_SHEET_NAME);
  if (!votesSheet) {
    votesSheet = ss.insertSheet(VOTES_SHEET_NAME);
    votesSheet.appendRow(['SuggestionID', 'VoterKey']);
    votesSheet.getRange(1, 1, 1, 2).setFontWeight('bold');
  }

  return {
    ss: ss,
    scheduleSheet: scheduleSheet,
    suggestionsSheet: suggestionsSheet,
    votesSheet: votesSheet,
  };
}

function readAllApps_() {
  var sheets = ensureSheets_();
  var values = sheets.scheduleSheet.getDataRange().getValues();
  var apps = [];
  for (var r = 1; r < values.length; r++) {
    var codeVal = String(values[r][0] || '').trim();
    if (!codeVal) continue;
    var sheetDate = normalizeSheetDate_(values[r][2]);
    var parsed = parseAppCode_(codeVal);
    if (parsed) {
      if (sheetDate) {
        var dateParts = sheetDate.split('-');
        parsed.releaseDate = sheetDate;
        parsed.releaseYear = Number(dateParts[0]);
        parsed.releaseMonth = Number(dateParts[1]);
      }
      if (values[r][1]) {
        parsed.name = String(values[r][1]).trim();
      }
      if (values[r][3]) {
        parsed.id = String(values[r][3]).trim();
      }
      apps.push(parsed);
    } else if (values[r][1] && sheetDate) {
      var parts = sheetDate.split('-');
      apps.push({
        id: String(values[r][3] || codeVal),
        code: codeVal,
        name: String(values[r][1]),
        releaseYear: Number(values[r][4] || parts[0]),
        releaseMonth: Number(values[r][5] || parts[1]),
        releaseDate: sheetDate,
      });
    }
  }
  return apps;
}

function syncAppsWithDate_(apps, referenceDateStr) {
  var todayStr =
    referenceDateStr && /^\d{4}-\d{2}-\d{2}$/.test(referenceDateStr)
      ? referenceDateStr
      : toDateOnlyString_(new Date());

  var todayMs = Date.parse(todayStr + 'T00:00:00Z');
  var sorted = apps.slice().sort(function (a, b) {
    return a.releaseDate.localeCompare(b.releaseDate);
  });

  return sorted.map(function (app) {
    var releaseMs = Date.parse(app.releaseDate + 'T00:00:00Z');
    var isReleased = todayStr >= app.releaseDate;
    var diffDays = Math.ceil((releaseMs - todayMs) / (1000 * 60 * 60 * 24));
    return {
      id: app.id,
      code: app.code,
      name: app.name,
      releaseYear: app.releaseYear,
      releaseMonth: app.releaseMonth,
      releaseDate: app.releaseDate,
      isReleased: isReleased,
      daysUntilRelease: isReleased ? 0 : Math.max(1, diffDays),
    };
  });
}

function getApps(asOf) {
  var isAdmin = isAdminUser_();
  var apps = readAllApps_();
  var serverToday = toDateOnlyString_(new Date());
  var effectiveDate =
    isAdmin && asOf && /^\d{4}-\d{2}-\d{2}$/.test(asOf) ? asOf : serverToday;
  var synced = syncAppsWithDate_(apps, effectiveDate);
  var released = synced.filter(function (a) {
    return a.isReleased;
  });
  var upcoming = synced.filter(function (a) {
    return !a.isReleased;
  });

  return {
    serverToday: serverToday,
    effectiveDate: effectiveDate,
    apps: isAdmin ? synced : released,
    releasedCount: released.length,
    upcomingCount: isAdmin ? upcoming.length : 0,
    nextRelease: isAdmin ? (upcoming[0] || null) : null,
  };
}

function addScheduledApp(payload) {
  requireAdmin_();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var parsed = null;
    if (payload && payload.code) {
      parsed = parseAppCode_(payload.code);
    } else if (payload && payload.name && payload.releaseDate && isValidDateString_(String(payload.releaseDate))) {
      var relDateStr = String(payload.releaseDate);
      var dParts = relDateStr.split('-');
      var yStr = dParts[0];
      var mStr = dParts[1];
      parsed = parseAppCode_(yStr + mStr + '_' + String(payload.name).trim() + ' | ' + relDateStr);
    } else if (payload && payload.name && payload.releaseYear && payload.releaseMonth) {
      var mm = Number(payload.releaseMonth);
      var yy = Number(payload.releaseYear);
      var padded = mm < 10 ? '0' + mm : String(mm);
      parsed = parseAppCode_(yy + padded + '_' + String(payload.name).trim());
    }
    if (!parsed) {
      throw new Error('Provide a valid YYYYMM_AppName code or app name with a valid release date.');
    }

    var existing = readAllApps_();
    for (var i = 0; i < existing.length; i++) {
      if (
        existing[i].id === parsed.id ||
        existing[i].code.toLowerCase() === parsed.code.toLowerCase()
      ) {
        throw new Error('An app with this release month and name already exists.');
      }
    }

    sheets.scheduleSheet.appendRow([
      parsed.code,
      parsed.name,
      parsed.releaseDate,
      parsed.id,
      parsed.releaseYear,
      parsed.releaseMonth,
    ]);
    return { app: parsed };
  } finally {
    lock.releaseLock();
  }
}

function updateScheduledAppDate(id, releaseDate) {
  requireAdmin_();
  var cleanDate = String(releaseDate || '').trim();
  if (!isValidDateString_(cleanDate)) {
    throw new Error('Provide a valid YYYY-MM-DD release date.');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var values = sheets.scheduleSheet.getDataRange().getValues();
    var parts = cleanDate.split('-');
    var relYear = Number(parts[0]);
    var relMonth = Number(parts[1]);

    for (var r = 1; r < values.length; r++) {
      var parsed = parseAppCode_(values[r][0]);
      var rowId = String(values[r][3] || (parsed ? parsed.id : '')).trim();
      if (rowId === id) {
        sheets.scheduleSheet.getRange(r + 1, 3).setValue(cleanDate);
        sheets.scheduleSheet.getRange(r + 1, 5).setValue(relYear);
        sheets.scheduleSheet.getRange(r + 1, 6).setValue(relMonth);
        return {
          app: {
            id: rowId,
            code: String(values[r][0] || ''),
            name: String(values[r][1] || (parsed ? parsed.name : '')),
            releaseYear: relYear,
            releaseMonth: relMonth,
            releaseDate: cleanDate,
          },
        };
      }
    }
    throw new Error('Scheduled app not found.');
  } finally {
    lock.releaseLock();
  }
}

function importScheduledApps(rawText) {
  requireAdmin_();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var existing = readAllApps_();
    var lines = String(rawText || '').split(/\r?\n/);
    var added = 0;
    var skipped = 0;

    for (var i = 0; i < lines.length; i++) {
      var parsed = parseAppCode_(lines[i]);
      if (!parsed) {
        if (String(lines[i]).trim()) skipped++;
        continue;
      }
      var dup = false;
      for (var j = 0; j < existing.length; j++) {
        if (
          existing[j].id === parsed.id ||
          existing[j].code.toLowerCase() === parsed.code.toLowerCase()
        ) {
          dup = true;
          break;
        }
      }
      if (dup) {
        skipped++;
        continue;
      }
      sheets.scheduleSheet.appendRow([
        parsed.code,
        parsed.name,
        parsed.releaseDate,
        parsed.id,
        parsed.releaseYear,
        parsed.releaseMonth,
      ]);
      existing.push(parsed);
      added++;
    }
    return { added: added, skipped: skipped };
  } finally {
    lock.releaseLock();
  }
}

function deleteScheduledApp(id) {
  requireAdmin_();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var values = sheets.scheduleSheet.getDataRange().getValues();
    for (var r = values.length - 1; r >= 1; r--) {
      var parsed = parseAppCode_(values[r][0]);
      var rowId = String(values[r][3] || (parsed ? parsed.id : ''));
      if (rowId === id) {
        sheets.scheduleSheet.deleteRow(r + 1);
        return { deleted: true };
      }
    }
    throw new Error('Scheduled app not found.');
  } finally {
    lock.releaseLock();
  }
}

function analyzeSuggestion_(rating, wentWell, toImprove) {
  var positiveWords = {
    love: 1, loved: 1, great: 1, awesome: 1, fun: 1, smooth: 1, clean: 1, easy: 1,
    intuitive: 1, fast: 1, helpful: 1, creative: 1, cozy: 1, engaging: 1, clear: 1,
    festive: 1, polished: 1, enjoyed: 1, enjoy: 1, fantastic: 1, nice: 1, good: 1,
    well: 1, clever: 1, responsive: 1, delightful: 1, bright: 1, cheerful: 1, accessible: 1
  };
  var constructiveWords = {
    slow: 1, lag: 1, laggy: 1, bug: 1, bugs: 1, broken: 1, confusing: 1, confused: 1,
    hard: 1, difficult: 1, unclear: 1, small: 1, tiny: 1, missing: 1, crash: 1, freeze: 1,
    stuck: 1, cluttered: 1, noisy: 1, contrast: 1, dark: 1, issue: 1, problem: 1,
    improve: 1, fix: 1, delayed: 1, timeout: 1, frustrating: 1, annoying: 1, awkward: 1, glitch: 1
  };
  var themeRules = [
    { theme: 'Visuals & Polish', keywords: ['art', 'color', 'colors', 'design', 'theme', 'festive', 'cozy', 'illustration', 'look', 'visual', 'ui', 'style', 'autumn', 'leaf'] },
    { theme: 'Rules & Clarity', keywords: ['rule', 'rules', 'instruction', 'instructions', 'clear', 'confusing', 'confused', 'tutorial', 'guide', 'explain', 'tooltip', 'how to'] },
    { theme: 'Mobile & Responsiveness', keywords: ['mobile', 'phone', 'screen', 'scroll', 'zoom', 'small', 'tap', 'touch', 'tablet', 'viewport', 'layout'] },
    { theme: 'Speed & Performance', keywords: ['fast', 'slow', 'lag', 'laggy', 'load', 'loading', 'speed', 'smooth', 'freeze', 'responsive', 'snappy'] },
    { theme: 'Accessibility & Contrast', keywords: ['contrast', 'font', 'text', 'read', 'readable', 'size', 'keyboard', 'accessible', 'accessibility', 'colorblind', 'dark'] },
    { theme: 'Gameplay & Engagement', keywords: ['fun', 'bingo', 'square', 'board', 'card', 'score', 'streak', 'timer', 'prize', 'reward', 'leaderboard', 'team', 'play', 'engaging'] },
    { theme: 'Audio & Notifications', keywords: ['sound', 'audio', 'mute', 'music', 'chime', 'notification', 'alert', 'ping', 'reminder'] }
  ];

  var ratingScore = (rating - 3) / 2;
  var combined = (wentWell + ' ' + toImprove).toLowerCase();
  var tokens = combined.match(/[a-z0-9']+/g) || [];
  var posHits = 0;
  var negHits = 0;

  for (var i = 0; i < tokens.length; i++) {
    if (positiveWords[tokens[i]]) posHits++;
    if (constructiveWords[tokens[i]]) negHits++;
  }

  var wellLen = wentWell.trim().length;
  var improveLen = toImprove.trim().length;
  var balanceAdjust = wellLen > 12 && improveLen === 0 ? 0.1 : improveLen > 20 && wellLen === 0 ? -0.1 : 0;
  var lexicalScore = posHits + negHits > 0 ? (posHits - negHits) / Math.max(3, posHits + negHits) : 0;
  var rawScore = ratingScore * 0.72 + lexicalScore * 0.28 + balanceAdjust;
  var sentimentScore = Math.max(-1, Math.min(1, Number(rawScore.toFixed(2))));

  var sentimentLabel = 'Neutral';
  if (rating >= 4 && sentimentScore >= 0.15) sentimentLabel = 'Positive';
  else if (rating <= 2 || sentimentScore <= -0.15) sentimentLabel = 'Constructive';
  else if (sentimentScore >= 0.25) sentimentLabel = 'Positive';

  var themes = [];
  for (var t = 0; t < themeRules.length; t++) {
    var kws = themeRules[t].keywords;
    for (var k = 0; k < kws.length; k++) {
      if (combined.indexOf(kws[k]) !== -1) {
        themes.push(themeRules[t].theme);
        break;
      }
    }
  }
  if (themes.length === 0) themes.push('General Experience');

  return {
    sentimentScore: sentimentScore,
    sentimentLabel: sentimentLabel,
    themes: themes.slice(0, 3),
  };
}

function getEffectiveVoterKey_(fallbackVoterId) {
  var email = '';
  try {
    email = Session.getActiveUser().getEmail() || '';
  } catch (e) {
    email = '';
  }
  return email || String(fallbackVoterId || 'anonymous_voter');
}

function readVotesMap_() {
  var sheets = ensureSheets_();
  var values = sheets.votesSheet.getDataRange().getValues();
  var map = {};
  for (var r = 1; r < values.length; r++) {
    var sugId = String(values[r][0] || '').trim();
    var voterKey = String(values[r][1] || '').trim();
    if (!sugId || !voterKey) continue;
    if (!map[sugId]) map[sugId] = [];
    if (map[sugId].indexOf(voterKey) === -1) {
      map[sugId].push(voterKey);
    }
  }
  return map;
}

function readAllSuggestions_(voterKey) {
  var sheets = ensureSheets_();
  var votesMap = readVotesMap_();
  var values = sheets.suggestionsSheet.getDataRange().getValues();
  var items = [];

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var id = String(row[0] || '').trim();
    if (!id) continue;
    var voters = votesMap[id] || [];
    var isAnon = row[8] === true || String(row[8]).toUpperCase() === 'TRUE';
    var themesRaw = String(row[13] || '').trim();
    var themes = themesRaw
      ? themesRaw.split(',').map(function (s) { return s.trim(); }).filter(Boolean)
      : ['General Experience'];

    items.push({
      id: id,
      createdAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1]),
      appId: String(row[2]),
      appName: String(row[3]),
      appCode: String(row[4]),
      rating: Number(row[5]),
      wentWell: String(row[6] || ''),
      toImprove: String(row[7] || ''),
      isAnonymous: isAnon,
      authorName: isAnon ? null : String(row[9] || '') || null,
      authorEmail: isAnon ? null : String(row[10] || '') || null,
      sentimentScore: Number(row[11] || 0),
      sentimentLabel: String(row[12] || 'Neutral'),
      themes: themes,
      status: String(row[14] || 'new'),
      voteCount: voters.length > 0 ? voters.length : Number(row[15] || 0),
      hasVoted: voterKey ? voters.indexOf(voterKey) !== -1 : false,
    });
  }
  return items;
}

function getSuggestions(params, fallbackVoterId) {
  var isAdmin = isAdminUser_();
  var voterKey = getEffectiveVoterKey_(fallbackVoterId);
  var items = readAllSuggestions_(voterKey).map(function (s) {
    if (!isAdmin) {
      s.authorEmail = null;
    }
    return s;
  });
  var total = items.length;

  var appId = params && params.appId ? params.appId : 'all';
  var sentiment = params && params.sentiment ? params.sentiment : 'all';
  var theme = params && params.theme ? params.theme : 'all';
  var sort = params && params.sort ? params.sort : 'votes';
  var q = params && params.q ? String(params.q).trim().toLowerCase() : '';

  if (appId !== 'all') {
    items = items.filter(function (s) { return s.appId === appId; });
  }
  if (sentiment !== 'all') {
    items = items.filter(function (s) { return s.sentimentLabel === sentiment; });
  }
  if (theme !== 'all') {
    items = items.filter(function (s) { return s.themes.indexOf(theme) !== -1; });
  }
  if (q) {
    items = items.filter(function (s) {
      return (
        s.wentWell.toLowerCase().indexOf(q) !== -1 ||
        s.toImprove.toLowerCase().indexOf(q) !== -1 ||
        s.appName.toLowerCase().indexOf(q) !== -1 ||
        (s.authorName && s.authorName.toLowerCase().indexOf(q) !== -1)
      );
    });
  }

  if (sort === 'newest') {
    items.sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); });
  } else if (sort === 'critical') {
    items.sort(function (a, b) { return a.rating - b.rating || b.voteCount - a.voteCount; });
  } else {
    items.sort(function (a, b) { return b.voteCount - a.voteCount || b.createdAt.localeCompare(a.createdAt); });
  }

  return { suggestions: items, total: total };
}

function submitSuggestion(payload, fallbackVoterId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var rating = Number(payload && payload.rating);
    if (!rating || rating < 1 || rating > 5) {
      throw new Error('Please select an experience rating between 1 and 5.');
    }

    var wentWell = payload && payload.wentWell ? String(payload.wentWell).trim().slice(0, 1200) : '';
    var toImprove = payload && payload.toImprove ? String(payload.toImprove).trim().slice(0, 1200) : '';
    if (!wentWell && !toImprove) {
      throw new Error('Please write feedback in at least one card section.');
    }

    var effectiveDate =
      payload && payload.asOf && /^\d{4}-\d{2}-\d{2}$/.test(payload.asOf)
        ? payload.asOf
        : toDateOnlyString_(new Date());

    var syncedApps = syncAppsWithDate_(readAllApps_(), effectiveDate);
    var appInfo = null;
    if (payload && payload.appId === NEW_APP_IDEA_OPTION.id) {
      appInfo = NEW_APP_IDEA_OPTION;
    } else {
      for (var i = 0; i < syncedApps.length; i++) {
        if (syncedApps[i].id === payload.appId && syncedApps[i].isReleased) {
          appInfo = syncedApps[i];
          break;
        }
      }
    }
    if (!appInfo) {
      throw new Error('Please select an app that has already been released.');
    }

    var isAnon = Boolean(payload && payload.isAnonymous);
    var cleanName = !isAnon && payload.authorName ? String(payload.authorName).trim().slice(0, 80) : '';
    if (!isAnon && !cleanName) {
      throw new Error('Enter your name or toggle "Submit anonymously" to keep your card private.');
    }

    var autoEmail = '';
    if (!isAnon) {
      try {
        autoEmail = Session.getActiveUser().getEmail() || '';
      } catch (e) {
        autoEmail = '';
      }
    }

    var analysis = analyzeSuggestion_(rating, wentWell, toImprove);
    var id = 'sug_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7);
    var createdAt = new Date().toISOString();
    var voterKey = getEffectiveVoterKey_(fallbackVoterId);

    sheets.suggestionsSheet.appendRow([
      id,
      createdAt,
      appInfo.id,
      appInfo.name,
      appInfo.code,
      rating,
      wentWell,
      toImprove,
      isAnon,
      isAnon ? '' : cleanName,
      isAnon ? '' : autoEmail,
      analysis.sentimentScore,
      analysis.sentimentLabel,
      analysis.themes.join(', '),
      'new',
      1,
    ]);

    sheets.votesSheet.appendRow([id, voterKey]);

    return {
      suggestion: {
        id: id,
        appId: appInfo.id,
        appName: appInfo.name,
        appCode: appInfo.code,
        rating: rating,
        wentWell: wentWell,
        toImprove: toImprove,
        isAnonymous: isAnon,
        authorName: isAnon ? null : cleanName,
        authorEmail: isAnon || !autoEmail ? null : autoEmail,
        sentimentScore: analysis.sentimentScore,
        sentimentLabel: analysis.sentimentLabel,
        themes: analysis.themes,
        status: 'new',
        voteCount: 1,
        hasVoted: true,
        createdAt: createdAt,
      },
    };
  } finally {
    lock.releaseLock();
  }
}

function toggleVote(suggestionId, fallbackVoterId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var voterKey = getEffectiveVoterKey_(fallbackVoterId);
    var voteValues = sheets.votesSheet.getDataRange().getValues();
    var removedRow = -1;
    var count = 0;

    for (var r = 1; r < voteValues.length; r++) {
      if (String(voteValues[r][0]) === suggestionId) {
        if (String(voteValues[r][1]) === voterKey) {
          removedRow = r + 1;
        } else {
          count++;
        }
      }
    }

    var hasVoted = false;
    if (removedRow !== -1) {
      sheets.votesSheet.deleteRow(removedRow);
      hasVoted = false;
    } else {
      sheets.votesSheet.appendRow([suggestionId, voterKey]);
      count++;
      hasVoted = true;
    }

    var sugValues = sheets.suggestionsSheet.getDataRange().getValues();
    for (var s = 1; s < sugValues.length; s++) {
      if (String(sugValues[s][0]) === suggestionId) {
        sheets.suggestionsSheet.getRange(s + 1, 16).setValue(count);
        break;
      }
    }

    return { id: suggestionId, voteCount: count, hasVoted: hasVoted };
  } finally {
    lock.releaseLock();
  }
}

function updateSuggestionStatus(suggestionId, status) {
  requireAdmin_();
  var allowed = ['new', 'reviewing', 'planned', 'shipped'];
  if (allowed.indexOf(status) === -1) {
    throw new Error('Invalid status value.');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheets = ensureSheets_();
    var values = sheets.suggestionsSheet.getDataRange().getValues();
    for (var r = 1; r < values.length; r++) {
      if (String(values[r][0]) === suggestionId) {
        sheets.suggestionsSheet.getRange(r + 1, 15).setValue(status);
        var updated = readAllSuggestions_('').filter(function (item) {
          return item.id === suggestionId;
        })[0];
        return { suggestion: updated };
      }
    }
    throw new Error('Suggestion card not found.');
  } finally {
    lock.releaseLock();
  }
}

function getAnalytics(appIdFilter) {
  requireAdmin_();
  var allSuggestions = readAllSuggestions_('');
  var allApps = readAllApps_();
  var filtered =
    appIdFilter && appIdFilter !== 'all'
      ? allSuggestions.filter(function (s) { return s.appId === appIdFilter; })
      : allSuggestions;

  var totalCards = filtered.length;
  var ratingCounts = { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0 };
  var sentimentCounts = { Positive: 0, Neutral: 0, Constructive: 0 };
  var ratingSum = 0;
  var anonymousCount = 0;
  var totalVotes = 0;

  for (var i = 0; i < filtered.length; i++) {
    var item = filtered[i];
    ratingCounts[item.rating] = (ratingCounts[item.rating] || 0) + 1;
    sentimentCounts[item.sentimentLabel] = (sentimentCounts[item.sentimentLabel] || 0) + 1;
    ratingSum += item.rating;
    if (item.isAnonymous) anonymousCount++;
    totalVotes += item.voteCount;
  }

  var avgRating = totalCards > 0 ? Number((ratingSum / totalCards).toFixed(2)) : 0;
  var positiveRate = totalCards > 0 ? Math.round((sentimentCounts.Positive / totalCards) * 100) : 0;
  var anonymousRate = totalCards > 0 ? Math.round((anonymousCount / totalCards) * 100) : 0;

  var byDate = {};
  var sorted = filtered.slice().sort(function (a, b) {
    return a.createdAt.localeCompare(b.createdAt);
  });
  for (var d = 0; d < sorted.length; d++) {
    var key = sorted[d].createdAt.slice(0, 10);
    if (!byDate[key]) byDate[key] = [];
    byDate[key].push(sorted[d]);
  }

  var monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  var trends = Object.keys(byDate).sort().map(function (dateKey) {
    var list = byDate[dateKey];
    var pos = 0, neu = 0, con = 0, sum = 0;
    for (var j = 0; j < list.length; j++) {
      if (list[j].sentimentLabel === 'Positive') pos++;
      else if (list[j].sentimentLabel === 'Neutral') neu++;
      else con++;
      sum += list[j].rating;
    }
    var parts = dateKey.split('-');
    var label = (monthNames[Number(parts[1]) - 1] || '') + ' ' + Number(parts[2]);
    return {
      date: dateKey,
      label: label,
      total: list.length,
      positive: pos,
      neutral: neu,
      constructive: con,
      avgRating: Number((sum / list.length).toFixed(2)),
    };
  });

  var breakdownTargets = allApps.concat([NEW_APP_IDEA_OPTION]);
  var appBreakdown = [];
  for (var a = 0; a < breakdownTargets.length; a++) {
    var app = breakdownTargets[a];
    var appItems = allSuggestions.filter(function (s) { return s.appId === app.id; });
    if (appItems.length === 0) continue;
    var aSum = 0, aPos = 0, topV = 0;
    for (var k = 0; k < appItems.length; k++) {
      aSum += appItems[k].rating;
      if (appItems[k].sentimentLabel === 'Positive') aPos++;
      if (appItems[k].voteCount > topV) topV = appItems[k].voteCount;
    }
    appBreakdown.push({
      appId: app.id,
      appName: app.name,
      appCode: app.code,
      count: appItems.length,
      avgRating: Number((aSum / appItems.length).toFixed(2)),
      positivePct: Math.round((aPos / appItems.length) * 100),
      topVotes: topV,
    });
  }
  appBreakdown.sort(function (x, y) { return y.count - x.count; });

  var themeMap = {};
  for (var sIdx = 0; sIdx < filtered.length; sIdx++) {
    var sug = filtered[sIdx];
    for (var tIdx = 0; tIdx < sug.themes.length; tIdx++) {
      var tName = sug.themes[tIdx];
      if (!themeMap[tName]) {
        themeMap[tName] = { count: 0, pos: 0, con: 0, ratingSum: 0 };
      }
      themeMap[tName].count++;
      if (sug.sentimentLabel === 'Positive') themeMap[tName].pos++;
      if (sug.sentimentLabel === 'Constructive') themeMap[tName].con++;
      themeMap[tName].ratingSum += sug.rating;
    }
  }

  var themes = Object.keys(themeMap).map(function (tKey) {
    var st = themeMap[tKey];
    return {
      theme: tKey,
      count: st.count,
      positiveCount: st.pos,
      constructiveCount: st.con,
      avgRating: Number((st.ratingSum / st.count).toFixed(2)),
    };
  }).sort(function (x, y) { return y.count - x.count; });

  return {
    totalCards: totalCards,
    avgRating: avgRating,
    positiveRate: positiveRate,
    anonymousRate: anonymousRate,
    totalVotes: totalVotes,
    ratingCounts: ratingCounts,
    sentimentCounts: sentimentCounts,
    trends: trends,
    appBreakdown: appBreakdown,
    themes: themes,
  };
}
