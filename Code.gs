/**
 * OBZA LOG BACKEND - Google Apps Script
 *
 * Actions: lookup | login | enroll | punch
 * Sign-in is by the last 4 digits of the worker's NRIC (Workers sheet, column NRIC_Last4).
 * Sheets : Workers, Sites, Punches, Settings, Timesheet, Summary
 */

const SHEET = {
  WORKERS: 'Workers',
  SITES: 'Sites',
  PUNCHES: 'Punches',
  SETTINGS: 'Settings',
  TIMESHEET: 'Timesheet',
  SUMMARY: 'Summary'
};

const DEFAULTS = {
  FACE_THRESHOLD: 0.5,
  MAX_GPS_ACCURACY_M: 100,
  MAX_PIN_FAILURES: 5,
  SAVE_SELFIES: true,
  GEOFENCE_ON_CLOCK_OUT: true,
  OT_THRESHOLD_HOURS: 8,
  BREAK_DEDUCTED: true,
  BREAK_REQUIRES_FACE: true,
  CLOCK_IN_LIMIT: '08:00',
  CLOCK_OUT_LIMIT: '17:00'
};

const SETTING_NOTES = {
  FACE_THRESHOLD: 'Max face distance to accept. Lower = stricter (0.4 to 0.6 typical).',
  MAX_GPS_ACCURACY_M: 'Reject punches when GPS accuracy is worse than this many metres.',
  MAX_PIN_FAILURES: 'Wrong NRIC attempts allowed for one worker before a 10-minute lockout.',
  SAVE_SELFIES: 'TRUE = save the photo of every attempt to Google Drive.',
  GEOFENCE_ON_CLOCK_OUT: 'TRUE = worker must also be inside a site to clock out.',
  OT_THRESHOLD_HOURS: 'Hours of work per day before overtime starts (default 8).',
  BREAK_DEDUCTED: 'TRUE = breaks are unpaid and subtracted from worked hours. FALSE = breaks are tracked but still count as work.',
  BREAK_REQUIRES_FACE: 'TRUE = starting and ending a break also needs a face check. FALSE = one tap.',
  CLOCK_IN_LIMIT: 'Default 24h time (HH:mm) if a site has no ClockInLimit set. Leave blank to disable.',
  CLOCK_OUT_LIMIT: 'Default 24h time (HH:mm) if a site has no ClockOutLimit set. Leave blank to disable.'
};

const PUNCH_TYPES = ['IN', 'OUT', 'BREAK_START', 'BREAK_END'];

const LOOKUP_MAX_MISSES_DEVICE = 8;
const LOOKUP_MAX_MISSES_ALL = 80;

class UserError extends Error {
  constructor(msg, extra) { super(msg); this.extra = extra || null; }
}
function fail_(msg, extra) { throw new UserError(msg, extra); }

/* ===================== Web app entry points ===================== */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Obza Log - Clock In')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Bad request.' }); }
  return json_(handle_(req));
}

function doOptions() {
  return json_({ ok: true });
}

function apiCall(req) {
  return handle_(req);
}

function handle_(req) {
  try {
    switch (req && req.action) {
      case 'lookup': return lookup_(req);
      case 'login':  return login_(req);
      case 'enroll': return enroll_(req);
      case 'punch':  return punch_(req);
      default: fail_('Unknown request.');
    }
  } catch (err) {
    const isUser = err instanceof UserError;
    if (!isUser) console.error((err && err.stack) || err);
    const out = { ok: false, error: isUser ? err.message : 'Server error. Please try again.' };
    return isUser && err.extra ? Object.assign(out, err.extra) : out;
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON)
    .setHeaders({
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type'
    });
}

/* ========================== Actions ============================= */

function login_(req) {
  return profile_(auth_(req.workerId, req.ic));
}

function enroll_(req) {
  const a = auth_(req.workerId, req.ic);
  const idx = a.w.t.idx;
  if (String(a.w.row[idx.Descriptors] || '').trim()) {
    fail_('Your face is already enrolled. Ask your admin to reset it.');
  }
  const ds = req.descriptors;
  if (!Array.isArray(ds) || ds.length < 1 || ds.length > 5 || !ds.every(validDesc_)) {
    fail_('Invalid face data. Please try again.');
  }
  const url = saveSelfie_(req.photo, 'enroll_' + a.id + '_' + stamp_(new Date()));
  const sh = a.w.t.sh, r = a.w.rowNum;
  sh.getRange(r, idx.Descriptors + 1).setValue(JSON.stringify(ds));
  sh.getRange(r, idx.EnrolledAt + 1).setValue(new Date());
  sh.getRange(r, idx.ReferencePhoto + 1).setValue(url);
  const p = profile_(a);
  p.enrolled = true;
  return p;
}

function stateError_(type, state) {
  if (type === 'IN' && state !== 'out') return 'You are already clocked in.';
  if (type === 'OUT' && state === 'out') return 'You are not clocked in.';
  if (type === 'OUT' && state === 'break') return 'You are on a break. End your break before clocking out.';
  if (type === 'BREAK_START' && state === 'out') return 'Clock in before starting a break.';
  if (type === 'BREAK_START' && state === 'break') return 'You are already on a break.';
  if (type === 'BREAK_END' && state === 'out') return 'You are not clocked in.';
  if (type === 'BREAK_END' && state === 'in') return 'You are not on a break.';
  return '';
}

function normLimit_(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'HH:mm');
  }
  const m = /^(\d{1,2}):(\d{2})/.exec(String(val).trim());
  if (!m) return '';
  return ('0' + m[1]).slice(-2) + ':' + m[2];
}

function evaluateTimeFlag_(type, now, cfg, site) {
  const tz = Session.getScriptTimeZone();
  const curHHMM = Utilities.formatDate(now, tz, 'HH:mm');
  const parseMin = function (str) {
    const m = /^(\d{1,2}):(\d{2})$/.exec(String(str || '').trim());
    if (!m) return null;
    return Number(m[1]) * 60 + Number(m[2]);
  };
  const curMin = parseMin(curHHMM);
  if (curMin === null) return '';

  const inLimit = (site && site.clockInLimit) || cfg.CLOCK_IN_LIMIT;
  const outLimit = (site && site.clockOutLimit) || cfg.CLOCK_OUT_LIMIT;

  if (type === 'IN') {
    const lim = parseMin(inLimit);
    if (lim !== null && curMin > lim) {
      return 'LATE CLOCK IN (Limit ' + inLimit + ')';
    }
  } else if (type === 'OUT') {
    const lim = parseMin(outLimit);
    if (lim !== null && curMin < lim) {
      return 'EARLY CLOCKED OUT (Limit ' + outLimit + ')';
    }
  }
  return '';
}

function punch_(req) {
  const a = auth_(req.workerId, req.ic);
  const w = a.w, cfg = a.cfg, id = a.id, idx = w.t.idx;
  const type = String(req.type || '');
  if (PUNCH_TYPES.indexOf(type) === -1) fail_('Unknown request.');
  const isBreak = type === 'BREAK_START' || type === 'BREAK_END';
  const isSuper = isSuperuser_(w.row, idx);

  const stored = String(w.row[idx.Descriptors] || '').trim();
  if (!stored) fail_('Face not enrolled yet. Please enroll first.');

  const before = history_(id, cfg);
  const stateErr = stateError_(type, before.state);
  if (stateErr) fail_(stateErr);

  const needGeo = !isBreak && !isSuper;
  const needFace = !isBreak || cfg.BREAK_REQUIRES_FACE;

  const hasGps = [req.lat, req.lng, req.accuracy].every(function (v) { return typeof v === 'number' && isFinite(v); });
  let best = null, reason = '';

  // ---- Geofence ----
  if (needGeo) {
    const sites = sitesFor_(w.row[idx.AllowedSites]);
    if (!sites.length) fail_('No work site is assigned to you. Contact your admin.');
    if (!hasGps) {
      reason = 'Location unavailable. Turn on GPS and try again.';
    } else {
      const scored = sites
        .map(function (s) { return { s: s, d: haversine_(req.lat, req.lng, s.lat, s.lng) }; })
        .sort(function (x, y) { return x.d - y.d; });
      best = scored.find(function (x) { return x.d <= x.s.radius; }) || scored[0];
      if (type === 'IN' || cfg.GEOFENCE_ON_CLOCK_OUT) {
        if (req.accuracy > cfg.MAX_GPS_ACCURACY_M) {
          reason = 'GPS signal too weak (about ' + Math.round(req.accuracy) + ' m). Move to an open area and retry.';
        } else if (best.d > best.s.radius) {
          reason = 'You are ' + Math.round(best.d) + ' m from ' + best.s.name + ' (allowed ' + best.s.radius + ' m).';
        }
      }
    }
  }

  // ---- Face match ----
  let faceDist = null;
  if (!reason && needFace) {
    if (!validDesc_(req.descriptor)) {
      reason = isBreak ? 'Face verification is required for breaks. Please try again.' : 'Face data missing. Please try again.';
    } else {
      let enrolled;
      try { enrolled = JSON.parse(stored); } catch (e) { fail_('Face data is corrupted. Ask your admin to reset it.'); }
      faceDist = minDistance_(req.descriptor, enrolled);
      if (faceDist > cfg.FACE_THRESHOLD) reason = 'Face did not match. Try again in better light.';
    }
  }

  // ---- Time limit check (uses matched site's limits, falling back to Settings) ----
  const now = new Date();
  const timeFlag = (reason || isSuper) ? '' : evaluateTimeFlag_(type, now, cfg, best ? best.s : null);

  // ---- Log ----
  const selfie = needFace ? saveSelfie_(req.photo, type + '_' + id + '_' + stamp_(now)) : '';
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET.PUNCHES);
  const punchTbl = table_(SHEET.PUNCHES);

  const row = [
    now, id, w.row[idx.Name], type, reason ? 'REJECTED' : 'OK', reason,
    best ? best.s.id : '', best ? best.s.name : '',
    hasGps ? req.lat : '', hasGps ? req.lng : '',
    hasGps ? Math.round(req.accuracy) : '',
    best ? Math.round(best.d) : '',
    faceDist === null ? '' : Math.round(faceDist * 1000) / 1000,
    selfie, String(req.device || '').slice(0, 150)
  ];
  if (punchTbl.idx.Flag !== undefined) {
    while (row.length < punchTbl.idx.Flag) row.push('');
    row[punchTbl.idx.Flag] = timeFlag;
  }

  if (reason) {
    sh.appendRow(row);
    fail_(reason, isBreak ? { breakFace: !!cfg.BREAK_REQUIRES_FACE } : null);
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const again = stateError_(type, history_(id, cfg).state);
    if (again) fail_(again);
    sh.appendRow(row);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const p = profile_(a);
  p.time = now.toISOString();
  p.type = type;
  p.siteName = best ? best.s.name : '';
  p.timeFlag = timeFlag;
  return p;
}

/* ===================== Auth & profile ===================== */

function lookup_(req) {
  const raw = String(req.ic === null || req.ic === undefined ? '' : req.ic).trim();
  if (!/^\d{4}$/.test(raw)) fail_('Please key in exactly 4 digits.');
  lookupGuard_(req.deviceId, false);

  const t = table_(SHEET.WORKERS);
  if (t.idx.NRIC_Last4 === undefined) {
    fail_('The Workers sheet has no NRIC_Last4 column. Admin: run Attendance > Set up sheets.');
  }
  const hits = [];
  t.rows.forEach(function (r) {
    if (String(r[t.idx.WorkerID]).trim() !== '' &&
        String(r[t.idx.Active]).toUpperCase() !== 'FALSE' &&
        normIc_(r[t.idx.NRIC_Last4]) === raw) {
      hits.push({
        workerId: String(r[t.idx.WorkerID]).trim(),
        name: String(r[t.idx.Name]),
        designation: designationOf_(r, t.idx)
      });
    }
  });
  if (!hits.length) {
    lookupGuard_(req.deviceId, true);
    fail_('No record found. Please key in the last 4 digits of your NRIC again.');
  }
  return { ok: true, candidates: hits };
}

function lookupGuard_(deviceId, miss) {
  const cache = CacheService.getScriptCache();
  const dev = 'lkdev_' + (String(deviceId || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 40) || 'none');
  const all = 'lkall';
  const d = Number(cache.get(dev) || 0), g = Number(cache.get(all) || 0);
  if (miss) {
    cache.put(dev, String(d + 1), 600);
    cache.put(all, String(g + 1), 600);
    return;
  }
  if (d >= LOOKUP_MAX_MISSES_DEVICE || g >= LOOKUP_MAX_MISSES_ALL) {
    fail_('Too many attempts. Please wait 10 minutes and try again.');
  }
}

function normIc_(v) {
  const s = String(v === null || v === undefined ? '' : v).replace(/\D/g, '');
  if (!s) return '';
  return s.length > 4 ? s.slice(-4) : ('0000' + s).slice(-4);
}

function designationOf_(row, idx) {
  return idx.Designation === undefined ? '' : String(row[idx.Designation] || '');
}

function isSuperuser_(row, idx) {
  return idx.IsSuperuser !== undefined && String(row[idx.IsSuperuser]).trim().toUpperCase() === 'TRUE';
}

function competenciesOf_(row, idx) {
  if (idx.Competency === undefined) return [];
  return String(row[idx.Competency] || '')
    .split(',')
    .map(function (s) { return s.trim(); })
    .filter(Boolean);
}

function auth_(workerId, ic) {
  const id = String(workerId || '').trim();
  const code = normIc_(ic);
  if (!id || !code) fail_('Please sign in again.');

  const cfg = settings_();
  const cache = CacheService.getScriptCache();
  const key = 'pinfail_' + id.toLowerCase();
  const fails = Number(cache.get(key) || 0);
  if (fails >= cfg.MAX_PIN_FAILURES) fail_('Too many wrong attempts. Try again in 10 minutes.');

  const w = findWorker_(id);
  const ok = !!w && w.t.idx.NRIC_Last4 !== undefined &&
    String(w.row[w.t.idx.Active]).toUpperCase() !== 'FALSE' &&
    normIc_(w.row[w.t.idx.NRIC_Last4]) === code;
  if (!ok) {
    cache.put(key, String(fails + 1), 600);
    fail_('Sign-in failed. Please key in the last 4 digits of your NRIC again.');
  }
  cache.remove(key);
  return { w: w, cfg: cfg, id: String(w.row[w.t.idx.WorkerID]).trim() };
}

function profile_(a) {
  const idx = a.w.t.idx, row = a.w.row;
  const hist = history_(a.id, a.cfg);
  return {
    ok: true,
    name: String(row[idx.Name]),
    designation: designationOf_(row, idx),
    competencies: competenciesOf_(row, idx),
    isSuperuser: isSuperuser_(row, idx),
    enrolled: String(row[idx.Descriptors] || '').trim() !== '',
    sites: sitesFor_(row[idx.AllowedSites]),
    state: hist.state,
    since: hist.since,
    breakSince: hist.breakSince,
    recent: hist.recent,
    today: today_(hist.punches, a.cfg, new Date()),
    todayWarnings: hist.todayWarnings,
    otHours: a.cfg.OT_THRESHOLD_HOURS,
    breakDeducted: !!a.cfg.BREAK_DEDUCTED,
    breakFace: !!a.cfg.BREAK_REQUIRES_FACE,
    clockInLimit: String(a.cfg.CLOCK_IN_LIMIT || ''),
    clockOutLimit: String(a.cfg.CLOCK_OUT_LIMIT || ''),
    maxAccuracy: a.cfg.MAX_GPS_ACCURACY_M
  };
}

/* ===================== Data helpers ===================== */

function table_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) fail_('Sheet "' + name + '" is missing. Run Attendance > Set up sheets.');
  const values = sh.getDataRange().getValues();
  const head = values.shift() || [];
  const idx = {};
  head.forEach(function (h, i) { idx[String(h).trim()] = i; });
  return { sh: sh, idx: idx, rows: values };
}

function findWorker_(id) {
  const t = table_(SHEET.WORKERS);
  const want = String(id).trim().toLowerCase();
  for (let i = 0; i < t.rows.length; i++) {
    if (String(t.rows[i][t.idx.WorkerID]).trim().toLowerCase() === want) {
      return { t: t, row: t.rows[i], rowNum: i + 2 };
    }
  }
  return null;
}

function parseSiteRow_(r, idx) {
  return {
    id: String(r[idx.SiteID]).trim(),
    name: String(r[idx.Name]),
    lat: Number(r[idx.Lat]),
    lng: Number(r[idx.Lng]),
    radius: Number(r[idx.RadiusM]) || 100,
    clockInLimit: idx.ClockInLimit !== undefined ? normLimit_(r[idx.ClockInLimit]) : '',
    clockOutLimit: idx.ClockOutLimit !== undefined ? normLimit_(r[idx.ClockOutLimit]) : ''
  };
}

function sitesFor_(allowedCsv) {
  const t = table_(SHEET.SITES);
  const allow = String(allowedCsv || '').split(',')
    .map(function (s) { return s.trim().toLowerCase(); })
    .filter(Boolean);
  return t.rows
    .filter(function (r) {
      const sid = String(r[t.idx.SiteID]).trim();
      return sid !== '' &&
        String(r[t.idx.Active]).toUpperCase() !== 'FALSE' &&
        (!allow.length || allow.indexOf(sid.toLowerCase()) > -1);
    })
    .map(function (r) { return parseSiteRow_(r, t.idx); });
}

function allSitesMap_() {
  const map = {};
  try {
    const t = table_(SHEET.SITES);
    t.rows.forEach(function (r) {
      const sid = String(r[t.idx.SiteID]).trim();
      if (sid) map[sid.toLowerCase()] = parseSiteRow_(r, t.idx);
    });
  } catch (e) { /* ignore if Sites missing */ }
  return map;
}

function history_(wid, cfg) {
  cfg = cfg || settings_();
  const empty = { state: 'out', since: null, breakSince: null, recent: [], punches: [], todayWarnings: [] };
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET.PUNCHES);
  const last = sh.getLastRow();
  if (last < 2) return empty;
  const start = Math.max(2, last - 999);
  const cols = Math.max(8, sh.getLastColumn());
  const vals = sh.getRange(start, 1, last - start + 1, cols).getValues();
  const sitesMap = allSitesMap_();
  const want = String(wid).toLowerCase();
  const punches = [];
  vals.forEach(function (r) {
    if (String(r[1]).trim().toLowerCase() === want && r[4] === 'OK') {
      const ts = new Date(r[0]);
      const type = String(r[3]);
      const siteId = String(r[6] || '').trim().toLowerCase();
      const site = siteId ? sitesMap[siteId] : null;
      const flag = evaluateTimeFlag_(type, ts, cfg, site);
      punches.push({ ts: ts, type: type, flag: flag });
    }
  });
  punches.sort(function (x, y) { return x.ts - y.ts; });
  if (!punches.length) return empty;

  const lastP = punches[punches.length - 1];
  const state = lastP.type === 'OUT' ? 'out' : (lastP.type === 'BREAK_START' ? 'break' : 'in');
  let since = null, breakSince = null;
  if (state !== 'out') {
    for (let i = punches.length - 1; i >= 0; i--) {
      if (punches[i].type === 'IN') { since = punches[i].ts.toISOString(); break; }
    }
    since = since || lastP.ts.toISOString();
    if (state === 'break') breakSince = lastP.ts.toISOString();
  }
  const recent = punches.slice(-5).reverse().map(function (p) {
    return { type: p.type, time: p.ts.toISOString(), flag: p.flag };
  });

  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const todayWarnings = [];
  punches.forEach(function (p) {
    if (p.flag && Utilities.formatDate(p.ts, tz, 'yyyy-MM-dd') === todayStr) {
      if (todayWarnings.indexOf(p.flag) === -1) todayWarnings.push(p.flag);
    }
  });

  return { state: state, since: since, breakSince: breakSince, recent: recent, punches: punches, todayWarnings: todayWarnings };
}

function fold_(punches, nowMs, deductBreaks) {
  const sessions = [];
  let cur = null;
  punches.forEach(function (p) {
    const ms = p.ts.getTime();
    if (p.type === 'IN') {
      if (cur) { cur.abandoned = true; sessions.push(cur); }
      cur = { start: ms, end: null, breakMs: 0, breakStart: null, abandoned: false };
    } else if (!cur) {
      return;
    } else if (p.type === 'BREAK_START') {
      if (cur.breakStart === null) cur.breakStart = ms;
    } else if (p.type === 'BREAK_END') {
      if (cur.breakStart !== null) { cur.breakMs += ms - cur.breakStart; cur.breakStart = null; }
    } else if (p.type === 'OUT') {
      if (cur.breakStart !== null) { cur.breakMs += ms - cur.breakStart; cur.breakStart = null; }
      cur.end = ms;
      sessions.push(cur);
      cur = null;
    }
  });
  if (cur) sessions.push(cur);

  return sessions.map(function (s) {
    const open = s.end === null;
    const live = open && !s.abandoned && nowMs !== null && nowMs !== undefined;
    const end = s.end !== null ? s.end : (live ? nowMs : null);
    let breakMs = s.breakMs;
    if (s.breakStart !== null && live) breakMs += Math.max(0, end - s.breakStart);
    let workMs = 0;
    if (end !== null) {
      const total = Math.max(0, end - s.start);
      workMs = deductBreaks ? Math.max(0, total - breakMs) : total;
    }
    return { start: s.start, end: s.end, open: open, abandoned: s.abandoned, onBreak: s.breakStart !== null, breakMs: breakMs, workMs: workMs };
  });
}

function today_(punches, cfg, now) {
  const tz = Session.getScriptTimeZone();
  const day = function (ms) { return Utilities.formatDate(new Date(ms), tz, 'yyyy-MM-dd'); };
  const sessions = fold_(punches, now.getTime(), cfg.BREAK_DEDUCTED).filter(function (s) { return !s.abandoned; });
  const live = sessions.filter(function (s) { return s.open; })[0];
  const anchor = live ? day(live.start) : day(now.getTime());
  let work = 0, brk = 0;
  sessions.forEach(function (s) {
    if (day(s.start) === anchor) { work += s.workMs; brk += s.breakMs; }
  });
  return { workedMin: Math.floor(work / 60000), breakMin: Math.floor(brk / 60000), asOf: now.toISOString() };
}

function settings_() {
  const out = Object.assign({}, DEFAULTS);
  try {
    table_(SHEET.SETTINGS).rows.forEach(function (r) {
      const k = String(r[0]).trim();
      if (k in DEFAULTS && r[1] !== '' && r[1] !== null) {
        if (typeof DEFAULTS[k] === 'boolean') {
          out[k] = String(r[1]).toUpperCase() === 'TRUE';
        } else if (typeof DEFAULTS[k] === 'string') {
          if (r[1] instanceof Date) {
            out[k] = Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'HH:mm');
          } else {
            out[k] = String(r[1]).trim();
          }
        } else {
          out[k] = isFinite(Number(r[1])) ? Number(r[1]) : DEFAULTS[k];
        }
      }
    });
  } catch (e) { /* fall back to defaults */ }
  return out;
}

function getProp_(key, makeFn) {
  const p = PropertiesService.getScriptProperties();
  let v = p.getProperty(key);
  if (!v) { v = makeFn(); p.setProperty(key, v); }
  return v;
}

function saveSelfie_(dataUrl, name) {
  if (!settings_().SAVE_SELFIES || !dataUrl || dataUrl.length > 400000) return '';
  const m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(dataUrl);
  if (!m) return '';
  const folderId = getProp_('SELFIE_FOLDER_ID', function () { return DriveApp.createFolder('Attendance selfies').getId(); });
  const blob = Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', name + '.jpg');
  return DriveApp.getFolderById(folderId).createFile(blob).getUrl();
}

/* ===================== Math helpers ===================== */

function haversine_(lat1, lng1, lat2, lng2) {
  const R = 6371000, rad = Math.PI / 180;
  const dLat = (lat2 - lat1) * rad, dLng = (lng2 - lng1) * rad;
  const x = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(lat1 * rad) * Math.cos(lat2 * rad) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return 2 * R * Math.asin(Math.min(1, Math.sqrt(x)));
}

function validDesc_(d) {
  return Array.isArray(d) && d.length === 128 &&
    d.every(function (x) { return typeof x === 'number' && isFinite(x); });
}

function euclid_(a, b) {
  let s = 0;
  for (let i = 0; i < 128; i++) { const d = a[i] - b[i]; s += d * d; }
  return Math.sqrt(s);
}

function minDistance_(desc, enrolledList) {
  let best = Infinity;
  enrolledList.forEach(function (e) { if (validDesc_(e)) best = Math.min(best, euclid_(desc, e)); });
  if (best === Infinity) fail_('Face data is corrupted. Ask your admin to reset it.');
  return best;
}

function stamp_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
}

/* ===================== Admin: menu, setup, timesheet ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Attendance')
    .addItem('Set up sheets', 'setup')
    .addItem('Build timesheet', 'buildTimesheet')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const headerRow = function (sh) {
    return sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0]
      .map(function (h) { return String(h).trim(); });
  };
  const ensure = function (name, headers) {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sh.setFrozenRows(1);
    } else {
      const have = headerRow(sh);
      headers.forEach(function (h) {
        if (have.indexOf(h) === -1) {
          have.push(h);
          sh.getRange(1, have.length).setValue(h).setFontWeight('bold');
        }
      });
    }
    return sh;
  };
  const formatCol = function (sh, header, fmt) {
    const c = headerRow(sh).indexOf(header) + 1;
    if (c > 0) sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat(fmt);
  };

  const workers = ensure(SHEET.WORKERS, ['WorkerID', 'Name', 'Designation', 'Competency', 'NRIC_Last4', 'Active', 'IsSuperuser', 'AllowedSites', 'Descriptors', 'EnrolledAt', 'ReferencePhoto']);
  const sites = ensure(SHEET.SITES, ['SiteID', 'Name', 'Lat', 'Lng', 'RadiusM', 'Active', 'ClockInLimit', 'ClockOutLimit']);
  const punches = ensure(SHEET.PUNCHES, ['Timestamp', 'WorkerID', 'Name', 'Type', 'Status', 'Reason', 'SiteID', 'SiteName', 'Lat', 'Lng', 'AccuracyM', 'DistanceM', 'FaceDistance', 'Selfie', 'Device', 'Flag']);
  const settings = ensure(SHEET.SETTINGS, ['Key', 'Value', 'Notes']);

  formatCol(workers, 'WorkerID', '@');
  formatCol(workers, 'NRIC_Last4', '@');

  const superIdx = headerRow(workers).indexOf('IsSuperuser') + 1;
  if (superIdx > 0 && workers.getLastRow() >= 2) {
    const numRows = workers.getLastRow() - 1;
    const superRange = workers.getRange(2, superIdx, numRows, 1);
    const existing = superRange.getValues();
    const values = existing.map(function (row) {
      const v = String(row[0]).trim().toUpperCase();
      return [v === 'TRUE' ? 'TRUE' : 'FALSE'];
    });
    superRange.setValues(values);
  }

  formatCol(sites, 'ClockInLimit', '@');
  formatCol(sites, 'ClockOutLimit', '@');
  formatCol(punches, 'WorkerID', '@');
  formatCol(punches, 'Timestamp', 'yyyy-mm-dd hh:mm:ss');
  formatCol(settings, 'Value', '@');

  if (sites.getLastRow() < 2) {
    sites.appendRow(['HQ', 'Head Office (EDIT ME)', 3.139, 101.6869, 150, true, '09:00', '18:00']);
  }

  const haveKeys = settings.getDataRange().getValues().map(function (r) { return String(r[0]).trim(); });
  Object.keys(DEFAULTS).forEach(function (k) {
    if (haveKeys.indexOf(k) === -1) settings.appendRow([k, DEFAULTS[k], SETTING_NOTES[k]]);
  });

  getProp_('SELFIE_FOLDER_ID', function () { return DriveApp.createFolder('Attendance selfies').getId(); });

  SpreadsheetApp.getActiveSpreadsheet().toast('Setup done. ClockInLimit and ClockOutLimit columns added to Sites tab.');
}

function buildTimesheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = Session.getScriptTimeZone();
  const cfg = settings_();
  const thr = Number(cfg.OT_THRESHOLD_HOURS);
  const fmt = function (ms, p) { return Utilities.formatDate(new Date(ms), tz, p); };
  const round2 = function (x) { return Math.round(x * 100) / 100; };
  const t = table_(SHEET.PUNCHES);
  const sitesMap = allSitesMap_();

  const byWorker = {};
  t.rows.forEach(function (r) {
    if (r[t.idx.Status] !== 'OK') return;
    const id = String(r[t.idx.WorkerID]).trim();
    if (!id) return;
    const w = byWorker[id] || (byWorker[id] = { name: '', punches: [] });
    w.name = r[t.idx.Name];
    const ts = new Date(r[t.idx.Timestamp]);
    const type = String(r[t.idx.Type]);
    const siteId = t.idx.SiteID !== undefined ? String(r[t.idx.SiteID] || '').trim().toLowerCase() : '';
    const site = siteId ? sitesMap[siteId] : null;
    w.punches.push({ ts: ts, type: type, flag: evaluateTimeFlag_(type, ts, cfg, site) });
  });

  const days = {};
  Object.keys(byWorker).forEach(function (id) {
    const w = byWorker[id];
    w.punches.sort(function (x, y) { return x.ts - y.ts; });

    const flagsByDate = {};
    w.punches.forEach(function (p) {
      if (p.flag) {
        const dt = fmt(p.ts.getTime(), 'yyyy-MM-dd');
        flagsByDate[dt] = flagsByDate[dt] || [];
        if (flagsByDate[dt].indexOf(p.flag) === -1) flagsByDate[dt].push(p.flag);
      }
    });

    fold_(w.punches, null, cfg.BREAK_DEDUCTED).forEach(function (s) {
      const date = fmt(s.start, 'yyyy-MM-dd');
      const key = date + '|' + id;
      const d = days[key] || (days[key] = { date: date, id: id, name: w.name, first: s.start, last: null, workMs: 0, breakMs: 0, notes: [] });
      const note = function (n) { if (d.notes.indexOf(n) === -1) d.notes.push(n); };
      (flagsByDate[date] || []).forEach(note);
      d.first = Math.min(d.first, s.start);
      d.workMs += s.workMs;
      d.breakMs += s.breakMs;
      if (s.abandoned) {
        note('Missing clock-out (not counted)');
      } else if (s.open) {
        note(s.onBreak ? 'Still on break (not counted)' : 'Still clocked in (not counted)');
      } else {
        d.last = Math.max(d.last || 0, s.end);
        if (fmt(s.end, 'yyyy-MM-dd') !== date) note('Overnight shift');
      }
    });
  });

  const rows = Object.keys(days).sort().map(function (k) {
    const d = days[k];
    const worked = d.workMs / 3600000;
    return [d.date, d.id, d.name, fmt(d.first, 'HH:mm'), d.last ? fmt(d.last, 'HH:mm') : '',
            Math.round(d.breakMs / 60000), round2(worked), round2(Math.min(worked, thr)), round2(Math.max(0, worked - thr)),
            d.notes.join('; ')];
  });

  const sums = {};
  rows.forEach(function (r) {
    const s = sums[r[1]] || (sums[r[1]] = { id: r[1], name: r[2], days: 0, worked: 0, regular: 0, ot: 0, brk: 0 });
    if (r[6] > 0) s.days++;
    s.worked += r[6]; s.regular += r[7]; s.ot += r[8]; s.brk += r[5];
  });
  const sumRows = Object.keys(sums).sort().map(function (id) {
    const s = sums[id];
    return [s.id, s.name, s.days, round2(s.worked), round2(s.regular), round2(s.ot), s.brk];
  });

  const write = function (name, header, body, textCols, hourCols) {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.clear();
    textCols.forEach(function (c) { sh.getRange(1, c, body.length + 1, 1).setNumberFormat('@'); });
    const all = [header].concat(body);
    sh.getRange(1, 1, all.length, header.length).setValues(all);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (body.length) hourCols.forEach(function (c) { sh.getRange(2, c, body.length, 1).setNumberFormat('0.00'); });
  };
  write(SHEET.TIMESHEET, ['Date', 'WorkerID', 'Name', 'First in', 'Last out', 'Break (min)', 'Worked (h)', 'Regular (h)', 'Overtime (h)', 'Note'],
        rows, [1, 2, 4, 5], [7, 8, 9]);
  write(SHEET.SUMMARY, ['WorkerID', 'Name', 'Days worked', 'Worked (h)', 'Regular (h)', 'Overtime (h)', 'Break (min)'],
        sumRows, [1], [4, 5, 6]);
}