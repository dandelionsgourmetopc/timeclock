/**
 * Fajardos Family KTV — reservations (Jomu, December 4, 2026).
 * Lives in the Dandelions Time Clock project and uses its helpers (read_, append_, save_, sess_, lock_, at_, dKey_ ...).
 * Data: tabs KtvRooms, KtvBookings, KtvClosed, KtvLog in the TIME CLOCK DATABASE. Settings: KTV_* rows in the Settings tab.
 * First time: run ktvSetup() once from the editor (creates tabs, settings, rooms and the 5-minute alert timer).
 * Customer page: https://dandelionsgourmetopc.github.io/timeclock/ktv/   Staff page: .../ktv/staff.html
 */
var KTV_PAGES = 'https://dandelionsgourmetopc.github.io/timeclock/ktv/';
var KTV_TABS = {
  KtvRooms: ['room', 'name', 'type', 'minPax', 'maxPax', 'hourly', 'package', 'color', 'active', 'photo'],
  KtvBookings: ['resNo', 'token', 'createdAt', 'source', 'name', 'mobile', 'date', 'start', 'startMs', 'endMs', 'room', 'pax', 'rate', 'hours',
    'base', 'sc', 'est', 'occasion', 'requests', 'status', 'checkInAt', 'checkInBy', 'receiptNo', 'receiptTotal', 'receiptFile', 'receiptCheck',
    'sessStart', 'sessEnd', 'cancelReason', 'cancelBy', 'cancelOkBy', 'cancelAt', 'prevStatus', 'alertMark', 'createdBy', 'updatedAt', 'updatedBy'],
  KtvClosed: ['date', 'reason', 'addedBy', 'addedAt'],
  KtvLog: ['time', 'resNo', 'by', 'action']
};
var KTV_DEFAULTS = {
  KTV_ONLINE: ['yes', 'KTV: customers can book online (yes or no).'],
  KTV_BRANCH_NAME: ['Fajardos Family KTV', 'KTV: name shown on the reservation page.'],
  KTV_STAFF_BRANCH: ['DAS', 'KTV: staff of this branch can open the KTV staff app (managers, COO and CEO always can).'],
  KTV_PREFIX: ['FKTV', 'KTV: reservation number prefix.'],
  KTV_HOURS: ['Mon=closed;Tue=14:00-23:00;Wed=14:00-23:00;Thu=14:00-23:00;Fri=14:00-23:00;Sat=14:00-23:00;Sun=13:00-22:00', 'KTV: opening hours. Online arrival times stay inside these hours.'],
  KTV_LAST_END: ['03:00', 'KTV: latest time any session can end (staff OT limit).'],
  KTV_PACKAGE_HOURS: ['4', 'KTV: hours in the consumable package (change to 3 when the new package starts; old bookings keep their hours).'],
  KTV_SERVICE_PCT: ['5', 'KTV: service charge %, on hourly and package bills.'],
  KTV_HOLD_MIN: ['60', 'KTV: minutes a room is held for a late guest before the booking is voided.'],
  KTV_LATE_ALERT_MIN: ['10', 'KTV: a late alert is posted every this many minutes.'],
  KTV_GAP_MIN: ['20', 'KTV: cleaning gap in minutes between bookings in the same room.'],
  KTV_MAX_DAYS: ['20', 'KTV: customers can book up to this many days ahead.'],
  KTV_LEAD_MIN: ['60', 'KTV: online bookings must be made at least this many minutes before arrival.'],
  KTV_SLOT_MIN: ['30', 'KTV: arrival times are offered every this many minutes.'],
  KTV_MAX_HOURS: ['8', 'KTV: most hours for an hourly booking.'],
  KTV_CHAT_WEBHOOK: ['', 'KTV: Google Chat webhook for the "Fajardos KTV Alerts" space. Keep private.'],
  KTV_SECRET: ['', 'KTV: set automatically. Signs booking QR codes. Do not share.']
};
/** Functions the GitHub pages may call (added to the time clock's API_ALLOW list). */
['ktvPublicConfig', 'ktvAvailability', 'ktvBook', 'ktvFind', 'ktvCustomerCancel', 'ktvMe', 'ktvList', 'ktvGet', 'ktvScan', 'ktvCheckIn', 'ktvReceipt', 'ktvApproveReceipt',
  'ktvStart', 'ktvExtend', 'ktvEnd', 'ktvRequestCancel', 'ktvDecideCancel', 'ktvStaffBook', 'ktvClosedSave', 'ktvHistory'].forEach(function (f) { API_ALLOW[f] = 1; });
var KTV_ACTIVE = { 'Booked': 1, 'Late': 1, 'Ordering': 1, 'In session': 1, 'Cancel pending': 1 };
var KTV_DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

/* ---------- setup (run once) ---------- */
function ktvSetup() {
  ktvTabs_();
  var ss = SpreadsheetApp.openById(prop_('SHEET_ID'));
  Object.keys(KTV_TABS).forEach(function (t) {
    var sh = ss.getSheetByName(t) || ss.insertSheet(t);
    sh.getRange(1, 1, sh.getMaxRows(), KTV_TABS[t].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, KTV_TABS[t].length).setValues([KTV_TABS[t]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  MEMO = {};
  var have = {}; read_('Settings').forEach(function (r) { have[r.key] = 1; });
  Object.keys(KTV_DEFAULTS).forEach(function (k) {
    if (have[k]) return;
    var v = KTV_DEFAULTS[k][0];
    if (k === 'KTV_SECRET') v = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    append_('Settings', { key: k, value: v, note: KTV_DEFAULTS[k][1] });
  });
  if (!read_('KtvRooms').length) {
    [['1', 'Room 1', 'Corporate', 10, 25, 900, 4999, '#c9972f', 'yes'],
     ['2', 'Room 2', 'Pocket', 2, 4, 500, 2999, '#a6f0a0', 'no'],
     ['3', 'Room 3', 'Pocket', 2, 4, 500, 2999, '#a6f0a0', 'yes'],
     ['4', 'Room 4', 'Family', 5, 8, 700, 3999, '#8fd3ff', 'yes'],
     ['5', 'Room 5', 'Family', 5, 8, 700, 3999, '#dcc19a', 'yes']].forEach(function (r) {
      append_('KtvRooms', { room: r[0], name: r[1], type: r[2], minPax: r[3], maxPax: r[4], hourly: r[5], package: r[6], color: r[7], active: r[8], photo: '' });
    });
  }
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'ktvTick') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('ktvTick').timeBased().everyMinutes(5).create();
  audit_('setup', 'KTV setup ran');
  var ok = ktvNotify_('✅ Fajardos KTV alerts are connected. New bookings, late guests, cancellations and approvals will appear here.');
  Logger.log('KTV setup done.' + (ok ? ' Test message posted in Google Chat.' : ' Add the Google Chat webhook in Settings > KTV_CHAT_WEBHOOK to get alerts.'));
}
function ktvTabs_() { Object.keys(KTV_TABS).forEach(function (t) { if (!TABS[t]) TABS[t] = KTV_TABS[t]; }); }

/* ---------- helpers ---------- */
function ktvSt_() {
  ktvTabs_();
  var o = {}; Object.keys(KTV_DEFAULTS).forEach(function (k) { o[k] = KTV_DEFAULTS[k][0]; });
  read_('Settings').forEach(function (r) { if (r.key && r.key.indexOf('KTV_') === 0) o[r.key] = r.value; });
  return o;
}
function ktvHours_(st, k) {
  var dow = KTV_DOW[new Date(k + 'T12:00:00Z').getUTCDay()], m = {};
  String(st.KTV_HOURS || '').split(';').forEach(function (p) { var kv = p.split('='); if (kv.length === 2) m[kv[0].trim()] = kv[1].trim(); });
  var h = m[dow] || 'closed';
  if (!/^\d\d:\d\d-\d\d:\d\d$/.test(h)) return null;
  return { open: h.slice(0, 5), close: h.slice(6, 11) };
}
function ktvCutoff_(st, k) { return at_(addD_(k, 1), st.KTV_LAST_END || '03:00'); }
function ktvRooms_() { return read_('KtvRooms').map(function (r) { return { room: r.room, name: r.name, type: r.type, minPax: num_(r.minPax, 1), maxPax: num_(r.maxPax, 1), hourly: num_(r.hourly, 0), package: num_(r.package, 0), color: r.color, active: r.active === 'yes', photo: r.photo || '' }; }); }
function ktvRoom_(id) { var r = ktvRooms_().filter(function (x) { return x.room === String(id); })[0]; if (!r) throw new Error('Room not found.'); return r; }
function ktvClosed_(k) { return read_('KtvClosed').filter(function (c) { return c.date === k; })[0] || null; }
function ktvTok_(st, resNo) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature('ktv|' + resNo, st.KTV_SECRET || prop_('SECRET'))).replace(/[=_-]/g, '').slice(0, 14); }
function ktvMobile_(m) {
  var d = String(m || '').replace(/\D/g, '');
  if (/^639\d{9}$/.test(d)) d = '0' + d.slice(2);
  if (/^9\d{9}$/.test(d)) d = '0' + d;
  if (!/^09\d{9}$/.test(d)) throw new Error('Please enter a valid mobile number (09XX XXX XXXX).');
  return d;
}
function ktvEnd_(b) { return b.status === 'In session' && b.sessEnd ? +b.sessEnd : +b.endMs; }
function ktvBusy_(room, except) {
  return read_('KtvBookings').filter(function (b) { return b.room === String(room) && KTV_ACTIVE[b.status] && b.resNo !== except; });
}
function ktvConflict_(st, room, s, e, except) {
  var gap = num_(st.KTV_GAP_MIN, 20) * 6e4;
  return ktvBusy_(room, except).filter(function (b) { return s < ktvEnd_(b) + gap && +b.startMs < e + gap; })[0] || null;
}
function ktvPeso_(n) {
  n = Math.round(Number(n) * 100) / 100;
  var s = n % 1 ? n.toFixed(2) : String(Math.round(n)), p = s.split('.');
  return '₱' + p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (p[1] ? '.' + p[1] : '');
}
/** Joins byte arrays (works for Java byte[] on the legacy runtime too). */
function ktvCat_(parts) {
  var out = [];
  for (var i = 0; i < parts.length; i++) { var a = parts[i]; for (var j = 0; j < a.length; j++) out.push(a[j]); }
  return out;
}
function ktvDayTxt_(k) { return Utilities.formatDate(new Date(at_(k, '12:00')), 'Asia/Manila', 'EEE, MMM d'); }
function ktvT_(ms) { return Utilities.formatDate(new Date(+ms), 'Asia/Manila', 'h:mm a'); }
function ktvLog_(resNo, by, action) { try { append_('KtvLog', { time: iso_(), resNo: resNo, by: by, action: action }); } catch (e) {} }
function ktvNotify_(text) {
  try {
    var url = String(ktvSt_().KTV_CHAT_WEBHOOK || '').trim(); if (!url) { Logger.log('No KTV_CHAT_WEBHOOK set.'); return false; }
    var r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json; charset=UTF-8', payload: JSON.stringify({ text: text }), muteHttpExceptions: true });
    return r.getResponseCode() < 300;
  } catch (err) { Logger.log('KTV chat error: ' + err); return false; }
}
function ktvLine_(b) {
  var r = ktvRoom_(b.room);
  return r.name + ' (' + r.type + ') · ' + ktvDayTxt_(b.date) + ' ' + ktvT_(b.startMs) + '–' + ktvT_(b.endMs) + ' · ' + b.name + ' · ' + b.pax + ' pax';
}
function ktvPrice_(st, room, rate, hours) {
  var base = rate === 'Package' ? room.package : room.hourly * hours, sc = round2_(base * num_(st.KTV_SERVICE_PCT, 5) / 100);
  return { base: base, sc: sc, est: round2_(base + sc) };
}
function ktvPub_(b, full) {
  var o = { resNo: b.resNo, name: b.name, date: b.date, start: b.start, startMs: +b.startMs, endMs: +b.endMs, room: b.room, pax: +b.pax, rate: b.rate, hours: +b.hours,
    base: +b.base, sc: +b.sc, est: +b.est, occasion: b.occasion, requests: b.requests, status: b.status };
  if (full) {
    o.mobile = b.mobile; o.source = b.source; o.createdAt = b.createdAt; o.checkInAt = b.checkInAt ? +b.checkInAt : 0; o.checkInBy = b.checkInBy;
    o.receiptNo = b.receiptNo; o.receiptTotal = b.receiptTotal ? +b.receiptTotal : 0; o.receiptFile = b.receiptFile; o.receiptCheck = b.receiptCheck;
    o.sessStart = b.sessStart ? +b.sessStart : 0; o.sessEnd = b.sessEnd ? +b.sessEnd : 0; o.cancelReason = b.cancelReason; o.cancelBy = b.cancelBy; o.cancelOkBy = b.cancelOkBy;
    o.prevStatus = b.prevStatus; o.createdBy = b.createdBy; o.updatedBy = b.updatedBy; o.updatedAt = b.updatedAt;
  }
  return o;
}

/* ---------- public (customer page) ---------- */
function ktvPublicConfig() {
  var st = ktvSt_(), t = today_(), days = [], max = num_(st.KTV_MAX_DAYS, 20);
  for (var i = 0; i <= max; i++) {
    var k = addD_(t, i), h = ktvHours_(st, k), c = ktvClosed_(k);
    days.push({ date: k, open: h ? h.open : '', close: h ? h.close : '', closed: !h ? 'Closed' : c ? (c.reason || 'Closed') : '' });
  }
  return { name: st.KTV_BRANCH_NAME, online: st.KTV_ONLINE === 'yes', rooms: ktvRooms_().filter(function (r) { return r.active; }),
    pkgHours: num_(st.KTV_PACKAGE_HOURS, 4), scPct: num_(st.KTV_SERVICE_PCT, 5), holdMin: num_(st.KTV_HOLD_MIN, 60), gapMin: num_(st.KTV_GAP_MIN, 20),
    leadMin: num_(st.KTV_LEAD_MIN, 60), slotMin: num_(st.KTV_SLOT_MIN, 30), maxHours: num_(st.KTV_MAX_HOURS, 8), lastEnd: st.KTV_LAST_END, days: days, now: Date.now() };
}
/** Busy times per room for one date (no names). */
function ktvAvailability(k) {
  if (!/^\d{4}-\d\d-\d\d$/.test(String(k))) throw new Error('Bad date.');
  var st = ktvSt_(), from = at_(k, '00:00'), to = ktvCutoff_(st, k) + 6 * 36e5, busy = {};
  read_('KtvBookings').forEach(function (b) {
    if (!KTV_ACTIVE[b.status]) return;
    var s = +b.startMs, e = ktvEnd_(b);
    if (e < from - 36e5 || s > to) return;
    (busy[b.room] = busy[b.room] || []).push([s, e]);
  });
  var h = ktvHours_(st, k), c = ktvClosed_(k);
  return { date: k, busy: busy, open: h ? h.open : '', close: h ? h.close : '', closed: !h ? 'Closed' : c ? (c.reason || 'Closed') : '', cutoff: ktvCutoff_(st, k), now: Date.now() };
}
function ktvCheck_(st, f, staff) {
  var k = String(f.date || '');
  if (!/^\d{4}-\d\d-\d\d$/.test(k)) throw new Error('Please choose a date.');
  var h = ktvHours_(st, k), c = ktvClosed_(k);
  if (!h) throw new Error('We are closed on ' + ktvDayTxt_(k) + '. Please choose another date.');
  if (c && !staff) throw new Error('We are closed on ' + ktvDayTxt_(k) + (c.reason ? ' (' + c.reason + ')' : '') + '. Please choose another date.');
  var max = num_(st.KTV_MAX_DAYS, 20);
  if (k < today_() || (!staff && k > addD_(today_(), max))) throw new Error('You can book from today up to ' + max + ' days ahead.');
  var start = String(f.start || '');
  if (!/^\d\d:\d\d$/.test(start)) throw new Error('Please choose an arrival time.');
  var s = at_(k, start); if (start < '06:00') s += 864e5;
  if (!staff && (start < h.open || start > h.close)) throw new Error('Arrival time must be between ' + ktvT_(at_(k, h.open)) + ' and ' + ktvT_(at_(k, h.close)) + '.');
  if (!staff && s < Date.now() + num_(st.KTV_LEAD_MIN, 60) * 6e4) throw new Error('Online bookings must be made at least ' + st.KTV_LEAD_MIN + ' minutes before arrival. Please call us for earlier times.');
  if (staff && s < Date.now() - 30 * 6e4) throw new Error('That time has already passed.');
  var room = ktvRoom_(f.room); if (!room.active) throw new Error(room.name + ' is not available.');
  var pax = Math.round(num_(f.pax, 0));
  if (pax < 1) throw new Error('Please enter the number of guests.');
  if (pax > room.maxPax) throw new Error(room.name + ' fits up to ' + room.maxPax + ' guests. Please choose a bigger room.');
  var rate = f.rate === 'Package' ? 'Package' : f.rate === 'Hourly' ? 'Hourly' : '';
  if (!rate) throw new Error('Please choose Hourly or Consumable package.');
  var hours = rate === 'Package' ? num_(st.KTV_PACKAGE_HOURS, 4) : Math.round(num_(f.hours, 0));
  if (hours < 1 || hours > num_(st.KTV_MAX_HOURS, 8)) throw new Error('Please choose the number of hours.');
  var e = s + hours * 36e5;
  if (e > ktvCutoff_(st, k)) throw new Error('Sessions must end by ' + ktvT_(ktvCutoff_(st, k)) + '. Please choose an earlier time or fewer hours.');
  var name = String(f.name || '').replace(/\s+/g, ' ').trim();
  if (name.length < 2 || name.length > 60) throw new Error('Please enter your full name.');
  var mobile = staff && !f.mobile ? '' : ktvMobile_(f.mobile);
  return { k: k, start: start, s: s, e: e, room: room, pax: pax, rate: rate, hours: hours, name: name, mobile: mobile,
    occasion: String(f.occasion || '').slice(0, 40), requests: String(f.requests || '').slice(0, 400) };
}
function ktvCreate_(st, x, source, by) {
  var gap = num_(st.KTV_GAP_MIN, 20) * 6e4;
  var c = ktvConflict_(st, x.room.room, x.s, x.e, '');
  if (c) {
    var err = new Error('SLOT_TAKEN|Sorry, this slot is already taken. ' + x.room.name + ' is reserved on ' + ktvDayTxt_(c.date) + ' from ' + ktvT_(c.startMs) + ' – ' + ktvT_(ktvEnd_(c)) +
      ' (plus ' + st.KTV_GAP_MIN + ' min cleaning). Please try another room, date or time.');
    throw err;
  }
  if (x.mobile) {
    var dup = read_('KtvBookings').filter(function (b) { return b.mobile === x.mobile && b.date === x.k && KTV_ACTIVE[b.status]; })[0];
    if (dup && source === 'Online') throw new Error('This mobile number already has a reservation on ' + ktvDayTxt_(x.k) + ' (' + dup.resNo + '). Only one active booking per mobile number per day.');
  }
  var P = PropertiesService.getScriptProperties(), n = +(P.getProperty('KTV_SEQ') || 0) + 1; P.setProperty('KTV_SEQ', String(n));
  var resNo = (st.KTV_PREFIX || 'FKTV') + '-' + ('000' + n).slice(-4), pr = ktvPrice_(st, x.room, x.rate, x.hours);
  var b = { resNo: resNo, token: ktvTok_(st, resNo), createdAt: iso_(), source: source, name: x.name, mobile: x.mobile, date: x.k, start: x.start, startMs: x.s, endMs: x.e,
    room: x.room.room, pax: x.pax, rate: x.rate, hours: x.hours, base: pr.base, sc: pr.sc, est: pr.est, occasion: x.occasion, requests: x.requests, status: 'Booked',
    alertMark: 0, createdBy: by || '', updatedAt: iso_(), updatedBy: by || 'customer' };
  append_('KtvBookings', b);
  ktvLog_(resNo, by || 'customer', 'Booked (' + source + '): ' + ktvLine_(b));
  ktvNotify_('🆕 New KTV booking ' + resNo + (source !== 'Online' ? ' (' + source + ')' : '') + '\n' + ktvLine_(b) + '\n' + (x.rate === 'Package' ? 'Consumable package ' + x.hours + ' hrs' : x.hours + ' hr hourly') +
    ' · est. ' + ktvPeso_(pr.est) + (x.occasion ? '\n🎉 ' + x.occasion : '') + (x.requests ? '\n📝 ' + x.requests : '') + '\n' + KTV_PAGES + 'staff.html?r=' + resNo);
  return b;
}
function ktvBook(f) {
  var st = ktvSt_();
  if (st.KTV_ONLINE !== 'yes') throw new Error('Online reservations are paused right now. Please message us on Facebook.');
  if (!f || f.agree !== true || f.privacy !== true) throw new Error('Please tick both agreement boxes.');
  var x = ktvCheck_(st, f, false);
  var b = lock_(function () { MEMO = {}; return ktvCreate_(st, x, 'Online', ''); });
  return { ticket: ktvPub_(b), token: b.token };
}
/** Customer: find a reservation again (lost QR) with reservation no. + mobile. */
function ktvFind(resNo, mobile) {
  ktvTabs_();
  var b = find_('KtvBookings', 'resNo', String(resNo || '').trim().toUpperCase()), m;
  try { m = ktvMobile_(mobile); } catch (e) { m = ''; }
  if (!b || !m || b.mobile !== m) throw new Error('No reservation found for that number and mobile. Please check and try again.');
  return { ticket: ktvPub_(b), token: KTV_ACTIVE[b.status] ? b.token : '' };
}
function ktvCustomerCancel(resNo, mobile) {
  var st = ktvSt_();
  return lock_(function () {
    MEMO = {};
    var b = find_('KtvBookings', 'resNo', String(resNo || '').trim().toUpperCase()), m;
    try { m = ktvMobile_(mobile); } catch (e) { m = ''; }
    if (!b || !m || b.mobile !== m) throw new Error('No reservation found for that number and mobile.');
    if (b.status !== 'Booked' && b.status !== 'Late') throw new Error('This reservation can no longer be cancelled online (status: ' + b.status + '). Please talk to our staff.');
    b.status = 'Cancelled'; b.cancelReason = 'Customer cancelled online'; b.cancelBy = 'customer'; b.cancelAt = iso_(); b.updatedAt = iso_(); b.updatedBy = 'customer';
    save_('KtvBookings', b);
    ktvLog_(b.resNo, 'customer', 'Cancelled by customer');
    ktvNotify_('❌ Customer cancelled ' + b.resNo + '\n' + ktvLine_(b) + '\nThe room is free again.');
    return { ok: true };
  });
}

/* ---------- staff (same Staff ID + PIN as the time clock) ---------- */
function ktvSess_(token, mgr) {
  var s = sess_(token), st = ktvSt_(), isM = top_(s) || s.role === 'manager';
  if (!isM && s.home !== st.KTV_STAFF_BRANCH) throw new Error('No access. The KTV app is for ' + (BR[st.KTV_STAFF_BRANCH] || st.KTV_STAFF_BRANCH) + ' staff only.');
  if (mgr && !isM) throw new Error('Managers only.');
  s.isMgr = isM;
  return s;
}
function ktvMe(token) {
  var s = ktvSess_(token), c = ktvPublicConfig();
  c.me = { name: s.name, id: s.id, mgr: s.isMgr };
  c.allRooms = ktvRooms_();
  c.closedList = read_('KtvClosed').filter(function (x) { return x.date >= today_(); }).map(function (x) { return { date: x.date, reason: x.reason, by: x.addedBy }; });
  return c;
}
function ktvList(token, from, to) {
  var s = ktvSess_(token);
  var list = read_('KtvBookings').filter(function (b) { return b.date >= from && b.date <= to; }).map(function (b) { return ktvPub_(b, true); });
  var pend = s.isMgr ? read_('KtvBookings').filter(function (b) { return b.status === 'Cancel pending' || b.receiptCheck === 'needs manager'; }).map(function (b) { return ktvPub_(b, true); }) : [];
  return { list: list, pending: pend, now: Date.now() };
}
function ktvGet(token, resNo) {
  ktvSess_(token);
  var b = find_('KtvBookings', 'resNo', String(resNo || '').trim().toUpperCase());
  if (!b) {
    var m = String(resNo || '').replace(/\D/g, '');
    if (m.length >= 10) {
      var hits = read_('KtvBookings').filter(function (x) { return x.mobile && x.mobile.slice(-10) === m.slice(-10); }).sort(function (a, c) { return +c.startMs - +a.startMs; });
      if (hits.length) return { list: hits.slice(0, 10).map(function (x) { return ktvPub_(x, true); }) };
    }
    throw new Error('No reservation found. Check the reservation number (e.g. FKTV-0012) or mobile number.');
  }
  return { b: ktvPub_(b, true) };
}
/** Staff scans a booking QR. Checks the signature and the time window. */
function ktvScan(token, resNo, t) {
  ktvSess_(token);
  var st = ktvSt_(), b = find_('KtvBookings', 'resNo', String(resNo || '').toUpperCase());
  if (!b || ktvTok_(st, b.resNo) !== String(t || '')) return { bad: 'This QR code is not valid. Ask the guest for the reservation number and search it instead.' };
  var msg = '';
  if (b.status === 'Voided' || b.status === 'Cancelled') msg = 'QR expired: this booking was ' + b.status.toLowerCase() + '.';
  else if (b.status === 'Ordering' || b.status === 'In session' || b.status === 'Completed') msg = 'Already checked in.';
  else if (b.date !== today_() && dKey_(+b.startMs) !== today_()) msg = 'This QR is for ' + ktvDayTxt_(b.date) + ', not today.';
  else if (Date.now() < +b.startMs - 2 * 36e5) msg = 'Too early: this QR works from ' + ktvT_(+b.startMs - 2 * 36e5) + '.';
  return { b: ktvPub_(b, true), note: msg };
}
function ktvUpd_(token, resNo, mgr, fn) {
  var s = ktvSess_(token, mgr);
  return lock_(function () {
    MEMO = {};
    var b = find_('KtvBookings', 'resNo', String(resNo || '').toUpperCase());
    if (!b) throw new Error('Reservation not found.');
    var r = fn(b, s, ktvSt_());
    b.updatedAt = iso_(); b.updatedBy = s.name;
    save_('KtvBookings', b);
    return r || { b: ktvPub_(b, true) };
  });
}
function ktvCheckIn(token, resNo) {
  return ktvUpd_(token, resNo, false, function (b, s, st) {
    if (b.status !== 'Booked' && b.status !== 'Late') throw new Error('Cannot check in: status is ' + b.status + '.');
    if (Date.now() < +b.startMs - 2 * 36e5) throw new Error('Too early to check in. Check-in opens at ' + ktvT_(+b.startMs - 2 * 36e5) + '.');
    b.status = 'Ordering'; b.checkInAt = Date.now(); b.checkInBy = s.name;
    ktvLog_(b.resNo, s.name, 'Checked in (ordering)');
  });
}
/** OCR a receipt photo with Google Drive's text recognition. Returns the text or '' if it fails. */
function ktvOcr_(blob) {
  try {
    var tk = ScriptApp.getOAuthToken(), bd = '-------ktv' + Date.now();
    var meta = JSON.stringify({ name: 'ktv-ocr-' + Date.now(), mimeType: 'application/vnd.google-apps.document' });
    var head = '--' + bd + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + meta + '\r\n--' + bd + '\r\nContent-Type: ' + blob.getContentType() + '\r\n\r\n';
    var payload = ktvCat_([Utilities.newBlob(head).getBytes(), blob.getBytes(), Utilities.newBlob('\r\n--' + bd + '--').getBytes()]);
    var r = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=en', { method: 'post', contentType: 'multipart/related; boundary=' + bd,
      payload: payload, headers: { Authorization: 'Bearer ' + tk }, muteHttpExceptions: true });
    if (r.getResponseCode() >= 300) { Logger.log('OCR upload ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 300)); return ''; }
    var id = JSON.parse(r.getContentText()).id;
    var t = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=text/plain', { headers: { Authorization: 'Bearer ' + tk }, muteHttpExceptions: true });
    try { UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id, { method: 'delete', headers: { Authorization: 'Bearer ' + tk }, muteHttpExceptions: true }); } catch (e) {}
    return t.getResponseCode() < 300 ? t.getContentText() : '';
  } catch (err) { Logger.log('OCR error ' + err); return ''; }
}
function ktvRcptFolder_() {
  var P = PropertiesService.getScriptProperties(), id = P.getProperty('KTV_RCPT_FOLDER'), f = null;
  if (id) { try { f = DriveApp.getFolderById(id); } catch (e) { f = null; } }
  if (!f) { f = DriveApp.createFolder('KTV Receipts'); P.setProperty('KTV_RCPT_FOLDER', f.getId()); }
  var m = Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyy-MM'), it = f.getFoldersByName(m);
  return it.hasNext() ? it.next() : f.createFolder(m);
}
function ktvReceipt(token, resNo, dataUrl, receiptNo, total) {
  var s = ktvSess_(token), no = String(receiptNo || '').trim(), tot = num_(String(total || '').replace(/[,₱\s]/g, ''), 0);
  if (!no) throw new Error('Please type the receipt number.');
  if (!(tot > 0)) throw new Error('Please type the receipt total.');
  var m = /^data:(image\/[a-z]+);base64,(.+)$/.exec(String(dataUrl || ''));
  if (!m) throw new Error('Please take a photo of the receipt.');
  var b0 = find_('KtvBookings', 'resNo', String(resNo || '').toUpperCase()); if (!b0) throw new Error('Reservation not found.');
  var blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], b0.resNo + ' - ' + no + ' - ' + Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyy-MM-dd HHmm') + '.jpg');
  var file = ktvRcptFolder_().createFile(blob);
  file.setDescription(b0.resNo + ' · receipt ' + no + ' · ₱' + tot + ' · by ' + s.name);
  var text = ktvOcr_(blob), flat = text.replace(/(\d)[,\s](?=\d{3}(\D|$))/g, '$1').replace(/\s+/g, ' ');
  var core = String(no).toUpperCase().replace(/[^A-Z0-9]/g, '').replace(/^0+(?=.)/, '');
  var noOk = !!text && !!core && new RegExp('(^|[^0-9A-Z])0*' + core + '([^0-9A-Z]|$)').test(flat.toUpperCase().replace(/(\d)[\s-](?=\d)/g, '$1'));
  var totOk = !!text && (flat.indexOf(tot.toFixed(2)) >= 0 || (tot % 1 === 0 && new RegExp('(^|[^0-9.])' + tot + '(\\.00)?([^0-9]|$)').test(flat)));
  var check = noOk && totOk ? 'verified' : 'needs manager';
  var why = !text ? 'The photo could not be read.' : !noOk && !totOk ? 'Receipt number and total were not found on the photo.' : !noOk ? 'Receipt number was not found on the photo.' : 'Total was not found on the photo.';
  return ktvUpd_(token, resNo, false, function (b, s2, st) {
    if (b.status !== 'Ordering' && b.status !== 'In session') throw new Error('Check the guest in first.');
    if (b.status === 'Ordering') { b.receiptNo = no; b.receiptTotal = tot; b.receiptFile = file.getUrl(); b.receiptCheck = check; }
    ktvLog_(b.resNo, s2.name, 'Receipt ' + no + ' ₱' + tot + ' — ' + (check === 'verified' ? 'verified by photo reading' : 'needs manager: ' + why));
    if (check !== 'verified' && b.status === 'Ordering') ktvNotify_('🔐 Manager approval needed: receipt for ' + b.resNo + ' (' + why + ')\nReceipt ' + no + ' · ' + ktvPeso_(tot) + ' · ' + ktvLine_(b) + '\n' + KTV_PAGES + 'staff.html?r=' + b.resNo);
    return { b: ktvPub_(b, true), check: check, why: check === 'verified' ? '' : why, extra: b.status === 'In session' };
  });
}
function ktvApproveReceipt(token, resNo) {
  return ktvUpd_(token, resNo, true, function (b, s) {
    if (b.receiptCheck !== 'needs manager') throw new Error('Nothing to approve.');
    b.receiptCheck = 'manager ok (' + s.name + ')';
    ktvLog_(b.resNo, s.name, 'Approved receipt ' + b.receiptNo);
  });
}
function ktvStart(token, resNo) {
  return ktvUpd_(token, resNo, false, function (b, s, st) {
    if (b.status !== 'Ordering') throw new Error('Check the guest in and add the receipt first.');
    if (!/^(verified|manager ok)/.test(b.receiptCheck || '')) throw new Error(b.receiptCheck === 'needs manager' ? 'Waiting for a manager to approve the receipt.' : 'Add the receipt photo first.');
    var room = ktvRoom_(b.room);
    if (b.rate === 'Package' && num_(b.receiptTotal, 0) < room.package) throw new Error('Order below package amount (' + ktvPeso_(room.package) + '). Please complete the order first.');
    var now = Date.now(), dur = num_(b.hours, 1) * 36e5, gap = num_(st.KTV_GAP_MIN, 20) * 6e4, end = now + dur;
    var next = ktvBusy_(b.room, b.resNo).filter(function (x) { return +x.startMs >= +b.startMs; }).sort(function (a, c) { return +a.startMs - +c.startMs; })[0];
    if (next) end = Math.min(end, +next.startMs - gap);
    end = Math.min(end, ktvCutoff_(st, b.date));
    if (end <= now) throw new Error('No time left before the next booking in this room. Talk to the manager.');
    b.status = 'In session'; b.sessStart = now; b.sessEnd = end;
    ktvLog_(b.resNo, s.name, 'Session started ' + ktvT_(now) + '–' + ktvT_(end) + (next && end < now + dur ? ' (ends early: next booking ' + next.resNo + ')' : ''));
  });
}
function ktvExtend(token, resNo, hours) {
  return ktvUpd_(token, resNo, false, function (b, s, st) {
    if (b.status !== 'In session') throw new Error('Only a running session can be extended.');
    var h = Math.round(num_(hours, 0)); if (h < 1 || h > 6) throw new Error('Choose 1 to 6 hours.');
    var e = +b.sessEnd + h * 36e5;
    if (e > ktvCutoff_(st, b.date)) throw new Error('Sessions must end by ' + ktvT_(ktvCutoff_(st, b.date)) + '.');
    var c = ktvConflict_(st, b.room, +b.sessEnd, e, b.resNo);
    if (c) throw new Error('Cannot extend: ' + c.resNo + ' is booked at ' + ktvT_(c.startMs) + ' (plus ' + st.KTV_GAP_MIN + ' min cleaning).');
    b.sessEnd = e; b.hours = num_(b.hours, 0) + h;
    if (e > +b.endMs) b.endMs = e;
    ktvLog_(b.resNo, s.name, 'Extended ' + h + ' hr, now ends ' + ktvT_(e));
  });
}
function ktvEnd(token, resNo) {
  return ktvUpd_(token, resNo, false, function (b, s) {
    if (b.status !== 'In session') throw new Error('This session is not running.');
    b.status = 'Completed'; b.sessEnd = Math.min(+b.sessEnd, Date.now());
    ktvLog_(b.resNo, s.name, 'Session ended');
  });
}
function ktvRequestCancel(token, resNo, reason) {
  return ktvUpd_(token, resNo, false, function (b, s) {
    if (!KTV_ACTIVE[b.status] || b.status === 'Cancel pending') throw new Error('Cannot cancel: status is ' + b.status + '.');
    var why = String(reason || '').trim().slice(0, 200); if (!why) throw new Error('Please choose a reason.');
    b.cancelReason = why; b.cancelBy = s.name; b.cancelAt = iso_();
    if (s.isMgr) { b.prevStatus = b.status; b.status = 'Cancelled'; b.cancelOkBy = s.name; ktvLog_(b.resNo, s.name, 'Cancelled (manager): ' + why); ktvNotify_('❌ ' + b.resNo + ' cancelled by ' + s.name + ': ' + why + '\n' + ktvLine_(b) + '\nThe room is free again.'); return; }
    b.prevStatus = b.status; b.status = 'Cancel pending';
    ktvLog_(b.resNo, s.name, 'Cancel requested: ' + why);
    ktvNotify_('🔐 Manager approval needed: cancel ' + b.resNo + '\nRequested by ' + s.name + ': ' + why + '\n' + ktvLine_(b) + '\n' + KTV_PAGES + 'staff.html?r=' + b.resNo);
  });
}
function ktvDecideCancel(token, resNo, approve) {
  return ktvUpd_(token, resNo, true, function (b, s) {
    if (b.status !== 'Cancel pending') throw new Error('Nothing to approve.');
    if (approve) { b.status = 'Cancelled'; b.cancelOkBy = s.name; ktvLog_(b.resNo, s.name, 'Cancel approved'); ktvNotify_('❌ Cancel approved by ' + s.name + ': ' + b.resNo + '\n' + ktvLine_(b) + '\nThe room is free again.'); }
    else { b.status = b.prevStatus || 'Booked'; b.cancelOkBy = 'rejected by ' + s.name; ktvLog_(b.resNo, s.name, 'Cancel rejected'); ktvNotify_('↩️ Cancel rejected by ' + s.name + ': ' + b.resNo + ' stays booked.'); }
  });
}
/** Staff walk-in or phone booking. Lead time and online limits do not apply. */
function ktvStaffBook(token, f) {
  var s = ktvSess_(token), st = ktvSt_();
  var x = ktvCheck_(st, f, true), src = f.source === 'Phone' ? 'Phone' : 'Walk-in';
  var b = lock_(function () { MEMO = {}; return ktvCreate_(st, x, src, s.name); });
  return { b: ktvPub_(b, true), token: b.token };
}
function ktvClosedSave(token, k, reason, remove) {
  var s = ktvSess_(token, true);
  if (!/^\d{4}-\d\d-\d\d$/.test(String(k))) throw new Error('Choose a date.');
  return lock_(function () {
    MEMO = {};
    var c = ktvClosed_(k);
    if (remove) { if (c) { delRow_('KtvClosed', c); ktvLog_('', s.name, 'Reopened ' + k); } }
    else {
      if (c) throw new Error('That date is already blocked.');
      var bk = read_('KtvBookings').filter(function (b) { return b.date === k && KTV_ACTIVE[b.status]; }).length;
      append_('KtvClosed', { date: k, reason: String(reason || 'Closed').slice(0, 80), addedBy: s.name, addedAt: iso_() });
      ktvLog_('', s.name, 'Blocked ' + k + ': ' + reason);
      ktvNotify_('⛔ ' + ktvDayTxt_(k) + ' blocked for online booking by ' + s.name + (reason ? ': ' + reason : '') + (bk ? '\n⚠️ ' + bk + ' booking(s) already on that day — call the guests.' : ''));
    }
    return read_('KtvClosed').filter(function (x) { return x.date >= today_(); }).map(function (x) { return { date: x.date, reason: x.reason, by: x.addedBy }; });
  });
}
function ktvHistory(token, resNo) {
  ktvSess_(token);
  return read_('KtvLog').filter(function (l) { return l.resNo === String(resNo); }).map(function (l) { return { time: l.time, by: l.by, action: l.action }; });
}

/* ---------- for the DAS branch phone pop-up after time in ---------- */
function ktvTodayBrief_() {
  try {
    ktvTabs_();
    var t = today_(), rooms = {}; ktvRooms_().forEach(function (r) { rooms[r.room] = r; });
    return read_('KtvBookings').filter(function (b) { return b.date === t && KTV_ACTIVE[b.status]; })
      .sort(function (a, b) { return +a.startMs - +b.startMs; })
      .map(function (b) { var r = rooms[b.room] || {}; return { resNo: b.resNo, time: ktvT_(b.startMs) + '–' + ktvT_(ktvEnd_(b)), room: (r.name || b.room) + ' · ' + (r.type || ''), color: r.color || '', name: b.name, pax: b.pax, rate: b.rate === 'Package' ? 'Package' : b.hours + ' hr', occasion: b.occasion, requests: b.requests, status: b.status }; });
  } catch (e) { return []; }
}

/* ---------- timer: late alerts, auto-void, time's up, daily summary (every 5 minutes) ---------- */
function ktvTick() {
  ktvTabs_();
  var st = ktvSt_(), now = Date.now(), hold = num_(st.KTV_HOLD_MIN, 60), every = num_(st.KTV_LATE_ALERT_MIN, 10), t = today_();
  lock_(function () {
    MEMO = {};
    read_('KtvBookings').forEach(function (b) {
      try {
        if ((b.status === 'Booked' || b.status === 'Late') && now >= +b.startMs) {
          var late = Math.floor((now - +b.startMs) / 6e4);
          if (late >= hold) {
            b.status = 'Voided'; b.updatedAt = iso_(); b.updatedBy = 'system'; save_('KtvBookings', b);
            ktvLog_(b.resNo, 'system', 'Voided: no check-in ' + hold + ' min after booking time');
            ktvNotify_('🚫 ' + b.resNo + ' auto-voided (no show after ' + hold + ' min). The room is free again.\n' + ktvLine_(b));
          } else if (late >= every) {
            var mark = Math.floor(late / every) * every;
            if (mark > num_(b.alertMark, 0)) {
              b.status = 'Late'; b.alertMark = mark; b.updatedAt = iso_(); b.updatedBy = 'system'; save_('KtvBookings', b);
              ktvNotify_('⏰ Guest ' + mark + ' min late: ' + b.resNo + '\n' + ktvLine_(b) + (b.mobile ? '\n📞 Call: ' + b.mobile : '') + '\nVoids at ' + ktvT_(+b.startMs + hold * 6e4) + ' if not checked in.');
            }
          }
        } else if (b.status === 'In session' && b.sessEnd) {
          var left = +b.sessEnd - now;
          if (left <= 10 * 6e4 && left > 0 && num_(b.alertMark, 0) < 9000) {
            b.alertMark = 9000; save_('KtvBookings', b);
            ktvNotify_('⏳ 10 minutes left: ' + ktvRoom_(b.room).name + ' · ' + b.name + ' (' + b.resNo + ') ends ' + ktvT_(b.sessEnd) + '. Offer an extension?');
          } else if (left <= 0) {
            b.status = 'Completed'; b.updatedAt = iso_(); b.updatedBy = 'system'; save_('KtvBookings', b);
            ktvLog_(b.resNo, 'system', 'Session ended (time up)');
            ktvNotify_('🔔 Time is up: ' + ktvRoom_(b.room).name + ' · ' + b.name + ' (' + b.resNo + ').');
          }
        }
      } catch (err) { Logger.log('ktvTick ' + b.resNo + ': ' + err); }
    });
  });
  // Daily summary at opening time: today's bookings + tomorrow's call list.
  var h = ktvHours_(st, t), P = PropertiesService.getScriptProperties();
  var sumAt = h ? at_(t, h.open) - 30 * 6e4 : at_(t, '12:00');
  if (now >= sumAt && P.getProperty('KTV_SUM') !== t) {
    P.setProperty('KTV_SUM', t);
    var tm = addD_(t, 1), all = read_('KtvBookings');
    var tod = all.filter(function (b) { return b.date === t && KTV_ACTIVE[b.status]; }).sort(function (a, b) { return +a.startMs - +b.startMs; });
    var tmr = all.filter(function (b) { return b.date === tm && KTV_ACTIVE[b.status]; }).sort(function (a, b) { return +a.startMs - +b.startMs; });
    var msg = '📋 KTV today (' + ktvDayTxt_(t) + '): ' + (tod.length ? tod.length + ' booking(s)' : 'no bookings yet') + '\n' +
      tod.map(function (b) { return '• ' + ktvT_(b.startMs) + ' ' + ktvRoom_(b.room).name + ' · ' + b.name + ' · ' + b.pax + ' pax' + (b.occasion ? ' · 🎉 ' + b.occasion : ''); }).join('\n');
    if (tmr.length) msg += '\n\n📞 Call to confirm tomorrow (' + ktvDayTxt_(tm) + '):\n' + tmr.map(function (b) { return '• ' + ktvT_(b.startMs) + ' ' + ktvRoom_(b.room).name + ' · ' + b.name + (b.mobile ? ' · ' + b.mobile : ''); }).join('\n');
    if (h || tmr.length) ktvNotify_(msg + '\n' + KTV_PAGES + 'staff.html');
  }
}
