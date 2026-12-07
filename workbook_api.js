/**
 * INNRVZN Seer web: the SEER WORKBOOK versions of the data calls. A port of the workbook ("Nightly" / publish) branches of native/app.py.
 * Loaded right after sheets_api.js. Does nothing unless config.js sets WORKBOOK_ID (then sheets_api.js hands the calls here via window.__wb).
 * Same rules as the exe: every row write re-checks the row first, codes are never reused, only the workbook is written.
 */
(function () {
  'use strict';
  var C = window.__core;
  if (!C || !C.WB) return;
  var pad_ = C.pad_, pstr_ = C.pstr_;
  var ITEM_PARENT_OK = { Entity: ['Entity'], Artist: [], Project: ['Entity', 'Campaign', 'Project'], Campaign: ['Entity'] };
  var ITEM_COLS = { SERVICE: 'F', STATE: 'H', PAYMENT: 'I', 'CE CODES': 'J', NOTES: 'M', NAME: 'D', HASHTAG: 'B', PARENT: 'G' };
  var ITEM_STAGES = ['Pitching', 'Planning', 'Reviewing', 'Approved', 'Active', 'Completed', 'Lost', 'Cancelled'];
  var ITEM_STATES = { Campaign: ITEM_STAGES, Project: ITEM_STAGES, Artist: ['Prospect', 'Active', 'Inactive'], Entity: ['Prospect', 'Client', 'Partner', 'Inactive'] };
  var ITEM_SERVICES = ['360 Campaigns', 'Mass Media & Clipping', 'Influencer/UGC Campaign', 'Brand X Talent', 'Press Campaign', 'Creative Services'];
  var ITEM_TYPES = ['Campaign', 'Project', 'Artist (Label)', 'Artist (Distribution)', 'Entity'];
  var RECODE = [['ITEMS', 'G'], ['ITEM_DETAILS', 'A'], ['TASKS', 'B'], ['MEETINGS', 'A'], ['HISTORY', 'D']];   // every place that points at an item by its code

  var cache = { t: 0, p: null };
  function bust() { cache.p = null; }
  var lc = function (x) { return String(x == null ? '' : x).trim().toLowerCase(); };
  function enc(x) { return encodeURIComponent(x); }
  // formatted read (what Python's default read gives) and the raw/serial read (_wv)
  async function fv(rng) { var r = await C.api('GET', '/values/' + enc(rng)); return r.values || []; }
  function wput(data) { return C.vBatch(data, 'USER_ENTERED'); }
  function wappend(tab, row) { return C.vAppend("'" + tab + "'!A:A", [row], 'USER_ENTERED'); }
  async function wdel(tab, row) {
    return C.sBatch([{ deleteDimension: { range: { sheetId: await C.sheetId_(tab), dimension: 'ROWS', startIndex: row - 1, endIndex: row } } }]);
  }
  function wcheck(tab, row, col, expected) { return C.check_("'" + tab + "'", row, col, String(expected)); }
  async function wcode(name) {
    var n = lc(name); if (!n) return '';
    var rows = await C.vals_('ITEMS!A2:D');
    for (var i = 0; i < rows.length; i++) { var r = pad_(rows[i], 4); if (lc(r[3]) === n && pstr_(r[0]).trim()) return pstr_(r[0]).trim(); }
    return '';
  }
  async function who_() { var d = await getData(); return d.me || C.email(); }
  function stamp_() { var p = C.nowParts(); return p.weekday + ', ' + p.mon + ' ' + p.day + ', ' + p.year + ' · ' + p.hour + ':' + p.minute + ' ' + String(p.dayPeriod || '').toUpperCase(); }
  function dueFmt_(iso) { var d = new Date(iso.slice(0, 10) + 'T00:00:00Z'); return C.DOW[d.getUTCDay()] + ', ' + C.MON[d.getUTCMonth()] + ' ' + d.getUTCDate(); }
  function todaySerial_() { var s = C.dateNow().split('-'); return Math.floor(Date.UTC(+s[0], +s[1] - 1, +s[2]) / 86400000) + 25569; }
  function nowStamp_() { var p = C.nowParts(); return p.year + '-' + ('0' + p.month).slice(-2) + '-' + ('0' + p.day).slice(-2) + ' ' + ('0' + (+p.hour % 12 || 12)).slice(-2) + ':' + p.minute; }
  function nowStamp24_() { var d = new Date(), z = function (n) { return ('0' + n).slice(-2); }; return C.dateNow() + ' ' + z(d.getHours()) + ':' + z(d.getMinutes()); }

  // ------------------------------------------------------------ reads
  async function readLog() {
    var rows; try { rows = await C.vals_('CRM_LOG!A2:F'); } catch (e) { return []; }
    var out = [];
    rows.forEach(function (r) { r = pad_(r, 6); if (r[1]) out.push({ date: C.serialToIso_(r[0]), client: pstr_(r[1]), type: pstr_(r[2]), summary: pstr_(r[3]), by: pstr_(r[4]), followUp: C.serialToIso_(r[5]) }); });
    return out;
  }
  function matchMe(people) {
    var cl = function (s) { return String(s).toLowerCase().replace(/[^a-z0-9]/g, ''); }, loc = (C.email() || '').toLowerCase().split('@')[0].replace(/[^a-z0-9]/g, '');
    for (var i = 0; i < people.length; i++) if (cl(people[i]) && loc.indexOf(cl(people[i])) > -1) return people[i];
    for (var j = 0; j < people.length; j++) { var f = cl(String(people[j]).split(/\s+/)[0]); if (f && loc.indexOf(f) > -1) return people[j]; }
    return '';
  }
  async function getDataRaw() {
    var q = { ranges: ['TASKS!A2:L', 'MEETINGS!A2:O', 'ITEMS!A2:N', 'ITEM_DETAILS!A2:C', 'PEOPLE!A2:D', 'USERS!A2:E'], valueRenderOption: 'UNFORMATTED_VALUE', dateTimeRenderOption: 'SERIAL_NUMBER' };
    var all = await Promise.all([C.api('GET', '/values:batchGet', q), readLog()]);
    var vr = all[0].valueRanges.map(function (x) { return x.values || []; }), t = vr[0], mt = vr[1], it = vr[2], det = vr[3], pe = vr[4], us = vr[5];
    var D = {};
    det.forEach(function (r) { r = pad_(r, 3); if (r[0] && r[1]) (D[pstr_(r[0])] = D[pstr_(r[0])] || {})[pstr_(r[1])] = r[2]; });
    var d = function (code, k) { return pstr_((D[code] || {})[k] || '').trim(); };
    var items = it.map(function (r) { return pad_(r, 14); }), nameOf = {};
    items.forEach(function (r) { if (r[0]) nameOf[pstr_(r[0])] = pstr_(r[3]); });
    var camps = [], clients = [], forOpts = [];
    items.forEach(function (r, i) {
      var code = pstr_(r[0]), ty = pstr_(r[2]), nm = pstr_(r[3]).trim(), state = pstr_(r[7]).trim();
      if (!code || !nm) return;
      if (ty === 'Campaign' || ty === 'Project') {
        camps.push({ row: i + 2, line: pstr_(r[5]), priority: d(code, 'Priority'), code: code, type: ty, parent: nameOf[pstr_(r[6])] || '', payment: pstr_(r[8]), name: nm,
          lead: d(code, 'Lead'), status: state || 'No status', client: d(code, 'Client'), clipping: '', am: d(code, 'Account Manager'), start: '', end: '', flag: false, links: {},
          notes: pstr_(r[12]), next: '', item: code });
      } else if (ty === 'Entity') {
        clients.push({ src: 'Items', kind: (state === 'Client' || state === 'Partner' || state === 'Prospect') ? state : 'Prospect', sub: '', row: i + 2, priority: d(code, 'Priority'), name: nm,
          tier: d(code, 'Tier'), am: d(code, 'Account Manager'), status: state || 'No status', biz: d(code, 'Business Type'), deal: d(code, 'Deal Structure'),
          desc: d(code, 'Specialty / Description'), contact: d(code, 'Contact'), contactInfo: '', projects: '', notes: pstr_(r[12]), links: {}, item: code });
      }
      if (ty === 'Campaign' || ty === 'Project' || ty === 'Entity') forOpts.push(nm);
    });
    var meetings = [];
    mt.forEach(function (r, i) {
      r = pad_(r, 15);
      if (r[0] || r[1]) meetings.push({ row: i + 2, item: pstr_(r[0]), client: pstr_(r[13]) || nameOf[pstr_(r[0])] || '', subject: pstr_(r[1]), status: pstr_(r[2]), date: C.serialToIso_(r[3]),
        time: C.timeStr_(r[4]), attendees: pstr_(r[6]), link: pstr_(r[7]), project: pstr_(r[14]), agenda: pstr_(r[8]), outcome: pstr_(r[9]), end: C.timeStr_(r[5]),
        category: pstr_(r[10]), reminder: pstr_(r[11]), by: pstr_(r[12]) });
    });
    var tasks = [];
    t.forEach(function (r, i) {
      r = pad_(r, 12);
      if (!pstr_(r[0]).trim()) return;
      tasks.push({ row: i + 2, item: pstr_(r[1]), task: pstr_(r[0]), forName: pstr_(r[2]), type: pstr_(r[11]), owner: pstr_(r[3]), due: C.serialToIso_(r[4]), dueTime: C.timeStr_(r[5]),
        notes: pstr_(r[6]), bump: /^bump/i.test(pstr_(r[0])), deliv: (r[9] === true || /^(true|yes|x|1)$/i.test(pstr_(r[9]).trim())), delivUrl: pstr_(r[10]).trim(),
        added: C.serialToIso_(r[7]), addedBy: pstr_(r[8]).trim() });
    });
    var ams = [];
    pe.forEach(function (r, i) { r = pad_(r, 4); if (r[0]) ams.push({ row: i + 2, team: pstr_(r[3]), name: pstr_(r[0]), known: pstr_(r[1]), accounts: '', count: '', email: pstr_(r[2]), contact: '', where: '', tz: '', notes: '' }); });
    var people = [], seen = {};
    us.forEach(function (r) {
      r = pad_(r, 5); var n = pstr_(r[1]).trim();   // USERS columns: EMAIL, NAME, ROLE, ACTIVE, NOTE
      if (n && !/^(no|false|0)$/i.test(pstr_(r[3]).trim()) && !seen[n.toLowerCase()]) { seen[n.toLowerCase()] = 1; people.push(n); }
    });
    var acc = C.access(), me = (acc && acc.ok && acc.name && people.indexOf(acc.name) > -1) ? acc.name : matchMe(people);
    var fo = forOpts.filter(function (x, i, a) { return a.indexOf(x) === i; }).sort(function (a, b) { return a.toLowerCase() < b.toLowerCase() ? -1 : a.toLowerCase() > b.toLowerCase() ? 1 : 0; });
    return { tasks: tasks, campaigns: camps, forOptions: fo, people: people, clients: clients, meetings: meetings, ams: ams, log: all[1], me: me, email: C.email(), loaded: Date.now() / 1000 };
  }
  async function getData() {
    if (!cache.p || Date.now() - cache.t >= 45000) {
      cache.t = Date.now(); var p = getDataRaw(); cache.p = p; p.catch(function () { if (cache.p === p) cache.p = null; });
    }
    var d = await cache.p; return JSON.parse(JSON.stringify(d));
  }
  async function itemsData() {
    var r = (await C.api('GET', '/values:batchGet', { ranges: ['ITEMS!A1:N3000', 'ITEM_DETAILS!A1:C8000'] })).valueRanges.map(function (x) { return x.values || []; });
    var rows = r[0], det = r[1], hdr = (rows[0] || []).map(function (x) { return pstr_(x).trim().toLowerCase().replace(/ /g, '_'); }), items = [];
    rows.slice(1).forEach(function (row, k) {
      if (!row || !pstr_(row[0]).trim()) return;
      var o = {}; hdr.forEach(function (h, j) { o[h] = j < row.length ? pstr_(row[j]).trim() : ''; }); o.row = k + 2; items.push(o);
    });
    var details = {};
    det.slice(1).forEach(function (row) { if (row.length >= 3 && pstr_(row[0]).trim() && pstr_(row[2]).trim()) (details[pstr_(row[0]).trim()] = details[pstr_(row[0]).trim()] || {})[pstr_(row[1]).trim()] = pstr_(row[2]).trim(); });
    return { items: items, details: details, states: ITEM_STAGES, states_by_type: ITEM_STATES, services: ITEM_SERVICES, types: ITEM_TYPES };
  }
  async function reportsData() {
    var rows = await C.vals_('REPORTS!A2:N'), me = lc(await C.meName()), mail = lc(C.email()), out = [];
    rows.forEach(function (r, i) {
      r = pad_(r, 14);
      if (pstr_(r[4]).trim() && !pstr_(r[11]).trim()) {   // L = REMOVED flag: the workbook keeps removed reports in place
        var by = pstr_(r[1]), em = lc(r[6]), sp = function (v) { return pstr_(v).split('|').map(function (t) { return t.trim(); }).filter(Boolean); };
        out.push({ row: i + 2, date: C.serialToIso_(r[0]), by: by, added: pstr_(r[5]), meeting: pstr_(r[7]), rid: pstr_(r[10]).trim(), seen: sp(r[8]), done: sp(r[9]), tags: sp(r[2]), people: sp(r[3]),
          text: pstr_(r[4]), mine: !!((em && em === mail) || (me && lc(by) === me)) });
      }
    });
    return { reports: out };
  }
  async function reportDelete(row, expected) {
    row = +row;
    var r = pad_(((await fv('REPORTS!A' + row + ':L' + row))[0]) || [], 12).map(pstr_);
    if (r[11].trim()) throw new Error('That report was removed. Refresh and try again.');
    if (r[4].trim() !== String(expected).trim()) throw new Error('That report changed or moved. Refresh and try again.');
    var me = lc(await C.meName()), mail = lc(C.email());
    if (!((r[6] && lc(r[6]) === mail) || (me && lc(r[1]) === me))) throw new Error('Only the person who wrote this report can change or delete it.');
    await C.vUpdate('REPORTS!L' + row + ':N' + row, [['yes', (await who_()), nowStamp24_()]], 'RAW');
    return { ok: true };
  }

  // ------------------------------------------------------------ tasks, meetings, project status, CRM log
  async function addTask(task) {
    var row = (await C.vals_('TASKS!A:A')).length + 1, by = await who_();
    await wput([{ range: 'TASKS!A' + row + ':K' + row, values: [[task.task, await wcode(task.forName), task.forName || 'Internal', task.owner || '', task.due || '', task.dueTime || '', task.notes || '',
      C.dateNow(), by, !!task.deliv, '']] }]);
    bust(); return { ok: true, row: row };
  }
  async function completeTask(row, expected, deliverable) {
    var rr = (await C.vals_('TASKS!A' + row + ':L' + row))[0], r = rr ? pad_(rr, 12).slice(0, 12) : [];
    if (!r.length || pstr_(r[0]) !== expected) throw new Error('Rows moved. Refresh and try again.');
    deliverable = String(deliverable || r[10] || '').trim();
    if ((r[9] === true || /^(true|yes)$/i.test(pstr_(r[9]).trim())) && !deliverable) throw new Error('This task is deliverable-sensitive: submit the deliverable to complete it.');
    var who = (await who_()) || 'APP', due = C.serialToIso_(r[4]);
    if (/^\d{4}-\d\d-\d\d/.test(due)) due = dueFmt_(due);
    await wappend('HISTORY', [stamp_(), who, r[0], r[1], r[2], r[3], due, C.timeStr_(r[5]), '', deliverable]);
    await wdel('TASKS', row); bust(); return { ok: true };
  }
  async function snoozeTask(row, expected, days) {
    var rr = (await C.vals_('TASKS!A' + row + ':E' + row))[0], r = rr ? pad_(rr, 5) : [];
    if (!r.length || pstr_(r[0]) !== expected) throw new Error('Rows moved. Refresh and try again.');
    var base = (typeof r[4] === 'number' && r[4] > 30000) ? r[4] : todaySerial_();
    await wput([{ range: 'TASKS!E' + row, values: [[Math.floor(base) + parseInt(days, 10)]] }]); bust(); return { ok: true };
  }
  async function meetingSave(e, title, date, start, end, status, cat, rem, project, row) {
    var rows = await C.vals_('MEETINGS!A2:O');
    if (!e.force) rows.forEach(function (r, i) {
      r = pad_(r, 15);
      if (row === i + 2 || pstr_(r[2]) === 'Canceled') return;
      if (lc(r[1]) === title.toLowerCase() && C.serialToIso_(r[3]) === date && C.timeStr_(r[4]) === start && lc(r[14]) === project.toLowerCase())
        throw new Error('DUPLICATE: "' + title + '" is already scheduled at that time. Save it anyway?');
    });
    var who = await who_(), client = String(e.client || (project ? '' : 'Internal')).trim();
    if (row) await wcheck('MEETINGS', row, 'B', e.expected); else row = (await C.vals_('MEETINGS!B:B')).length + 1;
    var f = { A: await wcode(project || client), B: title, C: status, D: date, E: start, F: end, G: String(e.attendees || ''), H: String(e.place || ''), I: String(e.agenda || ''),
      K: cat, L: rem, N: client, O: project };
    var data = Object.keys(f).map(function (k) { return { range: 'MEETINGS!' + k + row, values: [[f[k]]] }; });
    if ('outcome' in e) data.push({ range: 'MEETINGS!J' + row, values: [[String(e.outcome || '')]] });
    if (!e.row) data.push({ range: 'MEETINGS!M' + row, values: [[who]] });
    await wput(data); bust(); return { ok: true, row: row };
  }
  async function meetingMove(row, expected, date, time, endTime) {
    await wcheck('MEETINGS', row, 'B', expected);
    await wput([{ range: 'MEETINGS!D' + row, values: [[date]] }, { range: 'MEETINGS!E' + row, values: [[time || '']] }, { range: 'MEETINGS!F' + row, values: [[endTime || '']] }]);
    bust(); return { ok: true };
  }
  async function projectSet(name, field, value) {
    var n = lc(name), hit = null, rows = await C.vals_('ITEMS!A2:D');
    rows.forEach(function (r, i) { r = pad_(r, 4); if (lc(r[3]) === n && (pstr_(r[2]) === 'Campaign' || pstr_(r[2]) === 'Project')) hit = [i + 2, pstr_(r[0])]; });
    if (!hit) throw new Error('Unknown project: ' + name);
    if (field === 'status' || field === 'payment') await wput([{ range: 'ITEMS!' + (field === 'status' ? 'H' : 'I') + hit[0], values: [[String(value)]] }]);
    else {   // type: kept as a detail line on the item
      var det = await C.vals_('ITEM_DETAILS!A2:C'), at = null;
      det.forEach(function (r, i) { if (r.length > 1 && pstr_(r[0]) === hit[1] && pstr_(r[1]) === 'Type') at = i + 2; });
      if (at) await wput([{ range: 'ITEM_DETAILS!C' + at, values: [[String(value)]] }]); else await wappend('ITEM_DETAILS', [hit[1], 'Type', String(value)]);
    }
    bust(); return { ok: true };
  }
  async function setClientStatus(src, row, expected, status) {
    await wcheck('ITEMS', row, 'D', expected);
    await wput([{ range: 'ITEMS!H' + row, values: [[status]] }]); bust(); return { ok: true };
  }
  async function addLog(entry) {
    var ids = await C.sheetIds_();
    if (!('CRM_LOG' in ids)) {
      await C.sBatch([{ addSheet: { properties: { title: 'CRM_LOG', gridProperties: { frozenRowCount: 1 } } } }]);
      await C.vUpdate('CRM_LOG!A1:F1', [['DATE', 'NAME', 'TYPE', 'SUMMARY', 'BY', 'FOLLOW-UP']], 'RAW');
    }
    await wappend('CRM_LOG', [C.dateNow(), entry.client, entry.type || 'Note', entry.summary || '', await who_(), entry.followUp || '']);
    bust(); return { ok: true };
  }

  // ------------------------------------------------------------ items
  function tagify(n) { return String(n || '').replace(/[^A-Za-z0-9_]+/g, '_').replace(/^_+|_+$/g, ''); }
  function tagsTaken(rows, skipRow) {   // lowercase hashtag / alias / old code -> owner name, over every item except skipRow
    var out = {};
    rows.slice(1).forEach(function (r, k) {
      var i = k + 2; if (i === skipRow || !r || !pstr_(r[0]).trim()) return;
      r = pad_(r, 14);
      [r[1]].concat(pstr_(r[13]).split(/[,;]/), [r[10]]).forEach(function (t) { t = pstr_(t).trim().replace(/^#/, '').toLowerCase(); if (t) out[t] = pstr_(r[3]) || pstr_(r[0]); });
    });
    return out;
  }
  function nextCode(rows, fam) {
    var re = new RegExp('^' + fam.replace(/[-]/g, '\\-') + '-(\\d+)$'), max = 0;
    rows.slice(1).forEach(function (r) { var m = r && re.exec(pstr_(r[0]).trim()); if (m && +m[1] > max) max = +m[1]; });
    return fam + '-' + ('00000' + (max + 1)).slice(-5);
  }
  async function recode(oldc, newc) {
    var data = [];
    for (var k = 0; k < RECODE.length; k++) {
      var tab = RECODE[k][0], col = RECODE[k][1], vals = (await C.api('GET', '/values/' + enc(tab + '!' + col + '2:' + col + '8000'))).values || [];
      vals.forEach(function (r, i) { if (r && pstr_(r[0]).trim() === oldc) data.push({ range: tab + '!' + col + (i + 2), values: [[newc]] }); });
    }
    if (data.length) await C.vBatch(data, 'RAW');
    return data.length;
  }
  function splitAl(v) { return pstr_(v).split(/[,;]/).map(function (x) { return x.trim(); }).filter(Boolean); }
  async function itemRetype(rows, row, cur, want) {
    if (ITEM_TYPES.indexOf(want) < 0) throw new Error('Unknown type.');
    var oldc = pstr_(cur[0]).trim(), typ = pstr_(cur[2]).trim(), div = pstr_(cur[4]).trim(), ntyp, fam;
    if (want === 'Campaign' || want === 'Project') { div = div || 'PLS'; ntyp = want; fam = div + '-' + (want === 'Campaign' ? 'C' : 'P'); }
    else if (want === 'Entity') { ntyp = 'Entity'; fam = 'ENT'; div = ''; }
    else { ntyp = 'Artist'; fam = want.indexOf('Label') > -1 ? 'LBL-LA' : 'LBL-DA'; div = 'LBL'; }
    if (oldc.indexOf(fam + '-') === 0 && typ === ntyp) return { ok: true, code: oldc };
    var code = nextCode(rows, fam), state = pstr_(cur[7]).trim();
    if (ITEM_STATES[ntyp].indexOf(state) < 0) state = '';
    var camp = ntyp === 'Campaign' || ntyp === 'Project', al = splitAl(cur[13]);
    if (al.indexOf(oldc) < 0) al.push(oldc);
    var r = function (c) { return 'ITEMS!' + c + row; };
    var upd = [[r('A'), code], [r('C'), ntyp], [r('E'), div], [r('H'), state], [r('N'), al.join(', ')]];
    if (!camp) upd.push([r('F'), ''], [r('I'), ''], [r('G'), '']); else if (ntyp === 'Campaign') upd.push([r('G'), '']);
    await C.vBatch(upd.map(function (u) { return { range: u[0], values: [[u[1]]] }; }), 'RAW');
    return { ok: true, code: code, moved: await recode(oldc, code) };
  }
  async function itemUpdate(row, code, field, value) {
    field = String(field || '').toUpperCase(); value = String(value == null ? '' : value).trim(); row = +row;
    var rows = (await C.api('GET', '/values/' + enc('ITEMS!A1:N3000'))).values || [];
    if (row < 2 || row > rows.length || !rows[row - 1] || pstr_(rows[row - 1][0]).trim() !== String(code)) throw new Error('That item moved. Reload the tracker and try again.');
    var cur = pad_(rows[row - 1], 14), typ = pstr_(cur[2]);
    if (field === 'TYPE') return itemRetype(rows, row, cur, value);
    if (field === 'ALIASADD' || field === 'ALIASDEL') {   // extra hashtags: the item answers to all of them
      var tag = value.replace(/^#/, '').replace(/ /g, '_');
      if (!/^[A-Za-z0-9_]{1,40}$/.test(tag)) throw new Error('A hashtag is letters, numbers and underscores only.');
      var al = splitAl(cur[13]);
      if (field === 'ALIASADD') {
        var taken = tagsTaken(rows, row);
        if (taken[tag.toLowerCase()] !== undefined) throw new Error('#' + tag + ' already belongs to ' + taken[tag.toLowerCase()] + '.');
        if (tag.toLowerCase() === lc(cur[1]) || al.some(function (x) { return x.toLowerCase() === tag.toLowerCase(); })) throw new Error('That hashtag is already on this item.');
        al.push(tag);
      } else al = al.filter(function (x) { return x.toLowerCase() !== tag.toLowerCase(); });
      await C.vBatch([{ range: 'ITEMS!N' + row, values: [[al.join(', ')]] }], 'RAW'); return { ok: true };
    }
    var col = ITEM_COLS[field]; if (!col) throw new Error('That field cannot be changed here.');
    var extra = [];
    if (field === 'STATE' && value && (ITEM_STATES[typ] || []).indexOf(value) < 0) throw new Error('That stage does not fit a ' + typ.toLowerCase() + '.');
    if (field === 'PAYMENT' && ['', 'Unpaid', 'Paid'].indexOf(value) < 0) throw new Error('Payment is Unpaid or Paid.');
    if (field === 'PARENT' && value) {
      var codes = {}; rows.slice(1).forEach(function (r) { if (r) codes[pstr_(r[0]).trim()] = 1; });
      if (value === String(code) || !codes[value]) throw new Error('Pick another item as the parent.');
      var pr = rows.slice(1).filter(function (r) { return r && pstr_(r[0]).trim() === value && r.length > 2; })[0], ptype = pr ? pstr_(pr[2]).trim() : '', okp = ITEM_PARENT_OK[typ] || [];
      if (okp.indexOf(ptype) < 0) throw new Error(typ + 's can sit under: ' + (okp.map(function (x) { return x.toLowerCase() + 's'; }).join(', ') || 'nothing (it is top level)') + '.');
      var up = value, seen = {};
      while (up && !seen[up]) {   // a parent can never sit under its own child
        if (up === String(code)) throw new Error('That item is already under this one.');
        seen[up] = 1; var nr = rows.slice(1).filter(function (r) { return r && pstr_(r[0]).trim() === up && r.length > 6; })[0]; up = nr ? pstr_(nr[6]).trim() : '';
      }
    }
    if (field === 'NAME') {
      if (!value) throw new Error('The name cannot be empty.');
      if (rows.slice(1).some(function (r, k) { return k + 2 !== row && r.length > 3 && lc(r[3]) === value.toLowerCase(); })) throw new Error('Another item already has that name.');
    }
    if (field === 'HASHTAG') {
      value = value.replace(/^#/, '').replace(/ /g, '_');
      if (!/^[A-Za-z0-9_]{1,40}$/.test(value)) throw new Error('A hashtag is letters, numbers and underscores only.');
      var tk = tagsTaken(rows, row);
      if (tk[value.toLowerCase()] !== undefined) throw new Error('#' + value + ' already belongs to ' + tk[value.toLowerCase()] + '.');
      var old = pstr_(cur[1]).trim();
      if (old && old.toLowerCase() !== value.toLowerCase()) {   // the old hashtag keeps working: reports are never rewritten
        var al2 = splitAl(cur[13]); if (!al2.some(function (x) { return x.toLowerCase() === old.toLowerCase(); })) al2.push(old);
        extra.push({ range: 'ITEMS!N' + row, values: [[al2.join(', ')]] });
      }
    }
    await C.vBatch([{ range: 'ITEMS!' + col + row, values: [[value]] }].concat(extra), 'RAW'); bust();
    return { ok: true };
  }
  async function itemCreate(entry) {
    var e = entry || {}, typ = String(e.type || 'Campaign');
    if (typ !== 'Campaign' && typ !== 'Project') throw new Error('The tracker creates campaigns and projects.');
    var name = String(e.name || '').replace(/#/g, '').replace(/\s+/g, ' ').trim();
    if (!name) throw new Error('Give it a name.');
    var div = String(e.division) === 'LBL' ? 'LBL' : 'PLS', fam = div + '-' + (typ === 'Campaign' ? 'C' : 'P');
    var rows = (await C.api('GET', '/values/' + enc('ITEMS!A1:N3000'))).values || [];
    if (rows.slice(1).some(function (r) { return r.length > 3 && lc(r[3]) === name.toLowerCase(); })) throw new Error('"' + name + '" already exists.');
    var taken = tagsTaken(rows), tag = tagify(e.hashtag || name) || 'item';
    if (String(e.hashtag || '').trim() && taken[tag.toLowerCase()] !== undefined) throw new Error('#' + tag + ' already belongs to ' + taken[tag.toLowerCase()] + '.');
    var t1 = tag, k = 2; while (taken[t1.toLowerCase()] !== undefined) { t1 = tag + '_' + k; k++; }
    var code = nextCode(rows, fam), st = String(e.state || 'Pitching').trim(); if (ITEM_STAGES.indexOf(st) < 0) st = 'Pitching';
    var ce = splitAl(e.ce).join(', ');
    await C.vAppend('ITEMS!A1', [[code, t1, typ, name, div, String(e.service || '').trim(), String(e.parent || '').trim(), st, '', ce, '', '', String(e.notes || '').trim(), '']], 'RAW');
    bust(); return { ok: true, code: code, hashtag: t1 };
  }

  window.__wb = {
    getData: getData, itemsData: itemsData, itemCreate: itemCreate, itemUpdate: itemUpdate, reportsData: reportsData, reportDelete: reportDelete, addTask: addTask,
    completeTask: completeTask, snoozeTask: snoozeTask, meetingSave: meetingSave, meetingMove: meetingMove, projectSet: projectSet, setClientStatus: setClientStatus, addLog: addLog,
    getLabs: function () { return Promise.resolve({ nightly: true, boards2: true, published: true }); }
  };
  // the workbook versions replace the old-sheet calls on the page's backend
  // (meetingSave / meetingMove keep their validation in sheets_api.js and call window.__wb for the write)
  var A = C.A; Object.keys(window.__wb).forEach(function (k) { if (k !== 'meetingSave' && k !== 'meetingMove') A[k] = window.__wb[k]; });
})();
