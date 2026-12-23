/* Timetable desk – runs fully in the browser. Data stays on this computer (localStorage + project file). */
'use strict';
{
const ALLDAYS = ['Sat', 'Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri'];
const KEY = 'ttdesk.project.v1';
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const norm = c => String(c ?? '').toUpperCase().replace(/[^A-Z0-9]/g, '');
const hm = m => String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0');
const toMin = v => {
  if (v == null || v === '') return null;
  if (typeof v === 'number') { if (v < 1) return Math.round(v * 1440); v = String(Math.round(v)); }
  let s = String(v).trim(); let m = s.match(/^(\d{1,2}):(\d{2})/); if (m) return +m[1] * 60 + +m[2];
  s = s.replace(/\D/g, ''); if (!s) return null; s = s.padStart(4, '0'); return +s.slice(0, 2) * 60 + +s.slice(2, 4);
};
const hhmm = m => String(Math.floor(m / 60)).padStart(2, '0') + String(m % 60).padStart(2, '0');

/* ---------------- project state ---------------- */
function defaultSetup() {
  return { college: '', days: ['Sat', 'Sun', 'Mon', 'Tue', 'Wed', 'Thu'], start: 540, end: 1140,
    slot: { on: true, s: 1020, e: 1140, lecOnly: true }, electiveRe: '^[A-Z]+E\\d|ELEC', step: 60,
    plans: [], overrides: [], roomRules: {}, roomReq: [], demand: {}, levelDays: {}, rooms: {}, restr: {}, words: { lab: 'LB', theatre: 'TH', room: 'R' } };
}
let P = { setup: defaultSetup(), sch: {}, active: null, ver: 1 };
let undoStack = [];
function save() { try { localStorage.setItem(KEY, JSON.stringify(P)); } catch (e) { flash('This browser could not keep the project (it may be too big). Use Project → Save project file.', true); } }
try { const raw = localStorage.getItem(KEY); if (raw) { const d = JSON.parse(raw); P = Object.assign(P, d); P.setup = Object.assign(defaultSetup(), d.setup || {}); P.setup.slot = Object.assign({ lecOnly: true }, P.setup.slot); } } catch (e) { }

function flash(t, err) { const m = $('msg'); m.textContent = t; m.className = 'show' + (err ? ' err' : ''); clearTimeout(flash.t); flash.t = setTimeout(() => m.className = '', 9000); }

/* ---------------- derived maps ---------------- */
let PLAN = {}, OVG = {}, PAIR = new Set(), ELRE = /ELEC/;
function rebuildMaps() {
  PLAN = {}; OVG = {}; PAIR = new Set();
  for (const p of P.setup.plans) for (const [lv, codes] of Object.entries(p.levels)) for (const c of codes) if (!PLAN[c]) PLAN[c] = { plan: p.prefix, level: +lv };
  for (const o of P.setup.overrides) { (OVG[o.guest] = OVG[o.guest] || []).push(o.host); PAIR.add(o.host + '|' + o.guest); PAIR.add(o.guest + '|' + o.host); }
  try { ELRE = new RegExp(P.setup.electiveRe || 'ELEC', 'i'); } catch (e) { ELRE = /ELEC/; }
}
function levelsOf(x) {
  const out = new Set();
  for (const c of x.codes) {
    if (PLAN[c]) out.add(PLAN[c].plan + PLAN[c].level);
    else for (const h of OVG[c] || []) if (PLAN[h]) out.add(PLAN[h].plan + PLAN[h].level);
  }
  return out.size ? [...out] : ['Other'];
}
const isElective = x => x.codes.some(c => ELRE.test(c));
function roomType(r) {
  if (!r) return '';
  const set = P.setup.rooms[r]; if (set && set.type) return set.type;
  const tok = r.toUpperCase().split(/[\s\-_/]+/), w = P.setup.words;
  if (tok.includes(w.lab.toUpperCase())) return 'Lab';
  if (tok.some(t => t === w.theatre.toUpperCase() || /\dTH$/.test(t))) return 'Theatre';
  if (tok.includes(w.room.toUpperCase())) return 'Room';
  return '';
}
const sch = () => P.sch[P.active];
const tbd = i => !i || /^TBD/i.test(i);

/* ---------------- Excel reading ---------------- */
function readBook(buf) { return XLSX.read(buf, { type: 'array', cellDates: false }); }
function sheetRows(ws) { return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null }); }
function findHeader(rows, need) {
  for (let i = 0; i < Math.min(rows.length, 15); i++) {
    const r = (rows[i] || []).map(v => String(v ?? '').trim().toLowerCase());
    if (need.every(n => r.includes(n.toLowerCase()))) return i;
  }
  return -1;
}
const idx = (h, ...names) => { const l = h.map(v => String(v ?? '').trim().toLowerCase()); for (const n of names) { const i = l.indexOf(n.toLowerCase()); if (i >= 0) return i; } return -1; };

function parseUni(rows, hi, name) {
  const h = rows[hi], I = n => idx(h, n);
  const dc = [['SAT', 'Sat'], ['SUN', 'Sun'], ['MON', 'Mon'], ['TU', 'Tue'], ['WE', 'Wed'], ['TH', 'Thu'], ['FR', 'Fri']].map(([k, d]) => [I(k), d]);
  const out = [];
  rows.forEach((r, ri) => {
    if (ri <= hi || !r || !/^\d+$/.test(String(r[I('CRN')] ?? ''))) return;
    const subj = String(r[I('SUBJECT')] ?? '');
    const parts = subj.split('/').map(s => s.trim()).filter(Boolean);
    let loc = String(r[I('Location')] ?? '').trim(); if (/ROOMLESS/i.test(loc)) loc = '';
    loc = loc.replace(/^(SS|PH|MC|HS|KC)\s+(?=\S+\s+\S+\s+\1$)/, '');
    out.push({ crn: String(r[I('CRN')]), codes: parts.map(norm), label: parts.join(' / '), title: r[I('Title')] || '', t: String(r[I('Type')] || '').toUpperCase().startsWith('P') ? 'PRA' : 'LEC',
      g: String(r[I('NO.')] ?? ''), i: String(r[I('Instructor')] ?? '').trim(), r: loc, rc: +r[I('RmCap')] || null, cap: +r[I('CrnCap')] || 0,
      reg: +r[I('Register')] || 0, d: dc.filter(([c]) => c >= 0 && r[c]).map(([, d]) => d), s: toMin(r[I('BTime')]), e: toMin(r[I('ETime')]), cls: [], ri });
  });
  return { name, format: 'unitime', hi, rows, cols: { s: I('BTime'), e: I('ETime'), r: I('Location'), i: I('Instructor'), days: dc }, secs: out };
}
function parseCollege(rows, hi, name) {
  const h = rows[hi], I = (...n) => idx(h, ...n);
  const dc = [[I('Sat'), 'Sat'], [I('Sun'), 'Sun'], [I('Mon'), 'Mon'], [I('Tues', 'Tue'), 'Tue'], [I('wed'), 'Wed'], [I('Thurs', 'Thu'), 'Thu'], [I('Fri'), 'Fri']];
  const yes = v => /^(yes|y|true|1|x|✓|☑)$/i.test(String(v ?? '').trim());
  const out = [];
  rows.forEach((r, ri) => {
    if (ri <= hi || !r || !r[I('Code')]) return;
    const raw = String(r[I('Code')]); const parts = raw.split('/').map(s => s.trim()).filter(Boolean);
    const cls = String(r[I('aSc classes', 'Classes')] ?? '').split(/[,;]\s*/).map(s => s.trim()).filter(Boolean);
    out.push({ crn: String(r[I('CRN')] ?? ''), codes: parts.map(norm), label: parts.join(' / '), title: r[I('Title')] || '', t: String(r[I('Type')] || '').toUpperCase().startsWith('P') ? 'PRA' : 'LEC',
      g: String(r[I('Group')] ?? ''), i: String(r[I('Teacher', 'Instructor')] ?? '').trim(), r: String(r[I('Location')] ?? '').trim(), rc: null,
      cap: +r[I('Capacity')] || 0, reg: +r[I('Registred', 'Registered')] || 0, d: dc.filter(([c]) => c >= 0 && yes(r[c])).map(([, d]) => d),
      s: toMin(r[I('Start')]), e: toMin(r[I('End')]), cls, link: r[I('Linker')] || '', ident: r[I('Identifier')] || '', ri });
  });
  return { name, format: 'college', hi, rows, cols: { s: I('Start'), e: I('End'), r: I('Location'), i: I('Teacher', 'Instructor'), link: I('Linker'), ident: I('Identifier'), days: dc }, secs: out };
}
function parsePlans(wb) {
  const plans = [];
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb.Sheets[sn]); let lv = null; const levels = {}; let n = 0;
    for (const r of rows) {
      const a = String(r?.[0] ?? '').trim();
      const m = a.match(/^level\s*(\d+)/i); if (m) { lv = +m[1]; continue; }
      if (lv && a && r[1] && !/^course code$/i.test(a) && /\d/.test(a)) { (levels[lv] = levels[lv] || []).push(norm(a)); n++; }
    }
    if (n) {
      const low = sn.toLowerCase();
      const prefix = /clinic/.test(low) ? 'CL' : /pharm\s*d|pharmd/.test(low) ? 'PD' : sn.replace(/[^A-Za-z]/g, '').slice(0, 2).toUpperCase() || 'P' + (plans.length + 1);
      plans.push({ name: sn.trim(), prefix, levels });
    }
  }
  return plans;
}
function parseOverrides(wb) {
  const out = [];
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb.Sheets[sn]); const h = findHeader(rows, ['Course Code Clincal']) >= 0 ? findHeader(rows, ['Course Code Clincal']) : findHeader(rows, ['Course Code Clinical']);
    if (h >= 0) {
      const H = rows[h], gi = H.findIndex(v => /clin/i.test(String(v ?? ''))), hi = H.findIndex((v, i) => i !== gi && /pharm/i.test(String(v ?? '')));
      rows.slice(h + 1).forEach(r => { if (r?.[gi] && r?.[hi]) out.push({ host: norm(r[hi]), guest: norm(r[gi]), note: 'clinical' }); });
      continue;
    }
    rows.forEach(r => {
      const a = String(r?.[0] ?? '').replace(/[•\u2060]/g, '').trim();
      const m = a.split('/').map(norm).filter(Boolean);
      if (m.length >= 2 && /\d/.test(m[0]) && /\d/.test(m[1])) for (const g of m.slice(1)) out.push({ host: m[0], guest: g, note: String(r[2] ?? '').trim() || 'old plan' });
    });
  }
  return out;
}
function parseRoomRules(wb) {
  const rules = {};
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb.Sheets[sn]);
    let h = findHeader(rows, ['Course code', 'Allowed labs']); let ci, ai;
    if (h >= 0) { ci = idx(rows[h], 'Course code'); ai = idx(rows[h], 'Allowed labs'); }
    else { h = findHeader(rows, ['Code', 'Allowed rooms']); if (h < 0) continue; ci = idx(rows[h], 'Code'); ai = idx(rows[h], 'Allowed rooms'); }
    rows.slice(h + 1).forEach(r => {
      const c = norm(r?.[ci]); const a = String(r?.[ai] ?? '').split(',').map(s => s.trim()).filter(Boolean);
      if (c && a.length) rules[c] = [...new Set([...(rules[c] || []), ...a])];
    });
  }
  return rules;
}

/* availability: per entity, per day a 24-char string ('.' free, 'x' not available, '?' only if needed) */
const blankDay = () => '.'.repeat(24);
function entity(type, name) {
  const k = type + ':' + name; const R = P.setup.restr;
  return R[k] = R[k] || { type, name, aliases: [], days: {}, note: '' };
}
function setHours(e, day, from, to, ch) { const a = (e.days[day] || blankDay()).split(''); for (let h = from; h < to; h++) a[h] = ch; e.days[day] = a.join(''); }
function parseInstructorTemplate(rows, h) {
  const H = rows[h], I = n => idx(H, n), dayCols = [['SAT', 'Sat'], ['SUN', 'Sun'], ['MON', 'Mon'], ['TUE', 'Tue'], ['WED', 'Wed'], ['THU', 'Thu']].map(([c, d]) => [I(c), d]);
  let n = 0; const st = P.setup;
  rows.slice(h + 1).forEach(r => {
    const id = String(r?.[I('Instructor_ID')] ?? '').trim(); if (!id) return;
    const e = entity('teacher', id); String(r[I('Other_Names')] ?? '').split(/[,;]/).map(x => x.trim()).filter(Boolean).forEach(a => e.aliases.includes(a) || e.aliases.push(a)); e.note = [r[I('Emp_Type')], r[I('Role')], r[I('Courses')]].filter(Boolean).join(' · ');
    e.courses = String(r[I('Courses')] ?? '').split(/[,;]/).map(norm).filter(Boolean);
    const vals = dayCols.map(([c, d]) => [d, String(r[c] ?? '').trim()]);
    if (vals.every(([, v]) => !v)) { e.days = {}; n++; return; }
    for (const [d, v] of vals) {
      if (!v) { setHours(e, d, 0, 24, 'x'); continue; }
      if (/^yes$/i.test(v)) { e.days[d] = blankDay(); continue; }
      setHours(e, d, 0, 24, 'x');
      for (const m of v.matchAll(/(\d{1,2})(?::(\d{2}))?\s*-\s*(\d{1,2})(?::(\d{2}))?/g)) setHours(e, d, +m[1], +m[3] + (m[4] && +m[4] > 0 ? 1 : 0), '.');
    }
    n++;
  });
  return n;
}
function parseDemand(rows, h) {
  const H = rows[h], I = n => idx(H, n), yes = v => /^y/i.test(String(v ?? '')); let n = 0;
  rows.slice(h + 1).forEach(r => {
    const c = norm(r?.[I('COURSE')]); if (!c) return;
    P.setup.demand[c] = { count: +r[I('STUDENT_COUNT')] || 0, lec: yes(r[I('HAS_LECTURE')]), lab: yes(r[I('HAS_SECTION')]), lecH: +r[I('LEC_HOURS')] || 0, lecM: +r[I('LEC_MEETINGS')] || 0,
      labH: +r[I('PRAC_HOURS')] || 0, labM: +r[I('PRAC_MEETINGS')] || 0, lecIds: String(r[I('LEC_INSTRUCTOR_IDS')] ?? '').toUpperCase().split(/[,\s]+/).filter(Boolean),
      labIds: String(r[I('PRAC_INSTRUCTOR_IDS')] ?? '').toUpperCase().split(/[,\s]+/).filter(Boolean), online: yes(r[I('IS_ONLINE')]), until7: yes(r[I('ALLOW_UNTIL_7PM')]) };
    n++;
  });
  return n;
}
function parseRoomTemplate(rows, h) {
  const H = rows[h], I = n => idx(H, n); let n = 0; const st = P.setup;
  rows.slice(h + 1).forEach(r => {
    const c = norm(r?.[I('Course_Code')]); if (!c) return;
    const comp = String(r[I('Component')] ?? 'ALL').toUpperCase(), type = String(r[I('Required_Room_Type')] ?? '').trim(), rooms = String(r[I('Specific_Rooms')] ?? '').split(',').map(x => x.trim()).filter(Boolean);
    const strength = /PREF/i.test(String(r[I('Strength')] ?? '')) ? 'preferred' : 'required';
    st.roomReq = st.roomReq.filter(q => !(q.code === c && q.comp === comp));
    st.roomReq.push({ code: c, comp, type, rooms, strength, note: String(r[I('Notes')] ?? '') }); n++;
  });
  return n;
}
function parseAscGrid(rows, type) {
  const h = findHeader(rows, ['Name', 'Day']); if (h < 0) return 0;
  const H = rows[h], hcols = H.map((v, i) => { const m = String(v ?? '').match(/^(\d{1,2})\s*-\s*(\d{1,2})$/); return m ? [i, +m[1], +m[2]] : null; }).filter(Boolean);
  let cur = null, n = 0;
  rows.slice(h + 1).forEach(r => {
    if (r?.[0]) { let nm = String(r[0]).trim(); const al = []; const m = nm.match(/^(.*?)\s*\(([^)]+)\)\s*$/); if (m) { nm = m[1]; al.push(m[2]); }
      if (type === 'course') nm = norm(nm.split(/\s+/)[0]);
      const was = cur; cur = entity(type, nm); al.forEach(a => cur.aliases.includes(a) || cur.aliases.push(a)); if (cur !== was) n++; }
    const d = String(r?.[1] ?? '').trim().slice(0, 3); if (!cur || !ALLDAYS.includes(d)) return;
    for (const [ci, a, b] of hcols) { const v = String(r[ci] ?? ''); setHours(cur, d, a, b, /✗|x/i.test(v) ? 'x' : /\?/.test(v) ? '?' : '.'); }
  });
  return n;
}

/* ---------- blank template (one workbook, one sheet per kind of data) ---------- */
const TPL = {
  'Course demand': ['COLLEGE_CODE', 'COURSE', 'STUDENT_COUNT', 'HAS_LECTURE', 'HAS_SECTION', 'LEC_HOURS', 'LEC_MEETINGS', 'PRAC_HOURS', 'PRAC_MEETINGS', 'LEC_INSTRUCTOR_IDS', 'PRAC_INSTRUCTOR_IDS', 'IS_ONLINE', 'ALLOW_UNTIL_7PM'],
  'Plans': ['Plan name', 'Prefix', 'Level', 'Course code', 'Course title'],
  'Overrides': ['Host course', 'Guest course', 'Note'],
  'Rooms': ['Room', 'Type', 'Capacity'],
  'Room rules': ['Course code', 'Allowed labs'],
  'Room requirements': ['College_Code', 'Course_Code', 'Track', 'Component', 'Required_Room_Type', 'Specific_Rooms', 'Strength', 'Notes'],
  'Instructors': ['College_Code', 'Instructor_ID', 'Other_Names', 'Emp_Type', 'Role', 'Courses', 'SAT', 'SUN', 'MON', 'TUE', 'WED', 'THU', 'Notes'],
  'Availability grid': ['Type', 'Name', 'Day', '8-9', '9-10', '10-11', '11-12', '12-13', '13-14', '14-15', '15-16', '16-17', '17-18', '18-19', '19-20'],
  'Level days': ['Level', 'Sat', 'Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri'],
};
const TPL_HELP = [
  ['Sheet', 'Fill in', 'Example'],
  ['Course demand', 'One row per course: expected students, lecture / lab hours and meetings per week, instructor IDs, online, may run until 7 PM (Yes/No)', 'Pharmacy | PT 202 | 346 | Yes | Yes | 2 | 1 | 2 | 1 | DP0282 | DP0428,DP0256 | No | No'],
  ['Plans', 'One row per course in a plan. Prefix + Level make the level code (PD + 3 = PD3)', 'Pharm D | PD | 3 | PT303 | Pharmaceutics I'],
  ['Overrides', 'A guest course that is taught on (overlapped with) a host course: old plans, clinical on Pharm D', 'PT303 | PHCT212 | old plan'],
  ['Rooms', 'Every room you use: type Lab / Theatre / Room and how many students it holds', '429 LB PH | Lab | 50'],
  ['Room rules', 'Courses that may use only some rooms (comma separated)', 'PB402 | 202 LB SS'],
  ['Room requirements', 'Component LEC / PRA / ALL; either a room type or specific rooms; Strength REQUIRED or PREFERRED', '9 - PHAR | PB402 | ALL | PRA | | 202 LB SS | REQUIRED | only this lab'],
  ['Instructors', 'FT: YES under the days they teach. PT: hours like 09-12 or 09-11, 13-15. All days blank = free all week. Other_Names = the name as written in the schedule', 'PHAR | DP0080 | د. فلان | FT | LEC | PL601, PLC401 | | YES | YES | YES | YES |'],
  ['Availability grid', 'Type = Teacher, Room, Class, Level, Course or College. One row per day. x = not available, ? = only if needed, blank = available', 'College | College | Thu | x | x | x | …'],
  ['Level days', 'Days each level may use: yes under each allowed day', 'PD2 | yes | yes | yes | | | |'],
];
function downloadTemplate(filled) {
  const wb = XLSX.utils.book_new(), st = P.setup;
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Timetable desk – data template. Fill the sheets you need, leave the others empty, then upload this file in the app (Upload Excel files). You can also copy a sheet (with its header row) and paste it in Setup → Paste from Excel.'], [], ...TPL_HELP]), 'Read me');
  const rows = {};
  if (filled) {
    rows['Course demand'] = Object.entries(st.demand).map(([c, d]) => ['', c, d.count, d.lec ? 'Yes' : 'No', d.lab ? 'Yes' : 'No', d.lecH, d.lecM, d.labH, d.labM, d.lecIds.join(','), d.labIds.join(','), d.online ? 'Yes' : 'No', d.until7 ? 'Yes' : 'No']);
    rows['Plans'] = st.plans.flatMap(p => Object.entries(p.levels).flatMap(([lv, cs]) => cs.map(c => [p.name, p.prefix, +lv, c, ''])));
    rows['Overrides'] = st.overrides.map(o => [o.host, o.guest, o.note]);
    rows['Rooms'] = Object.entries(st.rooms).map(([r, v]) => [r, v.type || roomType(r), v.cap || '']);
    rows['Room rules'] = Object.entries(st.roomRules).map(([c, a]) => [c, a.join(', ')]);
    rows['Room requirements'] = st.roomReq.map(q => ['', q.code, 'ALL', q.comp, q.type, q.rooms.join(', '), q.strength.toUpperCase(), q.note]);
    rows['Availability grid'] = Object.values(st.restr).flatMap(e => Object.entries(e.days).filter(([, str]) => /[x?]/.test(str)).map(([d, str]) => [TNAME[e.type], e.name + (e.aliases.length ? ' (' + e.aliases.join(', ') + ')' : ''), d, ...Array.from({ length: 12 }, (_, i) => str[8 + i] === 'x' ? 'x' : str[8 + i] === '?' ? '?' : '')]));
    rows['Level days'] = Object.entries(st.levelDays).map(([L, ds]) => [L, ...['Sat', 'Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri'].map(d => ds.includes(d) ? 'yes' : '')]);
  }
  for (const [n, h] of Object.entries(TPL)) {
    const ws = XLSX.utils.aoa_to_sheet([h, ...(rows[n] || [])]); ws['!cols'] = h.map(x => ({ wch: Math.max(12, x.length + 2) })); XLSX.utils.book_append_sheet(wb, ws, n);
  }
  XLSX.writeFile(wb, filled ? `Timetable desk data ${new Date().toLocaleDateString('en-CA')}.xlsx` : 'Timetable desk – blank data template.xlsx');
}
/* rows (array of arrays, header included) of one sheet or one paste → setup; returns a message or null */
function importRows(rows, label) {
  const st = P.setup; let h;
  if ((h = findHeader(rows, ['COURSE', 'STUDENT_COUNT'])) >= 0) return `${label}: student counts and hours for ${parseDemand(rows, h)} courses`;
  if ((h = findHeader(rows, ['Instructor_ID', 'Emp_Type'])) >= 0) return `${label}: availability for ${parseInstructorTemplate(rows, h)} instructors`;
  if ((h = findHeader(rows, ['Course_Code', 'Specific_Rooms'])) >= 0) return `${label}: room requirements for ${parseRoomTemplate(rows, h)} rows`;
  if ((h = findHeader(rows, ['Prefix', 'Level', 'Course code'])) >= 0) {
    const H = rows[h], I = n => idx(H, n); let n = 0;
    rows.slice(h + 1).forEach(r => { const pref = String(r?.[I('Prefix')] ?? '').trim().toUpperCase(), lv = +r?.[I('Level')], c = norm(r?.[I('Course code')]); if (!pref || !lv || !c) return;
      let p = st.plans.find(q => q.prefix === pref); if (!p) { p = { name: String(r[I('Plan name')] ?? pref).trim() || pref, prefix: pref, levels: {} }; st.plans.push(p); }
      p.levels[lv] = p.levels[lv] || []; if (!p.levels[lv].includes(c)) { p.levels[lv].push(c); n++; } });
    fillDefaultDays(); return `${label}: ${n} plan courses`;
  }
  if ((h = findHeader(rows, ['Host course', 'Guest course'])) >= 0) {
    const H = rows[h], hi = idx(H, 'Host course'), gi = idx(H, 'Guest course'), ni = idx(H, 'Note'); let n = 0; const have = new Set(st.overrides.map(o => o.host + '|' + o.guest));
    rows.slice(h + 1).forEach(r => { const a = norm(r?.[hi]), b = norm(r?.[gi]); if (a && b && !have.has(a + '|' + b)) { st.overrides.push({ host: a, guest: b, note: String(r[ni] ?? '').trim() }); have.add(a + '|' + b); n++; } });
    return `${label}: ${n} override pairs`;
  }
  if ((h = findHeader(rows, ['Room', 'Type', 'Capacity'])) >= 0) {
    const H = rows[h], I = n => idx(H, n); let n = 0;
    rows.slice(h + 1).forEach(r => { const rm = String(r?.[I('Room')] ?? '').trim(); if (!rm) return; const t = String(r[I('Type')] ?? '').trim(); st.rooms[rm] = { type: /lab/i.test(t) ? 'Lab' : /thea/i.test(t) ? 'Theatre' : /room|class/i.test(t) ? 'Room' : '', cap: +r[I('Capacity')] || null }; n++; });
    return `${label}: ${n} rooms`;
  }
  if ((h = findHeader(rows, ['Type', 'Name', 'Day'])) >= 0) {
    const H = rows[h], ti = idx(H, 'Type'), map = Object.fromEntries(Object.entries(TNAME).map(([k, v]) => [v.toLowerCase(), k]));
    const groups = {}; rows.slice(h + 1).forEach(r => { const t = map[String(r?.[ti] ?? '').trim().toLowerCase()]; if (t) (groups[t] = groups[t] || []).push(r.slice(ti + 1)); });
    let n = 0; for (const [t, rs] of Object.entries(groups)) n += parseAscGrid([H.slice(ti + 1), ...rs], t);
    return `${label}: ${n} availability grids`;
  }
  if ((h = findHeader(rows, ['Level', 'Sat', 'Sun'])) >= 0 && findHeader(rows, ['Course code']) < 0) {
    const H = rows[h]; let n = 0;
    rows.slice(h + 1).forEach(r => { const L = String(r?.[idx(H, 'Level')] ?? '').trim().toUpperCase(); if (!L) return; st.levelDays[L] = ALLDAYS.filter(d => idx(H, d) >= 0 && /^(y|yes|x|1|✓)$/i.test(String(r[idx(H, d)] ?? '').trim())); n++; });
    return `${label}: days for ${n} levels`;
  }
  if ((h = findHeader(rows, ['Course code', 'Allowed labs'])) >= 0) {
    const H = rows[h]; let n = 0; rows.slice(h + 1).forEach(r => { const c = norm(r?.[idx(H, 'Course code')]), a = String(r?.[idx(H, 'Allowed labs')] ?? '').split(',').map(x => x.trim()).filter(Boolean); if (c && a.length) { st.roomRules[c] = a; n++; } });
    return `${label}: room rules for ${n} courses`;
  }
  return null;
}
function pasteImport(text) {
  const rows = text.replace(/\r/g, '').split('\n').filter(l => l.trim()).map(l => l.split('\t').map(v => v.trim() === '' ? null : v.trim()));
  if (!rows.length) { flash('Nothing pasted.', true); return; }
  const msg = importRows(rows, 'Pasted data');
  if (!msg) { flash('The first pasted row must be the header row of one of the template sheets (for example “Host course, Guest course, Note”).', true); return; }
  learnRooms(); rebuildMaps(); save(); renderAll(); flash(msg);
}

async function handleFiles(files) {
  const found = [];
  for (const f of files) {
    let wb; try { wb = readBook(new Uint8Array(await f.arrayBuffer())); } catch (e) { found.push(`${f.name}: could not be read`); continue; }
    let used = false;
    for (const sn of wb.SheetNames) {
      const rows = sheetRows(wb.Sheets[sn]);
      if (findHeader(rows, ['CRN']) < 0 && !/rooms allowed/i.test(sn)) { const m = importRows(rows, `${f.name} › ${sn}`); if (m) { found.push(m); used = true; continue; } }
      const gt = /^lecturers\s*[–-]\s*grid/i.test(sn) ? 'teacher' : /^classes\s*[–-]\s*grid/i.test(sn) ? 'class' : /^courses\s*[–-]\s*grid/i.test(sn) ? 'course' : /^rooms?\s*[–-]\s*grid/i.test(sn) ? 'room' : null;
      if (gt) { const n = parseAscGrid(rows, gt); if (n) { found.push(`${f.name} › ${sn}: ${n} ${gt} availability grids`); used = true; } continue; }
      let h = findHeader(rows, ['CRN', 'SUBJECT', 'BTime']);
      if (h >= 0) { addSchedule(parseUni(rows, h, f.name)); found.push(`${f.name}: university system schedule (${P.sch[P.active].secs.length} sections)`); used = true; break; }
      h = findHeader(rows, ['Code', 'Start', 'End', 'Sat']);
      if (h >= 0) { addSchedule(parseCollege(rows, h, f.name)); found.push(`${f.name}: college schedule (${P.sch[P.active].secs.length} sections)`); used = true; break; }
    }
    if (used && !wb.SheetNames.some(n => /rooms allowed/i.test(n))) continue;
    const plans = used ? [] : parsePlans(wb);
    if (plans.length && plans.some(p => Object.keys(p.levels).length >= 2)) {
      for (const p of plans) { P.setup.plans = P.setup.plans.filter(q => q.name !== p.name); P.setup.plans.push(p); }
      found.push(`${f.name}: ${plans.length} academic plan(s) – ${plans.map(p => p.prefix).join(', ')}`); used = true;
    }
    const rr = parseRoomRules(wb);
    if (Object.keys(rr).length) { for (const [c, a] of Object.entries(rr)) P.setup.roomRules[c] = a; found.push(`${f.name}: room rules for ${Object.keys(rr).length} courses`); used = true; }
    if (!used) {
      const ov = parseOverrides(wb);
      if (ov.length) { const k = o => o.host + '|' + o.guest; const have = new Set(P.setup.overrides.map(k)); ov.forEach(o => { if (!have.has(k(o))) P.setup.overrides.push(o); }); found.push(`${f.name}: ${ov.length} override pairs`); used = true; }
    }
    if (!used) found.push(`${f.name}: nothing recognised`);
  }
  learnRooms(); fillDefaultDays(); rebuildMaps(); save(); renderAll();
  flash('Read: ' + found.join(' · '));
}
function addSchedule(s) {
  let id = s.name.replace(/\.[^.]+$/, ''), n = 2; while (P.sch[id]) id = s.name.replace(/\.[^.]+$/, '') + ' (' + n++ + ')';
  s.id = id; s.secs.forEach((x, i) => { x.id = i; x.o = { d: [...x.d], s: x.s, e: x.e, r: x.r, i: x.i }; });
  P.sch[id] = s; P.active = id; undoStack = [];
}
function learnRooms() {
  for (const s of Object.values(P.sch)) for (const x of s.secs) if (x.r) {
    const R = P.setup.rooms[x.r] = P.setup.rooms[x.r] || { type: '', cap: null };
    if (x.rc && (!R.cap || x.rc > R.cap)) R.cap = x.rc;
  }
}
function fillDefaultDays() {
  rebuildMaps();
  for (const p of P.setup.plans) for (const lv of Object.keys(p.levels)) { const k = p.prefix + lv; if (!P.setup.levelDays[k]) P.setup.levelDays[k] = [...P.setup.days]; }
}

/* ---------------- checks ---------------- */
let ISS = [], BAD = new Map();
function linkedLectures(x, xs) { return xs.filter(L => L.t === 'LEC' && L.codes.some(c => x.codes.includes(c)) && (x.ident ? String(L.link) === String(x.ident) : true) && (x.link ? String(L.ident) === String(x.link) : true)); }
const ov = (a, b) => a.s != null && b.s != null && a.s < b.e && b.s < a.e && a.d.some(d => b.d.includes(d));
const paired = (a, b) => a.crn && a.crn === b.crn || a.codes.some(c => b.codes.some(k => k === c ? false : PAIR.has(c + '|' + k)));
let KNOWN = new Set(), TIDX = null;
function teacherIndex() {
  TIDX = { names: new Map(), ids: [] };
  for (const e of Object.values(P.setup.restr)) if (e.type === 'teacher') {
    for (const n of [e.name, ...e.aliases]) TIDX.names.set(String(n).trim().toLowerCase(), e);
    if (/^[A-Z]{1,4}\d{3,}$/i.test(e.name)) TIDX.ids.push(e);
  }
}
function entitiesOf(x, room) {
  const R = P.setup.restr, out = [];
  if (R['college:College']) out.push(R['college:College']);
  if (x.i && !tbd(x.i)) { const e = TIDX.names.get(x.i.trim().toLowerCase()) || TIDX.ids.find(e => x.i.toUpperCase().includes(e.name.toUpperCase())); if (e) out.push(e); }
  const r = room === undefined ? x.r : room; if (r && R['room:' + r]) out.push(R['room:' + r]);
  for (const c of x.cls) if (R['class:' + c]) out.push(R['class:' + c]);
  for (const L of levelsOf(x)) if (R['level:' + L]) out.push(R['level:' + L]);
  for (const c of x.codes) if (R['course:' + c]) out.push(R['course:' + c]);
  return out;
}
function blocked(x, d, s, e, room) {
  const res = [];
  for (const en of entitiesOf(x, room)) for (const day of d) { const str = en.days[day]; if (!str) continue;
    let worst = '.'; for (let h = Math.floor(s / 60); h < Math.ceil(e / 60); h++) { if (str[h] === 'x') { worst = 'x'; break; } if (str[h] === '?') worst = '?'; }
    if (worst !== '.') res.push({ en, day, ch: worst }); }
  return res;
}
const TNAME = { teacher: 'Teacher', room: 'Room', class: 'Class', level: 'Level', course: 'Course', college: 'College' };
function roomReqFor(x) { return P.setup.roomReq.filter(q => x.codes.includes(q.code) && (q.comp === 'ALL' || q.comp === x.t)); }
function runChecks() {
  rebuildMaps(); teacherIndex(); KNOWN = new Set([...Object.values(P.setup.roomRules).flat(), ...P.setup.roomReq.flatMap(q => q.rooms)]); ISS = []; BAD = new Map(); const S = sch(); if (!S) return;
  const st = P.setup, xs = S.secs, add = (sev, kind, msg, ids) => { ISS.push({ sev, kind, msg, ids }); ids.forEach(i => BAD.set(i, Math.max(BAD.get(i) || 0, sev))); };
  const lab = x => `${x.label} ${x.t} ${x.g}`;
  const when = x => `${x.d.join('/')} ${x.s != null ? hm(x.s) + '–' + hm(x.e) : 'no time'}`;
  const clash = (key, kind, skip) => {
    const by = {};
    for (const x of xs) for (const k of key(x)) if (k && !skip(k)) for (const d of x.d) (by[k + '|' + d] = by[k + '|' + d] || []).push(x);
    const seen = new Set();
    for (const [k, g] of Object.entries(by)) {
      g.sort((a, b) => a.s - b.s);
      for (let i = 0; i < g.length; i++) for (let j = i + 1; j < g.length && g[j].s < g[i].e; j++) {
        const a = g[i], b = g[j]; if (a === b || paired(a, b) || (kind === 'Class clash' && a.codes.join() === b.codes.join() && a.t === b.t && a.g === b.g)) continue;
        const pk = kind + Math.min(a.id, b.id) + '-' + Math.max(a.id, b.id); if (seen.has(pk)) continue; seen.add(pk);
        add(3, kind, `${k.split('|')[0]}: ${lab(a)} and ${lab(b)} on ${k.split('|')[1]} ${hm(Math.max(a.s, b.s))}`, [a.id, b.id]);
      }
    }
  };
  clash(x => [x.r], 'Room clash', k => !k);
  clash(x => [x.i], 'Teacher clash', tbd);
  clash(x => x.cls, 'Class clash', k => !k);
  for (const x of xs) {
    if (x.s == null || !x.d.length) { add(3, 'No time', `${lab(x)} has no day or time`, [x.id]); continue; }
    if (!x.r) add(2, 'No room', `${lab(x)} – ${when(x)}`, [x.id]);
    if (x.s < st.start || x.e > st.end || x.d.some(d => !st.days.includes(d))) add(3, 'Outside college hours', `${lab(x)} – ${when(x)}`, [x.id]);
    const el = isElective(x), inSlot = st.slot.on && x.s < st.slot.e && st.slot.s < x.e;
    if (st.slot.on && inSlot && !el && (!st.slot.lecOnly || x.t === 'LEC')) add(2, st.slot.lecOnly ? 'Non-elective lecture in the elective slot' : 'Non-elective in the elective slot', `${lab(x)} – ${when(x)}`, [x.id]);
    if (st.slot.on && el && !inSlot) add(1, 'Elective outside its slot', `${lab(x)} – ${when(x)}`, [x.id]);
    const lv = levelsOf(x);
    for (const b of blocked(x, x.d, x.s, x.e)) add(b.ch === 'x' ? 3 : 1, b.ch === 'x' ? `${TNAME[b.en.type]} not available` : `${TNAME[b.en.type]} – time marked “only if needed”`, `${b.en.name}: ${lab(x)} on ${b.day} ${hm(x.s)}–${hm(x.e)}`, [x.id]);
    for (const c of x.codes) { const dm = P.setup.demand[c]; if (!dm) continue;
      if (!dm.until7 && x.e > (st.slot.on ? st.slot.s : 1020) && x.t === 'LEC' && !isElective(x)) add(1, 'Runs after 17:00 though “allow until 7 PM” is No', `${lab(x)} – ${when(x)}`, [x.id]);
      const want = (x.t === 'LEC' ? dm.lecH : dm.labH) * 60; if (want && x.e - x.s < want - 15) add(1, 'Session shorter than the course hours', `${lab(x)}: ${x.e - x.s} min, course needs ${want / 60} h`, [x.id]);
      break; }
    for (const q of roomReqFor(x)) {
      const okRoom = q.rooms.length ? q.rooms.includes(x.r) : q.type ? (q.type === x.r || roomType(x.r).toLowerCase() === q.type.toLowerCase()) : true;
      if (x.r && !okRoom) add(q.strength === 'required' ? 2 : 1, q.strength === 'required' ? 'Required room not used' : 'Preferred room not used', `${lab(x)} in ${x.r} (wanted: ${q.rooms.join(', ') || q.type})`, [x.id]);
    }
    for (const L of lv) { const ok = st.levelDays[L]; if (ok && ok.length && x.d.some(d => !ok.includes(d))) add(2, 'Wrong days for the level', `${L}: ${lab(x)} on ${x.d.join('/')} (level days: ${ok.join('/')})`, [x.id]); }
    if (x.r) {
      const rules = roomReqFor(x).length ? [] : x.codes.map(c => st.roomRules[c]).filter(Boolean);
      if (rules.length && !rules.some(a => a.includes(x.r))) add(2, KNOWN.has(x.r) ? 'Room not allowed for the course' : 'Room outside the course\'s allowed list (room not in your rules)', `${lab(x)} in ${x.r} (allowed: ${rules[0].slice(0, 6).join(', ')}${rules[0].length > 6 ? '…' : ''})`, [x.id]);
      const ty = roomType(x.r);
      if (x.t === 'PRA' && ty && ty !== 'Lab') add(2, 'Lab not in a lab', `${lab(x)} in ${x.r} (${ty})`, [x.id]);
      if (x.t === 'LEC' && ty === 'Lab') add(1, 'Lecture in a lab', `${lab(x)} in ${x.r}`, [x.id]);
      const rc = P.setup.rooms[x.r]?.cap || x.rc;
      if (rc && x.cap > rc) add(1, 'More seats than the room holds', `${lab(x)}: ${x.cap} seats, ${x.r} holds ${rc}`, [x.id]);
    }
  }
  // lecture–lab linking (Linker / Identifier)
  for (const x of xs) if (x.t === 'PRA' && (x.link || x.ident)) {
    const lecs = linkedLectures(x, xs);
    if (!lecs.length) add(1, 'Lab not linked to any lecture', `${lab(x)} (Linker ${x.link || '—'}, Identifier ${x.ident || '—'})`, [x.id]);
    for (const L of lecs) if (ov(x, L)) add(3, 'Lab clashes with its own lecture', `${lab(x)} and ${lab(L)} on ${x.d.filter(d => L.d.includes(d)).join('/')}`, [x.id, L.id]);
  }
  const have = new Set(xs.flatMap(x => x.codes));
  // seats against expected students (course demand file)
  for (const [c, dm] of Object.entries(st.demand)) {
    const mine = xs.filter(x => x.codes.includes(c)); if (!dm.count) continue;
    if (!mine.length && (OVG[c] || []).some(h => have.has(h))) continue;
    if (!mine.length) { ISS.push({ sev: 3, kind: 'Course in the demand file but not in the schedule', msg: `${c}: ${dm.count} students`, ids: [] }); continue; }
    const seats = t => mine.filter(x => x.t === t).reduce((a, x) => a + (x.cap || 0), 0);
    if (dm.lec && mine.some(x => x.cap) && seats('LEC') < dm.count) ISS.push({ sev: 2, kind: 'Not enough lecture seats', msg: `${c}: ${seats('LEC')} seats for ${dm.count} students`, ids: mine.filter(x => x.t === 'LEC').map(x => x.id) });
    if (dm.lab && mine.some(x => x.cap) && seats('PRA') < dm.count) ISS.push({ sev: 2, kind: 'Not enough lab seats', msg: `${c}: ${seats('PRA')} seats for ${dm.count} students`, ids: mine.filter(x => x.t === 'PRA').map(x => x.id) });
  }
  // plan courses missing from active levels
  const active = new Set(xs.flatMap(levelsOf));
  for (const p of st.plans) for (const [lv, codes] of Object.entries(p.levels)) {
    if (!active.has(p.prefix + lv)) continue;
    const miss = codes.filter(c => !have.has(c) && !ELRE.test(c) && !(OVG[c] || []).some(h => have.has(h)));
    if (miss.length) ISS.push({ sev: 3, kind: 'Plan course not in the schedule', msg: `${p.prefix}${lv}: ${miss.join(', ')}`, ids: [] });
  }
}

/* ---------------- timetable grid ---------------- */
let mode = 'L', CW = 26, q = '', onlyBad = false, selId = null;
function rowKeys(x) {
  if (mode === 'L') return levelsOf(x);
  if (mode === 'c') return x.cls.length ? x.cls : levelsOf(x).map(l => l + ' (no class)');
  if (mode === 'r') return [x.r || '(no room)'];
  if (mode === 'i') return [x.i || '(no teacher)'];
  return [x.label];
}
function sortKeys(ks) {
  const order = P.setup.plans.map(p => p.prefix);
  const pk = s => { const m = s.match(/^([A-Z]+)(\d+)/); if (!m) return null; const i = order.indexOf(m[1]); return [i < 0 ? 99 : i, +m[2], s]; };
  return ks.sort((a, b) => { const A = pk(a), B = pk(b); if (A && B) return A[0] - B[0] || A[1] - B[1] || a.localeCompare(b); if (A) return -1; if (B) return 1; return a.localeCompare(b, undefined, { numeric: true }); });
}
function color(code, lab) { let h = 0; for (const c of code) h = (h * 37 + c.charCodeAt(0) * 7) % 360; return lab ? `hsl(${h},85%,88%)` : `hsl(${h},90%,70%)`; }
let geo = null; const EMPTY = $('grid').innerHTML;
function drawGrid() {
  const S = sch(); const g = $('grid');
  if (!S) { g.innerHTML = EMPTY; $('stats').textContent = ''; return; }
  const st = P.setup, days = st.days, T0 = Math.floor(Math.min(st.start, ...S.secs.filter(x => x.s != null).map(x => x.s)) / 60) * 60;
  const T1 = Math.ceil(Math.max(st.end, ...S.secs.filter(x => x.e != null).map(x => x.e)) / 60) * 60;
  const HRS = (T1 - T0) / 60, DW = HRS * CW, PX = CW / 60, RLW = mode === 'i' ? 200 : mode === 'r' ? 120 : 110;
  const KH = CW >= 26 ? Math.round(CW * .62) + 12 : Math.round(CW * .62) + 4;
  geo = { T0, T1, DW, PX, days };
  const ql = q.toLowerCase();
  const vis = S.secs.filter(x => (!onlyBad || BAD.has(x.id)) && (!ql || [x.label, x.r, x.i, x.crn, x.title, x.g].join(' ').toLowerCase().includes(ql)));
  const groups = {}; for (const x of vis) for (const k of rowKeys(x)) (groups[k] = groups[k] || []).push(x);
  const keys = sortKeys(Object.keys(groups));
  let h = `<div class="W" style="width:${RLW + DW * days.length}px"><div class="hd"><div class="corner" style="width:${RLW}px"></div>`;
  for (const d of days) { h += `<div class="dh" style="width:${DW}px"><div class="dn">${d}</div><div class="hs">`; for (let t = T0; t < T1; t += 60) h += `<span style="width:${CW}px">${t / 60}</span>`; h += '</div></div>'; }
  h += '</div>';
  for (const k of keys) {
    const cards = [];
    for (const x of groups[k]) if (x.s != null) for (const d of x.d) { const di = days.indexOf(d); if (di < 0) continue; cards.push({ x, d, a: di * DW + (x.s - T0) * PX, b: di * DW + (x.e - T0) * PX }); }
    cards.sort((p, q2) => p.a - q2.a); const lanes = [];
    for (const c of cards) { let i = lanes.findIndex(e => e <= c.a + .5); if (i < 0) { i = lanes.length; lanes.push(0); } lanes[i] = c.b; c.l = i; }
    const H = Math.max(1, lanes.length) * KH + 2, okd = mode === 'L' ? st.levelDays[k] : null;
    h += `<div class="row"><div class="rl" style="width:${RLW}px;height:${H}px" title="${esc(k)}">${esc(k)}</div><div class="rc" data-k="${esc(k)}" style="width:${DW * days.length}px;height:${H}px">`;
    days.forEach((d, i) => {
      if (okd && okd.length && !okd.includes(d)) h += `<div class="off" style="left:${i * DW}px;width:${DW}px"></div>`;
      if (st.slot.on) h += `<div class="sl" style="left:${i * DW + (st.slot.s - T0) * PX}px;width:${(st.slot.e - st.slot.s) * PX}px"></div>`;
      if (i) h += `<div class="dv" style="left:${i * DW}px"></div>`;
      for (let t = 1; t < HRS; t++) h += `<div class="hv" style="left:${i * DW + t * CW}px"></div>`;
    });
    for (const c of cards) {
      const x = c.x, lec = x.t === 'LEC', moved = x.s !== x.o.s || x.e !== x.o.e || x.r !== x.o.r || x.d.join() !== x.o.d.join() || x.i !== x.o.i;
      const txt = CW >= 26 ? (lec ? `<b>${esc(x.label)}</b> ${esc(x.g)}<br>${esc(x.i || x.r)}` : `${esc(x.label)} ${esc(x.g)}<br>${esc(x.r || 'no room')}`) : `<b>${esc(x.label)}</b>`;
      h += `<div class="k ${lec ? 'lec' : ''} ${BAD.get(x.id) >= 3 ? 'bad' : BAD.get(x.id) === 2 ? 'warn' : ''} ${moved ? 'moved' : ''} ${x.r ? '' : 'noroom'} ${selId === x.id ? 'sel' : ''}" tabindex="0" data-id="${x.id}" data-d="${c.d}" style="left:${c.a + 1}px;top:${1 + c.l * KH}px;width:${Math.max(6, c.b - c.a - 2)}px;height:${KH - 2}px;background:${color(x.codes[0] || x.label, !lec)}">${txt}</div>`;
    }
    h += '</div></div>';
  }
  g.innerHTML = h + '</div>';
  $('stats').textContent = `${keys.length} rows · ${vis.length} of ${S.secs.length} sections · ${[...BAD.values()].filter(v => v >= 3).length} serious · ${[...BAD.values()].filter(v => v === 2).length} with warnings`;
}
function drawWhich() {
  const ids = Object.keys(P.sch);
  $('which').innerHTML = ids.map(id => `<button data-id="${esc(id)}" class="${id === P.active ? 'on' : ''}" title="${esc(P.sch[id].name)}">${esc(id.length > 28 ? id.slice(0, 26) + '…' : id)}</button>`).join('');
}

/* ---------------- side panel + solver ---------------- */
function openSide(id) {
  selId = id; const S = sch(), x = S.secs[id]; if (!x) return;
  const iss = ISS.filter(i => i.ids.includes(id)), lv = levelsOf(x), st = P.setup;
  const rooms = Object.keys(P.setup.rooms).sort();
  $('side').hidden = false;
  $('side-body').innerHTML = `<h3>${esc(x.label)} ${esc(x.t)} ${esc(x.g)}</h3>
   <div class="meta">${x.crn ? 'CRN ' + esc(x.crn) + ' · ' : ''}${esc(x.title)}<br>Level: ${lv.map(esc).join(', ')}${x.cls.length ? ' · Classes: ' + x.cls.map(esc).join(', ') : ''}<br>Seats ${x.cap || '—'}${x.reg ? ' · registered ' + x.reg : ''}</div>
   <div class="fields">
    <span>Days</span><div class="days">${st.days.map(d => `<label><input type="checkbox" data-day="${d}" ${x.d.includes(d) ? 'checked' : ''}>${d}</label>`).join('')}</div>
    <label for="f-s">Start</label><input id="f-s" type="time" step="300" value="${x.s != null ? hm(x.s) : ''}">
    <label for="f-e">End</label><input id="f-e" type="time" step="300" value="${x.e != null ? hm(x.e) : ''}">
    <label for="f-r">Room</label><input id="f-r" list="room-list" value="${esc(x.r)}"><datalist id="room-list">${rooms.map(r => `<option value="${esc(r)}">`).join('')}</datalist>
    <label for="f-i">Teacher</label><input id="f-i" value="${esc(x.i)}">
    <label for="f-l">Linker</label><input id="f-l" value="${esc(x.link || '')}" placeholder="e.g. L1 or P1">
    <label for="f-d">Identifier</label><input id="f-d" value="${esc(x.ident || '')}" placeholder="e.g. P1 or L1">
   </div>
   ${x.t === 'PRA' && (x.link || x.ident) ? `<p class="meta">Linked lectures: ${linkedLectures(x, S.secs).map(l => esc(l.label + ' ' + l.g + ' (' + l.d.join('/') + ' ' + hm(l.s) + ')')).join(', ') || 'none found'}</p>` : ''}
   <button class="small-btn go" id="f-save">Save changes</button> <button class="small-btn" id="f-reset">Back to the uploaded version</button>
   <h4>Problems</h4>${iss.length ? `<ul class="iss">${iss.map(i => `<li>${esc(i.kind)}: ${esc(i.msg)}</li>`).join('')}</ul>` : '<p>None.</p>'}
   <h4>Where else it fits</h4><p class="meta">Free slots on the level's days, in rooms allowed for the course, with no room, teacher or class clash.</p>
   <button class="small-btn" id="f-sugg">Suggest places</button><div class="sugg" id="sugg"></div>`;
  $('f-save').onclick = () => {
    const d = [...$('side-body').querySelectorAll('[data-day]')].filter(c => c.checked).map(c => c.dataset.day);
    change(x, { d, s: toMin($('f-s').value), e: toMin($('f-e').value), r: $('f-r').value.trim(), i: $('f-i').value.trim(), link: $('f-l').value.trim(), ident: $('f-d').value.trim() }, 'Edited');
  };
  $('f-reset').onclick = () => change(x, { ...x.o, d: [...x.o.d] }, 'Reset');
  $('f-sugg').onclick = () => {
    const list = suggest(x, 15);
    $('sugg').innerHTML = list.length ? list.map((c, i) => `<button data-i="${i}"><span>${c.d.join('/')} ${hm(c.s)}–${hm(c.e)} · <b>${esc(c.r || 'no room')}</b></span><small>${esc(c.why)}</small></button>`).join('') : '<p>No clash-free place found. Try a different room rule or day setting.</p>';
    $('sugg').querySelectorAll('button').forEach(b => b.onclick = () => { const c = list[+b.dataset.i]; change(x, { d: c.d, s: c.s, e: c.e, r: c.r }, 'Moved by suggestion'); });
  };
  drawGrid();
}
function candidateRooms(x) {
  const req = roomReqFor(x).filter(q => q.strength === 'required' && q.rooms.length);
  if (req.length) return [...new Set(req.flatMap(q => q.rooms))];
  const rules = x.codes.map(c => P.setup.roomRules[c]).filter(Boolean);
  if (rules.length) return [...new Set(rules.flat())];
  const want = x.t === 'PRA' ? 'Lab' : null;
  return Object.entries(P.setup.rooms).filter(([r, v]) => {
    const ty = roomType(r); if (want ? ty !== 'Lab' : ty === 'Lab') return false;
    return !v.cap || !x.cap || v.cap >= x.cap;
  }).map(([r]) => r);
}
function fits(x, c, S) {
  if (blocked(x, c.d, c.s, c.e, c.r).some(b => b.ch === 'x')) return false;
  const y = { ...x, d: c.d, s: c.s, e: c.e, r: c.r };
  for (const z of S.secs) {
    if (z.id === x.id || !ov(y, z) || paired(y, z)) continue;
    if (y.r && z.r === y.r) return false;
    if (!tbd(y.i) && z.i === y.i) return false;
    if (y.cls.length && z.cls.some(k => y.cls.includes(k))) return false;
  }
  return true;
}
function suggest(x, n) {
  const S = sch(), st = P.setup, dur = (x.e ?? x.s + 110) - (x.s ?? 0) || 110;
  const lv = levelsOf(x); let days = st.days;
  for (const L of lv) if (st.levelDays[L]?.length) days = days.filter(d => st.levelDays[L].includes(d));
  if (!days.length) days = st.days;
  const el = isElective(x), rooms = candidateRooms(x); if (x.r && !rooms.includes(x.r)) rooms.unshift(x.r);
  const out = [];
  const multi = x.d.length > 1 ? [x.d] : days.map(d => [d]);
  for (const dd of multi) for (let s = st.start; s + dur <= st.end; s += st.step) {
    const inSlot = st.slot.on && s < st.slot.e && st.slot.s < s + dur;
    if (st.slot.on && (el ? !inSlot : inSlot && (!st.slot.lecOnly || x.t === 'LEC'))) continue;
    for (const r of rooms) {
      const c = { d: dd, s, e: s + dur, r };
      if (!fits(x, c, S)) continue;
      let score = 0, why = [];
      if (dd.join() === x.d.join()) why.push('same day'); else score += 2;
      if (r === x.r) why.push('same room'); else score += 1;
      if (s === x.s) why.push('same time'); else score += Math.abs(s - (x.s ?? s)) / 120;
      const rc = st.rooms[r]?.cap; if (rc && x.cap) { score += Math.max(0, rc - x.cap) / 200; why.push(`room holds ${rc}`); }
      if (blocked(x, c.d, c.s, c.e, c.r).length) { score += 3; why.push('uses an “only if needed” time'); }
      if (x.t === 'PRA') { const L = linkedLectures(x, S.secs); if (L.some(l => ov({ ...x, ...c }, l))) continue; }
      out.push({ ...c, score, why: why.join(', ') || 'free' });
    }
  }
  return out.sort((a, b) => a.score - b.score).slice(0, n);
}
function placeUnplaced() {
  const S = sch(); let n = 0, fail = 0; const before = S.secs.map(x => ({ id: x.id, d: [...x.d], s: x.s, e: x.e, r: x.r, i: x.i }));
  for (const x of S.secs) {
    if (x.s != null && x.d.length && x.r) continue;
    const c = suggest(x, 1)[0]; if (!c) { fail++; continue; }
    Object.assign(x, { d: c.d, s: c.s, e: c.e, r: c.r }); n++;
  }
  if (n) undoStack.push(before);
  save(); renderAll(); flash(`Placed ${n} section(s)${fail ? `; ${fail} still have no clash-free place` : ''}. Undo brings them back.`);
}

/* ---------------- changes + undo ---------------- */
function snapshot() { return sch().secs.map(x => ({ id: x.id, d: [...x.d], s: x.s, e: x.e, r: x.r, i: x.i, link: x.link, ident: x.ident })); }
function change(x, v, what) {
  if (v.s != null && v.e != null && v.e <= v.s) { flash('End time must be after start time.', true); return; }
  undoStack.push(snapshot()); if (undoStack.length > 100) undoStack.shift();
  Object.assign(x, v); save(); renderAll(); if (selId === x.id) openSide(x.id);
  const n = ISS.filter(i => i.ids.includes(x.id)).length;
  flash(`${what}: ${x.label} ${x.t} ${x.g} → ${x.d.join('/')} ${x.s != null ? hm(x.s) : ''} ${x.r || ''}. ${n ? n + ' problem(s) on this section – see the panel.' : 'No problems on this section.'}`);
}
function undo() {
  const s = undoStack.pop(); if (!s) { flash('Nothing to undo.'); return; }
  const S = sch(); for (const v of s) Object.assign(S.secs[v.id], v); save(); renderAll(); if (selId != null) openSide(selId); flash('Undone.');
}

/* ---------------- drag ---------------- */
let drag = null; const tip = $('tip');
$('grid').addEventListener('pointerdown', e => {
  const b = e.target.closest('.k'); if (!b) return; e.preventDefault();
  drag = { b, id: +b.dataset.id, from: b.dataset.d, row: b.parentElement.dataset.k, ox: e.clientX, oy: e.clientY, l: b.offsetLeft, t: b.offsetTop, gx: e.clientX - b.getBoundingClientRect().left, moved: false };
  b.setPointerCapture(e.pointerId);
});
document.addEventListener('pointermove', e => {
  if (drag) { if (Math.abs(e.clientX - drag.ox) + Math.abs(e.clientY - drag.oy) > 4) drag.moved = true; if (drag.moved) { drag.b.style.zIndex = 9; drag.b.style.left = (drag.l + e.clientX - drag.ox) + 'px'; drag.b.style.top = (drag.t + e.clientY - drag.oy) + 'px'; } tip.style.display = 'none'; return; }
  const b = e.target.closest?.('.k'); if (!b || !sch()) { tip.style.display = 'none'; return; }
  const x = sch().secs[+b.dataset.id];
  tip.innerHTML = `<b>${esc(x.label)} ${x.t} ${esc(x.g)}</b>${x.crn ? ' · CRN ' + esc(x.crn) : ''}<br>${x.d.join(', ')} ${hm(x.s)}–${hm(x.e)}<br>Room: ${esc(x.r || 'none')}<br>Teacher: ${esc(x.i || 'none')}<br>Seats: ${x.cap || '—'}${BAD.has(x.id) ? '<br>⚠ has problems – click for details' : ''}`;
  tip.style.display = 'block'; tip.style.left = Math.min(e.clientX + 14, innerWidth - 350) + 'px'; tip.style.top = (e.clientY + 14) + 'px';
});
document.addEventListener('pointerup', e => {
  if (!drag) return; const d0 = drag; drag = null; const S = sch(), x = S.secs[d0.id];
  if (!d0.moved) { openSide(x.id); return; }
  d0.b.style.display = 'none'; const el = document.elementFromPoint(e.clientX, e.clientY); d0.b.style.display = '';
  const rc = el && el.closest('.rc'); if (!rc) { drawGrid(); return; }
  const r = rc.getBoundingClientRect(), dur = x.e - x.s, px = e.clientX - d0.gx - r.left;
  const di = Math.max(0, Math.min(geo.days.length - 1, Math.floor((px + dur * geo.PX / 2) / geo.DW)));
  let s = Math.round(((px - di * geo.DW) / geo.PX + geo.T0) / 5) * 5; s = Math.max(geo.T0, Math.min(geo.T1 - dur, s));
  const to = geo.days[di], days = [...new Set(x.d.map(d => d === d0.from ? to : d))];
  let room = x.r; if (mode === 'r' && rc.dataset.k !== d0.row) room = rc.dataset.k === '(no room)' ? '' : rc.dataset.k;
  let inst = x.i; if (mode === 'i' && rc.dataset.k !== d0.row) inst = rc.dataset.k === '(no teacher)' ? '' : rc.dataset.k;
  if (s === x.s && days.join() === x.d.join() && room === x.r && inst === x.i) { drawGrid(); return; }
  change(x, { d: days, s, e: s + dur, r: room, i: inst }, 'Moved');
});

/* ---------------- checks tab ---------------- */
function drawChecks() {
  const S = sch(); const el = $('checks');
  $('issue-count').textContent = ISS.filter(i => i.sev >= 2).length;
  if (!S) { el.innerHTML = '<p>Upload a schedule first.</p>'; $('check-sum').textContent = ''; return; }
  const min = +$('sev').value || 0, by = {};
  for (const i of ISS) if (i.sev >= min) (by[i.kind] = by[i.kind] || []).push(i);
  const kinds = Object.keys(by).sort((a, b) => by[b][0].sev - by[a][0].sev || by[b].length - by[a].length);
  $('check-sum').textContent = `${S.id}: ${ISS.filter(i => i.sev === 3).length} serious, ${ISS.filter(i => i.sev === 2).length} warnings, ${ISS.filter(i => i.sev === 1).length} notes`;
  el.innerHTML = kinds.length ? kinds.map(k => `<details class="cgroup sev${by[k][0].sev}" ${by[k][0].sev === 3 ? 'open' : ''}><summary>${esc(k)}<span class="n">${by[k].length}</span></summary><ol>${by[k].slice(0, 400).map(i => `<li>${esc(i.msg)} ${i.ids.length ? `<button data-go="${i.ids[0]}">show</button>` : ''}</li>`).join('')}${by[k].length > 400 ? `<li>…and ${by[k].length - 400} more</li>` : ''}</ol></details>`).join('')
    : '<div class="okbox">No problems found with the current rules.</div>';
  el.querySelectorAll('[data-go]').forEach(b => b.onclick = () => { tab('grid'); openSide(+b.dataset.go); document.querySelector(`.k[data-id="${b.dataset.go}"]`)?.scrollIntoView({ block: 'center', inline: 'center' }); });
}

/* ---------------- setup tab ---------------- */
function drawSetup() {
  const st = P.setup, el = $('setup');
  const levels = sortKeys(Object.keys(st.levelDays));
  el.innerHTML = `
  <div class="card"><h2>Your college's data</h2><p class="h">Download the template, fill the sheets you need (or export them from your system into the same columns), and upload it. Or copy one sheet from Excel – with its header row – and paste it below.</p>
   <p><button class="small-btn go" id="t-blank">Download blank template</button> <button class="small-btn" id="t-filled">Download my data in the template</button></p>
   <label class="h" for="t-paste">Paste from Excel</label><textarea id="t-paste" placeholder="Select the cells in Excel including the header row, copy (Ctrl+C) and paste here (Ctrl+V)"></textarea>
   <p><button class="small-btn go" id="t-import">Add pasted data</button></p></div>
  <div class="card"><h2>College</h2><p class="h">Basic rules. Change anything – the checks update straight away.</p>
   <div class="row2">
    <label>College name<input type="text" id="s-col" value="${esc(st.college)}" placeholder="e.g. Faculty of Pharmacy"></label>
    <label>Day starts<input type="time" id="s-start" value="${hm(st.start)}"></label>
    <label>Day ends<input type="time" id="s-end" value="${hm(st.end)}"></label>
    <label>Suggestion step (minutes)<input type="number" id="s-step" min="5" step="5" value="${st.step}"></label>
   </div>
   <p class="h" style="margin-top:10px">Teaching days</p>
   <div class="days">${ALLDAYS.map(d => `<label class="chk"><input type="checkbox" data-sday="${d}" ${st.days.includes(d) ? 'checked' : ''}> ${d}</label>`).join(' ')}</div>
   <div class="row2" style="margin-top:10px">
    <label class="chk"><input type="checkbox" id="s-slot" ${st.slot.on ? 'checked' : ''}> Keep an elective slot</label>
    <label>Slot from<input type="time" id="s-ss" value="${hm(st.slot.s)}"></label>
    <label>Slot to<input type="time" id="s-se" value="${hm(st.slot.e)}"></label>
    <label class="chk"><input type="checkbox" id="s-lec" ${st.slot.lecOnly ? 'checked' : ''}> Only lectures must stay out (labs may use it)</label>
    <label>Elective codes look like (pattern)<input type="text" id="s-re" value="${esc(st.electiveRe)}"></label>
   </div>
   <div class="row2" style="margin-top:10px">
    <label>Word in a room name that means lab<input type="text" id="s-wl" value="${esc(st.words.lab)}"></label>
    <label>…theatre<input type="text" id="s-wt" value="${esc(st.words.theatre)}"></label>
    <label>…classroom<input type="text" id="s-wr" value="${esc(st.words.room)}"></label>
   </div>
   <p style="margin-top:12px"><button class="small-btn go" id="s-apply">Apply</button></p></div>

  <div class="card"><h2>Plans and level codes</h2><p class="h">Upload an academic-plan workbook (one sheet per plan) or add a plan by typing. The prefix + level number is the level code used everywhere (e.g. PD3).</p>
   ${st.plans.length ? `<div class="scroll"><table><tr><th>Plan</th><th>Prefix</th><th>Levels and courses</th><th></th></tr>${st.plans.map((p, i) => `<tr><td>${esc(p.name)}</td><td><input type="text" data-pref="${i}" value="${esc(p.prefix)}" style="width:70px"></td><td>${Object.entries(p.levels).map(([lv, c]) => `<div><b>${esc(p.prefix + lv)}</b> ${c.map(x => `<span class="tag">${esc(x)}</span>`).join('')}</div>`).join('')}</td><td><button class="small-btn" data-delplan="${i}">Remove</button></td></tr>`).join('')}</table></div>` : '<p>No plans yet.</p>'}
   <details><summary>Add a plan by typing</summary><div class="row2"><label>Plan name<input type="text" id="np-name"></label><label>Prefix<input type="text" id="np-pref" placeholder="PD"></label></div>
    <label>One line per level: <i>1: PO101, PA101, PT101</i><textarea id="np-lines"></textarea></label><button class="small-btn go" id="np-add">Add plan</button></details></div>

  <div class="card"><h2>Days for each level</h2><p class="h">Which days each level may use. Unticked days show as hatched in the grid and are flagged.</p>
   ${levels.length ? `<p><button class="small-btn go" id="ld-learn">Learn from the open schedule</button> <button class="small-btn" id="ld-alt">Fill alternating pattern (first plan: levels 2,3,6,7,10 on the first three days)</button> <button class="small-btn" id="ld-all">Allow all days</button></p>
   <div class="scroll"><table><tr><th>Level</th>${st.days.map(d => `<th>${d}</th>`).join('')}</tr>${levels.map(L => `<tr><td><b>${esc(L)}</b></td>${st.days.map(d => `<td><input type="checkbox" data-ld="${esc(L)}" data-d="${d}" ${st.levelDays[L].includes(d) ? 'checked' : ''}></td>`).join('')}</tr>`).join('')}</table></div>` : '<p>Add plans first.</p>'}</div>

  <div class="card"><h2>Override pairs</h2><p class="h">A guest course sits on a host course (old plans, clinical on Pharm D). Pairs are never reported as clashes and the guest takes the host's level.</p>
   <p><input type="text" id="ov-host" placeholder="Host, e.g. PT303" style="width:160px"> ← <input type="text" id="ov-guest" placeholder="Guest, e.g. PHCT212" style="width:160px"> <button class="small-btn go" id="ov-add">Add pair</button></p>
   ${st.overrides.length ? `<div class="scroll"><table><tr><th>Host</th><th>Guest</th><th>Note</th><th></th></tr>${st.overrides.map((o, i) => `<tr><td>${esc(o.host)}</td><td>${esc(o.guest)}</td><td>${esc(o.note)}</td><td><button class="small-btn" data-delov="${i}">Remove</button></td></tr>`).join('')}</table></div>` : ''}</div>

  <div class="card"><h2>Course demand</h2><p class="h">From the starting template (COURSE, STUDENT_COUNT, hours, instructor IDs, ALLOW_UNTIL_7PM). Used to check seats and session length.</p>
   ${Object.keys(st.demand).length ? `<div class="scroll"><table><tr><th>Course</th><th>Students</th><th>Lecture h × meetings</th><th>Lab h × meetings</th><th>Until 7 PM</th><th>Instructor IDs</th></tr>${Object.entries(st.demand).sort().map(([c, d]) => `<tr><td>${esc(c)}</td><td>${d.count}</td><td>${d.lec ? d.lecH + ' × ' + d.lecM : '—'}</td><td>${d.lab ? d.labH + ' × ' + d.labM : '—'}</td><td>${d.until7 ? 'Yes' : 'No'}</td><td><small>${esc([...d.lecIds, ...d.labIds].join(', '))}</small></td></tr>`).join('')}</table></div>` : '<p>Not uploaded yet.</p>'}</div>
  <div class="card"><h2>Room requirements</h2><p class="h">From the course room requirements template: a course component (LEC / PRA / ALL) that needs specific rooms or a room type. Required = warning when broken, preferred = note.</p>
   ${st.roomReq.length ? `<div class="scroll"><table><tr><th>Course</th><th>Part</th><th>Rooms / type</th><th>Strength</th><th></th></tr>${st.roomReq.map((q, i) => `<tr><td>${esc(q.code)}</td><td>${esc(q.comp)}</td><td>${q.rooms.map(r => `<span class="tag">${esc(r)}</span>`).join('') || esc(q.type)}</td><td>${q.strength}</td><td><button class="small-btn" data-delrq="${i}">Remove</button></td></tr>`).join('')}</table></div>` : '<p>Not uploaded yet.</p>'}</div>
  <div class="card"><h2>Rooms and room rules</h2><p class="h">Rooms come from the uploaded schedules. Set type and size where missing. A course with a room rule may only use the listed rooms.</p>
   <div class="scroll"><table><tr><th>Room</th><th>Type</th><th>Holds</th><th>Courses that may use only a few rooms here</th></tr>${Object.keys(st.rooms).sort().map(r => `<tr><td>${esc(r)}</td><td><select data-rt="${esc(r)}"><option value="">auto (${roomType(r) || '?'})</option>${['Lab', 'Theatre', 'Room'].map(t => `<option ${st.rooms[r].type === t ? 'selected' : ''}>${t}</option>`).join('')}</select></td><td><input type="number" data-rc="${esc(r)}" value="${st.rooms[r].cap || ''}" style="width:80px"></td><td>${Object.entries(st.roomRules).filter(([, a]) => a.includes(r) && a.length <= 4).map(([c]) => `<span class="tag">${esc(c)}</span>`).join('')}</td></tr>`).join('')}</table></div>
   <h3 style="font-size:15px">Room rules (${Object.keys(st.roomRules).length} courses)</h3>
   <p><input type="text" id="rr-code" placeholder="Course code" style="width:140px"> may use <input type="text" id="rr-rooms" placeholder="rooms, comma separated" style="width:340px"> <button class="small-btn go" id="rr-add">Save rule</button></p>
   <div class="scroll"><table>${Object.entries(st.roomRules).sort().map(([c, a]) => `<tr><td><b>${esc(c)}</b></td><td>${a.map(x => `<span class="tag">${esc(x)}</span>`).join('')}</td><td><button class="small-btn" data-delrr="${esc(c)}">Remove</button></td></tr>`).join('')}</table></div></div>`;
  const on = (id, f) => { const n = $(id); if (n) n.onclick = f; };
  on('t-blank', () => downloadTemplate(false));
  on('t-filled', () => downloadTemplate(true));
  on('t-import', () => pasteImport($('t-paste').value));
  on('s-apply', () => {
    st.college = $('s-col').value.trim(); st.start = toMin($('s-start').value); st.end = toMin($('s-end').value); st.step = Math.max(5, +$('s-step').value || 60);
    st.days = ALLDAYS.filter(d => el.querySelector(`[data-sday="${d}"]`).checked);
    st.slot = { on: $('s-slot').checked, s: toMin($('s-ss').value), e: toMin($('s-se').value), lecOnly: $('s-lec').checked }; st.electiveRe = $('s-re').value;
    st.words = { lab: $('s-wl').value.trim() || 'LB', theatre: $('s-wt').value.trim() || 'TH', room: $('s-wr').value.trim() || 'R' };
    save(); renderAll(); flash('Setup saved.');
  });
  el.querySelectorAll('[data-pref]').forEach(i => i.onchange = () => { const p = st.plans[+i.dataset.pref], old = p.prefix, nw = i.value.trim().toUpperCase(); p.prefix = nw; for (const lv of Object.keys(p.levels)) { st.levelDays[nw + lv] = st.levelDays[old + lv] || [...st.days]; delete st.levelDays[old + lv]; } save(); renderAll(); });
  el.querySelectorAll('[data-delplan]').forEach(b => b.onclick = () => { st.plans.splice(+b.dataset.delplan, 1); save(); renderAll(); });
  on('np-add', () => {
    const levels = {}; $('np-lines').value.split('\n').forEach(l => { const m = l.match(/^\s*(\d+)\s*[:\-]\s*(.+)$/); if (m) levels[+m[1]] = m[2].split(/[,;\s]+/).map(norm).filter(Boolean); });
    const pref = $('np-pref').value.trim().toUpperCase(); if (!pref || !Object.keys(levels).length) { flash('Give a prefix and at least one level line.', true); return; }
    st.plans.push({ name: $('np-name').value.trim() || pref, prefix: pref, levels }); fillDefaultDays(); save(); renderAll();
  });
  el.querySelectorAll('[data-ld]').forEach(c => c.onchange = () => { const L = c.dataset.ld, a = new Set(st.levelDays[L]); c.checked ? a.add(c.dataset.d) : a.delete(c.dataset.d); st.levelDays[L] = st.days.filter(d => a.has(d)); save(); runChecks(); drawChecks(); });
  on('ld-alt', () => {
    const A = st.days.slice(0, 3), B = st.days.slice(3, 6);
    st.plans.forEach((p, pi) => Object.keys(p.levels).forEach(lv => { const first = [2, 3].includes(+lv % 4); st.levelDays[p.prefix + lv] = [...((first ? pi === 0 : pi !== 0) ? A : B)]; }));
    save(); renderAll(); flash('Alternating pattern filled. Check it against your college before relying on it.');
  });
  on('ld-learn', () => {
    const S = sch(); if (!S) { flash('Open a schedule you trust first (e.g. your own timetable).', true); return; }
    const use = {}; for (const x of S.secs) for (const L of levelsOf(x)) for (const d of x.d) { use[L] = use[L] || {}; use[L][d] = (use[L][d] || 0) + 1; }
    let n = 0; for (const [L, u] of Object.entries(use)) { if (!st.levelDays[L]) continue; const tot = Object.values(u).reduce((a, b) => a + b, 0); st.levelDays[L] = st.days.filter(d => (u[d] || 0) / tot >= 0.15); n++; }
    save(); renderAll(); flash(`Level days learned from “${S.id}” for ${n} levels (a day counts when at least 15% of the level's sessions use it). Check the table.`);
  });
  on('ld-all', () => { for (const L of Object.keys(st.levelDays)) st.levelDays[L] = [...st.days]; save(); renderAll(); });
  on('ov-add', () => { const h = norm($('ov-host').value), g = norm($('ov-guest').value); if (h && g) { st.overrides.push({ host: h, guest: g, note: 'typed' }); save(); renderAll(); } });
  el.querySelectorAll('[data-delov]').forEach(b => b.onclick = () => { st.overrides.splice(+b.dataset.delov, 1); save(); renderAll(); });
  el.querySelectorAll('[data-rt]').forEach(s => s.onchange = () => { st.rooms[s.dataset.rt].type = s.value; save(); runChecks(); drawChecks(); });
  el.querySelectorAll('[data-rc]').forEach(s => s.onchange = () => { st.rooms[s.dataset.rc].cap = +s.value || null; save(); runChecks(); drawChecks(); });
  on('rr-add', () => { const c = norm($('rr-code').value), a = $('rr-rooms').value.split(',').map(s => s.trim()).filter(Boolean); if (c && a.length) { st.roomRules[c] = a; save(); renderAll(); } });
  el.querySelectorAll('[data-delrq]').forEach(b => b.onclick = () => { st.roomReq.splice(+b.dataset.delrq, 1); save(); renderAll(); });
  el.querySelectorAll('[data-delrr]').forEach(b => b.onclick = () => { delete st.roomRules[b.dataset.delrr]; save(); renderAll(); });
}

/* ---------------- restrictions tab (aSc-style availability) ---------------- */
let rType = '', rSel = null, rQ = '';
function namesFor(type) {
  const S = sch(); if (!S) return [];
  const v = { teacher: x => [x.i], room: x => [x.r], class: x => x.cls, level: levelsOf, course: x => x.codes, college: () => ['College'] }[type];
  return [...new Set(S.secs.flatMap(v).filter(n => n && !tbd(n)))].sort();
}
function affected(en) {
  const S = sch(); if (!S) return 0; let n = 0;
  for (const x of S.secs) if (x.s != null && entitiesOf(x).includes(en) && blocked(x, x.d, x.s, x.e).some(b => b.en === en && b.ch === 'x')) n++;
  return n;
}
function drawRestr() {
  teacherIndex(); rebuildMaps();
  const st = P.setup, el = $('restr'), all = Object.values(st.restr).filter(e => (!rType || e.type === rType) && (!rQ || (e.name + ' ' + e.aliases.join(' ') + ' ' + (e.note || '')).toLowerCase().includes(rQ.toLowerCase())))
    .sort((a, b) => a.type.localeCompare(b.type) || a.name.localeCompare(b.name, undefined, { numeric: true }));
  const sel = rSel && st.restr[rSel];
  const H0 = Math.floor(st.start / 60), H1 = Math.ceil(st.end / 60);
  const xcount = e => Object.values(e.days).join('').split('x').length - 1;
  el.innerHTML = `<div class="rlist card"><h2>Restrictions</h2><p class="h">Times when a teacher, room, class, level, course or the whole college is not available – like aSc. Upload the instructor availability template or an aSc restrictions workbook, or add them here.</p>
    <div class="row2"><label>Show<select id="r-type"><option value="">all</option>${Object.entries(TNAME).map(([k, v]) => `<option value="${k}" ${rType === k ? 'selected' : ''}>${v}s</option>`).join('')}</select></label><label>Search<input type="text" id="r-q" value="${esc(rQ)}"></label></div>
    <p style="margin-top:10px"><select id="r-nt">${Object.entries(TNAME).map(([k, v]) => `<option value="${k}">${v}</option>`).join('')}</select> <input type="text" id="r-nn" list="r-names" placeholder="name, ID or code" style="width:200px"><datalist id="r-names"></datalist> <button class="small-btn go" id="r-add">Add</button></p>
    <div class="scroll" style="max-height:520px"><table><tr><th>Type</th><th>Name</th><th>Blocked hours</th><th>Clashing now</th></tr>${all.slice(0, 600).map(e => { const k = e.type + ':' + e.name; return `<tr class="${k === rSel ? 'selrow' : ''}"><td>${TNAME[e.type]}</td><td><button class="linkish" data-rs="${esc(k)}">${esc(e.name)}</button>${e.aliases.length ? ' <small>' + esc(e.aliases.join(', ')) + '</small>' : ''}</td><td>${xcount(e)}</td><td>${affected(e) || ''}</td></tr>`; }).join('')}</table>${all.length > 600 ? `<p>…${all.length - 600} more – use search.</p>` : ''}</div></div>
   <div class="redit card">${sel ? `<h2>${TNAME[sel.type]}: ${esc(sel.name)}</h2><p class="h">${esc(sel.note || '')}</p>
    <div class="row2"><label>Other names for the same ${TNAME[sel.type].toLowerCase()} (comma separated – e.g. the name as written in the schedule)<input type="text" id="r-al" value="${esc(sel.aliases.join(', '))}"></label></div>
    <p class="h" style="margin-top:10px">Click a cell to switch: ✓ available → ✗ not available → ? only if needed. Use the day buttons for a whole day off.</p>
    <div class="scroll"><table class="avail"><tr><th></th>${Array.from({ length: H1 - H0 }, (_, i) => `<th>${H0 + i}–${H0 + i + 1}</th>`).join('')}<th></th></tr>
    ${st.days.map(d => { const str = sel.days[d] || blankDay(); return `<tr><th>${d}</th>${Array.from({ length: H1 - H0 }, (_, i) => { const c = str[H0 + i]; return `<td><button class="av av-${c === 'x' ? 'x' : c === '?' ? 'q' : 'ok'}" data-d="${d}" data-h="${H0 + i}" aria-label="${d} ${H0 + i}:00">${c === 'x' ? '✗' : c === '?' ? '?' : '✓'}</button></td>`; }).join('')}<td><button class="small-btn" data-off="${d}">Day off</button> <button class="small-btn" data-free="${d}">Free</button></td></tr>`; }).join('')}</table></div>
    <p style="margin-top:10px"><button class="small-btn" id="r-del">Remove this restriction</button> ${affected(sel) ? `<b>${affected(sel)} section(s)</b> of the open schedule sit in its ✗ time – see Checks.` : ''}</p>`
    : `<h2>Pick one</h2><p class="h">Choose a row on the left, or add a new one. Tip: add type <b>College</b> named <b>College</b> for a day off or break for everyone.</p>`}</div>`;
  const upd = () => { save(); runChecks(); drawChecks(); drawRestr(); };
  $('r-type').onchange = e => { rType = e.target.value; drawRestr(); };
  $('r-q').onchange = e => { rQ = e.target.value; drawRestr(); };
  const fillNames = () => { const t = $('r-nt').value; $('r-names').innerHTML = namesFor(t).map(n => `<option value="${esc(n)}">`).join(''); if (t === 'college') $('r-nn').value = 'College'; };
  $('r-nt').onchange = fillNames; fillNames();
  $('r-add').onclick = () => { const t = $('r-nt').value; let n = $('r-nn').value.trim(); if (t === 'course') n = norm(n); if (!n) return; entity(t, n); rSel = t + ':' + n; upd(); };
  el.querySelectorAll('[data-rs]').forEach(b => b.onclick = () => { rSel = b.dataset.rs; drawRestr(); });
  if (!sel) return;
  $('r-al').onchange = e => { sel.aliases = e.target.value.split(',').map(x => x.trim()).filter(Boolean); upd(); };
  el.querySelectorAll('.av').forEach(b => b.onclick = () => { const str = sel.days[b.dataset.d] || blankDay(), c = str[+b.dataset.h]; setHours(sel, b.dataset.d, +b.dataset.h, +b.dataset.h + 1, c === '.' ? 'x' : c === 'x' ? '?' : '.'); upd(); });
  el.querySelectorAll('[data-off]').forEach(b => b.onclick = () => { setHours(sel, b.dataset.off, 0, 24, 'x'); upd(); });
  el.querySelectorAll('[data-free]').forEach(b => b.onclick = () => { setHours(sel, b.dataset.free, 0, 24, '.'); upd(); });
  $('r-del').onclick = () => { delete P.setup.restr[rSel]; rSel = null; upd(); };
}

/* ---------------- compare tab ---------------- */
let cmpA = null, cmpB = null;
function issuesFor(id) { const keep = P.active; P.active = id; runChecks(); const r = ISS; P.active = keep; runChecks(); return r; }
function drawCompare() {
  const ids = Object.keys(P.sch), el = $('compare');
  if (ids.length < 2) { el.innerHTML = `<div class="card"><h2>Compare two schedules</h2><p>Upload two schedules (for example the university system's version and your own) and they appear here side by side.</p>${ids.length ? `<button class="small-btn go" id="pl">Place sections that have no time or room in “${esc(P.active)}”</button>` : ''}</div>`; if ($('pl')) $('pl').onclick = placeUnplaced; return; }
  cmpA = ids.includes(cmpA) ? cmpA : ids[0]; cmpB = ids.includes(cmpB) && cmpB !== cmpA ? cmpB : ids.find(i => i !== cmpA);
  const A = P.sch[cmpA], B = P.sch[cmpB], IA = issuesFor(cmpA), IB = issuesFor(cmpB);
  const kinds = [...new Set([...IA, ...IB].map(i => i.kind))];
  const cnt = (I, k) => I.filter(i => i.kind === k).length;
  const stats = S => { const rooms = new Set(S.secs.map(x => x.r).filter(Boolean)); return { Sections: S.secs.length, Lectures: S.secs.filter(x => x.t === 'LEC').length, Labs: S.secs.filter(x => x.t === 'PRA').length, 'Rooms used': rooms.size, 'Without room': S.secs.filter(x => !x.r).length, 'Teacher TBD': S.secs.filter(x => tbd(x.i)).length, 'Median lab size': median(S.secs.filter(x => x.t === 'PRA').map(x => x.cap).filter(Boolean)) }; };
  const sa = stats(A), sb = stats(B), ch = changes(A, B);
  el.innerHTML = `<div class="card"><h2>Compare</h2><div class="row2"><label>Schedule A<select id="ca">${ids.map(i => `<option ${i === cmpA ? 'selected' : ''}>${esc(i)}</option>`).join('')}</select></label><label>Schedule B<select id="cb">${ids.map(i => `<option ${i === cmpB ? 'selected' : ''}>${esc(i)}</option>`).join('')}</select></label></div>
   <p style="margin-top:10px"><button class="small-btn go" id="c-xl">Download analysis workbook</button> <button class="small-btn" id="pl">Place sections with no time or room in the open schedule</button></p></div>
   <div class="card"><h2>Key figures</h2><table class="cmp"><tr><th>Measure</th><th>${esc(cmpA)}</th><th>${esc(cmpB)}</th></tr>${Object.keys(sa).map(k => `<tr><td>${k}</td><td>${sa[k]}</td><td>${sb[k]}</td></tr>`).join('')}</table></div>
   <div class="card"><h2>Rule check</h2><p class="h">Fewer is better. Green = this schedule has fewer of this problem.</p><table class="cmp"><tr><th>Problem</th><th>${esc(cmpA)}</th><th>${esc(cmpB)}</th></tr>${kinds.map(k => { const a = cnt(IA, k), b = cnt(IB, k); return `<tr><td>${esc(k)}</td><td class="${a < b ? 'better' : a > b ? 'worse' : ''}">${a}</td><td class="${b < a ? 'better' : b > a ? 'worse' : ''}">${b}</td></tr>`; }).join('')}</table></div>
   <div class="card"><h2>Section changes A → B (${ch.length})</h2><div class="scroll"><table><tr><th>Section</th><th>Change</th><th>A</th><th>B</th></tr>${ch.slice(0, 600).map(c => `<tr><td>${esc(c.key)}</td><td>${esc(c.change)}</td><td>${esc(c.a)}</td><td>${esc(c.b)}</td></tr>`).join('')}</table></div></div>`;
  $('ca').onchange = e => { cmpA = e.target.value; drawCompare(); }; $('cb').onchange = e => { cmpB = e.target.value; drawCompare(); };
  $('pl').onclick = placeUnplaced;
  $('c-xl').onclick = () => {
    const wb = XLSX.utils.book_new(), add = (n, rows) => XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), n.slice(0, 31));
    add('Key figures', Object.keys(sa).map(k => ({ Measure: k, [cmpA.slice(0, 40)]: sa[k], [cmpB.slice(0, 40)]: sb[k] })));
    add('Rule check', kinds.map(k => ({ Problem: k, [cmpA.slice(0, 40)]: cnt(IA, k), [cmpB.slice(0, 40)]: cnt(IB, k) })));
    add('Problems A', IA.map(i => ({ Severity: ['', 'note', 'warning', 'serious'][i.sev], Problem: i.kind, Detail: i.msg })));
    add('Problems B', IB.map(i => ({ Severity: ['', 'note', 'warning', 'serious'][i.sev], Problem: i.kind, Detail: i.msg })));
    add('Section changes', ch.map(c => ({ Section: c.key, Change: c.change, A: c.a, B: c.b })));
    add('Seats per course', seatTable(A, B));
    XLSX.writeFile(wb, `Timetable comparison ${new Date().toLocaleDateString('en-CA')}.xlsx`);
  };
}
function median(a) { if (!a.length) return '—'; a = [...a].sort((x, y) => x - y); return a[Math.floor(a.length / 2)]; }
function changes(A, B) {
  const key = x => `${x.codes[0] || x.label} ${x.t} ${x.g}`, desc = x => `${x.d.join('/')} ${x.s != null ? hm(x.s) + '–' + hm(x.e) : ''} ${x.r || 'no room'}`;
  const ma = {}, mb = {}; A.secs.forEach(x => (ma[key(x)] = ma[key(x)] || []).push(x)); B.secs.forEach(x => (mb[key(x)] = mb[key(x)] || []).push(x));
  const out = [];
  for (const k of [...new Set([...Object.keys(ma), ...Object.keys(mb)])].sort()) {
    const a = ma[k] || [], b = mb[k] || [];
    for (let i = 0; i < Math.max(a.length, b.length); i++) {
      const x = a[i], y = b[i];
      if (!x) out.push({ key: k, change: 'Only in B', a: '', b: desc(y) }); else if (!y) out.push({ key: k, change: 'Only in A', a: desc(x), b: '' });
      else if (desc(x) !== desc(y)) out.push({ key: k, change: 'Moved', a: desc(x), b: desc(y) });
    }
  }
  return out;
}
function seatTable(A, B) {
  const seats = (S, c, t) => S.secs.filter(x => x.codes.includes(c) && x.t === t).reduce((s, x) => s + (x.cap || 0), 0);
  const rows = [];
  for (const p of P.setup.plans) for (const [lv, codes] of Object.entries(p.levels)) for (const c of codes)
    rows.push({ Level: p.prefix + lv, Course: c, 'A lecture seats': seats(A, c, 'LEC'), 'A lab seats': seats(A, c, 'PRA'), 'B lecture seats': seats(B, c, 'LEC'), 'B lab seats': seats(B, c, 'PRA') });
  return rows;
}

/* ---------------- export ---------------- */
function exportSchedule() {
  const S = sch(); if (!S) { flash('Upload a schedule first.', true); return; }
  const rows = S.rows.map(r => r ? [...r] : r), c = S.cols, uni = S.format === 'unitime';
  for (const x of S.secs) {
    const r = rows[x.ri]; if (!r) continue;
    if (c.s >= 0) r[c.s] = x.s != null ? hhmm(x.s) : null; if (c.e >= 0) r[c.e] = x.e != null ? hhmm(x.e) : null;
    if (c.r >= 0) r[c.r] = x.r || (uni ? null : ''); if (c.i >= 0) r[c.i] = x.i || null;
    for (const [ci, d] of c.days) if (ci >= 0) r[ci] = x.d.includes(d) ? (uni ? '☑' : 'yes') : (uni ? null : 'false');
    if (c.link >= 0) r[c.link] = x.link || null; if (c.ident >= 0) r[c.ident] = x.ident || null;
  }
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), uni ? 'Schedule Report' : 'College schedule');
  const ch = S.secs.filter(x => x.s !== x.o.s || x.e !== x.o.e || x.r !== x.o.r || x.i !== x.o.i || x.d.join() !== x.o.d.join())
    .map(x => ({ CRN: x.crn, Course: x.label, Type: x.t, Group: x.g, Before: `${x.o.d.join('/')} ${x.o.s != null ? hm(x.o.s) : ''}–${x.o.e != null ? hm(x.o.e) : ''} ${x.o.r} ${x.o.i}`, After: `${x.d.join('/')} ${hm(x.s)}–${hm(x.e)} ${x.r} ${x.i}` }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ch.length ? ch : [{ Note: 'No changes' }]), 'Changes');
  XLSX.writeFile(wb, S.id + ' (edited).xlsx');
}

/* ---------------- wiring ---------------- */
function tab(t) { document.querySelectorAll('#tabs button').forEach(b => b.classList.toggle('on', b.dataset.tab === t)); document.querySelectorAll('.tab').forEach(s => s.classList.toggle('on', s.id === 'tab-' + t)); if (t === 'compare') drawCompare(); if (t === 'restr') drawRestr(); }
function renderAll() {
  runChecks(); drawWhich(); drawGrid(); drawChecks(); drawSetup();
  $('college-name').textContent = P.setup.college || (sch() ? sch().id : 'No college set up yet');
  if (document.querySelector('#tab-compare.on')) drawCompare();
  if (document.querySelector('#tab-restr.on')) drawRestr();
}
$('tabs').onclick = e => { const b = e.target.closest('button'); if (b) tab(b.dataset.tab); };
$('which').onclick = e => { const b = e.target.closest('button'); if (!b) return; P.active = b.dataset.id; undoStack = []; selId = null; $('side').hidden = true; save(); renderAll(); };
$('up').onchange = e => { handleFiles([...e.target.files]); e.target.value = ''; };
$('mode').onchange = e => { mode = e.target.value; drawGrid(); };
$('zoom').onchange = e => { CW = +e.target.value; drawGrid(); };
$('q').oninput = e => { q = e.target.value; drawGrid(); };
$('only-bad').onchange = e => { onlyBad = e.target.checked; drawGrid(); };
$('sev').onchange = drawChecks;
$('side-close').onclick = () => { $('side').hidden = true; selId = null; drawGrid(); };
$('undo').onclick = undo;
document.addEventListener('keydown', e => { if ((e.ctrlKey || e.metaKey) && e.key === 'z' && !/INPUT|TEXTAREA/.test(document.activeElement.tagName)) { e.preventDefault(); undo(); } if (e.key === 'Enter' && document.activeElement.classList?.contains('k')) openSide(+document.activeElement.dataset.id); });
$('export').onclick = exportSchedule;
$('save-proj').onclick = () => { const b = new Blob([JSON.stringify(P)], { type: 'application/json' }); const a = document.createElement('a'); a.href = URL.createObjectURL(b); a.download = `Timetable project ${new Date().toLocaleDateString('en-CA')}.json`; a.click(); };
$('open-proj').onchange = async e => {
  const f = e.target.files[0]; if (!f) return;
  try { const d = JSON.parse(await f.text()); if (!d.setup || !d.sch) throw 0; P = d; P.setup = Object.assign(defaultSetup(), d.setup); undoStack = []; save(); renderAll(); flash('Project opened.'); } catch (_) { flash('That file is not a timetable project.', true); }
  e.target.value = '';
};
$('reset-all').onclick = () => { if ($('reset-all').dataset.sure) { localStorage.removeItem(KEY); P = { setup: defaultSetup(), sch: {}, active: null, ver: 1 }; undoStack = []; renderAll(); flash('Cleared.'); delete $('reset-all').dataset.sure; $('reset-all').textContent = 'Clear everything'; } else { $('reset-all').dataset.sure = 1; $('reset-all').textContent = 'Click again to clear'; } };
document.addEventListener('click', e => { const m = document.querySelector('details.more[open]'); if (m && (!m.contains(e.target) || e.target.closest('.menu button'))) setTimeout(() => m.removeAttribute('open'), 0); });
window.TT = { get P() { return P; }, set P(v) { P = v; P.setup = Object.assign(defaultSetup(), v.setup); undoStack = []; selId = null; $('side').hidden = true; }, save, renderAll, flash, tab,
  view() { return { tab: document.querySelector('#tabs button.on')?.dataset.tab || 'grid', mode, CW, q, onlyBad }; },
  setView(v) { if (!v) return; mode = v.mode || 'L'; CW = +v.CW || 26; q = v.q || ''; onlyBad = !!v.onlyBad; $('mode').value = mode; $('zoom').value = String(CW); $('q').value = q; $('only-bad').checked = onlyBad; } };
rebuildMaps(); renderAll();
}
