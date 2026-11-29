/* Playtrack Progress Reports
   Single-page app. All data is saved in this browser (localStorage).
   Use Data > Export to back up or move data to another computer. */
(function () {
'use strict';

// ---------------------------------------------------------------- constants
const STORE_KEY = 'playtrack-pr-v1';
// The 6 Stations of UpKidz PlayTrack (k = internal key only; never printed)
const STATIONS = [
  { k: 'DO', name: 'Focus & Independence', icon: '🎯', short: 'focus and independence' },
  { k: 'CONNECT', name: 'Social Confidence', icon: '⭐', short: 'social confidence' },
  { k: 'TALK', name: 'Communication and Language', icon: '💬', short: 'communication and language' },
  { k: 'EXPLORE', name: 'Curiosity and Discovery', icon: '🔍', short: 'curiosity and discovery' },
  { k: 'MOVE', name: 'Body & Movement', icon: '💪', short: 'body and movement' },
  { k: 'THINK', name: 'Thinking and Problem Solving', icon: '💡', short: 'thinking and problem solving' },
];
const stName = s => `${s.icon} ${s.name}`;
const LEVELS = ['', 'Beginning', 'Emerging', 'Developing', 'Confident'];
const LEVEL_HELP = ['', 'joins with full help', 'tries with a lot of help', 'does it with 1 reminder', 'does it on own'];
const MIN_EVIDENCE = 3;

// Quick-tap observation chips (general observations beyond the goals)
const CHIP_CATS = [
  { cat: 'Arrival', chips: ['Happy entry', 'Needed time to settle', 'Cried at drop-off', 'Guardian stayed inside', 'Waved goodbye'] },
  { cat: 'Mood', chips: ['Cheerful', 'Quiet', 'Frustrated', 'Calmed with a hug or song', 'Tired'] },
  { cat: 'Behaviour', chips: ['Waited for turn', 'Grabbed a toy', 'Needed 1 reminder', 'Needed many reminders', 'Hard transition', 'Gentle hands'] },
  { cat: 'Social play', chips: ['Played alone', 'Played beside others', 'Played with a friend', 'Led the play', 'Helped or comforted a friend'] },
  { cat: 'Participation', chips: ['Joined circle time', 'Watched circle time', 'Finished worksheet', 'Joined clean-up'] },
  { cat: 'Self-help', chips: ['Ate snack alone', 'Washed hands alone', 'Put on shoes alone', 'Needed help with self-care'] },
  { cat: 'Firsts', chips: ['First time joining circle', 'First time without guardian', 'First 2-word phrase', 'First time sharing'] },
];

const PRESETS = {
  classic: { name: 'UpKidz Classic', colors: {
    title: '#17B3C9', subtitle: '#F26419', accentLine: '#17B3C9', labelLeft: '#F9A85B', labelRight: '#F7D64A', labelText: '#2B2B2B',
    heading: '#1E3A4C', text: '#26333B', muted: '#5B6B76', frame: '#C9D4DA', boxTop: '#12A3B8', themeTitle: '#12A3B8',
    homeBg: '#FFF6D6', attended: '#12A3B8', absent: '#F26419', dots: '#12A3B8' } },
  navy: { name: 'Navy Professional', colors: {
    title: '#1E3A4C', subtitle: '#F26419', accentLine: '#17C5CE', labelLeft: '#E6F1F3', labelRight: '#E6F1F3', labelText: '#1E3A4C',
    heading: '#1E3A4C', text: '#26333B', muted: '#5B6B76', frame: '#C9D4DA', boxTop: '#0F8C94', themeTitle: '#0F8C94',
    homeBg: '#F3F7F9', attended: '#5B6B76', absent: '#F26419', dots: '#0F8C94' } },
  sunny: { name: 'Sunny Bright', colors: {
    title: '#F26419', subtitle: '#17B3C9', accentLine: '#F7D64A', labelLeft: '#FFD8B5', labelRight: '#FFF0A8', labelText: '#3A2A1A',
    heading: '#3A2A1A', text: '#33302C', muted: '#7A6F66', frame: '#E7D9C8', boxTop: '#F9A85B', themeTitle: '#E8730C',
    homeBg: '#E6F7FA', attended: '#0E8A9C', absent: '#C25A00', dots: '#F9A85B' } },
};
const COLOR_LABELS = {
  title: 'Report title', subtitle: 'Subtitle (program name)', accentLine: 'Line under header', labelLeft: 'Left labels (Name, Duration, Program)',
  labelRight: 'Right labels (Date, Month)', labelText: 'Label text', heading: 'Section headings', text: 'Body text', muted: 'Small/grey text',
  frame: 'Borders', boxTop: 'Theme box top line', themeTitle: 'Theme titles', homeBg: 'Try at Home background', attended: 'Attended text',
  absent: 'Absent text', dots: 'Level dots & arrows',
};
const FONTS = [
  ['Arial, Helvetica, sans-serif', 'Arial'], ['Verdana, Geneva, sans-serif', 'Verdana'], ['"Trebuchet MS", Tahoma, sans-serif', 'Trebuchet MS'],
  ['Tahoma, Geneva, sans-serif', 'Tahoma'], ['Georgia, "Times New Roman", serif', 'Georgia'], ['"Century Gothic", "Avenir", Arial, sans-serif', 'Century Gothic'],
];

function defaultDesign() {
  return {
    preset: 'classic',
    colors: Object.assign({}, PRESETS.classic.colors),
    font: FONTS[0][0], fontScale: 1, titleSpacing: 5,
    labels: {
      title: 'MONTHLY PROGRESS REPORT', subtitle: '{program}',
      concepts: 'Concepts/Skills Covered', conceptsSub: 'Our goals, what we prepared in each session, and activities to try at home',
      goal: 'Goal:', prepared: 'What we prepared:', tryHome: 'Try at Home:',
      progress: 'Progress in the 6 Stations of PlayTrack', strengths: 'Areas of Strength', comments: 'Comments/Suggestions',
      attended: '✔ Attended', absent: '✖ Absent this week. The activities above are easy to do at home.',
      fName: 'Name:', fDuration: 'Duration:', fProgram: 'Program:', fDate: 'Date Reported:', fMonth: 'Month:',
    },
    show: { photo: true, subtitle: true, progress: true, levelKey: true, attendance: true, stationTags: true, sessions: true, strengths: true },
  };
}
function defaultSettings() {
  return {
    programName: 'Toddlers PlayTrack', programMonths: 6, logo: window.DEFAULT_LOGO || '',
    signatories: [
      { name: "Teacher's Name, LPT", role: 'Class Teacher' },
      { name: 'Name, LPT', role: 'Academic Head' },
      { name: 'Name, LPT', role: 'Operations Manager' },
    ],
  };
}
function emptyState() {
  return { version: 1, settings: defaultSettings(), design: defaultDesign(), children: [], months: [], themes: [], sessions: [], obs: {}, reports: {} };
}

// ---------------------------------------------------------------- state
let S = null; // loaded at start-up (bottom of file)
const UI = { view: 'dashboard', monthId: null, themeId: null, sessionId: null, childId: null, previewScale: 0.62 };

function load() {
  try {
    const raw = localStorage.getItem(STORE_KEY);
    if (raw) return migrate(JSON.parse(raw));
  } catch (e) { console.warn('load failed', e); }
  return sampleState();
}
function migrate(s) {
  const base = emptyState();
  s = Object.assign(base, s);
  s.settings = Object.assign(defaultSettings(), s.settings || {});
  const d = defaultDesign();
  s.design = Object.assign(d, s.design || {});
  s.design.colors = Object.assign({}, PRESETS.classic.colors, (s.design && s.design.colors) || {});
  s.design.labels = Object.assign(defaultDesign().labels, s.design.labels || {});
  s.design.show = Object.assign(defaultDesign().show, s.design.show || {});
  return s;
}
// ---------------------------------------------------------------- saving
// Two modes:
//  • Local: opened as a file. Everything is saved in this browser (localStorage).
//  • Google: running as a Google Apps Script web app. Each changed record is saved
//    as its own row in the Google Sheet, so teachers working at the same time
//    don't overwrite each other's work.
const REMOTE = !!(window.google && google.script && google.script.run);
let saveTimer = null;
let synced = {};          // key -> JSON last saved to the Sheet
let syncing = false, syncAgain = false, lastLoad = 0;
const SYNC = { state: 'idle', user: '' };

function save() {
  clearTimeout(saveTimer);
  if (REMOTE) { setSync('pending'); saveTimer = setTimeout(syncNow, 900); return; }
  saveTimer = setTimeout(() => {
    try { localStorage.setItem(STORE_KEY, JSON.stringify(S)); }
    catch (e) { toast('Could not save: browser storage is full. Use smaller photos or export and clear old data.'); }
  }, 250);
}

// Every record becomes one row: "Table|id" -> object
function recordMap(st) {
  const m = {};
  st.children.forEach(x => { m['Children|' + x.id] = x; });
  st.months.forEach(x => { m['Months|' + x.id] = x; });
  st.themes.forEach(x => { m['Themes|' + x.id] = x; });
  st.sessions.forEach(x => { m['Sessions|' + x.id] = x; });
  Object.keys(st.obs || {}).forEach(sid => Object.keys(st.obs[sid] || {}).forEach(cid => { m[`Observations|${sid}|${cid}`] = st.obs[sid][cid]; }));
  Object.keys(st.reports || {}).forEach(k => { m['Reports|' + k] = st.reports[k]; });
  m['Config|settings'] = st.settings;
  m['Config|design'] = st.design;
  return m;
}
// Readable columns written next to the data, so the Sheet is easy to read.
// Order must match HEADERS in Code.gs.
function viewRow(table, id, x) {
  const T = s => String(s == null ? '' : s).slice(0, 40000);
  if (table === 'Children') return [x.fullName, x.nickname, x.pronoun, x.birthdate, x.program, x.start, x.end];
  if (table === 'Months') return [x.label, x.start, x.end];
  if (table === 'Themes') { const m = getMonth(x.monthId); return [m ? m.label : '', x.week, x.name, x.goal].concat(STATIONS.map(s => T((x.prepared || {})[s.k])), [T(x.tryHome)]); }
  if (table === 'Sessions') { const t = getTheme(x.themeId); return [x.date, t ? t.name : '']; }
  if (table === 'Observations') {
    const [sid, cid] = id.split('|'); const s = S.sessions.find(q => q.id === sid), t = s && getTheme(s.themeId), c = getChild(cid);
    return [s ? s.date : '', t ? t.name : '', c ? c.fullName : '', x.present === false ? 'Absent' : 'Present']
      .concat(STATIONS.map(q => (x.levels || {})[q.k] || ''), STATIONS.map(q => T((x.notes || {})[q.k])), [(x.chips || []).join(', '), T(x.language), T(x.general)]);
  }
  if (table === 'Reports') { const [cid, mid] = id.split('|'); const c = getChild(cid), m = getMonth(mid); return [c ? c.fullName : '', m ? m.label : '', x.status, x.dateReported, T(x.strengths), T(x.comments)]; }
  return [];
}
function syncNow() {
  if (!REMOTE) return;
  if (syncing) { syncAgain = true; return; }
  const cur = recordMap(S), upserts = [], deletes = [], sent = {};
  Object.keys(cur).forEach(k => {
    const j = JSON.stringify(cur[k]);
    if (synced[k] !== j) {
      const i = k.indexOf('|'), table = k.slice(0, i), id = k.slice(i + 1);
      upserts.push({ table, id, data: j, view: viewRow(table, id, cur[k]) }); sent[k] = j;
    }
  });
  Object.keys(synced).forEach(k => { if (!(k in cur)) { const i = k.indexOf('|'); deletes.push({ table: k.slice(0, i), id: k.slice(i + 1) }); } });
  if (!upserts.length && !deletes.length) { setSync('saved'); return; }
  syncing = true; setSync('saving');
  google.script.run
    .withSuccessHandler(() => {
      Object.assign(synced, sent); deletes.forEach(d => { delete synced[d.table + '|' + d.id]; });
      syncing = false; setSync('saved');
      if (syncAgain) { syncAgain = false; syncNow(); }
    })
    .withFailureHandler(err => {
      syncing = false; setSync('error', err && err.message);
      clearTimeout(saveTimer); saveTimer = setTimeout(syncNow, 8000); // retry
    })
    .saveChanges({ upserts, deletes });
}
function remoteLoad(cb) {
  setSync('loading');
  google.script.run
    .withSuccessHandler(res => {
      const data = JSON.parse(res);
      SYNC.user = data.user || '';
      S = migrate(data.state);
      synced = {};
      Object.entries(recordMap(S)).forEach(([k, v]) => { synced[k] = JSON.stringify(v); });
      // settings/design rows that don't exist yet in the Sheet should be saved
      if (!data.hasConfig) { delete synced['Config|settings']; delete synced['Config|design']; }
      lastLoad = Date.now(); setSync('saved'); cb && cb();
    })
    .withFailureHandler(err => { setSync('error', err && err.message); $('#view').innerHTML = `<div class="card"><h2>Could not open the data</h2><p class="hint">${esc(err && err.message)}</p><p class="hint">Make sure the Google Sheet is shared with your Google account (${esc(SYNC.user || 'this account')}) as an Editor, then reload.</p></div>`; })
    .getData();
}
function refreshFromSheet() {
  if (!REMOTE) return;
  if (syncing || SYNC.state === 'pending' || SYNC.state === 'saving') { toast('Still saving. Try again in a moment.'); return; }
  remoteLoad(() => { render(); toast('Updated with the latest data.'); });
}
function setSync(state, msg) {
  SYNC.state = state;
  const el = $('#sync'); if (!el) return;
  const txt = { idle: '', loading: 'Loading…', pending: 'Saving…', saving: 'Saving…', saved: '✓ Saved', error: '⚠ Not saved, retrying' }[state] || '';
  el.textContent = txt; el.className = 'sync ' + state; el.title = msg || (SYNC.user ? 'Signed in as ' + SYNC.user : '');
}
window.addEventListener('beforeunload', e => { if (REMOTE && (syncing || SYNC.state === 'pending' || SYNC.state === 'error')) { e.preventDefault(); e.returnValue = ''; } });

// ---------------------------------------------------------------- helpers
const $ = (sel, root = document) => root.querySelector(sel);
const uid = () => Math.random().toString(36).slice(2, 10);
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function toast(msg) { const t = $('#toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(t._t); t._t = setTimeout(() => t.classList.remove('show'), 2600); }
function setPath(obj, path, val) {
  const parts = path.split('.');
  let o = obj;
  for (let i = 0; i < parts.length - 1; i++) {
    const p = parts[i];
    if (o[p] == null || typeof o[p] !== 'object') o[p] = /^\d+$/.test(parts[i + 1]) ? [] : {};
    o = o[p];
  }
  o[parts[parts.length - 1]] = val;
}
function getPath(obj, path) { return path.split('.').reduce((o, p) => (o == null ? undefined : o[p]), obj); }
const MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTHS_LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
function parseD(s) { if (!s) return null; const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); }
function fmtLong(s) { const d = parseD(s); return d ? `${MONTHS_LONG[d.getMonth()]} ${d.getDate()}, ${d.getFullYear()}` : ''; }
function fmtShort(s) { const d = parseD(s); return d ? `${MONTHS_SHORT[d.getMonth()]} ${d.getDate()}` : ''; }
function fmtRange(a, b) {
  const da = parseD(a), db = parseD(b);
  if (!da || !db) return '';
  if (da.getFullYear() === db.getFullYear()) return `${MONTHS_SHORT[da.getMonth()]} ${da.getDate()} – ${MONTHS_SHORT[db.getMonth()]} ${db.getDate()}, ${db.getFullYear()}`;
  return `${MONTHS_SHORT[da.getMonth()]} ${da.getDate()}, ${da.getFullYear()} – ${MONTHS_SHORT[db.getMonth()]} ${db.getDate()}, ${db.getFullYear()}`;
}
function todayISO() { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }
function ageText(birth, at) {
  const b = parseD(birth), a = parseD(at) || new Date();
  if (!b) return '';
  let m = (a.getFullYear() - b.getFullYear()) * 12 + (a.getMonth() - b.getMonth());
  if (a.getDate() < b.getDate()) m--;
  if (m < 0) return '';
  const y = Math.floor(m / 12), mm = m % 12;
  return `${y} yr${y === 1 ? '' : 's'} ${mm} mo`;
}
function sentence(s) { s = String(s || '').trim(); if (!s) return ''; s = s[0].toUpperCase() + s.slice(1); return /[.!?"”]$/.test(s) ? s : s + '.'; }
function joinList(a) { return a.length <= 1 ? (a[0] || '') : a.slice(0, -1).join(', ') + ' and ' + a[a.length - 1]; }
function pron(child) {
  return child.pronoun === 'he'
    ? { sub: 'he', obj: 'him', pos: 'his', own: 'his own' }
    : { sub: 'she', obj: 'her', pos: 'her', own: 'her own' };
}
function nick(child) { return (child.nickname || child.fullName || '').trim().split(' ')[0] || 'Child'; }

// ---------------------------------------------------------------- data queries
const sortedMonths = () => S.months.slice().sort((a, b) => (a.start || '').localeCompare(b.start || ''));
const getChild = id => S.children.find(c => c.id === id);
const getMonth = id => S.months.find(m => m.id === id);
const getTheme = id => S.themes.find(t => t.id === id);
const themesOf = monthId => S.themes.filter(t => t.monthId === monthId).sort((a, b) => (a.week || 0) - (b.week || 0));
const sessionsOfTheme = themeId => S.sessions.filter(s => s.themeId === themeId).sort((a, b) => a.date.localeCompare(b.date));
function sessionsOfMonth(monthId) { const ids = new Set(themesOf(monthId).map(t => t.id)); return S.sessions.filter(s => ids.has(s.themeId)).sort((a, b) => a.date.localeCompare(b.date)); }
function obsOf(sessionId, childId) { return (S.obs[sessionId] || {})[childId]; }
function ensureObs(sessionId, childId) {
  S.obs[sessionId] = S.obs[sessionId] || {};
  S.obs[sessionId][childId] = S.obs[sessionId][childId] || { present: true, levels: {}, notes: {}, chips: [], language: '', general: '', internal: '' };
  return S.obs[sessionId][childId];
}
function prevMonthId(monthId) { const ms = sortedMonths(); const i = ms.findIndex(m => m.id === monthId); return i > 0 ? ms[i - 1].id : null; }
function childActiveIn(child, month) {
  if (!month) return false;
  if (child.end && month.start && month.start > child.end) return false;
  if (child.start && month.end && month.end < child.start) return false;
  return true;
}
function childrenIn(monthId) { const m = getMonth(monthId); return S.children.filter(c => childActiveIn(c, m)).sort((a, b) => nick(a).localeCompare(nick(b))); }
function monthNumber(child, monthId) {
  const ms = sortedMonths().filter(m => childActiveIn(child, m) && (!child.start || m.end >= child.start));
  const i = ms.findIndex(m => m.id === monthId);
  return i >= 0 ? i + 1 : null;
}
const repKey = (childId, monthId) => `${childId}|${monthId}`;
function getReport(childId, monthId) { return S.reports[repKey(childId, monthId)]; }
function ensureReport(childId, monthId) {
  const k = repKey(childId, monthId);
  S.reports[k] = S.reports[k] || { strengths: '', comments: '', levels: {}, status: 'draft', dateReported: todayISO(), generated: false };
  return S.reports[k];
}

// Compute levels + evidence for a child in a month.
function stats(childId, monthId) {
  const res = { stations: {}, attended: 0, total: 0, themeAttendance: {}, chips: [], language: [], general: [] };
  const sess = sessionsOfMonth(monthId);
  res.total = sess.length;
  for (const st of STATIONS) res.stations[st.k] = { values: [], notes: [], level: 0 };
  for (const s of sess) {
    const o = obsOf(s.id, childId);
    const ta = res.themeAttendance[s.themeId] = res.themeAttendance[s.themeId] || { present: 0, sessions: 0 };
    ta.sessions++;
    if (!o) continue;
    if (o.present === false) continue;
    res.attended++; ta.present++;
    for (const st of STATIONS) {
      const v = Number((o.levels || {})[st.k]) || 0;
      if (v) res.stations[st.k].values.push(v);
      const n = ((o.notes || {})[st.k] || '').trim();
      if (n) res.stations[st.k].notes.push({ date: s.date, text: n });
    }
    (o.chips || []).forEach(c => res.chips.push({ date: s.date, text: c }));
    if ((o.language || '').trim()) res.language.push({ date: s.date, text: o.language.trim() });
    if ((o.general || '').trim()) res.general.push({ date: s.date, text: o.general.trim() });
  }
  // sessions without any observation record count as "not recorded", not absent
  for (const st of STATIONS) {
    const vals = res.stations[st.k].values;
    if (!vals.length) continue;
    // Typical level = most frequent; on a tie, the most recent of the tied values
    const count = {}; vals.forEach(v => { count[v] = (count[v] || 0) + 1; });
    const maxN = Math.max(...Object.values(count));
    let best = 0;
    for (let i = vals.length - 1; i >= 0; i--) { if (count[vals[i]] === maxN) { best = vals[i]; break; } }
    res.stations[st.k].level = best;
  }
  return res;
}
function finalLevels(childId, monthId) {
  const st = stats(childId, monthId);
  const rep = getReport(childId, monthId);
  const out = {};
  for (const s of STATIONS) {
    const ov = rep && rep.levels && Number(rep.levels[s.k]);
    out[s.k] = ov || st.stations[s.k].level || 0;
  }
  return out;
}
function trend(childId, monthId) {
  const cur = finalLevels(childId, monthId);
  const pm = prevMonthId(monthId);
  const prev = pm && getChild(childId) && childActiveIn(getChild(childId), getMonth(pm)) ? finalLevels(childId, pm) : null;
  const t = {};
  for (const s of STATIONS) {
    if (!prev || !prev[s.k] || !cur[s.k]) t[s.k] = '';
    else t[s.k] = cur[s.k] > prev[s.k] ? 'up' : cur[s.k] < prev[s.k] ? 'down' : 'same';
  }
  return t;
}

// ---------------------------------------------------------------- draft generation (rule-based, from teacher notes only)
function generateDraft(childId, monthId) {
  const c = getChild(childId), st = stats(childId, monthId), lv = finalLevels(childId, monthId), tr = trend(childId, monthId);
  const n = nick(c), p = pron(c);
  const latest = k => { const a = st.stations[k].notes; return a.length ? a[a.length - 1].text : ''; };

  // Strengths: highest levels first, improved first, must have a note
  const ranked = STATIONS.slice().sort((a, b) => (lv[b.k] - lv[a.k]) || ((tr[b.k] === 'up') - (tr[a.k] === 'up')));
  const strengths = [];
  for (const s of ranked) { if (strengths.length >= 3) break; const note = latest(s.k); if (note && lv[s.k] >= 2) strengths.push(`${s.name}: ${sentence(note)}`); }

  // Comments
  const parts = [];
  const improved = STATIONS.filter(s => tr[s.k] === 'up').map(s => s.short);
  if (improved.length) parts.push(`This month, ${n} showed growth in ${joinList(improved)}.`);
  else parts.push(`This month, ${n} continued to grow more comfortable with our class routines and weekly themes.`);
  const firsts = st.chips.filter(x => /^First/.test(x.text)).map(x => x.text.toLowerCase());
  if (firsts.length) parts.push(`A special moment: ${[...new Set(firsts)].slice(0, 2).join(' and ')}.`.replace(/: first/, ': the first') );
  st.general.slice(-2).forEach(g => parts.push(sentence(g.text)));
  // Notes from stations not already used in Areas of Strength
  const usedInStrengths = new Set(strengths.map(x => x.split(':')[0]));
  const extraNotes = STATIONS.filter(s => !usedInStrengths.has(s.name) && latest(s.k) && lv[s.k] >= 3).map(s => sentence(latest(s.k)));
  extraNotes.slice(0, 2).forEach(x => parts.push(x));
  // Frequent quick-tap observations, turned into a sentence
  const CHIP_PHRASES = {
    'Played with a friend': 'enjoys playing with friends', 'Helped or comforted a friend': 'shows care by helping friends', 'Joined circle time': 'joins circle time happily',
    'Waited for turn': 'is learning to wait for a turn', 'Happy entry': 'comes to class happy', 'Waved goodbye': 'says goodbye at the door with confidence',
    'Led the play': 'likes to lead pretend play', 'Gentle hands': 'plays with gentle hands', 'Joined clean-up': 'helps during clean-up',
  };
  const freq = {}; st.chips.forEach(x => { if (CHIP_PHRASES[x.text]) freq[x.text] = (freq[x.text] || 0) + 1; });
  const top = Object.entries(freq).filter(([, v]) => v >= 2).sort((a, b) => b[1] - a[1]).slice(0, 2).map(([k]) => CHIP_PHRASES[k]);
  if (top.length) parts.push(`${n} ${joinList(top)}.`);
  if (st.language.length) parts.push(`${n} told us, "${st.language[st.language.length - 1].text.replace(/^"|"$/g, '')}"`);
  const lowest = STATIONS.slice().filter(s => lv[s.k]).sort((a, b) => lv[a.k] - lv[b.k])[0];
  if (lowest && lv[lowest.k] <= 2) {
    const note = latest(lowest.k);
    parts.push(`${n} is still building ${p.pos} ${lowest.short} skills${note ? '. ' + sentence(note) : ', and we will keep supporting this in class.'}`);
  }
  const absentTheme = themesOf(monthId).find(t => { const a = st.themeAttendance[t.id]; return a && a.sessions && !a.present; });
  const homeTheme = absentTheme || themesOf(monthId).find(t => (t.tryHome || '').trim());
  if (homeTheme && homeTheme.tryHome) parts.push(`At home, you can try this from our ${homeTheme.name} theme: ${homeTheme.tryHome.trim().split(/(?<=[.!?])\s/)[0]}`);

  const rep = ensureReport(childId, monthId);
  rep.strengths = strengths.join('\n');
  rep.comments = parts.join(' ').replace(/\s+/g, ' ').trim();
  rep.generated = true;
  rep.status = 'draft';
  save();
}

// ---------------------------------------------------------------- checks before approval
function wordSet(t) { const w = String(t || '').toLowerCase().replace(/[^a-z0-9\s]/g, ' ').split(/\s+/).filter(Boolean); const s = new Set(); for (let i = 0; i < w.length - 2; i++) s.add(w[i] + ' ' + w[i + 1] + ' ' + w[i + 2]); return s; }
function similarity(a, b) { const A = wordSet(a), B = wordSet(b); if (!A.size || !B.size) return 0; let inter = 0; A.forEach(x => { if (B.has(x)) inter++; }); return inter / Math.min(A.size, B.size); }
function checks(childId, monthId) {
  const c = getChild(childId), rep = getReport(childId, monthId) || {}, st = stats(childId, monthId), out = [];
  const text = `${rep.strengths || ''}\n${rep.comments || ''}`;
  if (!(rep.comments || '').trim()) out.push({ t: 'warn', m: 'Comments are empty.' });
  if (!(rep.strengths || '').trim() && S.design.show.strengths) out.push({ t: 'warn', m: 'Areas of Strength are empty.' });
  const wrong = c.pronoun === 'he' ? /\b(she|her|hers|herself)\b/i : /\b(he|him|his|himself)\b/i;
  const m = text.match(wrong);
  if (m) out.push({ t: 'warn', m: `Pronoun check: found "${m[0]}" but ${nick(c)}'s profile says ${c.pronoun === 'he' ? 'he/him' : 'she/her'}.` });
  const lv = finalLevels(childId, monthId);
  const thin = STATIONS.filter(s => st.stations[s.k].values.length < MIN_EVIDENCE && !(rep.levels || {})[s.k]).map(s => s.name);
  if (thin.length) out.push({ t: 'warn', m: `Few observations (fewer than ${MIN_EVIDENCE}) for: ${thin.join(', ')}. Observe more or confirm the level.` });
  const missing = STATIONS.filter(s => !lv[s.k]).map(s => s.name);
  if (missing.length) out.push({ t: 'warn', m: `No level yet for: ${missing.join(', ')}.` });
  const others = S.children.filter(o => o.id !== childId && nick(o).length > 2 && new RegExp(`\\b${nick(o).replace(/[.*+?^${}()|[\]\\]/g, '')}\\b`).test(text));
  if (others.length) out.push({ t: 'info', m: `Mentions another child: ${others.map(nick).join(', ')}. Fine if it's a friend; check it's not copied from their report.` });
  for (const o of childrenIn(monthId)) {
    if (o.id === childId) continue;
    const r = getReport(o.id, monthId);
    if (r && r.comments && similarity(rep.comments, r.comments) > 0.5) out.push({ t: 'warn', m: `Comments are very similar to ${nick(o)}'s report this month. Make them personal.` });
  }
  const pm = prevMonthId(monthId), pr = pm && getReport(childId, pm);
  if (pr && pr.comments && similarity(rep.comments, pr.comments) > 0.6) out.push({ t: 'warn', m: 'Comments look copied from last month\'s report.' });
  if (c.end && parseD(c.end) && c.start && c.end < c.start) out.push({ t: 'warn', m: 'Package end date is before the start date.' });
  if (!out.length) out.push({ t: 'ok', m: 'All checks passed.' });
  return out;
}

// ---------------------------------------------------------------- report rendering
function designVars(d) {
  const c = d.colors;
  return `--rp-font:${d.font};--fs:${d.fontScale};--rp-title-spacing:${d.titleSpacing}px;--rp-title:${c.title};--rp-subtitle:${c.subtitle};--rp-accent-line:${c.accentLine};` +
    `--rp-label-left:${c.labelLeft};--rp-label-right:${c.labelRight};--rp-label-text:${c.labelText};--rp-heading:${c.heading};--rp-text:${c.text};--rp-muted:${c.muted};` +
    `--rp-frame:${c.frame};--rp-box-top:${c.boxTop};--rp-theme-title:${c.themeTitle};--rp-home-bg:${c.homeBg};--rp-attended:${c.attended};--rp-absent:${c.absent};--rp-dots:${c.dots};`;
}
function fill(tpl, ctx) { return String(tpl || '').replace(/\{(\w+)\}/g, (_, k) => ctx[k] != null ? ctx[k] : ''); }

function renderReport(childId, monthId, design = S.design) {
  const c = getChild(childId), month = getMonth(monthId);
  if (!c || !month) return '<div class="rp-page"></div>';
  const L = design.labels, show = design.show;
  const st = stats(childId, monthId), lv = finalLevels(childId, monthId), tr = trend(childId, monthId);
  const rep = getReport(childId, monthId) || {};
  const ctx = { nick: esc(nick(c)), program: esc(c.program || S.settings.programName) };
  const mNum = monthNumber(c, monthId);
  const monthVal = [mNum ? `${mNum} of ${S.settings.programMonths}` : esc(month.label), show.sessions && st.total ? `${st.attended}/${st.total} sessions` : ''].filter(Boolean).join(' · ');

  const themes = themesOf(monthId);
  const boxes = themes.map(t => {
    const a = st.themeAttendance[t.id];
    const prepared = STATIONS.map(s => ({ s, txt: ((t.prepared || {})[s.k] || '').trim() })).filter(x => x.txt)
      .map((x, i) => { let t = x.txt.replace(/[.;,]\s*$/, ''); if (i > 0 && /^[A-Z][a-z]/.test(t)) t = t[0].toLowerCase() + t.slice(1); return esc(t) + (show.stationTags ? ` (${x.s.name})` : ''); }).join(', ');
    let att = '';
    if (show.attendance && a && a.sessions) att = a.present ? `<div class="rp-att">${esc(L.attended)}</div>` : `<div class="rp-att miss">${esc(L.absent)}</div>`;
    return `<div class="rp-box"><h3>${esc(t.name)}</h3>
      ${t.goal ? `<p><b>${esc(L.goal)}</b> ${esc(t.goal)}</p>` : ''}
      ${prepared ? `<p><b>${esc(L.prepared)}</b> ${prepared}.</p>` : ''}
      ${t.tryHome ? `<p class="rp-home"><b>${esc(L.tryHome)}</b> ${esc(t.tryHome)}</p>` : ''}
      ${att}</div>`;
  }).join('');

  const arrow = k => tr[k] === 'up' ? ' <i>▲</i>' : tr[k] === 'same' ? ' <i>●</i>' : tr[k] === 'down' ? ' <i>▼</i>' : '';
  const areas = STATIONS.map(s => `<div class="rp-area"><span class="ic">${s.icon}</span><b>${s.name}</b>` +
    [1, 2, 3, 4].map(i => `<span class="rp-d${lv[s.k] >= i ? ' on' : ''}"></span>`).join('') +
    `<div class="rp-lv">${lv[s.k] ? LEVELS[lv[s.k]] : '—'}${arrow(s.k)}</div></div>`).join('');

  const strengths = (rep.strengths || '').split('\n').map(x => x.trim()).filter(Boolean).map(x => {
    const i = x.indexOf(':');
    return i > 0 && i < 40 ? `<li><b>${esc(x.slice(0, i + 1))}</b>${esc(x.slice(i + 1))}</li>` : `<li>${esc(x)}</li>`;
  }).join('');
  const pr = pron(c);
  const sig = (S.settings.signatories || []).filter(s => s.name || s.role).map(s => `<div><b>${esc(s.name)}</b>${esc(s.role)}</div>`).join('');

  return `<div class="rp-page" style="${designVars(design)}">
    <div class="rp-top">${S.settings.logo ? `<img src="${S.settings.logo}" alt="logo">` : ''}
      <div class="rp-title">${esc(L.title)}${show.subtitle ? `<span>${fill(esc(L.subtitle), ctx).toUpperCase()}</span>` : ''}</div></div>
    <div class="rp-hdr">
      ${show.photo ? `<div class="rp-photo">${c.photo ? `<img src="${c.photo}" alt="">` : "Child's<br>photo"}</div>` : ''}
      <div class="rp-fields">
        <div class="rp-lab">${esc(L.fName)}</div><div class="rp-val rp-span3">${esc(c.fullName)}</div>
        <div class="rp-lab">${esc(L.fDuration)}</div><div class="rp-val">${esc(fmtRange(c.start, c.end))}</div>
        <div class="rp-lab r">${esc(L.fDate)}</div><div class="rp-val">${esc(fmtLong(rep.dateReported || todayISO()))}</div>
        <div class="rp-lab">${esc(L.fProgram)}</div><div class="rp-val">${esc(c.program || S.settings.programName)}</div>
        <div class="rp-lab r">${esc(L.fMonth)}</div><div class="rp-val">${monthVal}</div>
      </div>
    </div>
    <div class="rp-body">
      <div class="rp-frame"><div class="rp-sec">${esc(L.concepts)}<small>${esc(L.conceptsSub)}</small></div>
        ${themes.length ? `<div class="rp-grid">${boxes}</div>` : '<p class="rp-empty">No themes added for this month yet.</p>'}
      </div>
      ${show.progress ? `<div class="rp-frame"><div class="rp-sec">${fill(esc(L.progress), ctx)}</div><div class="rp-areas">${areas}</div>
        ${show.levelKey ? `<div class="rp-scale"><b>Levels:</b> 1 Beginning (joins with full help) · 2 Emerging (tries with a lot of help) · 3 Developing (does it with 1 reminder) · 4 Confident (does it on ${pr.own}). ▲ improved since last month · ● steady. Levels show ${esc(nick(c))}'s own growth, not a comparison with other children.</div>` : ''}
      </div>` : ''}
      ${show.strengths ? `<div class="rp-frame"><div class="rp-sec">${esc(L.strengths)}</div>${strengths ? `<ul class="rp-str">${strengths}</ul>` : '<p class="rp-empty">To be written.</p>'}</div>` : ''}
      <div class="rp-frame"><div class="rp-sec">${esc(L.comments)}</div>${(rep.comments || '').trim() ? `<p class="rp-para">${esc(rep.comments.trim())}</p>` : '<p class="rp-empty">To be written.</p>'}</div>
    </div>
    <div class="rp-sig">${sig}</div>
  </div>`;
}
function checkOverflow(root) {
  const page = root.querySelector('.rp-page'); if (!page) return false;
  const body = page.querySelector('.rp-body'), sig = page.querySelector('.rp-sig');
  if (!body || !sig) return false;
  return body.getBoundingClientRect().bottom > sig.getBoundingClientRect().top - 6;
}
function previewBlock(childId, monthId, design) {
  return `<div class="preview-wrap"><div class="row" style="justify-content:space-between;margin-bottom:6px">
      <span class="hint" style="margin:0">Preview (A4)</span>
      <span class="row" style="gap:4px"><button class="btn small" data-act="zoom" data-v="-0.08">−</button><button class="btn small" data-act="zoom" data-v="0.08">+</button></span></div>
    <div id="overflow-warn"></div>
    <div class="preview-scale" id="preview" style="--pv:${UI.previewScale}">${renderReport(childId, monthId, design)}</div></div>`;
}
function afterPreview() {
  const p = $('#preview'); const w = $('#overflow-warn');
  if (!p || !w) return;
  requestAnimationFrame(() => { w.innerHTML = checkOverflow(p) ? '<div class="alert warn">The text is longer than one page. Shorten the comments or lower the font size in Design.</div>' : ''; });
}
function printReports(list) {
  const root = $('#print-root');
  root.innerHTML = list.map(([cid, mid]) => renderReport(cid, mid)).join('');
  const imgs = [...root.querySelectorAll('img')].filter(i => !i.complete);
  Promise.all(imgs.map(i => new Promise(r => { i.onload = i.onerror = r; }))).then(() => setTimeout(() => window.print(), 50));
}

// ---------------------------------------------------------------- views
const VIEWS = [
  ['dashboard', 'Dashboard'], ['children', 'Children'], ['themes', 'Themes'], ['observe', 'Observe'],
  ['reports', 'Reports'], ['design', 'Design'], ['data', 'Data & Settings'],
];
function renderNav() {
  $('#nav').innerHTML = VIEWS.map(([k, l]) => `<button data-nav="${k}" class="${UI.view === k ? 'on' : ''}">${l}</button>`).join('') +
    (REMOTE ? `<button data-act="refresh" title="Load the latest changes from other teachers">↻ Refresh</button><span id="sync"></span>` : '');
  $('#brand-logo').src = S.settings.logo || '';
  if (REMOTE) setSync(SYNC.state);
}
function ensureMonth() {
  if (!UI.monthId || !getMonth(UI.monthId)) {
    const ms = sortedMonths(); const t = todayISO();
    const cur = ms.find(m => m.start <= t && t <= m.end) || ms[ms.length - 1];
    UI.monthId = cur ? cur.id : null;
  }
  return UI.monthId;
}
function monthSelect() {
  const ms = sortedMonths();
  if (!ms.length) return '<span class="hint">No report months yet. Add one in Themes.</span>';
  return `<select data-ui="monthId" style="width:auto">${ms.map(m => `<option value="${m.id}" ${m.id === UI.monthId ? 'selected' : ''}>${esc(m.label)}</option>`).join('')}</select>`;
}
function render() {
  renderNav();
  ensureMonth();
  const v = $('#view');
  const y = window.scrollY;
  v.innerHTML = ({ dashboard: vDashboard, children: vChildren, themes: vThemes, observe: vObserve, reports: vReports, design: vDesign, data: vData }[UI.view] || vDashboard)();
  window.scrollTo(0, y);
  afterPreview();
}

// Dashboard ---------------------------------------------------------------
function vDashboard() {
  const mid = UI.monthId;
  if (!mid) return `<div class="card"><h1>Welcome</h1><p class="hint">Start by adding children, then a report month with its themes.</p></div>`;
  const kids = childrenIn(mid), sess = sessionsOfMonth(mid);
  const rows = kids.map(c => {
    const st = stats(c.id, mid), rep = getReport(c.id, mid);
    const cells = STATIONS.map(s => { const n = st.stations[s.k].values.length; return `<td class="num ${n < MIN_EVIDENCE ? 'low' : ''}">${n}</td>`; }).join('');
    const status = rep ? rep.status : 'none';
    return `<tr class="click" data-act="open-report" data-id="${c.id}"><td><b>${esc(nick(c))}</b> <span class="hint">${esc(c.fullName)}</span></td>
      <td class="num">${st.attended}/${st.total}</td>${cells}<td><span class="pill ${status}">${status === 'none' ? 'not started' : status}</span></td></tr>`;
  }).join('');
  const counts = { draft: 0, checked: 0, approved: 0 };
  kids.forEach(c => { const r = getReport(c.id, mid); if (r) counts[r.status] = (counts[r.status] || 0) + 1; });
  return `<div class="head"><div><h1>Dashboard</h1><p class="hint">Observation counts per station this month. Orange numbers need more observations (at least ${MIN_EVIDENCE}).</p></div>${monthSelect()}</div>
    <div class="grid3" style="margin-bottom:12px">
      <div class="card"><div class="hint">Children this month</div><h1>${kids.length}</h1></div>
      <div class="card"><div class="hint">Sessions recorded</div><h1>${sess.length}</h1></div>
      <div class="card"><div class="hint">Reports</div><h1>${counts.approved} <span class="hint">approved</span> · ${counts.checked} <span class="hint">checked</span> · ${counts.draft} <span class="hint">draft</span></h1></div>
    </div>
    <div class="card"><table class="t"><tr><th>Child</th><th class="num">Attended</th>${STATIONS.map(s => `<th class="num" title="${s.name}">${s.icon}<br>${s.name}</th>`).join('')}<th>Report</th></tr>${rows || '<tr><td colspan="9" class="hint">No children enrolled in this month.</td></tr>'}</table></div>`;
}

// Children ------------------------------------------------------------------
function vChildren() {
  const list = S.children.slice().sort((a, b) => nick(a).localeCompare(nick(b)));
  const cards = list.map(c => `<div class="card">
    <div class="row" style="align-items:flex-start">
      <div>${c.photo ? `<img class="thumb" src="${c.photo}">` : '<div class="thumb"></div>'}
        <label class="btn small" style="margin-top:4px;display:inline-block">Photo<input type="file" accept="image/*" hidden data-upload="photo" data-id="${c.id}"></label></div>
      <div class="grid3" style="flex:1">
        <label class="f">Full name<input type="text" value="${esc(c.fullName)}" data-e="children" data-id="${c.id}" data-f="fullName"></label>
        <label class="f">Nickname (used in report)<input type="text" value="${esc(c.nickname)}" data-e="children" data-id="${c.id}" data-f="nickname"></label>
        <label class="f">Pronoun<select data-e="children" data-id="${c.id}" data-f="pronoun"><option value="she" ${c.pronoun !== 'he' ? 'selected' : ''}>she / her</option><option value="he" ${c.pronoun === 'he' ? 'selected' : ''}>he / him</option></select></label>
        <label class="f">Birthdate ${c.birthdate ? `<span>(${ageText(c.birthdate)})</span>` : ''}<input type="date" value="${esc(c.birthdate)}" data-e="children" data-id="${c.id}" data-f="birthdate"></label>
        <label class="f">Program<input type="text" value="${esc(c.program)}" data-e="children" data-id="${c.id}" data-f="program"></label>
        <label class="f">Package start<input type="date" value="${esc(c.start)}" data-e="children" data-id="${c.id}" data-f="start"></label>
        <label class="f">Package end<input type="date" value="${esc(c.end)}" data-e="children" data-id="${c.id}" data-f="end"></label>
      </div>
      <button class="btn small danger" data-act="del-child" data-id="${c.id}">Remove</button>
    </div></div>`).join('');
  return `<div class="head"><div><h1>Children</h1><p class="hint">One record per child. The report always uses these details, so names, pronouns and dates stay consistent every month.</p></div>
    <button class="btn primary" data-act="add-child">+ Add child</button></div>${cards || '<div class="card hint">No children yet.</div>'}`;
}

// Themes ------------------------------------------------------------------
function vThemes() {
  const mid = UI.monthId, m = getMonth(mid);
  const monthsTable = sortedMonths().map(x => `<tr><td><input type="text" value="${esc(x.label)}" data-e="months" data-id="${x.id}" data-f="label"></td>
    <td><input type="date" value="${esc(x.start)}" data-e="months" data-id="${x.id}" data-f="start"></td>
    <td><input type="date" value="${esc(x.end)}" data-e="months" data-id="${x.id}" data-f="end"></td>
    <td><button class="btn small danger" data-act="del-month" data-id="${x.id}">Remove</button></td></tr>`).join('');
  const themes = mid ? themesOf(mid) : [];
  const tcards = themes.map(t => `<div class="card">
    <div class="row"><label class="f" style="width:70px">Week<input type="number" min="1" value="${esc(t.week)}" data-e="themes" data-id="${t.id}" data-f="week" data-num="1"></label>
      <label class="f" style="flex:1">Theme name<input type="text" value="${esc(t.name)}" data-e="themes" data-id="${t.id}" data-f="name"></label>
      <button class="btn small danger" data-act="del-theme" data-id="${t.id}" style="align-self:flex-end">Remove</button></div>
    <label class="f" style="margin-top:8px">Goal of this theme<input type="text" value="${esc(t.goal)}" data-e="themes" data-id="${t.id}" data-f="goal"></label>
    <h3 style="margin-top:10px">What we prepared, per station</h3>
    <p class="hint">Describe each activity in a parent-friendly way. These also show as "what to look for" on the Observe page.</p>
    ${STATIONS.map(s => `<div class="row" style="margin-bottom:6px;flex-wrap:nowrap"><span class="station-k">${stName(s)}</span>
      <input type="text" placeholder="Activity prepared for ${esc(s.name)}" value="${esc((t.prepared || {})[s.k])}" data-e="themes" data-id="${t.id}" data-f="prepared.${s.k}"></div>`).join('')}
    <label class="f" style="margin-top:6px">Try at Home (activities parents can do, also for absent children)<textarea data-e="themes" data-id="${t.id}" data-f="tryHome">${esc(t.tryHome)}</textarea></label>
  </div>`).join('');
  return `<div class="head"><div><h1>Themes</h1><p class="hint">Each report month has its weekly themes. Each theme has a goal, what was prepared for the 6 areas, and Try at Home activities.</p></div></div>
    <div class="card"><h2>Report months</h2><table class="t"><tr><th>Label</th><th>Start</th><th>End</th><th></th></tr>${monthsTable}</table>
      <button class="btn small" data-act="add-month" style="margin-top:8px">+ Add report month</button></div>
    ${m ? `<div class="head"><h2 style="margin:0">Themes for ${monthSelect()}</h2><button class="btn primary" data-act="add-theme">+ Add theme</button></div>${tcards || '<div class="card hint">No themes yet for this month.</div>'}` : ''}`;
}

// Observe -------------------------------------------------------------------
function vObserve() {
  const mid = UI.monthId;
  if (!mid) return '<div class="card hint">Add a report month and themes first.</div>';
  const themes = themesOf(mid);
  if (!themes.length) return `<div class="head"><h1>Observe</h1>${monthSelect()}</div><div class="card hint">No themes in this month yet. Add them in Themes.</div>`;
  if (!UI.themeId || !themes.find(t => t.id === UI.themeId)) UI.themeId = themes[0].id;
  const t = getTheme(UI.themeId), sess = sessionsOfTheme(t.id);
  if (!UI.sessionId || !sess.find(s => s.id === UI.sessionId)) UI.sessionId = sess.length ? sess[sess.length - 1].id : null;
  const session = S.sessions.find(s => s.id === UI.sessionId);
  const kids = childrenIn(mid);

  const lookfors = STATIONS.map(s => (t.prepared || {})[s.k] ? `<div><span class="station-k">${stName(s)}</span>${esc(t.prepared[s.k])}</div>` : '').join('');
  const head = `<div class="head"><div><h1>Observe</h1><p class="hint">Record each child after the session: a level for each station (1–4), a short note of what they did or said, and quick-tap observations.</p></div>
    <div class="row">${monthSelect()}
      <select data-ui="themeId" style="width:auto">${themes.map(x => `<option value="${x.id}" ${x.id === t.id ? 'selected' : ''}>Week ${esc(x.week)} · ${esc(x.name)}</option>`).join('')}</select>
      ${sess.length ? `<select data-ui="sessionId" style="width:auto">${sess.map(s => `<option value="${s.id}" ${s.id === UI.sessionId ? 'selected' : ''}>${esc(fmtLong(s.date))}</option>`).join('')}</select>` : ''}
      <input type="date" id="new-session-date" style="width:auto" value="${todayISO()}"><button class="btn primary" data-act="add-session">+ New session</button>
    </div></div>
    <div class="card"><b>${esc(t.name)}</b>${t.goal ? ` · Goal: ${esc(t.goal)}` : ''}<div class="hint" style="margin-top:6px">What to look for:</div>${lookfors || '<span class="hint">Add "what we prepared" in Themes.</span>'}
    <div class="hint" style="margin-top:6px">Levels: 1 Beginning (${LEVEL_HELP[1]}) · 2 Emerging (${LEVEL_HELP[2]}) · 3 Developing (${LEVEL_HELP[3]}) · 4 Confident (${LEVEL_HELP[4]})</div></div>`;
  if (!session) return head + '<div class="card hint">No session recorded for this theme yet. Pick a date and click "New session".</div>';

  const cards = kids.map(c => {
    const o = obsOf(session.id, c.id) || { present: true, levels: {}, notes: {}, chips: [] };
    const key = `${session.id}|${c.id}`;
    const rows = STATIONS.map(s => `<div class="lv-row"><span class="k">${stName(s)}</span><div class="lv-btns">
      ${[1, 2, 3, 4].map(i => `<button data-act="lv" data-key="${key}" data-s="${s.k}" data-v="${i}" class="${Number((o.levels || {})[s.k]) === i ? 'on' : ''}" title="${LEVELS[i]}">${i}</button>`).join('')}
      <input type="text" placeholder="What did ${esc(nick(c))} do or say?" value="${esc((o.notes || {})[s.k])}" data-e="obs" data-id="${key}" data-f="notes.${s.k}"></div></div>`).join('');
    const chips = CHIP_CATS.map(cat => `<div class="cat">${cat.cat}</div><div class="chips">${cat.chips.map(ch => `<button class="chip ${(o.chips || []).includes(ch) ? 'on' : ''}" data-act="chip" data-key="${key}" data-v="${esc(ch)}">${esc(ch)}</button>`).join('')}</div>`).join('');
    return `<div class="obs-card ${o.present === false ? 'absent' : ''}">
      <div class="who"><b>${esc(nick(c))}</b><label class="toggle"><input type="checkbox" data-act="present" data-key="${key}" ${o.present === false ? '' : 'checked'}> Present</label></div>
      ${o.present === false ? '<div class="hint">Absent. The report will show the Try at Home activities for this theme.</div>' : `${rows}
      <details><summary>More observations (behaviour, mood, play, words…)</summary>${chips}
        <label class="f" style="margin-top:6px">Child's own words (exact phrase)<input type="text" value="${esc(o.language)}" data-e="obs" data-id="${key}" data-f="language"></label>
        <label class="f" style="margin-top:6px">Other notes (shown to parents)<textarea data-e="obs" data-id="${key}" data-f="general">${esc(o.general)}</textarea></label>
        <label class="f" style="margin-top:6px">🔒 Internal note (never printed)<textarea data-e="obs" data-id="${key}" data-f="internal">${esc(o.internal)}</textarea></label>
      </details>`}</div>`;
  }).join('');
  return head + `<div class="row" style="justify-content:space-between;margin-bottom:8px"><b>Session: ${esc(fmtLong(session.date))}</b><button class="btn small danger" data-act="del-session" data-id="${session.id}">Delete this session</button></div>
    <div class="obs-grid">${cards || '<div class="card hint">No children enrolled in this month.</div>'}</div>`;
}

// Reports -------------------------------------------------------------------
function vReports() {
  const mid = UI.monthId;
  if (!mid) return '<div class="card hint">Add a report month first.</div>';
  const kids = childrenIn(mid);
  if (!UI.childId || !kids.find(c => c.id === UI.childId)) UI.childId = kids[0] ? kids[0].id : null;
  const list = kids.map(c => { const r = getReport(c.id, mid); const s = r ? r.status : 'none'; return `<button class="${c.id === UI.childId ? 'on' : ''}" data-act="pick-child" data-id="${c.id}">${esc(nick(c))}<span class="pill ${s}">${s === 'none' ? '—' : s}</span></button>`; }).join('');
  const approvedN = kids.filter(c => (getReport(c.id, mid) || {}).status === 'approved').length;
  const head = `<div class="head"><div><h1>Reports</h1><p class="hint">Generate a draft from the month's observations, check and edit it, then approve and print.</p></div>
    <div class="row">${monthSelect()}<button class="btn" data-act="print-approved" ${approvedN ? '' : 'disabled'}>Print all approved (${approvedN})</button></div></div>`;
  if (!UI.childId) return head + '<div class="card hint">No children enrolled in this month.</div>';
  const c = getChild(UI.childId), rep = getReport(c.id, mid), st = stats(c.id, mid), lv = finalLevels(c.id, mid), tr = trend(c.id, mid);

  const lvRows = STATIONS.map(s => {
    const x = st.stations[s.k];
    const ov = rep && rep.levels && rep.levels[s.k];
    const notes = x.notes.slice(-3).map(n => `<div class="hint" style="margin:0">${esc(fmtShort(n.date))}: ${esc(n.text)}</div>`).join('');
    return `<tr><td><span class="station-k">${stName(s)}</span><div class="hint" style="margin:0">${x.values.length} obs: ${x.values.join(', ') || '—'}</div></td>
      <td><select data-act="lv-override" data-s="${s.k}"><option value="">Auto: ${x.level ? LEVELS[x.level] : '—'}</option>${[1, 2, 3, 4].map(i => `<option value="${i}" ${Number(ov) === i ? 'selected' : ''}>${i} ${LEVELS[i]}</option>`).join('')}</select>
      ${tr[s.k] === 'up' ? ' ▲' : tr[s.k] === 'same' ? ' ●' : tr[s.k] === 'down' ? ' ▼' : ''}</td><td>${notes || '<span class="hint">No notes</span>'}</td></tr>`;
  }).join('');
  const extra = [...st.chips.map(x => x.text)].reduce((m, x) => (m[x] = (m[x] || 0) + 1, m), {});
  const chipSummary = Object.entries(extra).sort((a, b) => b[1] - a[1]).map(([k, v]) => `<span class="pill">${esc(k)}${v > 1 ? ' ×' + v : ''}</span>`).join(' ');
  const words = st.language.map(x => `"${esc(x.text)}"`).join(' · ');

  const ch = rep ? checks(c.id, mid) : [];
  const editor = rep ? `
    <div class="card"><h3>Areas of Strength <span class="hint">(one per line; text before ":" is bold)</span></h3>
      <textarea rows="4" data-e="report" data-id="${repKey(c.id, mid)}" data-f="strengths">${esc(rep.strengths)}</textarea>
      <h3 style="margin-top:10px">Comments/Suggestions</h3>
      <textarea rows="9" data-e="report" data-id="${repKey(c.id, mid)}" data-f="comments">${esc(rep.comments)}</textarea>
      <div class="row" style="margin-top:8px"><label class="f">Date reported<input type="date" value="${esc(rep.dateReported)}" data-e="report" data-id="${repKey(c.id, mid)}" data-f="dateReported"></label></div>
    </div>
    <div class="card"><h3>Checks</h3>${ch.map(x => `<div class="alert ${x.t}">${esc(x.m)}</div>`).join('')}
      <div class="row" style="margin-top:8px">
        <span>Status: <span class="pill ${rep.status}">${rep.status}</span></span>
        ${rep.status === 'draft' ? '<button class="btn primary" data-act="status" data-v="checked">Teacher checked ✓</button>' : ''}
        ${rep.status === 'checked' ? '<button class="btn primary" data-act="status" data-v="approved">Approve (Academic Head)</button><button class="btn" data-act="status" data-v="draft">Back to draft</button>' : ''}
        ${rep.status === 'approved' ? '<button class="btn" data-act="status" data-v="draft">Reopen</button>' : ''}
        <button class="btn orange" data-act="print-one">Print / Save PDF</button>
      </div></div>` : '';

  return head + `<div class="rep-layout">
    <div class="card rep-list">${list}</div>
    <div>
      <div class="card"><div class="row" style="justify-content:space-between"><div><h2 style="margin:0">${esc(c.fullName)}</h2>
        <span class="hint">Month ${monthNumber(c, mid) || '?'} of ${S.settings.programMonths} · attended ${st.attended}/${st.total} sessions${c.birthdate ? ' · ' + ageText(c.birthdate) : ''}</span></div>
        <button class="btn ${rep ? '' : 'primary'}" data-act="generate">${rep ? '↻ Regenerate draft' : 'Generate draft'}</button></div>
        <table class="t lv-table" style="margin-top:10px"><tr><th>Area</th><th>Level this month</th><th>Latest notes</th></tr>${lvRows}</table>
        ${chipSummary ? `<div class="hint" style="margin-top:8px">Other observations this month:</div><div>${chipSummary}</div>` : ''}
        ${words ? `<div class="hint" style="margin-top:8px">Child's words: ${words}</div>` : ''}
      </div>
      ${editor || '<div class="card hint">Click "Generate draft" to create this child\'s report from the observations. You can then edit everything.</div>'}
    </div>
    ${previewBlock(c.id, mid)}
  </div>`;
}

// Design --------------------------------------------------------------------
function vDesign() {
  const d = S.design, mid = UI.monthId;
  const kids = mid ? childrenIn(mid) : [];
  if (!UI.childId || !kids.find(c => c.id === UI.childId)) UI.childId = kids[0] ? kids[0].id : null;
  const presetBtns = Object.entries(PRESETS).map(([k, p]) => `<button class="btn small" data-act="preset" data-v="${k}"><span class="swatches">${['title', 'labelLeft', 'labelRight', 'boxTop'].map(x => `<i style="background:${p.colors[x]}"></i>`).join('')}</span>${p.name}</button>`).join('');
  const colorRows = Object.keys(COLOR_LABELS).map(k => `<div class="color-row"><span>${COLOR_LABELS[k]}</span><input type="color" value="${d.colors[k]}" data-e="design" data-f="colors.${k}"></div>`).join('');
  const labelField = (k, l) => `<label class="f">${l}<input type="text" value="${esc(d.labels[k])}" data-e="design" data-f="labels.${k}"></label>`;
  const showT = (k, l) => `<label class="toggle"><input type="checkbox" data-e="design" data-f="show.${k}" ${d.show[k] ? 'checked' : ''}> ${l}</label>`;
  const sigs = (S.settings.signatories || []).map((s, i) => `<div class="row" style="flex-wrap:nowrap;margin-bottom:6px"><input type="text" value="${esc(s.name)}" placeholder="Name" data-e="settings" data-f="signatories.${i}.name"><input type="text" value="${esc(s.role)}" placeholder="Role" data-e="settings" data-f="signatories.${i}.role"><button class="btn small danger" data-act="del-sig" data-v="${i}">✕</button></div>`).join('');
  return `<div class="head"><div><h1>Design</h1><p class="hint">Customize how the progress report looks. Changes apply to all reports and show in the preview right away.</p></div>
    <div class="row">${monthSelect()}${kids.length ? `<select data-ui="childId" style="width:auto">${kids.map(c => `<option value="${c.id}" ${c.id === UI.childId ? 'selected' : ''}>Preview: ${esc(nick(c))}</option>`).join('')}</select>` : ''}</div></div>
  <div class="design-layout"><div>
    <div class="card"><h2>Color themes</h2><div class="preset">${presetBtns}</div></div>
    <div class="card"><h2>Logo</h2><div class="row">${S.settings.logo ? `<img class="logo-thumb" src="${S.settings.logo}">` : '<span class="hint">No logo</span>'}
      <label class="btn small">Upload logo<input type="file" accept="image/*" hidden data-upload="logo"></label><button class="btn small" data-act="logo-reset">Use UpKidz logo</button></div></div>
    <div class="card"><h2>Colors</h2>${colorRows}</div>
    <div class="card"><h2>Text style</h2>
      <label class="f">Font<select data-e="design" data-f="font">${FONTS.map(([v, l]) => `<option value='${v}' ${d.font === v ? 'selected' : ''}>${l}</option>`).join('')}</select></label>
      <label class="f" style="margin-top:8px">Text size: ${Math.round(d.fontScale * 100)}%<input type="range" min="0.85" max="1.15" step="0.01" value="${d.fontScale}" data-e="design" data-f="fontScale" data-num="1" data-live="1"></label>
      <label class="f" style="margin-top:8px">Title letter spacing: ${d.titleSpacing}px<input type="range" min="0" max="9" step="1" value="${d.titleSpacing}" data-e="design" data-f="titleSpacing" data-num="1" data-live="1"></label></div>
    <div class="card"><h2>Show / hide</h2><div class="grid2">
      ${showT('photo', 'Child photo')}${showT('subtitle', 'Subtitle under title')}${showT('progress', '6 Stations progress')}${showT('levelKey', 'Levels explanation')}
      ${showT('strengths', 'Areas of Strength')}${showT('attendance', 'Attended/absent per theme')}${showT('stationTags', 'Station name after each activity')}${showT('sessions', 'Sessions attended in header')}</div></div>
    <div class="card"><h2>Section names & wording</h2><p class="hint">Use {nick} for the child's nickname and {program} for the program name.</p><div class="grid2">
      ${labelField('title', 'Report title')}${labelField('subtitle', 'Subtitle')}${labelField('concepts', 'Themes section')}${labelField('conceptsSub', 'Themes section note')}
      ${labelField('goal', 'Goal label')}${labelField('prepared', 'Prepared label')}${labelField('tryHome', 'Try at Home label')}${labelField('progress', '6 Stations section')}
      ${labelField('strengths', 'Strengths section')}${labelField('comments', 'Comments section')}${labelField('attended', 'Attended text')}${labelField('absent', 'Absent text')}
      ${labelField('fName', 'Name field')}${labelField('fDuration', 'Duration field')}${labelField('fProgram', 'Program field')}${labelField('fDate', 'Date field')}${labelField('fMonth', 'Month field')}</div></div>
    <div class="card"><h2>Signatures</h2>${sigs}<button class="btn small" data-act="add-sig">+ Add signature</button></div>
    <div class="card"><button class="btn danger" data-act="design-reset">Reset design to default</button></div>
  </div>
  ${UI.childId ? previewBlock(UI.childId, mid, d) : '<div class="card hint">Add a child and a month to see a preview.</div>'}</div>`;
}

// Data & settings -----------------------------------------------------------
function vData() {
  const size = Math.round(JSON.stringify(S).length / 1024);
  return `<div class="head"><div><h1>Data & Settings</h1></div></div>
    <div class="card"><h2>Program</h2><div class="grid3">
      <label class="f">Program name<input type="text" value="${esc(S.settings.programName)}" data-e="settings" data-f="programName"></label>
      <label class="f">Program length (months)<input type="number" min="1" max="24" value="${esc(S.settings.programMonths)}" data-e="settings" data-f="programMonths" data-num="1"></label></div></div>
    <div class="card"><h2>Backup</h2>
      ${REMOTE ? `<div class="alert info">Data is saved in your Google Sheet and shared by all teachers${SYNC.user ? ` (you are signed in as ${esc(SYNC.user)})` : ''}. Google keeps the Sheet's version history (File → Version history) if you ever need to recover old data.</div>` : `<div class="alert info">All data is saved in this browser on this computer only (${size} KB). Export a backup regularly, and use Import to move data to another computer.</div>`}
      <div class="row"><button class="btn primary" data-act="export">Export backup (.json)</button>
        <label class="btn">Import backup<input type="file" accept="application/json,.json" hidden data-upload="import"></label></div></div>
    <div class="card"><h2>Start over</h2><div class="row">
      <button class="btn" data-act="load-sample">Load sample data</button>
      <button class="btn danger" data-act="clear-all">Delete all data</button></div>
      <p class="hint">Sample data uses made-up children so you can try every page.</p></div>`;
}

// ---------------------------------------------------------------- events
function entityTarget(e, id) {
  if (e === 'design') return S.design;
  if (e === 'settings') return S.settings;
  if (e === 'obs') { const [sid, cid] = id.split('|'); return ensureObs(sid, cid); }
  if (e === 'report') { const [cid, mid] = id.split('|'); return ensureReport(cid, mid); }
  return (S[e] || []).find(x => x.id === id);
}
function applyField(el) {
  const obj = entityTarget(el.dataset.e, el.dataset.id);
  if (!obj) return;
  let v = el.type === 'checkbox' ? el.checked : el.value;
  if (el.dataset.num) v = Number(v);
  setPath(obj, el.dataset.f, v);
  if (el.dataset.e === 'design' && el.dataset.f.startsWith('colors.')) S.design.preset = 'custom';
  save();
}
function refreshPreview() {
  const p = $('#preview'); if (!p) return;
  const cid = UI.childId, mid = UI.monthId;
  if (!cid || !mid) return;
  p.innerHTML = renderReport(cid, mid, S.design);
  afterPreview();
}

document.addEventListener('input', e => {
  const el = e.target;
  if (!el.dataset || !el.dataset.e) return;
  applyField(el);
  if (el.type === 'range') { const lab = el.closest('label'); if (lab) lab.firstChild.textContent = el.dataset.f === 'fontScale' ? `Text size: ${Math.round(el.value * 100)}%` : `Title letter spacing: ${el.value}px`; }
  if (el.dataset.e === 'report' && UI.view === 'reports') { const r = getReport(UI.childId, UI.monthId); if (r && r.status !== 'draft') { r.status = 'draft'; } }
  refreshPreview();
});
document.addEventListener('change', e => {
  const el = e.target;
  if (el.dataset && el.dataset.ui) { UI[el.dataset.ui] = el.value; if (el.dataset.ui === 'monthId') { UI.themeId = null; UI.sessionId = null; } if (el.dataset.ui === 'themeId') UI.sessionId = null; render(); return; }
  if (el.dataset && el.dataset.upload) { handleUpload(el); return; }
  if (el.dataset && el.dataset.act === 'present') { const [sid, cid] = el.dataset.key.split('|'); ensureObs(sid, cid).present = el.checked; save(); render(); return; }
  if (el.dataset && el.dataset.act === 'lv-override') { const r = ensureReport(UI.childId, UI.monthId); r.levels = r.levels || {}; r.levels[el.dataset.s] = el.value ? Number(el.value) : ''; r.status = 'draft'; save(); render(); return; }
  if (el.dataset && el.dataset.e && (el.tagName === 'SELECT' || el.type === 'checkbox' || el.type === 'date' || el.type === 'color' || el.dataset.num)) {
    applyField(el);
    if (el.dataset.e === 'months' || el.dataset.e === 'children' || el.dataset.e === 'design' || el.dataset.f === 'week') render(); else refreshPreview();
  }
});
document.addEventListener('click', e => {
  const nav = e.target.closest('[data-nav]');
  if (nav) { UI.view = nav.dataset.nav; render(); window.scrollTo(0, 0); return; }
  const el = e.target.closest('[data-act]');
  if (!el || el.tagName === 'INPUT' || el.tagName === 'SELECT') return;
  const a = el.dataset.act, id = el.dataset.id;
  const acts = {
    'add-child': () => { S.children.push({ id: uid(), fullName: 'New Child', nickname: '', pronoun: 'she', birthdate: '', program: S.settings.programName, start: todayISO(), end: '', photo: '' }); },
    'del-child': () => { if (!confirm('Remove this child and all their observations and reports?')) return false; S.children = S.children.filter(c => c.id !== id); Object.values(S.obs).forEach(o => delete o[id]); Object.keys(S.reports).forEach(k => { if (k.startsWith(id + '|')) delete S.reports[k]; }); },
    'add-month': () => { const ms = sortedMonths(), last = ms[ms.length - 1]; const start = last ? addDays(last.end, 1) : todayISO(); const m = { id: uid(), label: 'New month', start, end: addDays(start, 27) }; S.months.push(m); UI.monthId = m.id; },
    'del-month': () => { if (!confirm('Remove this month with its themes, sessions and reports?')) return false; const tids = new Set(S.themes.filter(t => t.monthId === id).map(t => t.id)); const sids = S.sessions.filter(s => tids.has(s.themeId)).map(s => s.id); sids.forEach(s => delete S.obs[s]); S.sessions = S.sessions.filter(s => !tids.has(s.themeId)); S.themes = S.themes.filter(t => t.monthId !== id); Object.keys(S.reports).forEach(k => { if (k.endsWith('|' + id)) delete S.reports[k]; }); S.months = S.months.filter(m => m.id !== id); UI.monthId = null; },
    'add-theme': () => { const n = themesOf(UI.monthId).length + 1; S.themes.push({ id: uid(), monthId: UI.monthId, week: n, name: 'NEW THEME WEEK', goal: '', prepared: {}, tryHome: '' }); },
    'del-theme': () => { if (!confirm('Remove this theme and its sessions?')) return false; const sids = S.sessions.filter(s => s.themeId === id).map(s => s.id); sids.forEach(s => delete S.obs[s]); S.sessions = S.sessions.filter(s => s.themeId !== id); S.themes = S.themes.filter(t => t.id !== id); },
    'add-session': () => { const d = $('#new-session-date').value || todayISO(); const s = { id: uid(), themeId: UI.themeId, date: d }; S.sessions.push(s); UI.sessionId = s.id; childrenIn(UI.monthId).forEach(c => ensureObs(s.id, c.id)); },
    'del-session': () => { if (!confirm('Delete this session and its observations?')) return false; delete S.obs[id]; S.sessions = S.sessions.filter(s => s.id !== id); UI.sessionId = null; },
    'lv': () => { const [sid, cid] = el.dataset.key.split('|'); const o = ensureObs(sid, cid); const cur = Number(o.levels[el.dataset.s]); o.levels[el.dataset.s] = cur === Number(el.dataset.v) ? '' : Number(el.dataset.v); },
    'chip': () => { const [sid, cid] = el.dataset.key.split('|'); const o = ensureObs(sid, cid); o.chips = o.chips || []; const v = el.dataset.v; o.chips = o.chips.includes(v) ? o.chips.filter(x => x !== v) : o.chips.concat(v); },
    'open-report': () => { UI.childId = id; UI.view = 'reports'; },
    'pick-child': () => { UI.childId = id; },
    'generate': () => { const r = getReport(UI.childId, UI.monthId); if (r && r.generated && (r.strengths || r.comments) && !confirm('Replace the current Strengths and Comments with a new draft?')) return false; generateDraft(UI.childId, UI.monthId); toast('Draft generated from observations. Please review and edit.'); },
    'status': () => { const r = ensureReport(UI.childId, UI.monthId); if (el.dataset.v === 'approved' && checks(UI.childId, UI.monthId).some(x => x.t === 'warn') && !confirm('Some checks still have warnings. Approve anyway?')) return false; r.status = el.dataset.v; },
    'print-one': () => { printReports([[UI.childId, UI.monthId]]); return false; },
    'print-approved': () => { const list = childrenIn(UI.monthId).filter(c => (getReport(c.id, UI.monthId) || {}).status === 'approved').map(c => [c.id, UI.monthId]); printReports(list); return false; },
    'zoom': () => { UI.previewScale = Math.min(1, Math.max(0.4, UI.previewScale + Number(el.dataset.v))); },
    'preset': () => { S.design.colors = Object.assign({}, PRESETS[el.dataset.v].colors); S.design.preset = el.dataset.v; },
    'design-reset': () => { if (!confirm('Reset all design settings to default?')) return false; S.design = defaultDesign(); },
    'logo-reset': () => { S.settings.logo = window.DEFAULT_LOGO || ''; },
    'add-sig': () => { S.settings.signatories.push({ name: '', role: '' }); },
    'del-sig': () => { S.settings.signatories.splice(Number(el.dataset.v), 1); },
    'refresh': () => { refreshFromSheet(); return false; },
    'export': () => { const blob = new Blob([JSON.stringify(S, null, 1)], { type: 'application/json' }); const aEl = document.createElement('a'); aEl.href = URL.createObjectURL(blob); aEl.download = `playtrack-backup-${todayISO()}.json`; aEl.click(); return false; },
    'load-sample': () => { if (!confirm('Replace ALL current data with sample data?')) return false; S = sampleState(); UI.monthId = null; UI.childId = null; },
    'clear-all': () => { if (!confirm(REMOTE ? 'Delete ALL data in the Google Sheet for everyone? This cannot be undone here (use the Sheet\'s version history to recover).' : 'Delete ALL data in this browser? Export a backup first if you need it.')) return false; S = emptyState(); UI.monthId = null; UI.childId = null; },
  };
  if (!acts[a]) return;
  const r = acts[a]();
  if (r === false) return;
  save(); render();
});
function addDays(iso, n) { const d = parseD(iso) || new Date(); d.setDate(d.getDate() + n); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }

// Images are kept small: a Google Sheets cell holds at most 50,000 characters.
const MAX_IMG_CHARS = 38000;
function readImage(file, maxSide, cb, keepPng) {
  const fr = new FileReader();
  fr.onload = () => {
    const img = new Image();
    img.onload = () => {
      let side = maxSide, url = '';
      for (let tries = 0; tries < 8; tries++) {
        const scale = Math.min(1, side / Math.max(img.width, img.height));
        const cv = document.createElement('canvas'); cv.width = Math.round(img.width * scale); cv.height = Math.round(img.height * scale);
        const ctx = cv.getContext('2d');
        if (!keepPng || tries > 0) { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height); }
        ctx.drawImage(img, 0, 0, cv.width, cv.height);
        url = keepPng && tries === 0 ? cv.toDataURL('image/png') : cv.toDataURL('image/jpeg', 0.8);
        if (url.length <= MAX_IMG_CHARS) break;
        side = Math.round(side * 0.8);
      }
      cb(url);
    };
    img.src = fr.result;
  };
  fr.readAsDataURL(file);
}
function handleUpload(el) {
  const f = el.files && el.files[0]; if (!f) return;
  const kind = el.dataset.upload;
  if (kind === 'photo') readImage(f, 260, url => { const c = getChild(el.dataset.id); if (c) { c.photo = url; save(); render(); } });
  else if (kind === 'logo') readImage(f, 400, url => { S.settings.logo = url; save(); render(); }, true);
  else if (kind === 'import') {
    const fr = new FileReader();
    fr.onload = () => {
      try { const data = JSON.parse(fr.result); if (!data || !Array.isArray(data.children)) throw new Error('bad'); if (!confirm('Replace ALL current data with this backup?')) return; S = migrate(data); UI.monthId = null; UI.childId = null; save(); render(); toast('Backup imported.'); }
      catch (err) { alert('This file is not a valid Playtrack backup.'); }
    };
    fr.readAsText(f);
  }
}

// ---------------------------------------------------------------- sample data (made-up children)
function sampleState() {
  const s = emptyState();
  const C = (fullName, nickname, pronoun, birthdate) => ({ id: uid(), fullName, nickname, pronoun, birthdate, program: 'Toddlers PlayTrack', start: '2026-02-09', end: '2026-07-22', photo: '' });
  const mia = C('Mia R. Dela Cruz', 'Mia', 'she', '2023-10-02'), leo = C('Leo A. Santos', 'Leo', 'he', '2023-06-15'), ana = C('Ana Marie P. Reyes', 'Ana', 'she', '2024-01-20');
  s.children = [mia, leo, ana];
  const feb = { id: uid(), label: 'Month 1 · Feb 9 – Mar 6, 2026', start: '2026-02-09', end: '2026-03-06' };
  const mar = { id: uid(), label: 'Month 2 · Mar 9 – Apr 3, 2026', start: '2026-03-09', end: '2026-04-03' };
  s.months = [feb, mar];
  const T = (monthId, week, name, goal, prepared, tryHome) => ({ id: uid(), monthId, week, name, goal, prepared, tryHome });
  const febT = T(feb.id, 1, 'Hello Playtrack Week', 'Feel safe and happy in our new classroom.', {
    DO: 'A hello routine where children hang their bags and choose a name card', CONNECT: 'Circle-time name games to meet new friends',
    TALK: 'Hello songs where children say their own names', EXPLORE: 'A discovery table with sensory bottles',
    MOVE: 'Stacking blocks and scooping sand', THINK: 'Matching shapes to their holes in a shape sorter' }, 'Sing a hello song every morning and let your child choose what to wear from two options.');
  const t1 = T(mar.id, 1, 'Flower Shop Week', 'Learn how flowers grow and practice being a little florist.', {
    DO: 'A flower shop corner where children made their own bouquet and tidied up after', CONNECT: 'Florist and customer role play using "please" and "thank you"',
    TALK: 'Real flowers for naming petal, stem, and leaf', EXPLORE: 'Mongo seeds and soil cups for planting', MOVE: 'Tongs for picking up petals', THINK: 'Baskets for sorting flowers by color and size' },
    'Grow mongo seeds on wet cotton and check them every morning. Play "flower shop" and take turns buying and selling. Sort socks or clothespins by color.');
  const t2 = T(mar.id, 2, 'All About Me Week', 'Get to know my body, my feelings, and my family.', {
    DO: 'Self-care stations for washing hands and putting on shoes', CONNECT: 'A pretend kitchen for "cooking" for the baby doll',
    TALK: 'Feelings cards for naming happy, sad, and angry faces', EXPLORE: 'Playdough for making a self-portrait', MOVE: 'The "Head, Shoulders, Knees and Toes" action song', THINK: 'Emotion cards for matching pairs' },
    'Make faces in a mirror and name the feeling. Let your child put on slippers alone first. Look at family photos and ask "Who is this?"');
  const t3 = T(mar.id, 3, 'Movie Theater Week', 'Listen to stories, use imagination, and act out simple roles.', {
    DO: 'A mini cinema with cushions for watching a short film and tidying up after', CONNECT: 'A ticket booth for taking turns as seller and audience',
    TALK: 'A big-book story with "Who? What happened?" questions', EXPLORE: 'Costumes for acting out a scene', MOVE: 'Paper for crumpling into "popcorn"', THINK: 'Character-and-shadow matching cards' },
    'Read a picture book and ask "What is he doing?" Make paper tickets for a family "movie." Crumple newspaper into balls and toss them into a basket.');
  const t4 = T(mar.id, 4, "Doctor's Clinic Week", 'Learn healthy habits and how to care for others.', {
    DO: 'A hand-washing station for the 2-step "wash, then dry" routine', CONNECT: 'A pretend clinic with toy stethoscopes for taking turns as doctor and patient',
    TALK: 'New words: doctor, medicine, bandage', EXPLORE: 'Colored water and droppers for mixing "medicine"', MOVE: 'Tweezers and pompoms', THINK: 'Body-part cards for matching' },
    'Practice "wash, then dry" before meals. Let your child be teddy\'s doctor and ask "Where does it hurt?" Pick up cotton balls with a clothespin.');
  s.themes = [febT, t1, t2, t3, t4];
  const sess = (themeId, date) => { const x = { id: uid(), themeId, date }; s.sessions.push(x); return x; };
  const put = (session, child, o) => { s.obs[session.id] = s.obs[session.id] || {}; s.obs[session.id][child.id] = Object.assign({ present: true, levels: {}, notes: {}, chips: [], language: '', general: '', internal: '' }, o); };
  const L = a => ({ DO: a[0], CONNECT: a[1], TALK: a[2], EXPLORE: a[3], MOVE: a[4], THINK: a[5] });
  // Month 1 (baseline)
  ['2026-02-10', '2026-02-17', '2026-02-24'].forEach(d => { const x = sess(febT.id, d);
    put(x, mia, { levels: L([2, 2, 2, 3, 2, 3]), chips: ['Cried at drop-off', 'Played beside others'] });
    put(x, leo, { levels: L([3, 2, 3, 2, 3, 2]), chips: ['Happy entry'] });
    put(x, ana, { levels: L([2, 1, 2, 2, 2, 2]), chips: ['Guardian stayed inside', 'Played alone'] }); });
  // Month 2
  const m = [[t1, '2026-03-10'], [t1, '2026-03-12'], [t2, '2026-03-17'], [t2, '2026-03-19'], [t3, '2026-03-24'], [t3, '2026-03-26'], [t4, '2026-03-31'], [t4, '2026-04-02']];
  m.forEach(([t, d], i) => { const x = sess(t.id, d);
    if (t === t3) put(x, mia, { present: false });
    else put(x, mia, { levels: L([3, 2, i > 1 ? 3 : 2, 3, i > 1 ? 3 : 2, 4]), chips: i === 0 ? ['Waved goodbye', 'Joined circle time'] : i === 6 ? ['First 2-word phrase', 'Calmed with a hug or song'] : ['Played beside others', 'Needed 1 reminder'],
      notes: i === 0 ? { DO: 'Put the leftover flowers back in the basket on her own after making her bouquet', THINK: 'Sorted flowers into red, yellow, and pink baskets without help and showed a friend where the pink ones go', CONNECT: 'Waiting for the toy cash register is still hard; she waits after one reminder' }
        : i === 6 ? { TALK: 'Now uses 2-word phrases; said "Okay na, teddy" while putting a bandage on the bear', MOVE: 'Picked up 4 pompoms with tweezers on her own; last month she used her whole hand', EXPLORE: 'Asked "What\'s that?" when she saw the stethoscope' } : {},
      language: i === 6 ? 'Okay na, teddy' : '', general: i === 6 ? 'She cared for the teddy bear for almost ten minutes, checking its heartbeat and putting on a bandage.' : '' });
    put(x, leo, { levels: L([3, 3, 3, i > 4 ? 4 : 3, 4, 3]), chips: ['Played with a friend', i === 2 ? 'Helped or comforted a friend' : 'Joined circle time'],
      notes: i === 1 ? { MOVE: 'Climbed and jumped off the low step with two feet', CONNECT: 'Invited a friend to buy flowers from his shop' } : i === 5 ? { EXPLORE: 'Tried every costume and made up a story about a lion' } : {} });
    put(x, ana, { levels: L([2, 2, 2, 3, 2, 3]), chips: ['Needed time to settle', 'Watched circle time'], notes: i === 3 ? { EXPLORE: 'Made a playdough face and added hair with a fork', THINK: 'Matched happy and sad cards correctly' } : {} });
  });
  s.reports[`${mia.id}|${mar.id}`] = {
    strengths: 'Sorting: sorted flowers into red, yellow, and pink baskets on her own, and showed a friend where the pink ones go.\nLanguage: now uses 2-word phrases. While caring for the teddy bear, she said "Okay na, teddy."\nIndependence: puts materials back in the basket after an activity without being asked.',
    comments: 'This month, Mia has grown more confident in class. She now waves goodbye to her yaya at the door and joins the "Hello Song" every session. Mia loves hands-on activities. During Doctor\'s Clinic Week she cared for the teddy bear for almost ten minutes, checking its heartbeat and putting on a bandage. She also picked up four pompoms with tweezers on her own, where before she used her whole hand. Waiting for her turn is still hard when a friend has the toy she wants, but she waits after one reminder. In class we practice "my turn, your turn" with a short song. At home, you can roll a ball back and forth saying "Mia\'s turn… Mommy\'s turn," and praise her each time she waits.',
    levels: {}, status: 'checked', dateReported: '2026-04-06', generated: true };
  return s;
}

// ---------------------------------------------------------------- start
if (REMOTE) {
  S = emptyState();
  renderNav();
  $('#view').innerHTML = '<div class="card hint">Loading data from Google Sheets…</div>';
  remoteLoad(render);
  // pick up other teachers' changes when coming back to the tab
  document.addEventListener('visibilitychange', () => { if (!document.hidden && Date.now() - lastLoad > 120000 && SYNC.state === 'saved') refreshFromSheet(); });
} else {
  S = load();
  render();
}
})();
