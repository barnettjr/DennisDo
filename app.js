/* DennisDo — personal to-do app. No server: data lives on-device and syncs through
   a private Google Drive app-data file. Reminders can mirror to Google Calendar. */
(() => {
'use strict';
const APP_VERSION = '2026.12.22-b'; // shown in Settings so you can confirm which version a device is running
const P = window.DD_Parse;
const LSX = (() => { // localStorage with in-memory fallback (sandboxed frames can block storage)
  const mem = {}; let ok = true;
  try { window.localStorage.setItem('_t', '1'); window.localStorage.removeItem('_t'); } catch { ok = false; }
  return { getItem: k => { try { return ok ? window.localStorage.getItem(k) : (k in mem ? mem[k] : null); } catch { return mem[k] ?? null; } },
           setItem: (k, v) => { try { if (ok) return window.localStorage.setItem(k, v); } catch {} mem[k] = String(v); },
           removeItem: k => { try { if (ok) return window.localStorage.removeItem(k); } catch {} delete mem[k]; } };
})();

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
// Turn URLs and e-mail addresses in plain text into links (text is escaped first).
const linkify = s => esc(s).replace(/(https?:\/\/[^\s<]+|www\.[^\s<]+|[\w.+-]+@[\w-]+(?:\.[\w-]+)*\.[A-Za-z]{2,})/g, m => {
  const t = (m.match(/(?:[.,;:!?)\]]|&quot;|&#39;)+$/) || [''])[0], u = t ? m.slice(0, -t.length) : m;
  const href = /^https?:/i.test(u) ? u : /@/.test(u) && !/^www\./i.test(u) ? 'mailto:' + u : 'https://' + u;
  return `<a href="${href}" target="_blank" rel="noopener noreferrer" title="${href}">${/^https?:/i.test(u) ? shortUrl(u, 60) : u}</a>${t}`;
});
// "https://outlook.office.com/mail/MBX%3Abc8…/applink/…" -> "outlook.office.com/mail/MBX%3Abc8…"
function shortUrl(u, n) { const x = u.replace(/^https?:\/\/(www\.)?/i, '').replace(/\/$/, ''); return x.length > n ? x.slice(0, n - 1) + '…' : x; }
function linkLabel(u) {
  let h = ''; try { h = new URL(u).hostname.replace(/^www\./, ''); } catch { return 'Link'; }
  const L = [[/teams\.(microsoft|live)\.com/, 'Teams'], [/zoom\.us$/, 'Zoom'], [/meet\.google\.com/, 'Google Meet'], [/webex\.com/, 'Webex'], [/outlook\.(office|live)\.com|office365\.com/, /\/mail\//.test(u) ? 'Outlook email' : /calendar/.test(u) ? 'Outlook calendar' : 'Outlook'],
    [/sharepoint\.com/, 'SharePoint'], [/onedrive|1drv\.ms/, 'OneDrive'], [/docs\.google\.com/, 'Google Docs'], [/drive\.google\.com/, 'Google Drive'], [/github\.com/, 'GitHub'], [/servicenow|service-now/, 'ServiceNow'], [/atlassian|jira/, 'Jira']];
  const m = L.find(([re]) => re.test(h)); return m ? m[1] : h;
}
/* Links found in a task's text are remembered on the task, so they stay even if the text is deleted. Only the × on the link removes one. */
function captureLinks(t, ...texts) {
  let ch = false; const have = new Set((t.links || []).map(x => x.u)), gone = new Set(t.nolinks || []);
  texts.forEach(txt => taskLinks({ title: '', notes: txt, steps: [] }, true).forEach(l => { if (l.src === 'join' || have.has(l.url) || gone.has(l.url)) return; (t.links = t.links || []).push({ type: 'note', d: '', u: l.url }); have.add(l.url); ch = true; }));
  return ch;
}
function taskLinks(t, raw) {
  const seen = new Set(), out = [];
  const add = (u, src) => { u = u.replace(/(?:[.,;:!?)\]]|&quot;|&#39;)+$/, ''); if (!/^https?:/i.test(u)) u = 'https://' + u; if (seen.has(u)) return; seen.add(u); out.push({ url: u, label: linkLabel(u), src }); };
  if (t.meeting && t.meeting.link) add(t.meeting.link, 'join');
  [[t.title, 't'], [t.notes, 'n'], ...(t.steps || []).map(x => [x.t, 's'])].forEach(([txt, sr]) => (String(txt || '').match(/https?:\/\/[^\s<>"]+|www\.[^\s<>"]+/gi) || []).forEach(u => add(u, sr)));
  if (raw) return out;
  const gone = new Set(t.nolinks || []); (t.links || []).forEach(l => { if (l && l.type === 'note' && /^https?:\/\//i.test(l.u) && !seen.has(l.u)) { seen.add(l.u); out.push({ url: l.u, label: linkLabel(l.u), src: 'k' }); } });
  return out.filter(l => l.src === 'join' || !gone.has(l.url));
}
const linksHTML = ls => ls.map(l => `<div class="lrow"><a href="${esc(l.url)}" target="_blank" rel="noopener noreferrer" title="${esc(l.url)}"><b>${esc(l.src === 'join' ? 'Join · ' + l.label : l.label)}</b><span>${esc(shortUrl(l.url, 70))}</span></a><button class="btn sm" data-copy="${esc(l.url)}" title="Copy link">Copy</button>${l.src !== 'join' ? `<button class="lkx" data-rmnote="${esc(l.url)}" title="Remove this link" aria-label="Remove link">×</button>` : ''}</div>`).join('');
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
/* line icons (inline SVG, take the surrounding text colour) */
const ICP = {
  bulb: '<path d="M15 14c.2-1 .7-1.7 1.5-2.5 1-.9 1.5-2.2 1.5-3.5A6 6 0 0 0 6 8c0 1 .2 2.2 1.5 3.5.7.7 1.3 1.5 1.5 2.5"/><path d="M9 18h6M10 22h4"/>',
  x: '<path d="M18 6 6 18M6 6l12 12"/>',
  users: '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>',
  cal: '<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/>',
  calev: '<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/><path d="M12 16h.01" stroke-width="3"/>',
  clock: '<circle cx="12" cy="12" r="10"/><path d="M12 6v6l4 2"/>',
  bell: '<path d="M6 8a6 6 0 0 1 12 0c0 7 3 9 3 9H3s3-2 3-9"/><path d="M10.3 21a1.94 1.94 0 0 0 3.4 0"/>',
  pin: '<path d="M20 10c0 6-8 12-8 12S4 16 4 10a8 8 0 0 1 16 0"/><circle cx="12" cy="10" r="3"/>',
  user: '<path d="M19 21v-2a4 4 0 0 0-4-4H9a4 4 0 0 0-4 4v2"/><circle cx="12" cy="7" r="4"/>',
  link: '<path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/>',
  mail: '<rect x="2" y="4" width="20" height="16" rx="2"/><path d="m22 7-10 6L2 7"/>',
  note: '<path d="M15.5 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V8.5L15.5 3Z"/><path d="M15 3v6h6"/>',
  sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/>',
  star: '<path d="m12 2 3.09 6.26L22 9.27l-5 4.87 1.18 6.88L12 17.77l-6.18 3.25L7 14.14 2 9.27l6.91-1.01L12 2z"/>',
  search: '<circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>',
  dash: '<rect x="3" y="3" width="7" height="9" rx="1"/><rect x="14" y="3" width="7" height="5" rx="1"/><rect x="14" y="12" width="7" height="9" rx="1"/><rect x="3" y="16" width="7" height="5" rx="1"/>',
  list: '<path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/>',
  cdone: '<circle cx="12" cy="12" r="10"/><path d="m9 12 2 2 4-4"/>',
  arch: '<rect x="2" y="3" width="20" height="5" rx="1"/><path d="M4 8v11a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8"/><path d="M10 12h4"/>',
  rep: '<path d="M15.5 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V8.5L15.5 3Z"/><path d="M15 3v6h6"/><path d="M8 13h8M8 17h8"/>',
  cog: '<path d="M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2z"/><circle cx="12" cy="12" r="3"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  sparkles: '<path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9z"/><path d="M19 15l.7 1.8 1.8.7-1.8.7L19 20l-.7-1.8-1.8-.7 1.8-.7z"/>',
  listplus: '<path d="M11 12H3M16 6H3M16 18H3M18 9v6M21 12h-6"/>',
  cloud: '<path d="M17.5 19H9a7 7 0 1 1 6.71-9h1.79a4.5 4.5 0 1 1 0 9Z"/>',
  cloudok: '<path d="M17.5 19H9a7 7 0 1 1 6.71-9h1.79a4.5 4.5 0 1 1 0 9Z"/><path d="m9 13 2 2 4-4"/>',
  cloudoff: '<path d="m2 2 20 20"/><path d="M5.78 5.78A7 7 0 0 0 9 19h8.5a4.5 4.5 0 0 0 1.31-.2"/><path d="M21.53 16.5A4.5 4.5 0 0 0 17.5 10h-1.79A7 7 0 0 0 10 5"/>',
  cloudbad: '<path d="M17.5 19H9a7 7 0 1 1 6.71-9h1.79a4.5 4.5 0 1 1 0 9Z"/><path d="M12 9v4M12 16h.01"/>',
  drive: '<path d="M12 10l-6 10l-3-5l6-10z"/><path d="M9 15h12l-3 5H6"/><path d="M15 15l-6-10h6l6 10z"/>',
  calo: '<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/><circle cx="12" cy="16" r="2.3"/>',
  proj: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
  chev: '<path d="m9 6 6 6-6 6"/>',
  flag: '<path d="M5 21V4"/><path d="M5 4h12l-2 4 2 4H5"/>',
  alert: '<circle cx="12" cy="12" r="9"/><path d="M12 8v4"/><path d="M12 16h.01"/>',
  refresh: '<path d="M21 12a9 9 0 0 0-9-9 9.75 9.75 0 0 0-6.74 2.74L3 8"/><path d="M3 3v5h5"/><path d="M3 12a9 9 0 0 0 9 9 9.75 9.75 0 0 0 6.74-2.74L21 16"/><path d="M16 16h5v5"/>',
  moon: '<path d="M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z"/>',
  contrast: '<circle cx="12" cy="12" r="10"/><path d="M12 18a6 6 0 0 0 0-12z"/>',
  ext: '<path d="M15 3h6v6M10 14 21 3M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/>',
  chat: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>',
  eye: '<path d="M2 12s3.6-7 10-7 10 7 10 7-3.6 7-10 7S2 12 2 12"/><circle cx="12" cy="12" r="3"/>',
  eyeoff: '<path d="M9.88 9.88a3 3 0 1 0 4.24 4.24"/><path d="M10.73 5.08A10.43 10.43 0 0 1 12 5c7 0 10 7 10 7a13.16 13.16 0 0 1-1.67 2.68"/><path d="M6.61 6.61A13.53 13.53 0 0 0 2 12s3 7 10 7a9.74 9.74 0 0 0 5.39-1.61"/><path d="M2 2l20 20"/>'
};
const IC = (n, cls = '') => `<svg class="ic ${cls}" viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICP[n]}</svg>`;
const uid = () => { const a = new Uint8Array(6); crypto.getRandomValues(a); return [...a].map(b => b.toString(16).padStart(2, '0')).join(''); };
const p2 = n => String(n).padStart(2, '0');
const ymd = P.ymd;
const todayStr = () => ymd(new Date());
const addDaysStr = (s, n) => ymd(P.addDays(dateOf(s), n));
const dateOf = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const DAY = 864e5;

/* ================= state ================= */
const LS_DB = 'dennisdo.db.v1', LS_SET = 'dennisdo.settings.v1', LS_FIRED = 'dennisdo.fired.v1', LS_CAL = 'dennisdo.calmap.v1', LS_GT = 'dennisdo.gtasks.v1';
const DEF_PREFS = {
  steps: ['Review the agenda and what I want out of it', 'Check related open tasks', 'Write down questions / decisions needed', 'Confirm join link or room'],
  name: 'Dennis', remind: 0, meetingRemind: 30, defaultTime: '09:00', style: 'classic', workColor: '#D85A30', persColor: '#378ADD', avail: null, updated: 0
};
const COLORS = ['#2563eb', '#16a34a', '#d97706', '#dc2626', '#9333ea', '#0891b2', '#db2777', '#65a30d'];
/* Work / personal stripe: a list that is included in the Weekly report is Work, a list that is unticked there is Personal */
const listKind = l => (l && l.noReport ? 'p' : 'w');
const kindOf = t => listKind(listById(t.list));
const assignable = () => { const a = lists().filter(l => !l.cal); return a.length ? a : lists(); }; // Google calendar lists can't receive tasks
const kindName = k => (k === 'p' ? 'Personal' : 'Work');
const HEX = /^#[0-9a-f]{6}$/i;
const kindColor = k => { const c = k === 'p' ? db.prefs.persColor : db.prefs.workColor; return HEX.test(c || '') ? c : (k === 'p' ? '#378ADD' : '#D85A30'); };
/* list dot colours: shades of the Work / Personal colour (can be turned off in Settings → Personalization) */
const shadeOn = () => db.prefs.shades !== false;
function hexHsl(h) { const n = parseInt(h.slice(1), 16), r = (n >> 16 & 255) / 255, g = (n >> 8 & 255) / 255, b = (n & 255) / 255, mx = Math.max(r, g, b), mn = Math.min(r, g, b), d = mx - mn; let H = 0; if (d) H = mx === r ? ((g - b) / d + (g < b ? 6 : 0)) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; const L = (mx + mn) / 2; return [H * 60, d ? d / (1 - Math.abs(2 * L - 1)) : 0, L]; }
function hslHex(H, S, L) { const a = S * Math.min(L, 1 - L), f = n => { const k = (n + H / 30) % 12; return Math.round(255 * (L - a * Math.max(-1, Math.min(k - 3, 9 - k, 1)))).toString(16).padStart(2, '0'); }; return '#' + f(0) + f(8) + f(4); }
function lcol(l) {
  if (!l) return '';
  if (!shadeOn() || !l.id) return l.color || '';
  const k = listKind(l), pool = db.lists.filter(x => !x.deleted && listKind(x) === k), i = pool.findIndex(x => x.id === l.id), n = pool.length;
  if (i < 0 || n < 2) return kindColor(k);
  const [H, S, L0] = hexHsl(kindColor(k)), base = Math.max(.4, Math.min(.58, L0)), span = Math.min(.4, .06 * (n - 1)), L = base - span / 2 + span * i / (n - 1);
  return hslHex(H, S, Math.max(.2, Math.min(.8, L)));
}
function listOpts(sel, keep) {
  const pool = lists().filter(l => !l.cal || l.id === keep || l.id === sel);
  return ['w', 'p'].map(k => { const a = pool.filter(l => listKind(l) === k), c = kindColor(k); return a.length ? `<optgroup label="● ${kindName(k)}" style="color:${c}">${a.map(l => `<option value="${l.id}" style="color:${lcol(l)}" ${l.id === sel ? 'selected' : ''}>● ${esc(l.name)}</option>`).join('')}</optgroup>` : ''; }).join('');
}
const jget = (k, d) => { try { return JSON.parse(LSX.getItem(k)) ?? d; } catch { return d; } };
let db = jget(LS_DB, null) || { lists: [{ id: 'tasks', name: 'Tasks', color: COLORS[0], updated: 1 }], tasks: [], prefs: { ...DEF_PREFS } };
db.prefs = { ...DEF_PREFS, ...(db.prefs || {}) };
db.projects = db.projects || [];
let settings = { theme: 'auto', clientId: '', calendar: true, gtasks: false, calIn: false, cinErr: '', cinLast: 0, calList: [], gtErr: '', gtLast: 0, driveLast: 0, driveErr: '', calLast: 0, calErr: '', gConnected: false, fileId: '', lastSync: 0, ...jget(LS_SET, {}) };
const persist = () => { LSX.setItem(LS_DB, JSON.stringify(db)); };
const saveSettings = () => LSX.setItem(LS_SET, JSON.stringify(settings));

const userName = () => (db.prefs.name || '').trim() || 'Dennis';
const appName = () => userName() + 'Do';
const setTitle = () => { document.title = appName(); };
const live = () => db.tasks.filter(t => !t.deleted);
const byId = id => db.tasks.find(t => t.id === id);
const listById = id => db.lists.find(l => l.id === id && !l.deleted) || db.lists.find(l => !l.deleted);
const lists = () => db.lists.filter(l => !l.deleted);

const calLink = t => { const m = t.meeting || {}; if (m.cal) return m.cal; const d = t.due ? t.due.split('-') : null; return d ? `https://calendar.google.com/calendar/u/0/r/day/${d[0]}/${+d[1]}/${+d[2]}` : 'https://calendar.google.com/'; };
const isRO = t => { if (!t || !t.ce) return false; const l = db.lists.find(x => x.id === t.list); return !!(l && l.ro); }; // from a read-only Google calendar
function newTask(o = {}) {
  const now = Date.now();
  return { id: uid(), title: '', notes: '', list: assignable()[0].id, due: '', time: '', remind: null, repeat: '', priority: 0, star: false, myDay: false,
    done: false, doneAt: 0, steps: [], tags: [], meeting: null, source: '', created: now, updated: now, ...o };
}
function touch(t) { t.updated = Date.now(); }
function commit(opts = {}) { persist(); if (!opts.quiet) render(); scheduleSync(); }

/* ================= helpers ================= */
function dueDT(t) {
  if (!t.due) return null;
  const [y, m, d] = t.due.split('-').map(Number);
  const [h, mi] = (t.time || db.prefs.defaultTime || '09:00').split(':').map(Number);
  return new Date(y, m - 1, d, h, mi);
}
const fmtTime = s => { if (!s) return ''; const [h, m] = s.split(':').map(Number); return ((h + 11) % 12 + 1) + (m ? ':' + p2(m) : '') + (h < 12 ? ' AM' : ' PM'); };
function fmtDay(s) {
  const t = todayStr();
  if (s === t) return 'Today';
  if (s === addDaysStr(t, 1)) return 'Tomorrow';
  if (s === addDaysStr(t, -1)) return 'Yesterday';
  const d = dateOf(s);
  return d.toLocaleDateString(undefined, { weekday: 'short', month: 'short', day: 'numeric', ...(d.getFullYear() !== new Date().getFullYear() ? { year: 'numeric' } : {}) });
}
const doneDay = t => ymd(new Date(t.doneAt));
const fmtDoneAt = t => t.doneAt ? fmtDay(doneDay(t)) + ', ' + new Date(t.doneAt).toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' }) : '';
const fmtDT = d => d.toLocaleString(undefined, { weekday: 'short', month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' });
function countdown(ms) {
  const m = Math.round(ms / 60000), pl = (n, w) => n + ' ' + w + (n === 1 ? '' : 's');
  if (m < 1) return 'now';
  if (m < 60) return 'in ' + m + ' min';
  const h = Math.floor(m / 60);
  if (h < 24) return 'in ' + h + 'h' + (m % 60 ? ' ' + m % 60 + 'm' : '');
  const d = Math.floor(m / 1440), rh = h - d * 24;
  if (d < 3) return 'in ' + pl(d, 'day') + (rh ? ' ' + rh + 'h' : '');
  if (d < 14) return 'in ' + pl(d, 'day');
  if (d < 60) { const w = Math.floor(d / 7), rd = d - w * 7; return 'in ' + pl(w, 'week') + (rd ? ' ' + pl(rd, 'day') : ''); }
  if (d < 365) { const mo = Math.floor(d / 30.44); return 'in ' + pl(mo, 'month'); }
  const y = Math.floor(d / 365), mo = Math.floor((d - y * 365) / 30.44); return 'in ' + pl(y, 'year') + (mo ? ' ' + pl(mo, 'month') : '');
}
// live label for a meeting: counts down to the start, then to the end, then "ended"
function meetCD(st, en) {
  const now = Date.now(), a = +new Date(st), b = en ? +new Date(en) : 0;
  if (a > now) return countdown(a - now);
  if (b > now) return 'happening now · ends ' + countdown(b - now);
  return 'ended';
}
const tickCountdowns = () => document.querySelectorAll('[data-cds]').forEach(el => { el.textContent = meetCD(el.dataset.cds, el.dataset.cde); });
function toast(msg, action) {
  const el = $('#toast'); el.innerHTML = esc(msg) + (action ? `<button>${esc(action.label)}</button>` : '');
  if (action) $('button', el).onclick = () => { action.fn(); el.classList.remove('on'); };
  el.classList.add('on'); clearTimeout(toast.t); toast.t = setTimeout(() => el.classList.remove('on'), action ? 6000 : 2600);
}

/* ================= task operations ================= */
function stepDue(rep, d) {
  if (rep === 'daily') return P.addDays(d, 1);
  if (rep === 'weekly') return P.addDays(d, 7);
  if (rep === 'monthly') return new Date(d.getFullYear(), d.getMonth() + 1, d.getDate());
  if (rep === 'yearly') return new Date(d.getFullYear() + 1, d.getMonth(), d.getDate());
  let x = P.addDays(d, 1); while (x.getDay() === 0 || x.getDay() === 6) x = P.addDays(x, 1); return x; // weekdays
}
function nextDue(t) { // next occurrence strictly after the old date, and never in the past
  const today = P.sod(new Date()); let x = stepDue(t.repeat, dateOf(t.due)), g = 0;
  while (x < today && g++ < 800) x = stepDue(t.repeat, x);
  return ymd(x);
}
function toggleDone(id) {
  const t = byId(id); if (!t) return;
  if (!t.done) {
    t.done = true; t.doneAt = Date.now(); touch(t);
    if (t.repeat && t.due) {
      const nt = newTask({ ...t, id: uid(), done: false, doneAt: 0, due: nextDue(t), gt: '', ce: '', ad: false, steps: t.steps.map(s => ({ t: s.t, done: false })), meeting: null, created: Date.now(), updated: Date.now() });
      db.tasks.push(nt); toast('Done — next one: ' + fmtDay(nt.due));
    } else toast('Task completed', { label: 'Undo', fn: () => { t.done = false; t.doneAt = 0; touch(t); commit(); } });
  } else { t.done = false; t.doneAt = 0; touch(t); }
  commit();
}
function deleteTask(id) {
  const t = byId(id); if (!t) return; t.deleted = true; touch(t); closeDrawer(); commit();
  toast('Task deleted', { label: 'Undo', fn: () => { t.deleted = false; touch(t); commit(); } });
}
function addTasks(parsedList, defaults = {}) {
  const made = [];
  parsedList.forEach(p => {
    if (!p.title) return;
    let list = defaults.list;
    if (p.listName) {
      const norm = x => x.toLowerCase().replace(/[^a-z0-9]/g, '');
      let l = lists().find(l => norm(l.name) === norm(p.listName));
      if (!l) { l = { id: uid(), name: p.listName.replace(/\b\w/g, c => c.toUpperCase()), color: COLORS[lists().length % COLORS.length], updated: Date.now() }; db.lists.push(l); }
      list = l.id;
    }
    if (list && (listById(list) || {}).cal) list = null; // calendar lists are read-only for tasks
    const t = newTask({ title: p.title, due: p.due, time: p.time, priority: p.priority, tags: p.tags, repeat: p.repeat, done: !!p.done,
      list: list || assignable()[0].id, remind: p.due ? (p.remind ?? db.prefs.remind) : null, doneAt: p.done ? Date.now() : 0,
      ...(p.steps && p.steps.length ? { steps: p.steps.map(s => ({ t: s.t, done: !!s.done })) } : {}), ...(p.notes ? { notes: p.notes } : {}), ...(p.extra || {}) });
    db.tasks.push(t); made.push(t);
  });
  commit(); return made;
}

/* ================= routing & views ================= */
let q = '';
let openId = null;
let curHash = (location.hash || '').startsWith('#/') ? location.hash : '#/dash';
const rs = u => { try { history.replaceState(null, '', u); } catch {} };
function navTo(h) { curHash = '#/' + h; try { location.hash = curHash; } catch {} render(); }
const route = () => (curHash.replace(/^#\/?/, '') || 'dash').split('/');
const VIEWS = [['search', 'Search', 'search'], ['dash', 'Dashboard', 'dash'], ['today', 'Today', 'sun'], ['important', 'Important', 'star'], ['planned', 'Planned', 'calev'], ['all', 'All tasks', 'list'], ['done', 'Completed', 'cdone'], ['archive', 'Archive', 'arch'], ['report', 'Weekly report', 'rep'], ['avail', 'Availability', 'clock']];

function counts() {
  const td = todayStr(), open = live().filter(t => !t.done && !t.ce);
  return { today: open.filter(t => t.due === td || (t.due && t.due < td) || t.myDay).length, important: open.filter(t => t.star).length,
    planned: open.filter(t => t.due).length, all: open.length, archive: arcCache.length || '' };
}
function renderNav() {
  setTitle();
  const r = route()[0] + (route()[1] ? '/' + route()[1] : ''), c = counts();
  if (r !== navLast) { if (r.startsWith('project/')) projSec = null; navLast = r; }
  $('#side').innerHTML = `<h1>${esc(userName())}<span>Do</span></h1>` +
    VIEWS.map(([k, n, i]) => `<button class="nav ${r === k ? 'on' : ''}" data-go="${k}"><span>${IC(i)}</span>${n}${c[k] ? `<span class="n">${c[k]}</span>` : ''}</button>`).join('') +
    `<a class="nav" href="https://calendar.google.com/calendar/" target="_blank" rel="noopener noreferrer" title="Open Google Calendar in a new tab"><span>${IC('cal')}</span>Google Calendar<span class="n">${IC('ext')}</span></a>` +
    (projNav(r) || (`<div class="sep"></div><div class="sidelabel">Lists</div>` + ['w', 'p'].map(k => { const a = lists().filter(l => listKind(l) === k); return a.length ? `<div class="sgrp k${k}"><div class="sgl">${kindName(k)}</div>${a.map(l => `<button class="nav ${r === 'list/' + l.id ? 'on' : ''}" data-go="list/${l.id}"><span class="dot" style="background:${lcol(l)}"></span>${esc(l.name)}<span class="n">${live().filter(t => t.list === l.id && !t.done).length || ''}</span></button>`).join('')}</div>` : ''; }).join(''))) +
    `${projects().filter(p => !p.done).length && !listsOpen(r) ? '' : `<button class="nav" data-act="newlist"><span>${IC('plus')}</span>New list</button>`}${projects().filter(p => !p.done).length ? '' : `<button class="nav" data-act="newproj"><span>${IC('proj')}</span>New project</button>`}<div class="sep"></div>` +
    `<button class="nav ${r === 'settings' ? 'on' : ''}" data-go="settings"><span>${IC('cog')}</span>Settings &amp; sync</button>`;
  const tabs = [['dash', 'Home', 'dash'], ['today', 'Today', 'sun'], ['planned', 'Planned', 'calev'], ['lists', 'Lists', 'list'], ['settings', 'More', 'cog']];
  $('#tabs').innerHTML = tabs.map(([k, n, i]) => `<button class="${r === k || (k === 'lists' && (r.startsWith('list/') || r === 'all' || r === 'important' || r === 'done' || r === 'archive' || r === 'report' || r === 'avail' || r === 'projects' || r.startsWith('project/'))) ? 'on' : ''}" data-go="${k}"><b>${IC(i)}</b>${n}</button>`).join('');
}
function render() { applyTheme(); renderNav(); renderView(); renderSync(); if (openId) renderDrawer(); afterRender(); }

function taskRow(t, opts = {}) {
  const td = todayStr(), l = listById(t.list), od = t.due && t.due < td && !t.done;
  const steps = t.steps.length ? `<span>☑ ${t.steps.filter(s => s.done).length}/${t.steps.length}</span>` : '';
  const mk = opts.dash && ptMask(t);
  const due = t.due ? `<span class="${od ? 'od' : t.due === td ? 'td' : ''}">${t.meeting ? IC(isEv(t) ? 'calev' : 'users') + ' ' : ''}${fmtDay(t.due)}${t.time ? ' · ' + fmtTime(t.time) : ''}</span>` : '';
  return `<div class="t k${kindOf(t)} ${t.done ? 'done' : ''} p${t.priority}" data-open="${t.id}">
    <button class="ck" data-done="${t.id}" aria-label="Complete">✓</button>
    <div class="tb"><div class="ti">${mk ? '<span class="ptm">Personal task</span>' : opts.hl ? hl(t.title, opts.hl) : esc(t.title)}</div>${opts.snip ? `<div class="snip">${opts.snip}</div>` : ''}
      <div class="meta">${t.done && t.doneAt ? `<span style="color:var(--ok);font-weight:600">✓ Completed ${esc(fmtDoneAt(t))}</span>` : ''}${t.done ? '' : due}${mk ? '' : (t.repeat ? '<span>⟳ ' + t.repeat + '</span>' : '') + steps}${t.myDay && !opts.noDay ? '<span>' + IC('sun') + ' My Day</span>' : ''}${!mk && !t.done && wkList(t).length ? `<span class="wkmeta">${IC('clock')} ${wkMin(t) ? fmtMin(wkMin(t)) : 'worked on'}</span>` : ''}${mk ? '' : projChip(t, opts) + statusChip(t) + waitChip(t) + (opts.showList !== false && l ? `<span>● ${esc(l.name)}</span>` : '') + t.tags.map(x => `<span>@${esc(x)}</span>`).join('')}${t.remind != null && t.due && !t.done ? `<span>${IC('bell')}</span>` : ''}${mk ? '' : linkChips(t)}</div></div>
    ${opts.dash ? ptBtn(t) : ''}${!t.done && !t.ce && !t.meeting && !mk ? `<button class="st wkb" data-wk="${t.id}" aria-label="Worked on this" title="Worked on this today">${IC('clock')}</button>` : ''}<button class="st ${t.star ? 'on' : ''}" data-star="${t.id}" aria-label="Important">${t.star ? '★' : '☆'}</button></div>`;
}
/* links Google attaches to a task (a Keep note, an email, a chat message…) — read-only, shown as chips */
const lkInfo = l => { const ty = l.type || 'generic'; if (ty === 'keep_note') return [IC('note'), 'Keep note']; if (ty === 'email') return [IC('mail'), 'Email']; if (ty === 'chat_message') return [IC('chat'), 'Chat message']; let h = ''; try { h = new URL(l.u).hostname.replace(/^www\./, ''); } catch (e) {} return [IC('link'), l.d || h || 'Link']; };
const linkChips = (t, big) => (t.links || []).filter(l => l && l.type !== 'note' && /^https?:\/\//i.test(l.u)).map(l => { const [i, n] = lkInfo(l); const a = `<a class="lk ${big ? 'big' : ''}" href="${esc(l.u)}" target="_blank" rel="noopener noreferrer" title="${esc(l.d || n)}">${i} ${big ? 'Open ' + esc(n) : esc(n)}</a>`; return big ? `<span class="lkw">${a}<button class="lkx" data-rmlink="${esc(l.u)}" title="Remove this link" aria-label="Remove link">×</button></span>` : a; }).join('');
const group = (title, arr, cls = '') => arr.length ? `<div class="grp ${cls}">${title} · ${arr.length}</div><div class="card tg">${arr.map(t => taskRow(t)).join('')}</div>` : '';
const byDue = (a, b) => (a.due || '9').localeCompare(b.due || '9') || (a.time || '').localeCompare(b.time || '') || b.priority - a.priority || a.created - b.created;

function renderView() {
  const [r, arg] = route(), td = todayStr(), view = $('#view'), open = live().filter(t => !t.done && !t.ce);
  if (r !== 'dash') { evShow.clear(); syncOpen = false; }
  let h = '';
  if (r === 'search') {
    if ($('#sq')) { const sq = $('#sq'); if (sq.value !== q) sq.value = q; $('#sres').innerHTML = resultsHTML(); return; } // keep the input (and keyboard) alive on re-render
    h = viewSearch();
  } else if (r === 'dash') h = viewDash();
  else if (r === 'today') {
    const od = open.filter(t => t.due && t.due < td).sort(byDue), tt = open.filter(t => t.due === td || (t.myDay && !(t.due && t.due < td))).sort(byDue);
    h = `<h2 class="vt">Today</h2><p class="sub">${new Date().toLocaleDateString(undefined, { weekday: 'long', month: 'long', day: 'numeric' })}</p>` +
      group('Overdue', od, 'bad') + group('Today', tt) + (od.length + tt.length ? '' : '<div class="empty">Nothing due today. Add a task above, or star ☀ one into My Day.</div>');
  } else if (r === 'important') h = `<h2 class="vt">Important</h2><br>` + (open.filter(t => t.star).length ? `<div class="card tg">${open.filter(t => t.star).sort(byDue).map(t => taskRow(t)).join('')}</div>` : '<div class="empty">Star a task to see it here.</div>');
  else if (r === 'planned') {
    const w = addDaysStr(td, 7), items = open.filter(t => t.due).sort(byDue);
    h = `<h2 class="vt">Planned</h2>` + group('Overdue', items.filter(t => t.due < td), 'bad') + group('Today', items.filter(t => t.due === td)) + group('Tomorrow', items.filter(t => t.due === addDaysStr(td, 1))) +
      group('Next 7 days', items.filter(t => t.due > addDaysStr(td, 1) && t.due <= w)) + group('Later', items.filter(t => t.due > w)) + (items.length ? '' : '<div class="empty">No dated tasks.</div>');
  } else if (r === 'unscheduled') {
    const items = undated();
    h = `<h2 class="vt">Needs scheduling</h2><p class="sub">Open tasks with no due date, oldest first.</p>` + (items.length ? `<div class="card tg">${items.map(t => taskRow(t)).join('')}</div>` : '<div class="empty">Everything has a date.</div>');
  } else if (r === 'all') {
    h = `<h2 class="vt">All tasks</h2>` + lists().map(l => group(`<span style="color:${lcol(l)}">●</span> ${esc(l.name)}`, open.filter(t => t.list === l.id).sort(byDue))).join('') + (open.length ? '' : '<div class="empty">No open tasks 🎉</div>');
  } else if (r === 'list') {
    const l = listById(arg), items = live().filter(t => t.list === l.id);
    h = `<h2 class="vt" style="color:${lcol(l)}">${esc(l.name)}</h2><p class="sub">${l.cal ? `<span class="hint">${IC('cal')} Google Calendar list${l.ro ? ' · read-only' : ''} — it can’t be renamed or deleted here. To stop showing it, untick it in Settings → Google Calendar.</span>` : `<button class="btn sm" data-act="renlist" data-id="${l.id}">Rename</button> <button class="btn sm danger" data-act="dellist" data-id="${l.id}">Delete list</button>`}</p>${l.cal || !projects().length ? '' : `<label class="hint" style="display:flex;gap:8px;align-items:center;margin:-4px 0 10px">Project <select id="l-proj" data-id="${l.id}" class="hsel"><option value="">None</option>${projects().map(p => `<option value="${p.id}" ${l.project === p.id ? 'selected' : ''}>${esc(p.name)}</option>`).join('')}</select></label>`}<label class="hint" style="display:flex;gap:8px;align-items:center;margin:-4px 0 10px"><input type="checkbox" id="l-rep" data-id="${l.id}" ${l.noReport ? '' : 'checked'}> Include this list in the Weekly report (untick for personal lists)</label>` +
      group('Open', items.filter(t => !t.done).sort(byDue)) + doneGroup(items.filter(t => t.done).sort((a, b) => b.doneAt - a.doneAt).slice(0, 30)) + (items.length ? '' : '<div class="empty">Empty list. Add a task above — it lands here when you add <code>#' + esc(l.name) + '</code>.</div>');
  } else if (r === 'done') {
    const items = live().filter(t => t.done).sort((a, b) => b.doneAt - a.doneAt).slice(0, 300), days = [];
    items.forEach(t => { const k = t.doneAt ? doneDay(t) : ''; let g = days.find(x => x[0] === k); if (!g) days.push(g = [k, []]); g[1].push(t); });
    h = `<h2 class="vt">Completed</h2><p class="sub">${items.length} task${items.length === 1 ? '' : 's'} · <button class="btn sm" data-act="archiveDone">Archive all completed</button> <span class="hint">older than ${ARC_DAYS} days moves automatically · <a href="#/archive">Open the archive</a></span></p>` + (days.map(([k, arr]) => group(k ? fmtDay(k) : 'No date', arr)).join('') || '<div class="empty">Nothing completed yet.</div>');
  } else if (r === 'report') h = viewReport();
  else if (r === 'avail') h = viewAvail();
  else if (r === 'archive') h = viewArchive();
  else if (r === 'meetings') h = viewMeetings();
  else if (r === 'lists') h = viewLists();
  else if (r === 'projects') h = viewProjects();
  else if (r === 'project') h = viewProject(arg);
  else if (r === 'settings') h = viewSettings();
  view.innerHTML = h;
}

/* ---------- meetings this week ---------- */
let meetTab = 'm'; // Meetings page tab: m = meetings, e = events, a = all
let meetOff = 0; // 0 = this week, 1 = next week, -1 = last week
function viewMeetings() {
  const today = P.sod(new Date()), s = P.addDays(today, -((today.getDay() + 6) % 7) + 7 * meetOff), e = P.addDays(s, 7), now = new Date();
  const wkAll = live().filter(t => t.meeting && +new Date(t.meeting.start) >= +s && +new Date(t.meeting.start) < +e), nE = wkAll.filter(isEv).length, nM = wkAll.length - nE;
  const ms = wkAll.filter(t => meetTab === 'a' || (meetTab === 'e') === isEv(t)).sort((a, b) => new Date(a.meeting.start) - new Date(b.meeting.start));
  const days = [...new Set(ms.map(t => ymd(new Date(t.meeting.start))))];
  const lbl = `${dlabel(s, { month: 'short', day: 'numeric' })} – ${dlabel(P.addDays(e, -1), { month: 'short', day: 'numeric', year: 'numeric' })}`;
  const row = t => {
    const st = new Date(t.meeting.start), en = t.meeting.end ? new Date(t.meeting.end) : null, past = (en || st) < now, dn = t.steps.filter(x => x.done).length;
    const time = t.meeting.allDay ? 'All day' : fmtTime(`${p2(st.getHours())}:${p2(st.getMinutes())}`) + (en ? ' – ' + fmtTime(`${p2(en.getHours())}:${p2(en.getMinutes())}`) : '');
    return `<div class="mrow k${kindOf(t)} ${past ? 'past' : ''}"><button class="mmain" data-open="${t.id}"><span class="mtime">${esc(time)} <span class="mcd" data-cds="${esc(t.meeting.start)}" data-cde="${esc(t.meeting.end || '')}">${esc(meetCD(t.meeting.start, t.meeting.end))}</span></span><span class="mtt">${esc(t.title)} ${projChip(t)}</span>
      <span class="hint">${t.meeting.where ? IC('pin') + ' ' + esc(whereTxt(t.meeting.where)) + ' · ' : ''}${t.meeting.attendees && t.meeting.attendees.length ? IC('user') + ' ' + t.meeting.attendees.length + ' · ' : ''}${t.steps.length ? (dn === t.steps.length ? '✓ prepped' : 'prep ' + dn + '/' + t.steps.length) : 'no prep yet'}</span></button>
      ${t.meeting.link && !past ? `<a class="btn sm pri" href="${esc(t.meeting.link)}" target="_blank" rel="noopener">Join</a>` : ''}</div>`;
  };
  const noun = meetTab === 'e' ? 'event' : meetTab === 'a' ? 'item' : 'meeting', tabs = `<div class="mtabs">${[['m', 'Meetings', nM], ['e', 'Events', nE], ['a', 'All', nM + nE]].map(([k, n, c]) => `<button class="btn sm ${meetTab === k ? 'pri' : ''}" data-act="mtab" data-id="${k}">${n} <span class="hint">${c}</span></button>`).join('')}</div>`;
  return `<h2 class="vt">Meetings</h2>${tabs}
  <div class="repnav"><button class="btn sm" data-act="mprev" aria-label="Previous week">‹ Prev</button><b>${esc(lbl)}</b><button class="btn sm" data-act="mnext">Next ›</button>${meetOff !== 0 ? '<button class="btn sm" data-act="mthis">This week</button>' : ''}</div>
  <p class="hint" style="margin:8px 0">${ms.length} ${noun}${ms.length === 1 ? '' : 's'} ${meetOff === 0 ? 'this week' : meetOff === 1 ? 'next week' : meetOff === -1 ? 'last week' : 'that week'}. Tap one for its prep brief.</p>
  ${days.map(dk => { const dd = ms.filter(t => ymd(new Date(t.meeting.start)) === dk); return `<div class="grp ${dk === todayStr() ? 'td' : ''}">${fmtDay(dk)} · ${dd.length}</div><div class="card">${dd.map(row).join('')}</div>`; }).join('') || '<div class="empty">No meetings this week. Use the ✉ button to add one from an Outlook invite.</div>'}`;
}

/* ---------- weekly report ---------- */
/* ================= effort log ================= */
/* t.work = [{d:'YYYY-MM-DD', m:minutes|null, note, auto?}]: effort applied to a task without closing it or touching its due date. */
const wkList = t => Array.isArray(t.work) ? t.work : [];
const fmtMin = m => { m = Math.round(m || 0); if (m < 60) return m + ' m'; const h = Math.floor(m / 60), r = m % 60; return r ? `${h} h ${r} m` : `${h} h`; };
const wkMin = (t, a, b) => wkList(t).reduce((n, w) => n + ((!a || w.d >= a) && (!b || w.d < b) ? (w.m || 0) : 0), 0);
const wkAuto = () => !!db.prefs.autoEffort;
function wkAdd(t, o) {
  if (!Array.isArray(t.work)) t.work = [];
  const w = { d: o.d || todayStr(), m: o.m || null, note: (o.note || '').trim() }; if (o.auto) w.auto = 1;
  t.work.push(w); t.work.sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : 0); return w;
}
function wkAutoMark(t, kind, txt) { // a checked step or added notes counts as effort for the day (no time), when the setting is on
  if (!wkAuto() || t.done || t.ce || t.meeting) return;
  const d = todayStr(); if (!Array.isArray(t.work)) t.work = [];
  let w = t.work.find(x => x.auto && x.d === d); if (!w) { w = { d, m: null, note: '', auto: 1 }; t.work.push(w); t.work.sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : 0); }
  if (kind === 'step') { const tx = String(txt || 'a step').slice(0, 60); w.note = w.note.includes('Checked: ') ? w.note + ', ' + tx : (w.note ? w.note + '; ' : '') + 'Checked: ' + tx; }
  else if (!w.note.includes('Added notes')) w.note += (w.note ? '; ' : '') + 'Added notes';
}
let wkDraft = null;
const wkNew = id => ({ id, d: 'today', pick: '', m: 30, note: '' });
const wkDayLabel = d => dlabel(dateOf(d), { weekday: 'short', month: 'short', day: 'numeric' });
function effortHTML(t) {
  if (t.ce || t.meeting) return '';
  if (!wkDraft || wkDraft.id !== t.id) wkDraft = wkNew(t.id);
  const dr = wkDraft, w = wkList(t), tot = wkMin(t), days = new Set(w.map(x => x.d)).size;
  const ch = (act, v, on, l) => `<button type="button" class="wkchip ${on ? 'on' : ''}" data-act="${act}" data-v="${v}">${l}</button>`;
  const hist = w.map((x, i) => [x, i]).reverse().map(([x, i]) => `<div class="wkh"><span class="wkd">${esc(wkDayLabel(x.d))}</span><span class="wkm">${x.m ? esc(fmtMin(x.m)) : '–'}</span><span class="wkn">${x.auto ? '<i class="wkauto">Auto</i>' : ''}${esc(x.note || '')}</span><button class="st" data-act="wkdel" data-i="${i}" aria-label="Remove">✕</button></div>`).join('');
  return `<div class="fld wkfld"><label>${IC('clock')} Effort${tot ? ` <span class="wkpill">${esc(fmtMin(tot))} across ${days} day${days === 1 ? '' : 's'}</span>` : w.length ? ` <span class="wkpill">worked on ${days} day${days === 1 ? '' : 's'}</span>` : ''}</label>
    <div class="wkrow">${ch('wkday', 'today', dr.d === 'today', 'Today')}${ch('wkday', 'yest', dr.d === 'yest', 'Yesterday')}${ch('wkday', 'pick', dr.d === 'pick', 'Pick day')}${dr.d === 'pick' ? `<input type="date" id="wk-pick" value="${esc(dr.pick)}" max="${todayStr()}">` : ''}</div>
    <div class="wkrow">${[15, 30, 60, 120].map(m => ch('wkmin', m, dr.m === m, fmtMin(m))).join('')}${ch('wkmin', 0, !dr.m, 'No time')}</div>
    <div class="wkrow"><input id="wk-note" placeholder="What did you do? (optional)" value="${esc(dr.note)}"><button type="button" class="btn pri sm" data-act="wklog">Log</button></div>
    ${hist ? `<div class="wkhist">${hist}</div>` : ''}
    ${t.done ? '' : '<div class="hint">Task stays open. Due date unchanged.</div>'}
    <label class="hint wkautol"><input type="checkbox" id="k-auto" ${wkAuto() ? 'checked' : ''}> Count checked steps and added notes as effort for the day</label></div>`;
}
function wkLog() {
  const t = byId(openId); if (!t || t.ce || t.meeting) return;
  const n = $('#wk-note'); if (n) wkDraft.note = n.value; const dr = wkDraft;
  const day = dr.d === 'yest' ? ymd(P.addDays(P.sod(new Date()), -1)) : dr.d === 'pick' ? dr.pick : todayStr();
  if (!day) { toast('Pick a day first'); return; }
  if (day > todayStr()) { toast('Effort can’t be logged for a future day'); return; }
  wkAdd(t, { d: day, m: dr.m, note: dr.note }); wkDraft = wkNew(t.id); touch(t); commit(); toast('Logged' + (dr.m ? ' ' + fmtMin(dr.m) : ''));
}
function wkAct(a, id) {
  const t = byId(openId), v = actEl && actEl.dataset.v, n = $('#wk-note'); if (n && wkDraft) wkDraft.note = n.value;
  if (a === 'wkquick') {
    const x = byId(id); if (!x || x.ce || x.meeting || x.done) return;
    if (!matchMedia('(max-width:820px)').matches) { openTask(id); setTimeout(() => { const f = $('#wk-note'); if (f) { f.scrollIntoView({ block: 'center' }); f.focus(); } }, 60); return; }
    const w = wkAdd(x, { m: 30 }); touch(x); commit(); toast('Logged 30 m on ' + x.title.slice(0, 36), { label: 'Undo', fn: () => { const i = (x.work || []).indexOf(w); if (i >= 0) { x.work.splice(i, 1); touch(x); commit(); } } }); return;
  }
  if (!t || t.ce || !wkDraft) return;
  if (a === 'wkday') { wkDraft.d = v; renderDrawer(); }
  else if (a === 'wkmin') { wkDraft.m = +v || null; renderDrawer(); }
  else if (a === 'wklog') wkLog();
  else if (a === 'wkdel') { t.work.splice(+actEl.dataset.i, 1); touch(t); commit(); }
}
const repMax = () => { const d = new Date().getDay(); return d === 6 || d === 0 ? 1 : 0; }; // on a weekend the running week is already the next one
let repOff = 0; // 0 = this week, -1 = last week, ...
const dlabel = (d, o) => d.toLocaleDateString(undefined, o || { weekday: 'short', month: 'short', day: 'numeric' });
const inRep = () => { const ex = new Set(db.lists.filter(l => l.noReport).map(l => l.id)); return live().concat(arcCache).filter(t => !ex.has(t.list)); }; // archived tasks still count in older weeks' reports
function reportData(off) {
  const today = P.sod(new Date()), s = P.addDays(today, -((today.getDay() + 6) % 7) + 7 * off), e = P.addDays(s, 7), now = Date.now();
  // Report week = Mon–Fri. Weekend work belongs to the FOLLOWING week's report: the window runs from the Saturday before Monday up to (not including) the next Saturday.
  const w0 = P.addDays(s, -2), w1 = P.addDays(s, 5), S = +w0, E = +w1;
  const isDone = (t, a, b) => t.done && t.doneAt >= a && t.doneAt < b;
  const tasks = inRep().filter(t => !t.meeting && isDone(t, S, E)).sort((a, b) => a.doneAt - b.doneAt);
  const prevCount = inRep().filter(t => !t.meeting && isDone(t, +P.addDays(w0, -7), S)).length;
  const withDue = tasks.filter(t => t.due), onTime = withDue.filter(t => doneDay(t) <= t.due).length;
  const mt = t => +new Date(t.meeting.start);
  const meetings = inRep().filter(t => t.meeting && mt(t) >= S && mt(t) < E && mt(t) <= now).sort((a, b) => mt(a) - mt(b));
  const sy = ymd(w0), ey = ymd(w1), ty = todayStr();
  const slipped = inRep().filter(t => !t.done && !t.meeting && t.due && t.due >= sy && t.due < ey && t.due < ty).sort(byDue);
  const next = inRep().filter(t => !t.done && t.due && t.due >= ey && t.due < ymd(P.addDays(w1, 7))).sort(byDue);
  const inWin = w => w.d >= sy && w.d < ey;
  const worked = inRep().filter(t => !t.meeting && !t.ce && !t.done && wkList(t).some(inWin)).map(t => { const es = wkList(t).filter(inWin); return { t, es, min: es.reduce((n, w) => n + (w.m || 0), 0) }; });
  const workMin = worked.reduce((n, x) => n + x.min, 0);
  const dayMin = []; for (let i = 0; i < 7; i++) { const dt = P.addDays(w0, i), k = ymd(dt); dayMin.push({ d: k, label: dlabel(dt, { weekday: 'short' }), min: worked.reduce((n, x) => n + x.es.filter(w => w.d === k).reduce((a, w) => a + (w.m || 0), 0), 0), has: worked.some(x => x.es.some(w => w.d === k)) }); }
  return { s, e, w0, fri: P.addDays(s, 4), tasks, prevCount, withDue, onTime, meetings, slipped, next, worked, workMin, dayMin: dayMin.filter((x, i) => i >= 2 || x.has) };
}
const repRange = d => `${dlabel(d.s, { month: 'short', day: 'numeric' })} – ${dlabel(d.fri, { month: 'short', day: 'numeric', year: 'numeric' })}`;
function repGroups(d, by) {
  const g = new Map();
  d.tasks.forEach(t => {
    const key = by === 'list' ? (listById(t.list) || {}).name || 'Tasks' : dlabel(new Date(t.doneAt), { weekday: 'long', month: 'short', day: 'numeric' });
    if (!g.has(key)) g.set(key, []); g.get(key).push(t);
  });
  return [...g.entries()];
}
function workGroups(d, by) {
  const g = new Map();
  if (by === 'list') d.worked.forEach(x => {
    const pr = projOf(x.t) && projById(projOf(x.t)), key = (pr ? pr.name : (listById(x.t.list) || {}).name) || 'Tasks';
    if (!g.has(key)) g.set(key, { min: 0, items: [] }); const e = g.get(key); e.min += x.min;
    e.items.push({ t: x.t, min: x.min, days: [...new Set(x.es.map(w => w.d))].map(k => dlabel(dateOf(k), { weekday: 'short' })), notes: x.es.map(w => w.note).filter(Boolean) });
  });
  else {
    d.worked.forEach(x => [...new Set(x.es.map(w => w.d))].forEach(k => {
      const es = x.es.filter(w => w.d === k); if (!g.has(k)) g.set(k, { min: 0, items: [] }); const e = g.get(k), m = es.reduce((n, w) => n + (w.m || 0), 0);
      e.min += m; e.items.push({ t: x.t, min: m, notes: es.map(w => w.note).filter(Boolean) });
    }));
  }
  const arr = [...g.entries()];
  if (by !== 'list') arr.sort((a, b) => a[0] < b[0] ? -1 : 1).forEach(a => { a[0] = dlabel(dateOf(a[0]), { weekday: 'long', month: 'short', day: 'numeric' }); });
  return arr;
}
function workLines(d, by, md, B) {
  const nt = settings.repNotes !== false, tm = settings.repTimes !== false, out = [];
  workGroups(d, by).forEach(([k, g]) => {
    out.push((md ? '### ' : '') + k + (by === 'list' && tm && g.min ? ', ' + fmtMin(g.min) : ''));
    g.items.forEach(it => {
      if (by === 'list') { out.push(B + it.t.title + ' — ' + it.days.join(', ')); if (nt && it.notes.length) out.push('  ' + it.notes.join('; ')); }
      else out.push(B + it.t.title + (tm && it.min ? ' — ' + fmtMin(it.min) : '') + (nt && it.notes.length ? ': ' + it.notes.join('; ') : ''));
    });
    out.push('');
  });
  if (by === 'list' && tm && d.workMin) out.push('Effort by day: ' + d.dayMin.map(x => x.label + ' ' + (x.min ? fmtMin(x.min) : '–')).join(' · '));
  return out;
}
/* ================= archive ================= */
/* Completed tasks move into one local database (IndexedDB, one record per task) and are backed up one way to a single file in Google Drive.
   In the live data an archived task stays only as a tiny tombstone {id, arch:1, deleted:true} so no other device resurrects it and Google Tasks / Calendar leave it alone. */
const ARC_FILE = 'dennisdo-archive.json', ARC_DAYS = 30;
const ARC = {
  ok: true, db: null, _p: null,
  open() {
    return this._p || (this._p = new Promise(res => {
      try {
        const rq = indexedDB.open('dennisdo-archive', 3);
        rq.onupgradeneeded = () => { const d = rq.result; ['tasks', 'reports', 'projects'].forEach(n => { if (!d.objectStoreNames.contains(n)) d.createObjectStore(n, { keyPath: 'id' }); }); };
        rq.onsuccess = () => { ARC.db = rq.result; res(ARC.db); };
        rq.onerror = rq.onblocked = () => { ARC.ok = false; res(null); };
      } catch (e) { ARC.ok = false; res(null); }
    }));
  },
  async all(store = 'tasks') { const d = await this.open(); if (!d) return []; return new Promise(res => { const rq = d.transaction(store).objectStore(store).getAll(); rq.onsuccess = () => res(rq.result || []); rq.onerror = () => res([]); }); },
  async put(recs, store = 'tasks') { const d = await this.open(); if (!d) throw new Error('The archive isn’t available in this browser'); return new Promise((res, rej) => { const tx = d.transaction(store, 'readwrite'), st = tx.objectStore(store); recs.forEach(r => st.put(r)); tx.oncomplete = () => res(); tx.onerror = tx.onabort = () => rej(tx.error || new Error('Archive write failed')); }); },
};
let repCache = [], arcTab = 'tasks', arcCache = [], arcLoaded = false, arcBusy = false, arcQ = '', arcMax = 100; const arcIdx = new Map();
const arcText = r => [r.title, r.notes, r.ln, (r.tags || []).join(' '), (r.steps || []).map(x => x.t).join(' '), r.meeting && r.meeting.where].filter(Boolean).join(' ').toLowerCase();
function arcSet(recs) { const m = new Map(arcCache.map(r => [r.id, r])); recs.forEach(r => { m.set(r.id, r); arcIdx.set(r.id, arcText(r)); }); arcCache = [...m.values()]; }
async function loadArc() { if (arcLoaded) return; const a = await ARC.all(), rp = await ARC.all('reports'), pj = await ARC.all('projects'); projCache = pj.sort((x, y) => y.arch - x.arch); arcLoaded = true; arcSet(a); repCache = rp.sort((x, y) => (y.s > x.s ? 1 : -1)); renderNav(); if (['archive', 'report'].includes(route()[0])) renderView(); }
async function archiveTasks(items, quiet) {
  items = items.filter(t => t && !t.deleted); if (!items.length) return 0;
  const now = Date.now(), recs = items.map(t => { const l = listById(t.list) || {}; return { ...JSON.parse(JSON.stringify(t)), done: true, doneAt: t.doneAt || t.updated || now, arch: now, ln: l.name || '', lc: lcol(l) || '', lk: listKind(l), lcal: !!l.cal }; });
  await ARC.put(recs); // saved in the archive first, only then removed from the live data
  items.forEach(t => { const keep = { id: t.id, list: t.list, created: t.created, done: true, doneAt: t.doneAt || t.updated || now, gt: t.gt, ce: t.ce, source: t.source }; Object.keys(t).forEach(k => delete t[k]); Object.assign(t, keep, { title: '', notes: '', steps: [], tags: [], deleted: true, arch: 1, updated: now }); });
  arcSet(recs);
  if (quiet) { persist(); renderNav(); } else commit();
  return recs.length;
}
/* Weekly report snapshots: once Friday is over, that week's plain-text report is saved in the archive's own section. */
async function snapReports() {
  if (!ARC.ok) return 0; if (!arcLoaded) await loadArc();
  const have = new Set(repCache.filter(r => r.v === 2).map(r => r.id)), made = [], by = settings.reportGroup === 'list' ? 'list' : 'day', now = Date.now();
  for (let off = 0; off >= -3; off--) {
    const d = reportData(off), id = 'rep' + ymd(d.s);
    if (now < +P.addDays(d.s, 5) || have.has(id) || !(d.tasks.length || d.meetings.length || d.worked.length)) continue;
    made.push({ id, s: ymd(d.s), range: repRange(d), text: reportText(d, 'plain', by), n: d.tasks.length, m: d.meetings.length, open: d.slipped.length, made: now, v: 2 });
  }
  if (!made.length) return 0;
  await ARC.put(made, 'reports'); repCache = repCache.filter(r => !made.some(m => m.id === r.id)).concat(made).sort((x, y) => (y.s > x.s ? 1 : -1));
  if (route()[0] === 'archive') renderView(); return made.length;
}
async function autoArchive(quiet) {
  if (!ARC.ok || arcBusy) return 0; arcBusy = true;
  try {
    try { await snapReports(); } catch (e) { console.warn('report snapshot', e); }
    const cut = Date.now() - ARC_DAYS * DAY, old = live().filter(t => t.done && t.id !== openId && !(t.meeting && t.project && projById(t.project)) && (t.doneAt || t.updated) && (t.doneAt || t.updated) < cut);
    if (!old.length) return 0;
    const n = await archiveTasks(old, quiet); if (n) toast(`Archived ${n} completed task${n === 1 ? '' : 's'} older than ${ARC_DAYS} days`); return n;
  } catch (e) { console.warn('auto-archive', e); return 0; } finally { arcBusy = false; }
}
async function syncArchive() { // one-way backup: this device's archive -> one Drive file (records from other devices are merged in so nothing is lost)
  if (!ARC.ok) return;
  if (!arcLoaded) await loadArc();
  const pend = arcCache.filter(r => !r.bk).length + repCache.filter(r => !r.bk).length + projCache.filter(r => !r.bk).length, f = await driveFind(ARC_FILE);
  if (!pend && f && f.modifiedTime === settings.arcMod) return;
  let remote = [], remoteR = [], remoteP = []; if (f) { const j = await driveRead(f.id); remote = (j && j.tasks) || []; remoteR = (j && j.reports) || []; remoteP = (j && j.projects) || []; }
  const have = new Set(arcCache.map(r => r.id)), rIds = new Set(remote.map(r => r.id)), haveR = new Set(repCache.map(r => r.id)), rRIds = new Set(remoteR.map(r => r.id)), now = Date.now();
  const add = remote.filter(r => !have.has(r.id)).map(r => ({ ...r, bk: now })), miss = arcCache.filter(r => !rIds.has(r.id));
  const addR = remoteR.filter(r => !haveR.has(r.id)).map(r => ({ ...r, bk: now })), missR = repCache.filter(r => !rRIds.has(r.id) || !r.bk);
  const haveP = new Set(projCache.map(r => r.id)), rPIds = new Set(remoteP.map(r => r.id)), addP = remoteP.filter(r => !haveP.has(r.id)).map(r => ({ ...r, bk: now })), missP = projCache.filter(r => !rPIds.has(r.id) || !r.bk);
  const strip = r => { const { bk, ...o } = r; return o; };
  if (miss.length || missR.length || missP.length || !f) {
    await driveWrite(f ? f.id : null, { v: 1, updated: now, tasks: [...remote, ...miss.map(strip)], reports: [...remoteR.filter(x => !missR.some(m => m.id === x.id)), ...missR.map(strip)], projects: [...remoteP.filter(x => !missP.some(m => m.id === x.id)), ...missP.map(strip)] }, ARC_FILE);
    const g = await driveFind(ARC_FILE); settings.arcMod = g ? g.modifiedTime : '';
  } else settings.arcMod = f.modifiedTime;
  const mark = arcCache.filter(r => !r.bk && rIds.has(r.id) || miss.includes(r)).map(r => ({ ...r, bk: now }));
  const markR = repCache.filter(r => missR.includes(r)).map(r => ({ ...r, bk: now }));
  await ARC.put([...add, ...mark]); arcSet([...add, ...mark]);
  if (addR.length || markR.length) { await ARC.put([...addR, ...markR], 'reports'); const m = new Map(repCache.map(r => [r.id, r])); [...addR, ...markR].forEach(r => m.set(r.id, r)); repCache = [...m.values()].sort((x, y) => (y.s > x.s ? 1 : -1)); }
  const markP = projCache.filter(r => missP.includes(r)).map(r => ({ ...r, bk: now }));
  if (addP.length || markP.length) { await ARC.put([...addP, ...markP], 'projects'); const m = new Map(projCache.map(r => [r.id, r])); [...addP, ...markP].forEach(r => m.set(r.id, r)); projCache = [...m.values()].sort((x, y) => y.arch - x.arch); }
  settings.arcLast = now; saveSettings();
}
function arcStatus() {
  const n = arcCache.length + projCache.length, wait = arcCache.filter(r => !r.bk).length + repCache.filter(r => !r.bk).length + projCache.filter(r => !r.bk).length;
  if (!settings.clientId || !settings.gConnected) return `${n} archived · <span class="hint">not backed up yet. Connect Google in Settings → Cloud sync to back the archive up to Google Drive.</span>`;
  if (settings.arcErr) return `${n} archived · <span class="hint warn">Backup problem: ${esc(settings.arcErr)}</span> <button class="btn sm" data-act="arcsync">Try again</button>`;
  return `${n} archived · ` + (wait ? `<span class="hint">☁ ${wait} waiting to back up to Google Drive</span> <button class="btn sm" data-act="arcsync">Back up now</button>` : `<span class="hint">☁✓ all backed up to Google Drive${settings.arcLast ? ' · ' + esc(new Date(settings.arcLast).toLocaleString([], { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' })) : ''}</span>`);
}
function arcRow(r) {
  const dt = x => x ? new Date(x).toLocaleDateString([], { month: 'short', day: 'numeric', year: 'numeric' }) : '', m = r.meeting;
  const body = [r.notes ? `<div class="anotes">${esc(r.notes)}</div>` : '',
    (r.steps || []).length ? `<div>${r.steps.map(s => `<div class="hint">${s.done ? '☑' : '☐'} ${esc(s.t)}</div>`).join('')}</div>` : '',
    (r.tags || []).length ? `<div class="hint">${r.tags.map(x => '#' + esc(x)).join(' ')}</div>` : '',
    (r.links || []).length ? `<div class="lkrow">${linkChips(r)}</div>` : '',
    `<div class="hint">${[r.due ? 'Due ' + esc(fmtDay(r.due)) + (r.time ? ' ' + esc(fmtTime(r.time)) : '') : '', 'Completed ' + dt(r.doneAt), r.created ? 'Created ' + dt(r.created) : '', 'Archived ' + dt(r.arch)].filter(Boolean).join(' · ')}</div>`,
    m && m.start ? `<div class="hint">${IC('cal')} ${esc(fmtDT(new Date(m.start)))}${m.end ? ' – ' + esc(fmtTime(ymdTime(new Date(m.end)))) : ''}${m.where ? ' · ' + esc(whereTxt(m.where)) : ''}${(m.attendees || []).length ? ' · ' + m.attendees.length + ' people' : ''}${m.cal ? ` · <a href="${esc(m.cal)}" target="_blank" rel="noopener">Open in Google Calendar ↗</a>` : ''}</div>` : ''].join('');
  return `<details class="arow k${r.lk === 'p' ? 'p' : 'w'}"><summary><span class="atitle">${esc(r.title || '(no title)')}</span><span class="ameta">${esc(r.ln || '')} · ${dt(r.doneAt)}</span><span class="abk ${r.bk ? 'ok' : ''}" title="${r.bk ? 'Backed up to Google Drive ' + dt(r.bk) : 'Not backed up to Google Drive yet'}">${r.bk ? '☁✓' : '☁…'}</span></summary><div class="abody">${body}</div></details>`;
}
function arcResults() {
  const q = arcQ.trim().toLowerCase(), words = q.split(/\s+/).filter(Boolean);
  const hit = arcCache.filter(r => !words.length || words.every(w => (arcIdx.get(r.id) || '').includes(w))).sort((a, b) => (b.doneAt || 0) - (a.doneAt || 0));
  if (!arcLoaded) return '<div class="empty">Loading the archive…</div>';
  if (!hit.length) return `<div class="empty">${arcCache.length ? 'Nothing in the archive matches that.' : 'Nothing archived yet. Completed tasks older than ' + ARC_DAYS + ' days move here automatically, or use “Archive all completed” on the Completed page.'}</div>`;
  const shown = hit.slice(0, arcMax); let cur = '', out = '';
  shown.forEach(r => { const k = new Date(r.doneAt || 0).toLocaleDateString([], { month: 'long', year: 'numeric' }); if (k !== cur) { if (cur) out += '</div>'; cur = k; out += `<div class="grp">${esc(k)} · ${hit.filter(x => new Date(x.doneAt || 0).toLocaleDateString([], { month: 'long', year: 'numeric' }) === k).length}</div><div class="card tg arcgrp">`; } out += arcRow(r); });
  return out + '</div>' + (hit.length > shown.length ? `<button class="btn" data-act="arcmore">Show more (${hit.length - shown.length} more)</button>` : '') + (q ? `<p class="hint">${hit.length} match${hit.length === 1 ? '' : 'es'}</p>` : '');
}
function repRow(r) {
  return `<details class="arow"><summary><span class="atitle">Weekly report — ${esc(r.range)}</span><span class="ameta">${r.n} done · ${r.m} meeting${r.m === 1 ? '' : 's'} · ${r.open} open</span><span class="abk ${r.bk ? 'ok' : ''}" title="${r.bk ? 'Backed up to Google Drive' : 'Waiting to back up to Google Drive'}">${r.bk ? '☁✓' : '☁…'}</span></summary>
    <div class="abody"><pre class="arep">${esc(r.text)}</pre><div class="row"><button class="btn sm" data-act="arccopy" data-id="${r.id}">Copy text</button><span class="hint">Saved after Friday ended · read-only</span></div></div></details>`;
}
function repResults() {
  const words = arcQ.trim().toLowerCase().split(/\s+/).filter(Boolean), hit = repCache.filter(r => !words.length || words.every(w => (r.range + ' ' + r.text).toLowerCase().includes(w)));
  if (!arcLoaded) return '<div class="empty">Loading the archive…</div>';
  if (!hit.length) return `<div class="empty">${repCache.length ? 'No weekly report matches that.' : 'No weekly reports saved yet. Each week’s report is saved here automatically once Friday is over.'}</div>`;
  return hit.map(repRow).join('');
}
function projArcRow(r) {
  const ms = r.ms || [], cm = (r.comments || []).slice().sort((x, y) => y.at - x.at);
  return `<details class="card parc"><summary><b>${esc(r.name)}</b> <span class="hint">${r.kind === 'p' ? 'Personal' : 'Work'} · ${r.cont ? 'Continuous' : r.pct + '%'} · archived ${esc(new Date(r.arch).toLocaleDateString(undefined, { month: 'short', day: 'numeric', year: 'numeric' }))}</span></summary>
    <div class="hint">${r.start ? shortDay(r.start) : ''}${r.start && r.due ? ' to ' : ''}${r.due ? shortDay(r.due) : ''}${(r.lists || []).length ? ' · Lists: ' + esc(r.lists.join(', ')) : ''}</div>
    ${ms.length ? `<div class="grp">Milestones</div>${ms.map(m => `<div class="hint">${m.done ? '✓' : '○'} ${esc(m.name)}${m.done ? '' : ' — ' + msPct(m) + '%'}${m.due ? ' · ' + shortDay(m.due) : ''}</div>`).join('')}` : ''}
    ${cm.length ? `<div class="grp">Notes</div>${cm.map(n => `<div class="pnote"><div class="hint">${fmtStamp(n.at)}</div><div class="pnt">${esc(n.text)}</div></div>`).join('')}` : ''}
    ${(r.meetings || []).length ? `<div class="grp">Meetings · ${r.meetings.length}</div>${r.meetings.sort((a, b) => new Date(a.start) - new Date(b.start)).map(m => `<div class="hint">${esc(new Date(m.start).toLocaleDateString(undefined, { month: 'short', day: 'numeric' }))} · ${esc(m.t)}</div>`).join('')}` : ''}
    ${(r.tasks || []).length ? `<div class="grp">Tasks · ${r.tasks.length}</div>${r.tasks.map(t => `<div class="hint">${t.done ? '☑' : '☐'} ${esc(t.t)}</div>`).join('')}` : ''}</details>`;
}
function projArcResults() {
  if (!arcLoaded) return '<div class="empty">Loading the archive…</div>';
  const words = arcQ.trim().toLowerCase().split(/\s+/).filter(Boolean), hit = projCache.filter(r => !words.length || words.every(w => (r.name + ' ' + (r.ms || []).map(m => m.name).join(' ') + ' ' + (r.comments || []).map(n => n.text).join(' ')).toLowerCase().includes(w)));
  return hit.length ? hit.map(projArcRow).join('') : `<div class="empty">${projCache.length ? 'No archived project matches that.' : 'No archived projects yet. A project you mark complete lands here.'}</div>`;
}
function viewArchive() {
  if (!arcLoaded) loadArc();
  const tab = arcTab === 'reports' ? 'reports' : arcTab === 'projects' ? 'projects' : 'tasks';
  return `<h2 class="vt">Archive</h2><p class="sub" id="arcstat">${arcStatus()}</p>
  <div class="seg" style="margin-bottom:12px"><button class="${tab === 'tasks' ? 'on' : ''}" data-act="arctab" data-id="tasks">Completed tasks · ${arcCache.length}</button><button class="${tab === 'projects' ? 'on' : ''}" data-act="arctab" data-id="projects">Projects · ${projCache.length}</button><button class="${tab === 'reports' ? 'on' : ''}" data-act="arctab" data-id="reports">Weekly reports · ${repCache.length}</button></div>
  <div class="card" style="margin-bottom:12px"><input id="arcq" type="search" placeholder="${tab === 'reports' ? 'Search the weekly reports' : tab === 'projects' ? 'Search archived projects' : 'Search the archive (titles, notes, steps, tags, list names)'}" value="${esc(arcQ)}" autocomplete="off"></div>
  <div id="arcres">${tab === 'reports' ? repResults() : tab === 'projects' ? projArcResults() : arcResults()}</div>
  <p class="hint" style="margin-top:12px">${tab === 'projects' ? 'Archived projects are read-only. They keep their milestones, notes and tasks exactly as they were and are backed up to Google Drive once.' : tab === 'reports' ? 'Weekly reports are saved as plain text once Friday ends and never change afterwards.' : 'Archived tasks are read-only. They keep their list, colour, steps, notes and dates exactly as they were, and they no longer sync with Google Tasks or Google Calendar.'}</p>`;
}
document.addEventListener('input', e => { if (e.target.id === 'arcq') { arcQ = e.target.value; arcMax = 100; const r = $('#arcres'); if (r) r.innerHTML = arcTab === 'reports' ? repResults() : arcTab === 'projects' ? projArcResults() : arcResults(); } });

/* ---------- availability (busy / free, no event titles) ---------- */
const AV_DEF = { tz: '', from: '08:00', to: '17:00', wknd: false, buf: 0, min: 30, allday: false, tasks: true, tmins: 30, skip: [], pev: true, v: 2 };
const AV_TZ = [['America/New_York', 'Eastern'], ['America/Chicago', 'Central'], ['America/Denver', 'Mountain'], ['America/Los_Angeles', 'Pacific']];
const devTz = () => { try { return Intl.DateTimeFormat().resolvedOptions().timeZone || ''; } catch (e) { return ''; } };
const tzOff = (tz, d) => { try { const p = {}; new Intl.DateTimeFormat('en-US', { timeZone: tz, hourCycle: 'h23', year: 'numeric', month: 'numeric', day: 'numeric', hour: 'numeric', minute: 'numeric', second: 'numeric' }).formatToParts(d).forEach(x => { p[x.type] = +x.value; }); return Math.round((Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute, p.second) - Math.floor(d.getTime() / 1000) * 1000) / 60000); } catch (e) { return -d.getTimezoneOffset(); } };
const avTz = () => avCfg().tz || devTz();
const avCfg = () => { const a = db.prefs.avail || {}; return { ...AV_DEF, ...a, ...(a.v ? {} : { tasks: true }), v: 2 }; }; // v2: scheduled tasks count as busy by default (older saved settings are upgraded)
let avOff = 0, avOptOpen = false;
const toMin = hm => { const [h, m] = String(hm || '0:0').split(':').map(Number); return (h || 0) * 60 + (m || 0); };
const avT = m => { const h = Math.floor(m / 60) % 24, mm = m % 60; return (h % 12 || 12) + ':' + p2(mm) + ' ' + (h < 12 ? 'AM' : 'PM'); };
const avR = ([a, b]) => { const A = avT(a), B = avT(b); return A.slice(-2) === B.slice(-2) ? A.slice(0, -3) + ' – ' + B : A + ' – ' + B; };
const ymdTime = d => `${p2(d.getHours())}:${p2(d.getMinutes())}`;
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
function avWeek(off) { const d = new Date(); d.setHours(0, 0, 0, 0); d.setDate(d.getDate() - ((d.getDay() + 6) % 7) + off * 7); return d; }
function avMerge(a) { const o = []; a.slice().sort((x, y) => x[0] - y[0]).forEach(([s, e]) => { const l = o[o.length - 1]; if (l && s <= l[1]) l[1] = Math.max(l[1], e); else o.push([s, e]); }); return o; }
function avGaps(busy, lo, hi) { const o = []; let c = lo; avMerge(busy).forEach(([s, e]) => { if (s > c) o.push([c, Math.min(s, hi)]); c = Math.max(c, e); }); if (c < hi) o.push([c, hi]); return o.filter(([s, e]) => e > s); }
function avData(off) {
  const cfg = avCfg(), lo = toMin(cfg.from), hi = Math.max(toMin(cfg.to), lo + 30), ws = avWeek(off), nd = cfg.wknd ? 7 : 5, src = [];
  live().forEach(t => {
    const m = t.meeting;
    if (cfg.skip.includes(t.list)) return;
    if (m && m.start) {
      if (m.rs === 'declined' || m.fr) return;
      if (cfg.pev === false && kindOf(t) === 'p') return;
      if (m.allDay && !cfg.allday) return;
      const a = new Date(m.start).getTime(), b = m.end ? new Date(m.end).getTime() : a + 30 * 60000;
      if (!isNaN(a)) src.push({ a, b: Math.max(b, a + 5 * 60000), k: m.rs === 'tentative' ? 't' : 'b', id: t.id });
    } else if (cfg.tasks && t.due && t.time && !t.done) {
      const a = new Date(t.due + 'T' + t.time).getTime(); if (!isNaN(a)) src.push({ a, b: a + cfg.tmins * 60000, k: 'b', id: t.id });
    }
  });
  const used = new Set(), days = [];
  for (let i = 0; i < nd; i++) {
    const d0 = new Date(ws); d0.setDate(d0.getDate() + i); const s0 = d0.getTime(), e0 = new Date(d0.getFullYear(), d0.getMonth(), d0.getDate() + 1).getTime();
    const iv = [];
    src.forEach(x => { if (x.b > s0 && x.a < e0) { used.add(x.id); iv.push({ s: Math.max(0, Math.round((Math.max(x.a, s0) - s0) / 60000)), e: Math.min(1440, Math.round((Math.min(x.b, e0) - s0) / 60000)), k: x.k }); } });
    const inWin = iv.filter(x => x.e > lo && x.s < hi).map(x => ({ s: Math.max(x.s, lo), e: Math.min(x.e, hi), k: x.k }));
    const raw = avGaps(inWin.map(x => [x.s, x.e]), lo, hi), off2 = avGaps(inWin.map(x => [x.s - cfg.buf, x.e + cfg.buf]), lo, hi).filter(([a, b]) => b - a >= cfg.min);
    /* nothing that has already passed: past days are dropped, today starts at the next quarter hour */
    const nowT = Date.now(), past = e0 <= nowT || (nowT - s0) / 60000 >= hi, cut = past ? 1440 : s0 < nowT ? Math.ceil((nowT - s0) / 900000) * 15 : 0; // a day is over once working hours end
    const clip = (a, mn) => a.map(([p, q]) => [Math.max(p, cut), q]).filter(([p, q]) => q > p && q - p >= (mn || 0));
    days.push({ d: d0, label: DOW[d0.getDay()] + ' ' + MON[d0.getMonth()] + ' ' + d0.getDate(), iv: inWin, busy: clip(avMerge(inWin.map(x => [x.s, x.e]))), raw: clip(raw), free: clip(off2, cfg.min), past, today: cut > 0 && !past, cut });
  }
  const last = days[days.length - 1].d, mid = new Date(ws); mid.setDate(mid.getDate() + 2); mid.setHours(12, 0, 0, 0);
  const tz = cfg.tz || devTz(), shift = tz ? tzOff(tz, mid) - (-mid.getTimezoneOffset()) : 0, cl = v => Math.max(0, Math.min(1440, v + shift));
  if (shift) days.forEach(x => { const f = a => a.map(([p, q]) => [cl(p), cl(q)]).filter(([p, q]) => q > p); x.iv = x.iv.map(i => ({ ...i, s: cl(i.s), e: cl(i.e) })).filter(i => i.e > i.s); x.busy = f(x.busy); x.raw = f(x.raw); x.free = f(x.free); x.cut = x.cut ? cl(x.cut) : 0; });
  return { cfg, tz, mid, lo: cl(lo), hi: cl(hi), days, n: used.size, range: MON[ws.getMonth()] + ' ' + ws.getDate() + ' – ' + (last.getMonth() !== ws.getMonth() ? MON[last.getMonth()] + ' ' : '') + last.getDate(), ws };
}
const tzName = (tz, at) => { try { return (new Intl.DateTimeFormat('en-US', { timeZone: tz || undefined, timeZoneName: 'long' }).formatToParts(at || new Date()).find(p => p.type === 'timeZoneName') || {}).value || ''; } catch (e) { return ''; } };
function avText(d, mode) {
  const lines = [`${mode === 'busy' ? 'Busy times' : 'Availability'}, ${d.range}${tzName(d.tz, d.mid) ? ' (' + tzName(d.tz, d.mid) + ')' : ''}`, ''];
  if (d.days.every(x => x.past)) lines.push('Nothing left this week.');
  d.days.filter(x => !x.past).forEach(x => {
    if (mode === 'busy') lines.push(`${x.label}: ` + (x.busy.length ? 'Busy ' + x.busy.map(avR).join(', ') : 'No meetings'));
    else lines.push(`${x.label}: ` + (x.free.length ? (x.busy.length || x.today ? 'Free ' : 'Free all day, ') + x.free.map(avR).join(', ') : x.today ? 'No availability left today' : x.busy.length ? 'Busy all day' : 'No availability'));
  });
  return lines.join('\n');
}
function avTable(d) {
  const th = 'style="border:1px solid #ccc;padding:4px 8px;text-align:left"';
  return `<p><b>Availability, ${esc(d.range)}${tzName(d.tz, d.mid) ? ' (' + esc(tzName(d.tz, d.mid)) + ')' : ''}</b></p><table style="border-collapse:collapse;font-family:sans-serif;font-size:14px"><tr><th ${th}>Day</th><th ${th}>Free</th></tr>${d.days.filter(x => !x.past).map(x => `<tr><td ${th}>${esc(x.label)}</td><td ${th}>${x.free.length ? x.free.map(avR).map(esc).join('<br>') : x.busy.length ? 'Busy all day' : 'No availability'}</td></tr>`).join('')}</table>`;
}
async function avCopy(kind) {
  const d = avData(avOff), txt = avText(d, kind === 'busy' ? 'busy' : 'free');
  try {
    if (kind === 'table' && window.ClipboardItem) await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([avTable(d)], { type: 'text/html' }), 'text/plain': new Blob([avText(d, 'free')], { type: 'text/plain' }) })]);
    else await navigator.clipboard.writeText(kind === 'table' ? avText(d, 'free') : txt);
    toast(kind === 'table' ? 'Table copied — paste it into an email' : kind === 'busy' ? 'Busy times copied' : 'Availability copied');
  } catch (e) { toast('Clipboard blocked — select the text and copy it'); }
}
const avMinOff = () => (avData(0).days.every(x => x.past) ? 1 : 0); // this week is over (weekend, or after hours Friday): start at next week
function viewAvail() {
  const minOff = avMinOff(); if (avOff < minOff) avOff = minOff;
  const d = avData(avOff), c = d.cfg, PX = 36, a0 = Math.max(0, Math.floor(d.lo / 60) - 1), a1 = Math.min(24, Math.ceil(d.hi / 60) + 1), H = (a1 - a0) * PX, y = m => (m / 60 - a0) * PX;
  const ln = arr => arr.reduce((n, [a, b]) => n + b - a, 0), noff = d.days.some(x => ln(x.raw) > ln(x.free));
  const col = x => `<div class="avc" style="height:${H}px"><div class="avo" style="top:0;height:${y(d.lo)}px"></div><div class="avo" style="top:${y(d.hi)}px;height:${H - y(d.hi)}px"></div><div class="avn" style="top:${y(d.lo)}px;height:${y(d.hi) - y(d.lo)}px"></div>` +
    x.free.map(([s, e]) => `<div class="avf" style="top:${y(s)}px;height:${y(e) - y(s)}px"></div>`).join('') +
    x.iv.filter(i => i.k === 't').map(i => `<div class="avt" style="top:${y(i.s)}px;height:${Math.max(6, y(i.e) - y(i.s) - 1)}px">${i.e - i.s >= 30 ? avR([i.s, i.e]) + ' tentative' : ''}</div>`).join('') +
    x.iv.filter(i => i.k === 'b').map(i => `<div class="avb" style="top:${y(i.s)}px;height:${Math.max(6, y(i.e) - y(i.s) - 1)}px">${i.e - i.s >= 30 ? avR([i.s, i.e]) : ''}</div>`).join('') + (x.past || x.cut ? `<div class="avp" style="top:0;height:${x.past ? H : Math.min(H, Math.max(0, y(x.cut)))}px"></div>` : '') + '</div>';
  const hrs = []; for (let h = a0 + 1; h < a1; h++) hrs.push(`<span style="top:${(h - a0) * PX}px">${h % 12 || 12}${h === 12 ? ' PM' : h === 0 ? ' AM' : ''}</span>`);
  const mlists = db.lists.filter(l => !l.deleted && db.tasks.some(t => !t.deleted && t.list === l.id && ((t.meeting && t.meeting.start) || (t.due && t.time))));
  const opt = (k, v, lab, vals) => `<label class="avl">${lab}<select data-av="${k}">${vals.map(([a, b]) => `<option value="${a}" ${String(a) === String(v) ? 'selected' : ''}>${b}</option>`).join('')}</select></label>`;
  const far = d.ws.getTime() > Date.now() + 60 * DAY;
  const noData = !settings.calIn && !live().some(t => t.meeting && t.meeting.start);
  return `<h2 class="vt">Availability</h2>
  <div class="repnav noprint"><button class="btn sm" data-act="avprev" aria-label="Previous week" ${avOff <= minOff ? 'disabled' : ''}>‹ Prev</button><b>${esc(d.range)}</b><button class="btn sm" data-act="avnext" aria-label="Next week">Next ›</button>${avOff > minOff ? '<button class="btn sm" data-act="avthis">' + (minOff ? 'Next week' : 'This week') + '</button>' : ''}<span class="avtz"><label class="hint" for="avtz">Show in</label><select id="avtz" data-av="tz">${AV_TZ.concat(AV_TZ.some(z => z[0] === devTz()) ? [] : [[devTz(), 'This device']]).map(([v, n]) => `<option value="${v}" ${v === d.tz ? 'selected' : ''}>${n}${n === 'This device' ? ' (' + esc(v) + ')' : ' time'}</option>`).join('')}</select></span></div>
  <p class="hint" style="margin:6px 0 10px">Only times are shown or copied, never event titles, people or places. Based on ${d.n} calendar item${d.n === 1 ? '' : 's'} DennisDo knows about this week. Microsoft 365 meetings appear only if you shared, pasted or forwarded them in.</p>
  ${noData ? '<p class="hint warn">No calendar items found yet. Turn on calendar import in Settings → Cloud sync, or this page will show you as free all week.</p>' : ''}${far ? '<p class="hint warn">Calendar sync only reaches about 60 days ahead, so this week may look emptier than it is.</p>' : ''}
  <div class="card noprint" style="margin:0 0 12px"><div class="row" style="justify-content:space-between;flex-wrap:wrap;gap:8px"><b>Copy</b><div class="row" style="gap:6px;flex-wrap:wrap"><button class="btn pri sm" data-act="avcopy" data-id="free">Copy as text</button><button class="btn sm" data-act="avcopy" data-id="table">Copy as table</button><button class="btn sm" data-act="avcopy" data-id="busy">Copy busy times instead</button></div></div>
  <pre class="avtxt">${esc(avText(d, 'free'))}</pre></div>
  <div class="card avcard"><div class="avwrap" style="grid-template-columns:44px repeat(${d.days.length},minmax(0,1fr))"><div></div>${d.days.map(x => `<div class="avh">${x.label.replace(' ', '<br>')}</div>`).join('')}<div class="avtm" style="height:${H}px">${hrs.join('')}</div>${d.days.map(col).join('')}</div>
  <div class="avlg"><span><i class="avf"></i>Free</span><span><i class="avb"></i>Busy</span><span><i class="avt"></i>Tentative (counts as busy)</span><span><i class="avo"></i>Outside working hours</span>${noff ? '<span><i class="avn"></i>Not offered (buffer or too short)</span>' : ''}${d.days.some(x => x.past || x.cut) ? '<span><i class="avp"></i>Already passed</span>' : ''}</div></div>
  <details class="card avopt noprint" id="avopt" ${avOptOpen ? 'open' : ''}><summary><b>Options</b> <span class="hint">· ${esc(c.from)}–${esc(c.to)}${c.wknd ? ' · weekends' : ''}</span></summary>
    <div class="avgrid">
      <label class="avl">Working hours from (your time zone)<input type="time" data-av="from" value="${esc(c.from)}"></label><label class="avl">to<input type="time" data-av="to" value="${esc(c.to)}"></label>
      ${opt('buf', c.buf, 'Buffer around meetings', [[0, 'None'], [5, '5 min'], [10, '10 min'], [15, '15 min'], [30, '30 min']])}
      ${opt('min', c.min, 'Smallest free block to offer', [[15, '15 min'], [30, '30 min'], [45, '45 min'], [60, '1 hour']])}
    </div>
    <label class="avck"><input type="checkbox" data-av="wknd" ${c.wknd ? 'checked' : ''}> Include Saturday and Sunday</label>
    <label class="avck"><input type="checkbox" data-av="allday" ${c.allday ? 'checked' : ''}> All-day events block the whole day (off by default, so birthdays and holidays are ignored)</label>
    <label class="avck"><input type="checkbox" data-av="pev" ${c.pev !== false ? 'checked' : ''}> Count personal calendar events as busy</label>
    <label class="avck"><input type="checkbox" data-av="tasks" ${c.tasks ? 'checked' : ''}> Count my scheduled tasks (open tasks with a date and time) as busy, for <select data-av="tmins">${[[15, '15 min'], [30, '30 min'], [60, '1 hour'], [90, '90 min']].map(([a, b]) => `<option value="${a}" ${a === c.tmins ? 'selected' : ''}>${b}</option>`).join('')}</select></label>
    <p class="hint" style="margin:10px 0 4px">Lists and calendars that count as busy. Declined events and events marked “show as free” are always ignored.</p>
    ${mlists.length ? mlists.map(l => `<label class="avck"><input type="checkbox" data-av="list" data-id="${l.id}" ${c.skip.includes(l.id) ? '' : 'checked'}> <span class="dot" style="background:${lcol(l)};display:inline-block;width:9px;height:9px;border-radius:50%"></span> ${esc(l.name)}</label>`).join('') : '<p class="hint">No calendar items yet.</p>'}
  </details>`;
}
function avChange(el) {
  const k = el.dataset.av, c = avCfg();
  if (k === 'list') { const sk = new Set(c.skip); if (el.checked) sk.delete(el.dataset.id); else sk.add(el.dataset.id); c.skip = [...sk]; }
  else if (el.type === 'checkbox') c[k] = el.checked;
  else if (k === 'tz') c.tz = el.value;
  else if (el.type === 'time') { if (!el.value) return; c[k] = el.value; }
  else c[k] = +el.value;
  db.prefs.avail = c; db.prefs.updated = Date.now(); persist(); scheduleSync(); renderView();
}
document.addEventListener('toggle', e => { if (e.target.id === 'avopt') avOptOpen = e.target.open; }, true);
function viewReport() {
  const d = reportData(repOff), by = settings.reportGroup === 'list' ? 'list' : 'day', fmt = settings.reportFmt === 'md' ? 'md' : 'plain';
  const delta = d.tasks.length - d.prevCount, pct = d.withDue.length ? Math.round(d.onTime / d.withDue.length * 100) : null;
  const sec = (title, n, body, cls = '') => `<div class="card repsec" style="margin-bottom:12px"><h3 class="${cls}">${title}<span>${n}</span></h3>${body}</div>`;
  const line = (t, extra) => `<div class="rl">${t.lk ? `<span class="rlb" title="Archived">${esc(t.title)}</span>` : `<button class="rlb" data-open="${t.id}">${esc(t.title)}</button>`}<span class="hint">${extra}</span></div>`;
  const groups = repGroups(d, by);
  const wg = workGroups(d, by), nt = settings.repNotes !== false, tm = settings.repTimes !== false;
  const wkBody = () => {
    const body = wg.map(([k, g]) => `<div class="rgh">${esc(k)}${g.min ? ' · ' + esc(fmtMin(g.min)) : ''}</div>${g.items.map(it => by === 'list'
      ? `<div class="rl">${it.t.lk ? `<span class="rlb">${esc(it.t.title)}</span>` : `<button class="rlb" data-open="${it.t.id}">${esc(it.t.title)}</button>`}<span class="hint">${esc(it.days.join(', '))}${it.min ? ' · ' + esc(fmtMin(it.min)) : ''}</span></div>${it.notes.length ? `<div class="wknt">${esc(it.notes.join('; '))}</div>` : ''}`
      : `<div class="rl">${it.t.lk ? `<span class="rlb">${esc(it.t.title)}</span>` : `<button class="rlb" data-open="${it.t.id}">${esc(it.t.title)}</button>`}<span class="hint">${it.min ? esc(fmtMin(it.min)) : 'worked on'}${it.notes.length ? ' · ' + esc(it.notes.join('; ')) : ''}</span></div>`).join('')}`).join('');
    const cols = d.dayMin, grid = `grid-template-columns:minmax(0,1fr) repeat(${cols.length},minmax(30px,44px))`;
    const cell = (x, k) => { const es = x.es.filter(w => w.d === k), m = es.reduce((n, w) => n + (w.m || 0), 0); return `<span class="wkc ${es.length ? 'on' : ''}">${es.length ? (m ? esc(m >= 60 ? (m / 60).toFixed(m % 60 ? 1 : 0) + 'h' : m + 'm') : 'mark') : ''}</span>`; };
    const strip = `<div class="wkstrip"><div class="wkgr" style="${grid}"><span></span>${cols.map(c => `<b>${esc(c.label)}</b>`).join('')}</div>${d.worked.map(x => `<div class="wkgr" style="${grid}"><span class="wkt">${esc(x.t.title)}</span>${cols.map(c => cell(x, c.d)).join('')}</div>`).join('')}
      <div class="wkgr wktot" style="${grid}"><span>Effort per day</span>${cols.map(c => `<b>${c.min ? esc(fmtMin(c.min)) : '–'}</b>`).join('')}</div></div>`;
    return body + strip;
  };
  return `<h2 class="vt">Weekly report</h2>
  <div class="repnav noprint"><button class="btn sm" data-act="repprev" aria-label="Previous week">‹ Prev</button><b>${esc(repRange(d))}</b><button class="btn sm" data-act="repnext" ${repOff >= repMax() ? 'disabled' : ''} aria-label="Next week">Next ›</button>${repOff ? '<button class="btn sm" data-act="repthis">This week</button>' : ''}</div>
  <p class="hint noprint" style="margin-top:8px">Includes the weekend before (${esc(dlabel(d.w0, { month: 'short', day: 'numeric' }))}–${esc(dlabel(P.addDays(d.w0, 1), { month: 'short', day: 'numeric' }))}); this week’s weekend counts toward next week.</p>
  ${db.lists.some(l => l.noReport && !l.deleted) ? `<p class="hint noprint" style="margin-top:8px">Not included: ${db.lists.filter(l => l.noReport && !l.deleted).map(l => esc(l.name)).join(', ')} <button class="btn sm" data-go="lists">Change</button></p>` : ''}
  <div class="printonly"><b>${esc(repRange(d))}</b> · generated ${esc(new Date().toLocaleDateString())}</div>
  <div class="grid tiles" style="margin-top:12px">
    <div class="card tile ok"><b>${d.tasks.length}</b><span>Tasks completed${d.prevCount || d.tasks.length ? ` · <span style="color:${delta >= 0 ? 'var(--ok)' : 'var(--bad)'}">${delta >= 0 ? '▲' : '▼'} ${Math.abs(delta)}</span> vs last week` : ''}</span></div>
    <div class="card tile"><b>${pct === null ? '–' : pct + '%'}</b><span>Finished on time${d.withDue.length ? ` (${d.onTime}/${d.withDue.length} dated)` : ''}</span></div>
    <div class="card tile"><b>${d.meetings.length}</b><span>Meeting${d.meetings.length === 1 ? '' : 's'}</span></div>
    <div class="card tile ${d.slipped.length ? 'bad' : ''}"><b>${d.slipped.length}</b><span>Still open from this week</span></div>
  </div>
  ${d.worked.length ? `<p class="hint wksum">${IC('clock')} ${d.worked.length} open task${d.worked.length === 1 ? '' : 's'} worked on${d.workMin ? ' (' + esc(fmtMin(d.workMin)) + ' logged)' : ''}</p>` : ''}
  <div class="card noprint" style="margin-bottom:12px"><div class="row" style="justify-content:space-between"><div class="row"><span class="hint">Group by</span><div class="seg"><button class="${by === 'day' ? 'on' : ''}" data-act="repgroup" data-id="day">Day</button><button class="${by === 'list' ? 'on' : ''}" data-act="repgroup" data-id="list">List</button></div></div>
    <div class="row"><select id="repfmt" aria-label="Copy format"><option value="plain" ${fmt === 'plain' ? 'selected' : ''}>Plain text</option><option value="md" ${fmt === 'md' ? 'selected' : ''}>Markdown</option></select><button class="btn pri sm" data-act="repcopy">Copy report</button><button class="btn sm" data-act="repprint">Print / PDF</button><button class="btn sm" data-act="repcsv">CSV</button></div></div>
    <div class="row wkopt"><span class="hint">In the copied text:</span><label class="hint"><input type="checkbox" id="rp-notes" ${nt ? 'checked' : ''}> effort notes</label><label class="hint"><input type="checkbox" id="rp-times" ${tm ? 'checked' : ''}> times</label></div></div>
  ${sec('✓ Completed', d.tasks.length, groups.length ? groups.map(([k, arr]) => `<div class="rgh">${esc(k)} · ${arr.length}</div>${arr.map(t => line(t, esc(by === 'list' ? dlabel(new Date(t.doneAt)) : (listById(t.list) || {}).name || ''))).join('')}`).join('') : '<div class="empty">Nothing completed in this week.</div>', 'ok')}
  ${d.worked.length ? sec(IC('clock') + ' Worked on (still open)', d.worked.length, wkBody(), 'wk') : ''}
  ${d.meetings.length ? sec(IC('users') + ' Meetings', d.meetings.length, d.meetings.map(t => line(t, esc(fmtDT(new Date(t.meeting.start))) + (t.meeting.attendees?.length ? ` · ${t.meeting.attendees.length} people` : ''))).join('')) : ''}
  ${d.slipped.length ? sec('Still open from this week', d.slipped.length, d.slipped.map(t => line(t, 'was due ' + esc(fmtDay(t.due)))).join(''), 'bad') : ''}
  ${d.next.length ? sec('Coming up next week', d.next.length, d.next.map(t => line(t, esc(fmtDay(t.due)) + (t.time ? ' · ' + esc(fmtTime(t.time)) : ''))).join('')) : ''}`;
}
function reportText(d, fmt, by) {
  const md = fmt === 'md', H = s => md ? `\n## ${s}\n` : `\n${s.toUpperCase()}\n`, B = md ? '- ' : '• ';
  const delta = d.tasks.length - d.prevCount, pct = d.withDue.length ? Math.round(d.onTime / d.withDue.length * 100) + '% on time, ' : '';
  const out = [(md ? '# ' : '') + `Weekly report — ${repRange(d)}`,
    `${d.tasks.length} tasks completed (${delta >= 0 ? '+' : ''}${delta} vs last week), ${pct}${d.meetings.length} meeting${d.meetings.length === 1 ? '' : 's'}, ${d.worked.length ? d.worked.length + ' open task' + (d.worked.length === 1 ? '' : 's') + ' worked on' + (settings.repTimes !== false && d.workMin ? ' (' + fmtMin(d.workMin) + ' logged)' : '') + ', ' : ''}${d.slipped.length} still open.`];
  out.push(H('Completed'));
  if (!d.tasks.length) out.push('(nothing completed this week)');
  repGroups(d, by).forEach(([k, arr]) => { out.push((md ? '### ' : '') + k); arr.forEach(t => out.push(B + t.title + (by === 'day' && (listById(t.list) || {}).name ? ` (${listById(t.list).name})` : ''))); out.push(''); });
  if (d.worked.length) { out.push(H('Worked on (still open)')); workLines(d, by, md, B).forEach(l => out.push(l)); }
  if (d.meetings.length) { out.push(H('Meetings')); d.meetings.forEach(t => out.push(B + fmtDT(new Date(t.meeting.start)) + ' — ' + t.title)); }
  if (d.slipped.length) { out.push(H('Still open from this week')); d.slipped.forEach(t => out.push(B + t.title + ` (was due ${fmtDay(t.due)})`)); }
  if (d.next.length) { out.push(H('Coming up next week')); d.next.forEach(t => out.push(B + t.title + ` (${fmtDay(t.due)})`)); }
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim() + '\n';
}
const csvCell = v => { let s = String(v ?? ''); if (/^[=+\-@\t\r]/.test(s)) s = "'" + s; return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
function reportCSV(d) {
  const rows = [['Type', 'Date', 'Time', 'Task', 'List', 'Due', 'Priority', 'Tags', 'Notes']];
  d.tasks.forEach(t => { const c = new Date(t.doneAt); rows.push(['Completed', ymd(c), c.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' }), t.title, (listById(t.list) || {}).name || '', t.due, ['', 'Low', 'Medium', 'High'][t.priority], t.tags.join(' '), t.notes]); });
  d.meetings.forEach(t => { const c = new Date(t.meeting.start); rows.push(['Meeting', ymd(c), c.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' }), t.title, (listById(t.list) || {}).name || '', t.due, '', t.tags.join(' '), '']); });
  d.worked.forEach(x => x.es.forEach(w => rows.push(['Worked on', w.d, w.m ? fmtMin(w.m) : '', x.t.title, (listById(x.t.list) || {}).name || '', x.t.due, ['', 'Low', 'Medium', 'High'][x.t.priority], x.t.tags.join(' '), w.note || ''])));
  d.slipped.forEach(t => rows.push(['Still open', '', '', t.title, (listById(t.list) || {}).name || '', t.due, ['', 'Low', 'Medium', 'High'][t.priority], t.tags.join(' '), t.notes]));
  return rows.map(r => r.map(csvCell).join(',')).join('\r\n');
}
function download(name, text, type) {
  const b = new Blob(['﻿' + text], { type }), u = URL.createObjectURL(b), a = document.createElement('a');
  a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 3000);
}
async function reportAct(a, id) {
  const d = reportData(repOff), by = settings.reportGroup === 'list' ? 'list' : 'day';
  if (a === 'repprev') { repOff--; renderView(); }
  else if (a === 'repnext') { if (repOff < repMax()) { repOff++; renderView(); } }
  else if (a === 'repweek') { repOff = repMax(); navTo('report'); }
  else if (a === 'repthis') { repOff = 0; renderView(); }
  else if (a === 'repgroup') { settings.reportGroup = id; saveSettings(); renderView(); }
  else if (a === 'repcopy') {
    const text = reportText(d, settings.reportFmt === 'md' ? 'md' : 'plain', by);
    try { await navigator.clipboard.writeText(text); toast('Report copied — paste it into Outlook, Teams or a doc'); }
    catch { const m = modal(`<h2>Copy report</h2><p class="hint">Your browser blocked automatic copying. Select all and copy:</p><textarea id="repbox" readonly style="min-height:260px"></textarea><div class="row" style="justify-content:flex-end"><button class="btn pri" id="repok">Done</button></div>`); const box = $('#repbox', m); box.value = text; box.focus(); box.select(); $('#repok', m).onclick = () => m.close(); }
  }
  else if (a === 'repprint') { try { window.print(); } catch { toast('Printing isn’t available here — use Copy report or CSV'); } }
  else if (a === 'repcsv') { download(`weekly-report-${ymd(d.s)}.csv`, reportCSV(d), 'text/csv;charset=utf-8'); toast('Downloading CSV…'); }
}

/* ---------- search ---------- */
let searchFocusPending = false;
const tokensOf = s => s.toLowerCase().split(/\s+/).filter(Boolean);
function hl(raw, toks) {
  raw = String(raw ?? ''); if (!toks.length) return esc(raw);
  const re = new RegExp('(' + toks.map(x => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|') + ')', 'ig');
  return raw.split(re).map((p, i) => i % 2 ? `<mark>${esc(p)}</mark>` : esc(p)).join('');
}
function searchFields(t) {
  const m = t.meeting || {};
  return [['Notes', t.notes], ['Step', t.steps.map(s => s.t).join(' \u2022 ')], ['Tag', t.tags.map(x => '@' + x).join(' ')], ['Attendees', (m.attendees || []).join(', ')],
    ['Organizer', m.organizer], ['Where', m.where], ['Agenda', (m.agenda || []).join(' \u2022 ')], ['List', (listById(t.list) || {}).name], ['Source', t.source]];
}
function searchHits(toks) {
  return live().map(t => {
    const title = t.title.toLowerCase(), fields = searchFields(t), all = (title + ' ' + fields.map(f => (f[1] || '').toLowerCase()).join(' '));
    if (!toks.every(x => all.includes(x))) return null;
    let score = 0; toks.forEach(x => { if (title.startsWith(x)) score += 3; else if (title.includes(x)) score += 2; });
    let snip = '';
    if (!toks.every(x => title.includes(x))) { // matched somewhere other than the title: show where
      const f = fields.find(f => f[1] && toks.some(x => f[1].toLowerCase().includes(x)));
      if (f) { const low = f[1].toLowerCase(), k = Math.min(...toks.map(x => low.indexOf(x)).filter(n => n >= 0)), s = Math.max(0, k - 30);
        snip = `<b>${f[0]}:</b> ${s ? '\u2026' : ''}${hl(f[1].slice(s, s + 110), toks)}${f[1].length > s + 110 ? '\u2026' : ''}`; }
    }
    return { t, score, snip };
  }).filter(Boolean).sort((a, b) => (a.t.done - b.t.done) || (b.score - a.score) || byDue(a.t, b.t));
}
function resultsHTML() {
  const toks = tokensOf(q);
  if (!toks.length) return '<div class="empty">Search titles, notes, tags, steps, attendees, locations and list names.<br>Completed tasks are included.</div>';
  const hits = searchHits(toks);
  if (!hits.length) return `<div class="empty">No tasks match “${esc(q)}”.</div>`;
  return `<p class="sub" style="margin:4px 2px 8px">${hits.length} result${hits.length === 1 ? '' : 's'}</p><div class="card tg">${hits.slice(0, 200).map(h => taskRow(h.t, { hl: toks, snip: h.snip })).join('')}</div>${hits.length > 200 ? '<div class="hint" style="padding:8px">Showing the first 200 — narrow your search.</div>' : ''}`;
}
function viewSearch() {
  return `<h2 class="vt">Search</h2><div class="searchbox"><input id="sq" type="search" inputmode="search" enterkeyhint="search" autocomplete="off" autocapitalize="off" spellcheck="false" placeholder="Search tasks, notes, tags, people…" value="${esc(q)}"><button class="btn sm" id="sqClear" aria-label="Clear search">✕</button></div><div id="sres">${resultsHTML()}</div>`;
}
function goSearch() { searchFocusPending = true; closeDrawer(); navTo('search'); }
function afterRender() { if (searchFocusPending && route()[0] === 'search') { searchFocusPending = false; const el = $('#sq'); if (el) { el.focus(); el.select(); } } }

/* ---------- lists overview (the only way to reach lists on a phone) ---------- */
/* lists grouped into Work (included in the Weekly report) and Personal, each section carries its stripe colour */
function listCard(l) {
  const all = live().filter(t => t.list === l.id), o = all.filter(t => !t.done).length, pc = all.length ? Math.round((all.length - o) / all.length * 100) : 0;
  return `<button class="lcard" data-go="list/${l.id}"><div class="row" style="justify-content:space-between"><span><span style="color:${lcol(l)}">●</span> ${esc(l.name)}</span><span class="hint">${o} open</span></div></button>`;
}
function listSections(f) {
  const ls = f ? lists().filter(f) : lists();
  return [['w', ls.filter(l => !l.noReport)], ['p', ls.filter(l => l.noReport)]].filter(([, a]) => a.length)
    .map(([k, a]) => `<div class="ksec k${k}"><div class="grp ksh">${kindName(k)} · ${a.length}</div><div class="grid">${a.map(listCard).join('')}</div></div>`).join('');
}
let doneOpen = false; // Completed section inside a list: collapsed until opened, remembered while the app is open
function doneGroup(items) {
  return items.length ? `<details class="dgrp" id="dgrp" ${doneOpen ? 'open' : ''}><summary class="grp">Completed · ${items.length}</summary><div class="card tg">${items.map(t => taskRow(t)).join('')}</div></details>` : '';
}
document.addEventListener('toggle', e => { if (e.target.id === 'dgrp') doneOpen = e.target.open; }, true);
/* ---------- projects: a layer over lists and tasks ---------- */
const projects = () => (db.projects || []).filter(p => !p.deleted);
const projById = id => id ? (db.projects || []).find(p => p.id === id && !p.deleted) : null;
const projOfList = l => (l && l.project && projById(l.project)) ? l.project : '';
const projOf = t => (t.project && projById(t.project)) ? t.project : projOfList(db.lists.find(l => l.id === t.list));
const projMeetings = id => live().filter(t => t.meeting && t.meeting.start && projOf(t) === id);
const projTasks = id => live().filter(t => !t.ce && !t.meeting && projOf(t) === id);
const projLists = id => lists().filter(l => l.project === id);
const pcol = p => kindColor(p.kind === 'p' ? 'p' : 'w');
const HEALTH = { ok: 'On track', risk: 'At risk', blocked: 'Blocked' };
const SEV = { blocked: 0, risk: 1, ok: 2 };
const pMask = p => p.kind === 'p' && hideEv() && !evShow.has('j' + p.id);
const shortDay = s => s ? dateOf(s).toLocaleDateString(undefined, { month: 'short', day: 'numeric' }) : '';
const msPct = m => m.done ? 100 : Math.max(0, Math.min(100, Math.round(+m.pct || 0)));
const projPct = p => { const m = p.ms || []; return m.length ? Math.round(m.reduce((s, x) => s + msPct(x), 0) / m.length) : 0; };
function projStats(p) {
  const all = projTasks(p.id), open = all.filter(t => !t.done), td = todayStr(), cont = !!p.cont, ms = cont ? [] : (p.ms || []);
  const pct = cont ? 0 : projPct(p), blocked = open.filter(t => t.status === 'blocked');
  const msLate = ms.filter(m => !m.done && m.due && m.due < td);
  let h = 'ok';
  if (!cont && (msLate.length || (p.due && p.due < td && pct < 100))) h = 'risk';
  if (p.health) h = p.health;
  const nextMs = ms.filter(m => !m.done).sort((a, b) => (a.due || '9').localeCompare(b.due || '9'))[0];
  return { cont, all, open, pct, health: h, blocked, nextMs, msDone: ms.filter(m => m.done).length, msTotal: ms.length };
}
const contChip = '<span class="hp h-cont">Continuous</span>';
const hpChip = h => `<span class="hp h-${h}">${HEALTH[h]}</span>`;
const pbar = (pct, c) => `<span class="pbar"><i style="width:${pct}%;background:${c}"></i></span>`;
const projChip = (t, opts = {}) => {
  if (opts.noProj) return '';
  const p = projById(projOf(t)); if (!p) return '';
  return `<span class="pchip" style="--pc:${pcol(p)}" title="Project">${esc(p.name)}</span>`;
};
const statusChip = t => t.done || !t.status ? '' : `<span class="hp h-${t.status === 'blocked' ? 'blocked' : 'risk'}">${t.status === 'blocked' ? 'Blocked' : 'Doing'}</span>`;
const waitChip = t => !t.done && t.wait ? `<span title="Waiting on">${IC('clock')} ${esc(t.wait)}</span>` : '';

let projFilter = 'active';
function projCard(p) {
  const s = projStats(p), m = pMask(p), c = pcol(p);
  const eye = p.kind === 'p' && hideEv() ? `<button class="evb ptb" data-act="ptog" data-id="j${p.id}" aria-label="${m ? 'Show' : 'Hide'}">${IC(m ? 'eye' : 'eyeoff')}</button>` : '';
  const nm = m ? '<span class="ptm">Personal project</span>' : esc(p.name);
  return `<div class="pcard" style="--pc:${c}" data-go="project/${p.id}"><div class="pch"><b>${nm}</b>${eye}${m ? '' : hpChip(s.health)}</div>
    <div class="hint">${p.kind === 'p' ? 'Personal' : 'Work'}${p.due && !m && !s.cont ? ' · due ' + shortDay(p.due) : ''}</div>
    ${s.cont ? `<div class="pbw">${contChip}<span class="hint">Ongoing, no end date</span></div><div class="hint">${s.open.length} open task${s.open.length === 1 ? '' : 's'}</div></div>` : `<div class="pbw">${pbar(s.pct, c)}<span class="hint">${s.pct}%</span></div>
    <div class="hint">${s.msTotal ? s.msDone + ' of ' + s.msTotal + ' milestones' : 'No milestones yet'}${s.nextMs && !m ? ` · ${IC('flag')} ${esc(s.nextMs.name)}${s.nextMs.due ? ', ' + shortDay(s.nextMs.due) : ''}` : ''}</div></div>`}`;
}
function viewProjects() {
  const all = projects(), act = all.filter(p => !p.done);
  const show = projFilter === 'w' ? act.filter(p => p.kind !== 'p') : projFilter === 'p' ? act.filter(p => p.kind === 'p') : act;
  show.sort((a, b) => SEV[projStats(a).health] - SEV[projStats(b).health] || (a.due || '9').localeCompare(b.due || '9'));
  const tab = (k, n, c) => `<button class="ptab ${projFilter === k ? 'on' : ''}" data-act="pftab" data-id="${k}">${n} ${c}</button>`;
  return `<h2 class="vt">Projects</h2><p class="sub"><button class="btn pri sm" data-act="newproj">＋ New project</button></p>
  <div class="ptabs">${tab('active', 'Active', act.length)}${tab('w', 'Work', act.filter(p => p.kind !== 'p').length)}${tab('p', 'Personal', act.filter(p => p.kind === 'p').length)}<button class="ptab" data-act="projarch">Completed · Archive</button></div>
  ${show.length ? `<div class="grid">${show.map(projCard).join('')}</div>` : `<div class="empty">${all.length ? 'Nothing here.' : 'No projects yet. A project groups lists and tasks, tracks progress and milestones, and shows up on your dashboard.'}</div>`}`;
}
let msEdit = '', msDraft = [], noteDraft = '';
const fmtStamp = ts => { const d = new Date(ts); return d.toLocaleDateString(undefined, { weekday: 'short', month: 'short', day: 'numeric', year: d.getFullYear() === new Date().getFullYear() ? undefined : 'numeric' }) + ' · ' + d.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' }); };
function msEditHTML(p) {
  const n = msDraft.length;
  return `<div class="mse">${msDraft.map((m, i) => `<div class="msr"><div class="msmv"><button class="btn sm" data-act="msup" data-id="${i}" ${i ? '' : 'disabled'} aria-label="Move up">▲</button><button class="btn sm" data-act="msdn" data-id="${i}" ${i < n - 1 ? '' : 'disabled'} aria-label="Move down">▼</button></div>
    <label class="msdn"><input type="checkbox" data-msi="${i}" data-msf="done" ${m.done ? 'checked' : ''}> Done</label>
    <input class="msname" data-msi="${i}" data-msf="name" value="${esc(m.name)}" placeholder="Milestone name" aria-label="Milestone name">
    <input type="date" data-msi="${i}" data-msf="due" value="${m.due || ''}" aria-label="Due date">
    <label class="mspct">${m.done ? '100' : `<input type="number" min="0" max="100" step="5" data-msi="${i}" data-msf="pct" value="${msPct(m)}" aria-label="Percent complete">`}%</label>
    <button class="lkx" data-act="msdel" data-id="${i}" aria-label="Delete milestone">×</button></div>`).join('') || '<div class="hint">No milestones yet.</div>'}
    <div class="row padd"><button class="btn sm" data-act="msadd">＋ Add milestone</button><span style="flex:1"></span><button class="btn" data-act="mscancel">Cancel</button><button class="btn pri" data-act="mssave">Save milestones</button></div>
    <p class="hint">Overall progress is the average of the milestones: a finished one counts 100%, an unfinished one counts the percent you estimate. Nothing is saved or synced until you press Save.</p></div>`;
}
function viewProject(id) {
  const p = projById(id); if (!p) return '<h2 class="vt">Project</h2><div class="empty">That project was deleted, archived or isn’t synced yet. <a href="#/projects">All projects</a></div>';
  const s = projStats(p), td = todayStr(), c = pcol(p), editing = msEdit === p.id;
  const left = p.due && !p.cont ? Math.ceil((dateOf(p.due) - dateOf(td)) / DAY) : null;
  const dates = p.cont ? 'Continuous' : [p.start ? shortDay(p.start) : '', p.due ? shortDay(p.due) : ''].filter(Boolean).join(' to ');
  const ms = p.ms || [], nextId = (s.nextMs || {}).id;
  const grp = (title, arr, cls) => arr.length ? `<div class="grp ${cls || ''}">${title} · ${arr.length}</div><div class="card tg">${arr.map(t => taskRow(t, { noProj: true })).join('')}</div>` : '';
  const blocked = s.open.filter(t => t.status === 'blocked'), rest = s.open.filter(t => t.status !== 'blocked').sort(byDue);
  const doneL = s.all.filter(t => t.done).sort((a, b) => b.doneAt - a.doneAt).slice(0, 10);
  const pls = projLists(p.id), free = lists().filter(l => !l.cal && !projOfList(l));
  const notes = (p.comments || []).slice().sort((x, y) => y.at - x.at);
  return `<h2 class="vt" style="color:${c}">${esc(p.name)}</h2>
  <p class="sub">${p.kind === 'p' ? 'Personal' : 'Work'}${dates ? ' · ' + dates : ''}${left != null ? ` · ${left < 0 ? Math.abs(left) + ' days late' : left + ' days left'}` : ''}
    <button class="btn sm" data-act="editproj" data-id="${p.id}">Edit</button> <button class="btn sm" data-act="doneproj" data-id="${p.id}">${p.cont ? 'Close project' : 'Mark complete'}</button> <button class="btn sm" data-act="copyproj" data-id="${p.id}">${IC('note')} Copy status</button></p>
  <div class="card pov"><div class="pbw big">${s.cont ? `${contChip}<span class="hint">Ongoing. No percentage or milestones. Close it when it’s finished.</span>` : `${pbar(s.pct, c)}<b>${s.pct}%</b><span class="hint">${s.msTotal ? s.msDone + ' of ' + s.msTotal + ' milestones done' : 'Add milestones to track progress'}</span>`}
    <select id="p-health" data-id="${p.id}" class="hsel" aria-label="Health">${[['', 'Health: auto (' + HEALTH[s.health] + ')'], ['ok', 'On track'], ['risk', 'At risk'], ['blocked', 'Blocked'], [s.cont ? 'dated' : 'cont', s.cont ? 'Switch to dated project' : 'Switch to Continuous']].map(([v, n]) => `<option value="${v}" ${(p.health || '') === v ? 'selected' : ''}>${n}</option>`).join('')}</select></div>
    ${(() => { const r = riskInfo(p); return r && !sugOff('risk:' + p.id) ? `<div class="sgrow warn">${IC('bulb')}<span>Suggest At risk: ${esc(r)}</span><span class="row"><button class="btn sm" data-act="sugrisk" data-id="${p.id}">Set At risk</button><button class="btn sm" data-act="sugx" data-id="risk:${p.id}" data-ms="${7 * DAY}">Ignore for 7 days</button></span></div>` : ''; })()}
    ${s.cont ? '' : editing ? msEditHTML(p) : `${ms.length ? `<div class="pms">${ms.map(m => `<div class="${m.done ? 'd' : m.id === nextId ? 'n' : ''}"><b>${esc(m.name)}</b><span>${m.done ? '✓ done' : msPct(m) + '%'}${m.due ? ' · ' + shortDay(m.due) : ''}</span></div>`).join('')}</div>` : ''}
    <div class="row padd" style="margin-bottom:0"><button class="btn sm" data-act="msedit" data-id="${p.id}">${ms.length ? 'Edit milestones' : '＋ Add milestones'}</button></div>`}</div>
  <div class="card pnotes"><h3>Notes</h3><textarea id="p-note" rows="3" placeholder="Add an update. It’s saved as a dated comment.">${esc(noteDraft)}</textarea>
    <div class="row" style="justify-content:flex-end;margin-top:6px"><button class="btn pri sm" data-act="addnote" data-id="${p.id}">Add note</button></div>
    ${notes.map(n => `<div class="pnote"><div class="hint">${fmtStamp(n.at)}<button class="lkx" data-act="delnote" data-id="${p.id}|${n.id}" aria-label="Delete note">×</button></div><div class="pnt">${esc(n.text)}</div></div>`).join('')}</div>
  ${projEffortHTML(p)}
  <div class="grp">Your tasks</div><p class="hint" style="margin:-2px 4px 8px">Tasks are for you. They don’t count toward progress, but you can add them when you copy the status.</p>
  <div class="row padd"><input id="p-add" data-id="${p.id}" class="fld addin" placeholder="Add a task to this project and press Enter"></div>
  ${grp('Blocked', blocked, 'bad')}${grp('Open', rest)}${s.all.length ? '' : '<div class="empty">No tasks yet.</div>'}
  ${doneL.length ? `<details class="pdone"><summary>Completed tasks · ${s.all.length - s.open.length}</summary><div class="card tg">${doneL.map(t => taskRow(t, { noProj: true })).join('')}</div></details>` : ''}
  ${projMeetHTML(p)}
  <div class="grp">Lists in this project · ${pls.length}</div>
  <div class="grid">${pls.map(l => `<div class="lcard pl"><button class="plink" data-go="list/${l.id}"><span style="color:${lcol(l)}">●</span> ${esc(l.name)}</button><span class="hint">${live().filter(t => t.list === l.id && !t.done).length} open</span><button class="lkx" data-act="pjunlist" data-id="${l.id}" title="Remove from project" aria-label="Remove from project">×</button></div>`).join('')}</div>
  <div class="row padd"><button class="btn sm" data-act="pjnewlist" data-id="${p.id}">＋ New list in project</button>${free.length ? `<select id="p-addlist" data-id="${p.id}" class="hsel"><option value="">Add an existing list…</option>${free.map(l => `<option value="${l.id}">${esc(l.name)}</option>`).join('')}</select>` : ''}</div>`;
}
function projMeetHTML(p) {
  const nowT = Date.now(), st = t => +new Date(t.meeting.start), en = t => +new Date(t.meeting.end || t.meeting.start), all = projMeetings(p.id);
  const up = all.filter(t => en(t) >= nowT).sort((a, b) => st(a) - st(b)), past = all.filter(t => en(t) < nowT).sort((a, b) => st(b) - st(a));
  const row = t => { const m = p.cont ? null : (p.ms || []).find(x => x.id === t.ms); return `<div class="pmr"><button class="pmm" data-open="${t.id}"><span class="pmd">${fmtDay(t.due)} · ${esc(mtgTime(t))}</span><span class="pmt">${esc(t.title)}</span>${m ? `<span class="hint">${IC('flag')} ${esc(m.name)}</span>` : ''}</button>${t.meeting.link && en(t) >= nowT ? `<a class="btn sm" href="${esc(t.meeting.link)}" target="_blank" rel="noopener">Join</a>` : ''}<button class="lkx" data-act="mtgrm" data-id="${t.id}" title="Remove from project" aria-label="Remove from project">×</button></div>`; };
  const cand = live().filter(t => t.meeting && t.meeting.start && projOf(t) !== p.id && st(t) > nowT - 14 * DAY && st(t) < nowT + 60 * DAY).sort((a, b) => st(a) - st(b));
  return `<div class="grp">Meetings · ${all.length}</div><p class="hint" style="margin:-2px 4px 8px">Meetings from your calendar tracked with this project. This only labels them here: nothing is sent back to your calendar.</p>
  ${up.length ? `<div class="card tg pmw">${up.map(row).join('')}</div>` : ''}${all.length ? '' : '<div class="empty">No meetings in this project yet.</div>'}
  ${past.length ? `<details class="pdone"><summary>Past meetings · ${past.length}</summary><div class="card tg pmw">${past.slice(0, 20).map(row).join('')}</div></details>` : ''}
  ${cand.length ? `<div class="row padd"><select id="p-addmtg" data-id="${p.id}" class="hsel"><option value="">Add a meeting…</option>${cand.map(t => `<option value="${t.id}">${esc(fmtDay(t.due) + ' ' + mtgTime(t) + ' — ' + t.title)}</option>`).join('')}</select></div>` : ''}`;
}
const projEffTasks = p => live().concat(arcCache).filter(t => !t.meeting && !t.ce && projOf(t) === p.id && wkList(t).length);
function projEffortWeek(p) { const td = P.sod(new Date()), a = ymd(P.addDays(td, -((td.getDay() + 6) % 7))), b = ymd(P.addDays(td, 1)); return projEffTasks(p).map(t => ({ t, min: wkMin(t, a, b), has: wkList(t).some(w => w.d >= a && w.d < b) })).filter(x => x.has); }
function projEffortHTML(p) {
  const ts = projEffTasks(p); if (!ts.length) return '';
  const td = P.sod(new Date()), mon = P.addDays(td, -((td.getDay() + 6) % 7)), wk = [];
  for (let i = 4; i >= 0; i--) { const a = P.addDays(mon, -7 * i), b = P.addDays(a, 7); wk.push({ label: i ? dlabel(a, { month: 'short', day: 'numeric' }) : 'This week', min: ts.reduce((n, t) => n + wkMin(t, ymd(a), ymd(b)), 0) }); }
  const mx = Math.max(1, ...wk.map(x => x.min)), tot = ts.reduce((n, t) => n + wkMin(t), 0);
  const per = ts.map(t => ({ t, min: wkMin(t), n: new Set(wkList(t).map(w => w.d)).size })).sort((a, b) => b.min - a.min || b.n - a.n).slice(0, 6), pm = Math.max(1, ...per.map(x => x.min));
  return `<div class="card peff"><h3>${IC('clock')} Effort <span class="hint">${tot ? esc(fmtMin(tot)) + ' logged' : 'time not logged'}</span></h3>
    <div class="wkbars">${wk.map(x => `<div class="wkbr"><span>${esc(x.label)}</span><i><u style="width:${Math.round(x.min / mx * 100)}%"></u></i><b>${x.min ? esc(fmtMin(x.min)) : '–'}</b></div>`).join('')}</div>
    <div class="hint" style="margin:10px 0 4px">Where it went</div>
    ${per.map(x => `<div class="wkbr"><span class="wkt">${x.t.lk ? esc(x.t.title) : `<button class="rlb" data-open="${x.t.id}">${esc(x.t.title)}</button>`}</span><i><u style="width:${Math.round(x.min / pm * 100)}%"></u></i><b>${x.min ? esc(fmtMin(x.min)) : x.n + ' d'}</b></div>`).join('')}
    <p class="hint" style="margin:8px 0 0">Logged effort doesn’t change percent complete. That still comes only from milestones.</p></div>`;
}
function statusText(p, o) {
  const s = projStats(p), ms = p.cont ? [] : (p.ms || []);
  let t = `${p.name} — ${s.cont ? 'continuous' : s.pct + '% complete'}, ${HEALTH[s.health].toLowerCase()}${p.due ? ', due ' + shortDay(p.due) : ''}`;
  if (o.ms && ms.length) t += '\nMilestones:\n' + ms.map(m => `  ${m.done ? '✓' : '○'} ${m.name}${m.done ? '' : ' — ' + msPct(m) + '%'}${m.due ? ' (' + shortDay(m.due) + ')' : ''}`).join('\n');
  const n = (p.comments || []).slice().sort((x, y) => y.at - x.at)[0];
  if (o.note && n) t += `\nLatest update (${new Date(n.at).toLocaleDateString(undefined, { month: 'short', day: 'numeric' })}): ${n.text}`;
  if (o.mtg) { const nowT = Date.now(), mm = projMeetings(p.id).sort((a, b) => new Date(a.meeting.start) - new Date(b.meeting.start)), f = x => `  - ${shortDay(x.due)}: ${x.title}`; const held = mm.filter(x => +new Date(x.meeting.end || x.meeting.start) < nowT), nxt = mm.filter(x => !held.includes(x));
    if (held.length) t += '\nMeetings held:\n' + held.map(f).join('\n'); if (nxt.length) t += '\nUpcoming meetings:\n' + nxt.map(f).join('\n'); }
  if (o.eff) { const ef = projEffortWeek(p); if (ef.length) { const m = ef.reduce((n, x) => n + x.min, 0); t += `\nWorked ${m ? +(m / 60).toFixed(1) + ' h ' : 'on it '}this week on: ${ef.map(x => x.t.title).join(', ')}`; } }
  const ts = (o.tasks || []).map(id => byId(id)).filter(Boolean);
  if (ts.length) t += '\nTasks:\n' + ts.map(x => `  - ${x.title}${x.due ? ' (due ' + shortDay(x.due) + ')' : ''}${x.status === 'blocked' ? ' — blocked' : x.status === 'doing' ? ' — in progress' : ''}${x.wait ? ', waiting on ' + x.wait : ''}`).join('\n');
  return t;
}
function copyDialog(p) {
  const open = projStats(p).open.slice().sort(byDue), hasNote = (p.comments || []).length;
  const d = modal(`<h2>Copy status</h2>
    <label class="hint pjchk"><input type="checkbox" id="cs-ms" ${p.cont ? 'disabled' : 'checked'}> Milestones</label>
    <label class="hint pjchk"><input type="checkbox" id="cs-mtg" ${projMeetings(p.id).length ? 'checked' : 'disabled'}> Meetings</label>
    <label class="hint pjchk"><input type="checkbox" id="cs-eff" ${projEffortWeek(p).length ? 'checked' : 'disabled'}> Effort this week</label>
    <label class="hint pjchk"><input type="checkbox" id="cs-note" ${hasNote ? 'checked' : 'disabled'}> Latest note</label>
    ${open.length ? `<div class="hint" style="margin:8px 0 2px">Add tasks to the report</div><div class="cstasks">${open.map(t => `<label class="hint pjchk"><input type="checkbox" class="cs-t" value="${t.id}"> ${esc(t.title)}${t.due ? ' · ' + shortDay(t.due) : ''}</label>`).join('')}</div>` : ''}
    <textarea id="cs-prev" rows="9" readonly style="width:100%;margin-top:10px"></textarea>
    <div class="row" style="justify-content:flex-end"><button class="btn" id="cs-c">Close</button><button class="btn pri" id="cs-ok">Copy</button></div>`);
  const upd = () => { $('#cs-prev', d).value = statusText(p, { ms: $('#cs-ms', d).checked && !p.cont, note: $('#cs-note', d).checked, eff: $('#cs-eff', d).checked, mtg: $('#cs-mtg', d).checked, tasks: [...d.querySelectorAll('.cs-t:checked')].map(x => x.value) }); };
  d.addEventListener('change', upd); upd();
  $('#cs-c', d).onclick = () => d.close();
  $('#cs-ok', d).onclick = () => { const txt = $('#cs-prev', d).value; (navigator.clipboard ? navigator.clipboard.writeText(txt) : Promise.reject()).then(() => { toast('Status copied'); d.close(); }, () => { $('#cs-prev', d).select(); toast('Press Ctrl/Cmd+C to copy'); }); };
}
/* completed projects move to the Archive: saved there first, then removed from the live data (read-only, backed up once) */
let projCache = [];
async function archiveProject(p) {
  if (!ARC.ok) return toast('The archive isn’t available in this browser');
  const s = projStats(p), now = Date.now(), cp = x => JSON.parse(JSON.stringify(x));
  const rec = { id: p.id, name: p.name, kind: p.kind, start: p.start || '', due: p.due || '', ms: s.cont ? [] : cp(p.ms || []), comments: cp(p.comments || []), pct: s.cont ? null : s.pct, cont: s.cont, health: s.health, lists: projLists(p.id).map(l => l.name), tasks: s.all.map(t => ({ t: t.title, done: !!t.done, due: t.due })), meetings: projMeetings(p.id).map(t => ({ t: t.title, start: t.meeting.start })), arch: now, color: pcol(p) };
  await ARC.put([rec], 'projects');
  projCache = projCache.filter(x => x.id !== p.id).concat(rec);
  projLists(p.id).forEach(l => { l.project = ''; l.updated = now; });
  live().filter(t => t.project === p.id).forEach(t => { t.project = ''; touch(t); });
  Object.keys(p).forEach(k => delete p[k]); Object.assign(p, { id: rec.id, deleted: true, arch: true, updated: now });
  arcTab = 'projects'; commit(); navTo('archive'); toast('Project archived');
}
function projectsCard() {
  const act = projects().filter(p => !p.done); if (!act.length) return '';
  const rows = act.map(p => [p, projStats(p)]).sort((a, b) => SEV[a[1].health] - SEV[b[1].health] || (a[0].due || '9').localeCompare(b[0].due || '9'));
  return `<div class="card"><h3><span>${IC('proj')} Projects</span> <button class="btn sm" data-go="projects">See all</button></h3>${rows.map(([p, s]) => {
    const m = pMask(p), c = pcol(p), eye = p.kind === 'p' && hideEv() ? `<button class="evb ptb" data-act="ptog" data-id="j${p.id}" aria-label="${m ? 'Show' : 'Hide'}">${IC(m ? 'eye' : 'eyeoff')}</button>` : '';
    const nx = m || !dashPj.has(p.id) ? [] : s.open.slice().sort((a, b) => (a.status === 'blocked') - (b.status === 'blocked') || byDue(a, b)).slice(0, 2);
    return `<div class="pjr"><div class="pjh" data-go="project/${p.id}" style="--pc:${c}">${m ? '' : `<button class="chv ${dashPj.has(p.id) ? 'open' : ''}" data-act="pjdtog" data-id="${p.id}" aria-label="${dashPj.has(p.id) ? 'Hide tasks' : 'Show tasks'}">${IC('chev')}</button>`}<b>${m ? '<span class="ptm">Personal project</span>' : esc(p.name)}</b>${eye}${s.cont ? '' : pbar(s.pct, c) + `<span class="hint">${s.pct}%</span>`}${m ? '' : (s.cont ? contChip : '') + hpChip(s.health)}</div>
      ${nx.map(t => `<div class="pjt"><button class="ck" data-done="${t.id}" aria-label="Complete">✓</button><a href="#" data-open="${t.id}">${esc(t.title)}</a>${statusChip(t)}<span class="d ${t.due && t.due < todayStr() ? 'od' : t.due === todayStr() ? 'td' : ''}">${t.due ? fmtDay(t.due) : ''}</span></div>`).join('')}
      ${!m && (s.open.length || s.nextMs) ? `<div class="hint pjm">${dashPj.has(p.id) ? (s.open.length > nx.length ? '+ ' + (s.open.length - nx.length) + ' more' : '') : s.open.length + ' open task' + (s.open.length === 1 ? '' : 's')}${s.nextMs ? `${(dashPj.has(p.id) ? s.open.length > nx.length : s.open.length) ? ' · ' : ''}${IC('flag')} ${esc(s.nextMs.name)}${s.nextMs.due ? ', ' + shortDay(s.nextMs.due) : ''}` : ''}</div>` : ''}</div>`;
  }).join('')}</div>`;
}
function projFields(t, mtg) {
  const eff = projOf(t), own = t.project && projById(t.project) ? t.project : '', lp = projOfList(db.lists.find(l => l.id === t.list)), p = projById(eff);
  return `<div class="two"><div class="fld"><label>Project</label><select id="f-proj"><option value="">${lp ? 'Same as list (' + esc(projById(lp).name) + ')' : 'None'}</option>${projects().filter(x => !x.done || x.id === own).map(x => `<option value="${x.id}" ${own === x.id ? 'selected' : ''}>${esc(x.name)}</option>`).join('')}</select></div>
    <div class="fld"><label>Milestone</label><select id="f-ms" ${p && (p.ms || []).length ? '' : 'disabled'}><option value="">None</option>${p ? (p.ms || []).map(m => `<option value="${m.id}" ${t.ms === m.id ? 'selected' : ''}>${esc(m.name)}</option>`).join('') : ''}</select></div></div>
  ${mtg ? `<div class="hint" style="margin:-4px 0 8px">Tracks this meeting in the project only. Nothing changes in your calendar, and it stays on its own list.</div>` : ''}
  ${eff && !mtg ? `<div class="two"><div class="fld"><label>Status</label><select id="f-status">${[['', 'To do'], ['doing', 'Doing'], ['blocked', 'Blocked']].map(([v, n]) => `<option value="${v}" ${(t.status || '') === v ? 'selected' : ''}>${n}</option>`).join('')}</select></div>
    <div class="fld"><label>Waiting on</label><input id="f-wait" value="${esc(t.wait || '')}" placeholder="Person or note"></div></div>` : ''}`;
}
function projDialog(p) {
  const isNew = !p; p = p || { kind: 'w', ms: [], start: todayStr(), due: '' };
  const free = lists().filter(l => !l.cal && (!projOfList(l) || (!isNew && l.project === p.id)));
  const seg = (nm, opts, cur) => `<div class="seg" role="radiogroup">${opts.map(([v, n]) => `<label><input type="radio" name="${nm}" value="${v}" ${cur === v ? 'checked' : ''}><span>${n}</span></label>`).join('')}</div>`;
  const cont = !!p.cont;
  const d = modal(`<h2>${isNew ? 'New project' : 'Edit project'}</h2>
    <div class="pjbody">
    <div class="fld"><label>Name</label><input id="pj-name" value="${esc(p.name || '')}" placeholder="e.g. Server upgrades"></div>
    <div class="pjrow"><div class="pjf"><div class="pjlbl">Type</div>${seg('pj-kind', [['w', 'Work'], ['p', 'Personal']], p.kind === 'p' ? 'p' : 'w')}<div class="hint">Personal projects are masked on the dashboard.</div></div>
      <div class="pjf"><div class="pjlbl">Schedule</div>${seg('pj-sched', [['d', 'Dated'], ['c', 'Continuous']], cont ? 'c' : 'd')}<div class="hint" id="pj-schint"></div></div></div>
    <div class="pjdated"><div class="two"><div class="fld"><label>Start</label><input type="date" id="pj-start" value="${p.start || ''}"></div><div class="fld"><label>Due</label><input type="date" id="pj-due" value="${p.due || ''}"></div></div>
    ${isNew ? '<div class="fld"><label>Milestones (one per line, optional)</label><textarea id="pj-ms" rows="3" placeholder="Plan&#10;Build&#10;Pilot cutover"></textarea></div>' : ''}</div>
    ${free.length ? `<div class="pjf"><div class="pjlbl">Lists in this project <span class="hint">· optional</span></div><div class="pjlists">${free.map(l => `<label class="pjl"><input type="checkbox" class="pj-l" value="${l.id}" ${!isNew && l.project === p.id ? 'checked' : ''}><span class="dot" style="background:${lcol(l)}"></span><span class="pjln">${esc(l.name)}</span></label>`).join('')}</div></div>` : ''}
    </div>
    <div class="row pjfoot">${isNew ? '<span></span>' : '<button class="btn danger" id="pj-del">Delete project</button>'}<span class="row"><button class="btn" id="pj-c">Cancel</button><button class="btn pri" id="pj-ok">${isNew ? 'Create project' : 'Save'}</button></span></div>`);
  const sched = () => d.querySelector('input[name=pj-sched]:checked').value, sync = () => { const c = sched() === 'c'; d.querySelector('.pjdated').style.display = c ? 'none' : ''; $('#pj-schint', d).textContent = c ? 'Ongoing: no dates, no milestones, no percentage.' : 'Has dates and milestones, with a percentage.'; };
  d.addEventListener('change', e => { if (e.target.name === 'pj-sched') sync(); }); sync();
  $('#pj-c', d).onclick = () => d.close();
  if ($('#pj-del', d)) $('#pj-del', d).onclick = () => { if (!confirm(`Delete the project “${p.name}”? Its lists and tasks stay.`)) return; p.deleted = true; p.updated = Date.now(); d.close(); commit(); navTo('projects'); };
  $('#pj-ok', d).onclick = () => {
    const name = $('#pj-name', d).value.trim(); if (!name) return toast('Give the project a name');
    const isCont = sched() === 'c';
    if (isNew) { p.id = uid(); p.ms = isCont ? [] : ($('#pj-ms', d).value || '').split('\n').map(x => x.trim()).filter(Boolean).map(n => ({ id: uid(), name: n, due: '', done: false })); (db.projects = db.projects || []).push(p); }
    p.name = name; p.kind = d.querySelector('input[name=pj-kind]:checked').value; p.cont = isCont; p.start = isCont ? '' : $('#pj-start', d).value; p.due = isCont ? '' : $('#pj-due', d).value; if (isCont) msEdit = ''; p.updated = Date.now();
    d.querySelectorAll('.pj-l').forEach(cb => { const l = db.lists.find(x => x.id === cb.value); if (!l) return; const want = cb.checked ? p.id : ''; if ((l.project || '') !== want) { l.project = want; l.updated = Date.now(); } });
    d.close(); commit(); navTo('project/' + p.id);
  };
  $('#pj-name', d).focus();
}
let navLast = '', projOpen = new Set(), otherOpen = false, projSec = null, dashPj = new Set(); // projSec: null = automatic (collapsed unless you're inside a project)
const projSecOpen = () => projSec != null ? projSec : /^(project\/|list\/)/.test(route()[0] + '/' + (route()[1] || '')) && (route()[0] === 'project' || !!projOfList(db.lists.find(l => l.id === route()[1])));
const listsOpen = r => { const cl = r.startsWith('list/') ? r.slice(5) : ''; return otherOpen || !!(cl && !projOfList(db.lists.find(l => l.id === cl))); };
function projNav(r) {
  const ps = projects().filter(p => !p.done); if (!ps.length) return null;
  const cur = r.startsWith('project/') ? r.slice(8) : '', curList = r.startsWith('list/') ? r.slice(5) : '';
  const curListProj = curList ? projOfList(db.lists.find(l => l.id === curList)) : '';
  const kg = (arr, lab) => ['w', 'p'].map(k => { const x = arr.filter(l => listKind(l) === k); return x.length ? `<div class="sgrp k${k}">${lab ? `<div class="sgl">${kindName(k)}</div>` : ''}${x.map(lb).join('')}</div>` : ''; }).join('');
  const lb = l => `<button class="nav sub ${r === 'list/' + l.id ? 'on' : ''}" data-go="list/${l.id}"><span class="dot" style="background:${lcol(l)}"></span>${esc(l.name)}<span class="n">${live().filter(t => t.list === l.id && !t.done).length || ''}</span></button>`;
  const tree = ps.sort((a, b) => a.name.localeCompare(b.name)).map(p => {
    const open = projOpen.has(p.id) || cur === p.id || curListProj === p.id, m = pMask(p) && false, c = pcol(p), s = projStats(p);
    const nm = p.kind === 'p' && hideEv() && !evShow.has('j' + p.id) ? '<span class="ptm">Personal project</span>' : esc(p.name);
    return `<div class="pnav"><div class="pnr"><button class="chv ${open ? 'open' : ''}" data-act="projtog" data-id="${p.id}" aria-label="Show lists">${IC('chev')}</button><button class="nav ${cur === p.id ? 'on' : ''}" data-go="project/${p.id}"><span class="sq" style="background:${c}"></span><span class="pn">${nm}</span><span class="hd h-${s.health}" title="${HEALTH[s.health]}"></span></button></div>${open ? kg(projLists(p.id), false) || '<div class="hint pnone">No lists yet</div>' : ''}</div>`;
  }).join('');
  const other = lists().filter(l => !projOfList(l)), oo = listsOpen(r);
  return `<div class="sep"></div><div class="slrow"><button class="sidelabel sl-btn" data-act="projsec" aria-expanded="${projSecOpen()}">${IC('chev', projSecOpen() ? 'open' : '')} Projects · ${ps.length}</button><button class="sl-all ${r === 'projects' ? 'on' : ''}" data-go="projects">All</button></div>${projSecOpen() ? tree + `<button class="nav" data-act="newproj"><span>${IC('plus')}</span>New project</button>` : ''}
    <div class="sep"></div><button class="sidelabel sl-btn" data-act="othertog">${IC('chev', oo ? 'open' : '')} Lists · ${other.length}</button>${oo ? kg(other, true) : ''}`;
}

function projRow(p) {
  const st = projStats(p), nm = p.kind === 'p' && hideEv() && !evShow.has('j' + p.id) ? 'Personal project' : esc(p.name);
  return `<button class="lcard" data-go="project/${p.id}"><div class="row" style="justify-content:space-between"><span><span style="color:${pcol(p)}">■</span> ${nm}</span><span class="hint">${st.cont ? 'Continuous' : st.pct + '%'} · ${HEALTH[st.health]}</span></div></button>`;
}
function viewLists() {
  const c = counts();
  const quick = [['all', 'All tasks', 'list', c.all], ['important', 'Important', 'star', c.important], ['done', 'Completed', 'cdone', ''], ['archive', 'Archive', 'arch', arcCache.length || ''], ['report', 'Weekly report', 'rep', ''], ['avail', 'Availability', 'clock', '']];
  const pj = projects().filter(p => !p.done);
  return `<h2 class="vt">Lists</h2><p class="sub"><button class="btn pri sm" data-act="newlist">＋ New list</button> <button class="btn sm" data-act="newproj">＋ New project</button></p>
  <div class="grid">${quick.map(([k, n, i, cnt]) => `<button class="lcard" data-go="${k}"><div class="row" style="justify-content:space-between"><span>${IC(i)} ${n}</span><span class="hint">${cnt}</span></div></button>`).join('')}<a class="lcard" href="https://calendar.google.com/calendar/" target="_blank" rel="noopener noreferrer"><div class="row" style="justify-content:space-between"><span>${IC('cal')} Google Calendar</span><span class="hint">${IC('ext')}</span></div></a></div>
  ${pj.length ? `<div class="grp ksh">Projects · ${pj.length}</div>${['w', 'p'].map(k => { const a = pj.filter(x => x.kind === (k === 'p' ? 'p' : 'w')).sort((x, y) => x.name.localeCompare(y.name)); return a.length ? `<div class="ksec k${k}"><div class="grp ksh">${kindName(k)} · ${a.length}</div><div class="grid">${a.map(projRow).join('')}</div></div>` : ''; }).join('')}` : ''}
  ${pj.length ? `<div class="grp ksh">Other lists</div>` : ''}${listSections(pj.length ? (l => !projOfList(l)) : null)}
  <p class="hint" style="margin-top:12px">Open a list to rename or delete it.</p>`;
}

/* ---------- dashboard ---------- */
function syncCard() {
  const ago = ms => { if (!ms) return 'never'; const m = Math.round((Date.now() - ms) / 60000); return m < 1 ? 'just now' : m < 60 ? m + ' min ago' : new Date(ms).toLocaleString([], { weekday: 'short', hour: 'numeric', minute: '2-digit' }); };
  if (!settings.clientId || !settings.gConnected) return `<div class="card sync" data-go="settings"><div class="row" style="justify-content:space-between"><span><b>☁ Not syncing</b> <span class="hint">— this device only</span></span><button class="btn sm pri" data-go="settings">Set up sync</button></div></div>`;
  const row = (name, on, last, err) => `<div class="srow ${err ? 'bad' : on ? 'ok' : 'off'}" data-go="settings"><span class="sdot">${err ? '⚠' : on ? '✓' : '–'}</span><span class="sname">${name}</span><span class="sinfo">${err ? esc(err.length > 160 ? err.slice(0, 157) + '…' : err) : on ? (syncing ? 'syncing…' : ago(last)) : 'off'}</span></div>`;
  return `<div class="card sync"><div class="row" style="justify-content:space-between;margin-bottom:6px"><b>☁ Sync</b><button class="btn sm" data-act="syncnow" ${syncing ? 'disabled' : ''}>${syncing ? 'Syncing…' : 'Sync now'}</button></div>
    ${row('Google Drive', true, settings.driveLast || settings.lastSync, settings.driveErr)}
    ${row('Google Calendar', !!settings.calendar, settings.calLast, settings.calErr)}
    ${row('Google Tasks', !!settings.gtasks, settings.gtLast, settings.gtErr)}
    ${settings.calIn ? row('Other calendars (in)', true, settings.cinLast, settings.cinErr) : ''}</div>`;
}

let syncOpen = false; // dashboard sync popover
function syncChip() {
  const ago = ms => { if (!ms) return 'never'; const m = Math.round((Date.now() - ms) / 60000); return m < 1 ? 'just now' : m < 60 ? m + ' min ago' : new Date(ms).toLocaleString([], { weekday: 'short', hour: 'numeric', minute: '2-digit' }); };
  if (!settings.clientId || !settings.gConnected) return `<div class="schipw"><button class="schip off" data-go="settings"><span class="sdots"><i class="sd off"></i></span>Not syncing<span class="sgo">Set up sync</span></button></div>`;
  const sv = [['Google Drive', 'Drive', true, settings.driveLast || settings.lastSync, settings.driveErr, 'drive'], ['Google Calendar', 'Calendar', !!settings.calendar, settings.calLast, settings.calErr, 'cal'], ['Google Tasks', 'Tasks', !!settings.gtasks, settings.gtLast, settings.gtErr, 'cdone']];
  if (settings.calIn) sv.push(['Other calendars', 'Other calendars', true, settings.cinLast, settings.cinErr, 'calo']);
  const sico = s => `<span class="sv ${syncing && !s[4] ? 'busy' : s[4] ? 'bad' : s[2] ? 'ok' : 'off'}" title="${esc(s[0])}">${IC(s[5])}</span>`;
  const errs = sv.filter(s => s[4]);
  const dots = sv.map(sico).join('');
  const txt = syncing ? 'Syncing…' : errs.length === 1 ? errs[0][1] + ' failed' : errs.length ? errs.length + ' sync problems' : (settings.lastSync ? new Date(settings.lastSync).toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' }) : 'Not yet');
  const pop = syncOpen ? `<div class="spop card">${sv.map(s => `<div class="srow ${s[4] ? 'bad' : s[2] ? 'ok' : 'off'}" data-go="settings">${sico(s)}<span class="sname">${s[0]}</span><span class="sinfo">${s[4] ? esc(s[4].length > 110 ? s[4].slice(0, 107) + '…' : s[4]) : s[2] ? (syncing ? 'syncing…' : ago(s[3])) : 'off'}</span></div>`).join('')}<div class="row" style="justify-content:flex-end;margin-top:8px"><button class="btn sm" data-act="syncnow" ${syncing ? 'disabled' : ''}>${syncing ? 'Syncing…' : errs.length ? 'Retry' : 'Sync now'}</button></div></div>` : '';
  return `<div class="schipw"><button class="schip ${errs.length && !syncing ? 'er' : ''}" data-act="synctog" aria-expanded="${syncOpen}"><span class="sdots">${dots}</span>${txt}${IC(syncing ? 'refresh' : 'refresh', syncing ? 'spin' : '')}</button>${pop}</div>`;
}
/* Needs scheduling: open tasks with no due date (calendar imports, meetings and no-report lists are left out) */
function undated() {
  return live().filter(t => !t.done && !t.due && !t.ce && !t.meeting && !(listById(t.list) || {}).noReport).sort((a, b) => (a.created || 0) - (b.created || 0));
}
function ageTxt(t) { if (!(t.created > 1e12)) return ''; const d = Math.floor((Date.now() - t.created) / DAY); return d < 1 ? 'new' : d < 100 ? d + 'd' : Math.floor(d / 7) + 'w'; }
function schedCard(items) {
  const rows = items.slice(0, 5).map(t => { const l = listById(t.list) || {};
    return `<div class="ns k${kindOf(t)}"><span class="nsd" style="background:${lcol(l) || 'var(--mute)'}" title="${esc(l.name || '')}"></span><a href="#" class="nst" data-open="${t.id}">${ptMask(t) ? '<span class="ptm">Personal task</span>' : esc(t.title)}</a>${ptBtn(t)}${t.star ? '<span class="nsstar">★</span>' : ''}<span class="nsa" title="${ageTxt(t) ? 'Added ' + (ageTxt(t) === 'new' ? 'today' : ageTxt(t) + ' ago') : ''}">${ageTxt(t)}</span>` +
      `<span class="nsq"><button class="btn sm" data-ns="${t.id}" data-when="0">Today</button><button class="btn sm" data-ns="${t.id}" data-when="1">Tmrw</button><label class="btn sm nspick" title="Pick a date">${IC('cal')}<input type="date" data-nspick="${t.id}" aria-label="Pick date"></label></span></div>`; }).join('');
  return `<div class="card nscard"><h3>Needs scheduling <span class="hint">${items.length}</span><button class="btn sm" data-go="unscheduled">See all</button></h3>${rows}${items.length > 5 ? `<div class="hint" style="padding-top:6px">Showing 5 of ${items.length}, oldest first</div>` : ''}</div>`;
}
function setDue(id, d) { const x = byId(id); if (!x || x.ce) return; x.due = d; touch(x); commit(); toast('Scheduled ' + fmtDay(d)); }
/* Dashboard meetings: collapsible per-day summary in Coming up, and a thin "later today" ticker under Next meeting (meetings only) */
/* a meeting "location" that is just a link (Teams / Zoom join URL) is shown as a short label so it can't overflow the card */
const whereTxt = w => { w = String(w || ''); if (!/^https?:\/\//i.test(w.trim())) return w; try { const h = new URL(w.trim()).hostname.replace(/^www\./, ''); return /teams\.microsoft|teams\.live/.test(h) ? 'Microsoft Teams link' : /zoom\./.test(h) ? 'Zoom link' : /meet\.google/.test(h) ? 'Google Meet link' : 'Online meeting (' + h + ')'; } catch (e) { return 'Online meeting'; } };
let mtgOpen = new Set(), tkIdx = 0, tkPause = 0;
const mtgTime = t => { const st = new Date(t.meeting.start); return t.meeting.allDay ? 'All day' : fmtTime(`${p2(st.getHours())}:${p2(st.getMinutes())}`); };
const isEv = t => !!(t.meeting && kindOf(t) === 'p'); // events come from personal calendars; meetings from work ones
let evShow = new Set(); // dashboard event details revealed this visit only
const hideEv = () => db.prefs.hideEv !== false;
const isPT = t => !t.meeting && !t.ce && kindOf(t) === 'p'; // plain personal task
const ptMask = t => isPT(t) && hideEv() && !evShow.has('p' + t.id); // masked on the dashboard until revealed
const ptBtn = t => isPT(t) && hideEv() ? `<button class="evb ptb" data-act="ptog" data-id="p${t.id}" aria-label="${ptMask(t) ? 'Show task' : 'Hide task'}" title="${ptMask(t) ? 'Show' : 'Hide'}">${IC(ptMask(t) ? 'eye' : 'eyeoff')}</button>` : '';
const upMeetings = (ev) => live().filter(t => !t.done && t.meeting && t.meeting.start && isEv(t) === !!ev).sort((a, b) => new Date(a.meeting.start) - new Date(b.meeting.start));
function mtgDayHTML(day, ms) {
  const open = mtgOpen.has(day), first = ms[0];
  return `<div class="mtgd"><button class="mtgs ${open ? 'on' : ''}" data-act="mtgtog" data-id="${day}" aria-expanded="${open}"><span>${IC('users')} ${ms.length} meeting${ms.length === 1 ? '' : 's'} · ${first.meeting.allDay ? 'all day' : 'first ' + esc(mtgTime(first))}</span><span class="mtgc">${open ? '⌃' : '⌄'}</span></button>${open ? ms.map(t => `<div class="mtgi"><i class="kd k${kindOf(t)}"></i><span class="hint mtgt">${esc(mtgTime(t))}</span><a class="mtgn" href="#" data-open="${t.id}" style="color:inherit;text-decoration:none">${esc(t.title)}</a></div>`).join('') : ''}</div>`;
}
function evDayHTML(day, es) {
  const hide = hideEv(), key = hide ? day : 'ev' + day, first = es[0];
  const sum = `${IC('calev')} ${es.length} event${es.length === 1 ? '' : 's'} · ${first.meeting.allDay ? 'all day' : 'first ' + esc(mtgTime(first))}`;
  const list = () => es.map(t => `<div class="mtgi"><i class="kd kp"></i><span class="hint mtgt">${esc(mtgTime(t))}</span><a class="mtgn" href="#" data-open="${t.id}">${esc(t.title)}</a></div>`).join('');
  if (hide) { const on = evShow.has(key); return `<div class="mtgd evd"><div class="mtgs evs ${on ? 'on' : ''}"><span>${sum}</span><button class="evb" data-act="evtog" data-id="${key}" aria-label="${on ? 'Hide event details' : 'Show event details'}" title="${on ? 'Hide' : 'Show'} details">${IC(on ? 'eyeoff' : 'eye')}</button></div>${on ? list() : ''}</div>`; }
  const open = mtgOpen.has(key);
  return `<div class="mtgd evd"><button class="mtgs evs ${open ? 'on' : ''}" data-act="mtgtog" data-id="${key}" aria-expanded="${open}"><span>${sum}</span><span class="mtgc">${open ? '⌃' : '⌄'}</span></button>${open ? list() : ''}</div>`;
}
function evNext() { const td = todayStr(), now = new Date(); return upMeetings(true).find(t => ymd(new Date(t.meeting.start)) === td && new Date(t.meeting.end || t.meeting.start) >= now); }
function evStrip(t) {
  const hide = hideEv(), on = !hide || evShow.has('next'), mins = (new Date(t.meeting.start) - Date.now()) / 60000, cls = t.meeting.allDay ? '' : mins <= 30 ? 'hot' : mins <= 180 ? 'warm' : '';
  return `<div class="evn ${cls}" id="evn"><span class="evl">Next event</span><span class="evt">${esc(mtgTime(t))}</span>${on ? `<a class="evtt" href="#" data-open="${t.id}">${esc(t.title)}</a>` : '<span class="evtt">Personal event</span>'}<span class="hint evc" data-cds="${esc(t.meeting.start)}" data-cde="${esc(t.meeting.end || '')}">${meetCD(t.meeting.start, t.meeting.end)}</span>${hide ? `<button class="evb" data-act="evtog" data-id="next" aria-label="${on ? 'Hide event details' : 'Show event details'}">${IC(on ? 'eyeoff' : 'eye')}</button>` : ''}</div>`;
}
function tkItems(nm) { const td = todayStr(), now = new Date(); return upMeetings().filter(t => t !== nm && ymd(new Date(t.meeting.start)) === td && new Date(t.meeting.end || t.meeting.start) >= now); }
function tkHTML(nm) {
  const it = tkItems(nm); if (!it.length) return '';
  tkIdx = ((tkIdx % it.length) + it.length) % it.length; const t = it[tkIdx];
  return `<button class="tkb" data-act="tkprev" aria-label="Previous meeting"${it.length < 2 ? ' disabled' : ''}>‹</button><span class="tkl">Later today</span><span class="tkt">${esc(mtgTime(t))}</span><a class="tkn" href="#" data-open="${t.id}">${esc(t.title)}</a><span class="hint tkc">${tkIdx + 1} of ${it.length}</span><button class="tkb" data-act="tknext" aria-label="Next meeting"${it.length < 2 ? ' disabled' : ''}>›</button>`;
}
function tkRefresh() { const el = document.getElementById('tkr'); if (!el) return; const nm = upMeetings().find(t => !t.done && new Date(t.meeting.end || t.meeting.start) >= new Date()); const h = tkHTML(nm); if (!h) { el.remove(); return; } el.innerHTML = h; }
function viewDash() {
  const td = todayStr(), now = new Date(), open = live().filter(t => !t.done && !t.ce);
  const overdue = open.filter(t => t.due && t.due < td).sort(byDue), dueToday = open.filter(t => t.due === td);
  const wk = open.filter(t => t.due > td && t.due <= addDaysStr(td, 7)).sort(byDue);
  const wd = now.getDay(), rw = reportData(wd === 6 || wd === 0 ? 1 : 0), doneWeek = rw.tasks.length; // same week as the Weekly report (Sat–Fri; on a weekend it's already the next week's count)
  const hr = now.getHours(), greet = hr < 12 ? 'Good morning' : hr < 18 ? 'Good afternoon' : 'Good evening';
  const meetings = live().filter(t => !t.done && t.meeting && !isEv(t) && dueDT(t) && new Date(t.meeting.end || t.meeting.start) >= now).sort((a, b) => new Date(a.meeting.start) - new Date(b.meeting.start));
  const nm = meetings[0];
  const unsched = undated();
  let nextCard = '';
  if (nm) {
    const st = new Date(nm.meeting.start), done = nm.steps.filter(s => s.done).length;
    nextCard = `<div class="card next"><h3 data-go="meetings" style="cursor:pointer">Next meeting <span data-cds="${esc(nm.meeting.start)}" data-cde="${esc(nm.meeting.end || '')}">${meetCD(nm.meeting.start, nm.meeting.end)}</span></h3><div class="big" data-go="meetings" style="cursor:pointer">${esc(nm.title)}</div>
      <div class="meta"><span>${fmtDT(st)}</span>${nm.meeting.where ? `<span>${IC('pin')} ${esc(whereTxt(nm.meeting.where))}</span>` : ''}${nm.meeting.attendees?.length ? `<span>${IC('user')} ${nm.meeting.attendees.length}</span>` : ''}</div>
      <div class="row" style="margin-top:10px">${nm.meeting.link ? `<a class="btn pri" href="${esc(nm.meeting.link)}" target="_blank" rel="noopener">Join</a>` : ''}<button class="btn" data-go="meetings">All meetings this week</button><button class="btn" data-open="${nm.id}">Open prep brief</button>
      <span class="hint">${nm.steps.length ? `Prep ${done}/${nm.steps.length}` : 'No prep checklist yet'}</span></div></div>`;
    const tk = tkHTML(nm); if (tk) nextCard = nextCard.replace(/<\/div><\/div>$/, `</div><div class="tkr" id="tkr">${tk}</div></div>`);
  }
  const en = evNext();
  if (en) {
    if (nextCard) nextCard = nextCard.replace(/<\/div>$/, evStrip(en) + '</div>');
    else nextCard = `<div class="card next evonly"><h3>Next event</h3>${evStrip(en)}</div>`;
  }
  const starred = open.filter(t => t.star).sort(byDue);
  const focus = [...overdue, ...open.filter(t => t.due === td || (t.myDay && t.due !== td && !(t.due && t.due < td))).sort(byDue)].slice(0, 8);
  const days = {}, mdays = {}, edays = {}; wk.filter(t => !t.meeting).forEach(t => (days[t.due] = days[t.due] || []).push(t));
  upMeetings().forEach(t => { const d = ymd(new Date(t.meeting.start)); if (d > td && d <= addDaysStr(td, 7)) (mdays[d] = mdays[d] || []).push(t); });
  upMeetings(true).forEach(t => { const d = ymd(new Date(t.meeting.start)); if (d > td && d <= addDaysStr(td, 7)) (edays[d] = edays[d] || []).push(t); });
  const upcoming = [...new Set([...Object.keys(days), ...Object.keys(mdays), ...Object.keys(edays)])].sort().map(d => `<div class="day"><b>${fmtDay(d)}</b><div>${mdays[d] ? mtgDayHTML(d, mdays[d]) : ''}${edays[d] ? evDayHTML(d, edays[d]) : ''}${(days[d] || []).map(t => `<div><i class="kd k${kindOf(t)}"></i><a href="#" data-open="${t.id}" style="color:inherit;text-decoration:none">${t.meeting ? IC(isEv(t) ? 'calev' : 'users') + ' ' : ''}${ptMask(t) ? '<span class="ptm">Personal task</span>' : esc(t.title)}</a>${ptBtn(t)} <span class="hint">${fmtTime(t.time)}</span></div>`).join('')}</div></div>`).join('');
  const hist = []; for (let i = 13; i >= 0; i--) { const a = new Date(); a.setHours(0, 0, 0, 0); a.setDate(a.getDate() - i); const s = +a, e = s + DAY; hist.push([a, live().filter(t => t.done && t.doneAt >= s && t.doneAt < e).length]); }
  const mx = Math.max(1, ...hist.map(x => x[1]));
  return `<div class="dhead"><div><h2 class="vt">${greet}, ${esc(userName())}</h2><p class="sub">${now.toLocaleDateString(undefined, { weekday: 'long', month: 'long', day: 'numeric' })}${overdue.length ? ` · <b style="color:var(--bad)">${overdue.length} overdue</b>` : ''}</p></div>${syncChip()}</div>
  <div class="grid tiles">
    <div class="card tile ${overdue.length ? 'bad' : ''}" data-go="today">${IC('alert')}<b>${overdue.length}</b><span>Overdue</span></div>
    <div class="card tile" data-go="today">${IC('sun')}<b>${dueToday.length}</b><span>Due today</span></div>
    <div class="card tile" data-go="planned">${IC('cal')}<b>${wk.length}</b><span>Next 7 days</span></div>
    <div class="card tile ok" data-act="repweek">${IC('cdone')}<b>${doneWeek}</b><span>Done this week</span></div>
  </div>
  <div class="grid cols"><div class="grid">
    ${sugCard()}
    ${nextCard}
    <div class="card"><h3>Focus <button class="btn sm" data-go="today">See all</button></h3>${focus.length ? `<div class="tg">${focus.map(t => taskRow(t, { noDay: true, dash: true })).join('')}</div>` : '<div class="empty">All clear — nothing due today.</div>'}</div>
    <div class="card"><h3><span>${IC('star')} Important</span> <button class="btn sm" data-go="important">See all</button></h3>${starred.length ? `<div class="tg">${starred.slice(0, 6).map(t => taskRow(t, { dash: true })).join('')}</div>${starred.length > 6 ? `<div class="hint" style="padding-top:8px">+${starred.length - 6} more</div>` : ''}` : '<div class="empty">Tap ☆ on any task to pin it here.</div>'}</div>
    ${projectsCard()}
    ${unsched.length ? schedCard(unsched) : ''}
  </div><div class="grid">
    <div class="card"><h3>Coming up</h3>${upcoming || '<div class="empty">Nothing in the next 7 days.</div>'}</div>
    <div class="card"><h3>Lists <button class="btn sm" data-act="newlist">＋ New list</button></h3>${listSections(l => !projOfList(l))}</div>
    <div class="card"><h3>This week <button class="btn sm" data-go="report">Weekly report</button></h3>${(() => { const w = rw, dl = w.tasks.length - w.prevCount; return `<div class="row" style="align-items:baseline;gap:10px"><b style="font-size:30px;letter-spacing:-1px;color:var(--ok)">${w.tasks.length}</b><span class="hint">tasks completed${w.prevCount || w.tasks.length ? ` · ${dl >= 0 ? '▲' : '▼'} ${Math.abs(dl)} vs last week` : ''}${w.meetings.length ? ` · ${w.meetings.length} meeting${w.meetings.length > 1 ? 's' : ''}` : ''}</span></div>`; })()}</div>
    <div class="card"><h3>Completed · last 14 days</h3><div class="spark">${hist.map(([d, n]) => `<i class="${n ? '' : 'z'}" style="height:${n ? Math.max(8, n / mx * 100) : 3}%" title="${d.toLocaleDateString(undefined, { month: 'short', day: 'numeric' })}: ${n}"></i>`).join('')}</div><div class="sparklbl"><span>${hist[0][0].toLocaleDateString(undefined, { month: 'short', day: 'numeric' })}</span><span>today</span></div></div>
  </div></div>`;
}


/* ================= Suggestions (plain rules over your own data; nothing leaves this device) ================= */
let actEl = null;
const sugOff = k => { const u = (db.prefs.sugDis || {})[k]; return !!u && u > Date.now(); };
function sugDismiss(k, ms) { const n = Date.now(), o = {}; Object.entries(db.prefs.sugDis || {}).forEach(([a, b]) => { if (b > n) o[a] = b; }); o[k] = n + ms; db.prefs.sugDis = o; db.prefs.updated = n; commit(); }
const SUG_STOP = new Set('about after again also been before being both call check could does done each email from have into just like make more need other over please send should some than that their them then there these they this those update very want what when where which while will with without work would your tasks task meeting review follow schedule prepare finish test'.split(' '));
const sWords = x => [...new Set((String(x || '').toLowerCase().match(/[a-z0-9]{4,}/g) || []).filter(w => !SUG_STOP.has(w)))];
const mtgHours = t => { const m = t.meeting; if (!m || m.allDay || !m.start) return 0; return Math.max(0, Math.min(+new Date(m.end || m.start) - +new Date(m.start), 12 * 36e5)) / 36e5; };
const hrTxt = h => (Math.round(h * 2) / 2).toString().replace(/\.0$/, '') + ' h';
function heavyDays() {
  const td = todayStr(), hrs = {}, due = {}, out = [];
  live().forEach(t => { if (t.meeting && t.meeting.start && !isEv(t)) { const d = ymd(new Date(t.meeting.start)); hrs[d] = (hrs[d] || 0) + mtgHours(t); } else if (!t.done && !t.meeting && !t.ce && t.due && !isPT(t)) (due[t.due] = due[t.due] || []).push(t); });
  for (let i = 0; i < 7; i++) {
    const d = addDaysStr(td, i), h = hrs[d] || 0, ts = due[d] || []; if (h < 4 || ts.length < 3 || sugOff('heavy:' + d)) continue;
    const to = [1, 2, 3, 4, 5, 6, 7].map(k => addDaysStr(d, k)).find(x => { const w = dateOf(x).getDay(); return w !== 0 && w !== 6 && (hrs[x] || 0) <= 3 && (due[x] || []).length < 3; });
    const mv = ts.slice().sort((a, b) => ((a.star ? 4 : 0) + (a.priority || 0)) - ((b.star ? 4 : 0) + (b.priority || 0))).slice(0, Math.min(2, ts.length - 2));
    out.push({ d, h, n: ts.length, mv, to: to || '' });
  }
  return out;
}
function riskInfo(p) {
  if (!p || p.deleted || p.done || p.arch || p.cont || pMask(p)) return null;
  const s = projStats(p); if (s.health === 'risk' || s.health === 'blocked') return null;
  const nx = s.nextMs; if (!nx || !nx.due) return null;
  const dd = Math.round((dateOf(nx.due) - dateOf(todayStr())) / DAY); if (dd < 0 || dd > 7 || msPct(nx) >= 75) return null;
  const last = Math.max(p.updated || 0, ...(p.comments || []).map(c => c.at || 0), ...s.all.map(t => t.doneAt || 0), ...s.all.map(t => Math.max(0, ...wkList(t).map(w => +dateOf(w.d))))), idle = Math.floor((Date.now() - last) / DAY); if (idle < 14) return null;
  return `Milestone “${nx.name}” is due ${dd === 0 ? 'today' : 'in ' + dd + ' day' + (dd === 1 ? '' : 's')} at ${msPct(nx)}%, and nothing has moved in ${idle} days.`;
}
function meetCtxData(t) {
  const pid = projOf(t), p = pid && projById(pid); if (!p || !t.meeting || !t.meeting.start || (isEv(t) && hideEv()) || pMask(p)) return null;
  const st = +new Date(t.meeting.start), open = projTasks(p.id).filter(x => !x.done), day = ymd(new Date(st));
  const blocked = open.filter(x => x.status === 'blocked'), dueBefore = open.filter(x => x.status !== 'blocked' && x.due && x.due <= day);
  const prev = projMeetings(p.id).filter(m => m.id !== t.id && +new Date(m.meeting.start) < st).sort((a, b) => new Date(b.meeting.start) - new Date(a.meeting.start))[0];
  const note = (p.comments || []).slice().sort((a, b) => (b.at || 0) - (a.at || 0))[0];
  const ms = p.cont ? null : ((p.ms || []).find(m => m.id === t.ms) || projStats(p).nextMs);
  if (!blocked.length && !dueBefore.length && !prev && !note && !ms) return null;
  return { p, blocked, dueBefore, prev, note, ms };
}
const ctxShort = x => esc(x.length > 110 ? x.slice(0, 107) + '…' : x);
function meetCtxHTML(t) {
  const c = meetCtxData(t); if (!c) return '';
  const row = (k, v) => `<div class="kv"><span>${k}</span><span>${v}</span></div>`;
  return `<div class="ctxb"><div class="ctxh">${IC('bulb')} Project context · ${esc(c.p.name)}</div>
  ${c.prev ? row('Last meeting', `${shortDay(c.prev.due)}, ${esc(c.prev.title)}`) : ''}
  ${c.note ? row('Last note', `${shortDay(ymd(new Date(c.note.at)))}: ${ctxShort(c.note.text)}`) : ''}
  ${c.blocked.length ? row('Blocked', `<span class="bad">${c.blocked.length}: ${c.blocked.slice(0, 2).map(x => esc(x.title) + (x.wait ? ' (waiting on ' + esc(x.wait) + ')' : '')).join('; ')}</span>`) : ''}
  ${c.dueBefore.length ? row('Due by then', `${c.dueBefore.length}: ${c.dueBefore.slice(0, 2).map(x => esc(x.title)).join('; ')}`) : ''}
  ${c.ms ? row('Milestone', `${esc(c.ms.name)} · ${msPct(c.ms)}%`) : ''}
  <div class="row" style="margin-top:8px"><button type="button" class="btn sm" data-act="ctxcopy" data-id="${t.id}">Copy as agenda</button>${t.ce ? '' : `<button type="button" class="btn sm" data-act="ctxsteps" data-id="${t.id}">Add to prep steps</button>`}</div></div>`;
}
function ctxLines(t) {
  const c = meetCtxData(t); if (!c) return [];
  return [...c.blocked.map(x => 'Blocked: ' + x.title + (x.wait ? ' (waiting on ' + x.wait + ')' : '')), ...c.dueBefore.map(x => 'Due by then: ' + x.title), ...(c.ms ? ['Milestone: ' + c.ms.name + ' (' + msPct(c.ms) + '%)'] : [])];
}
function projGuess(t) {
  if (!t || t.done || projOf(t) || sugOff('proj:' + t.id) || (isEv(t) && hideEv())) return null;
  const ws = sWords(t.title); if (!ws.length) return null;
  const score = {}, hits = {}, cnt = {};
  projects().filter(p => !p.done && !pMask(p)).forEach(p => {
    const bag = new Map(), add = (txt, w) => sWords(txt).forEach(x => bag.set(x, (bag.get(x) || 0) + w));
    add(p.name, 3); (p.ms || []).forEach(m => add(m.name, 2)); db.lists.filter(l => !l.deleted && l.project === p.id).forEach(l => add(l.name, 2));
    const past = [...projTasks(p.id), ...projMeetings(p.id)]; past.forEach(x => add(x.title, 1));
    ws.forEach(w => { if (bag.has(w)) { score[p.id] = (score[p.id] || 0) + bag.get(w); (hits[p.id] = hits[p.id] || []).push(w); } });
    if (hits[p.id]) cnt[p.id] = past.filter(x => sWords(x.title).some(w => hits[p.id].includes(w))).length;
  });
  const r = Object.keys(score).sort((a, b) => score[b] - score[a]); if (!r.length || score[r[0]] < 2) return null;
  if (r[1] && score[r[0]] < score[r[1]] * 1.5) return null;
  return { p: projById(r[0]), hits: hits[r[0]], n: cnt[r[0]] || 0 };
}
function projGuessHTML(t) {
  if (!projects().length) return ''; const g = projGuess(t); if (!g) return '';
  return `<div class="sgrow">${IC('bulb')}<span>Looks like <b>${esc(g.p.name)}</b></span><span class="pill">matched “${esc(g.hits[0])}”${g.n ? ' · ' + g.n + ' past item' + (g.n === 1 ? '' : 's') : ''}</span><span class="row"><button type="button" class="btn sm" data-act="pgassign" data-id="${t.id}">Assign</button><button type="button" class="btn sm" data-act="pgno" data-id="${t.id}">Not this</button></span></div>`;
}
function sugList() {
  const out = [], td = todayStr(), now = Date.now();
  projects().forEach(p => { const r = riskInfo(p); if (r && !sugOff('risk:' + p.id)) out.push({ pri: 1, key: 'risk:' + p.id, ms: 7 * DAY, tone: 'red', icon: 'flag', title: `${esc(p.name)} may be at risk`, why: esc(r), btns: `<button class="btn sm" data-act="sugrisk" data-id="${p.id}">Mark at risk</button>` }); });
  heavyDays().forEach(x => out.push({ pri: x.d <= addDaysStr(td, 1) ? 0 : 2, key: 'heavy:' + x.d, ms: 8 * DAY, tone: 'amb', icon: 'alert', title: `${esc(fmtDay(x.d))} looks heavy: ${hrTxt(x.h)} of meetings and ${x.n} tasks due`,
    why: x.to && x.mv.length ? `Move ${x.mv.map(t => '“' + esc(t.title) + '”').join(' and ')} to ${esc(fmtDay(x.to))}?` : 'No lighter weekday in the next week. Consider rescheduling something.',
    btns: x.to && x.mv.length ? `<button class="btn sm" data-act="sugmove" data-id="${x.mv.map(t => t.id).join(',')}" data-to="${x.to}">Move ${x.mv.length === 1 ? 'it' : 'both'}</button>` : '' }));
  live().filter(t => t.meeting && t.meeting.start && !t.done && projOf(t)).forEach(t => {
    const st = +new Date(t.meeting.start); if (st < now || st > now + 36 * 36e5 || sugOff('mctx:' + t.id)) return;
    const c = meetCtxData(t); if (!c || !(c.blocked.length || c.dueBefore.length)) return;
    const bits = []; if (c.blocked.length) bits.push(c.blocked.length + ' blocked'); if (c.dueBefore.length) bits.push(c.dueBefore.length + ' open due by then');
    out.push({ pri: st < now + 24 * 36e5 ? 0 : 2, key: 'mctx:' + t.id, ms: 3 * DAY, tone: 'blu', icon: 'calev', title: `${esc(fmtDay(t.due))} ${esc(mtgTime(t))} “${esc(t.title)}” is tracked in ${esc(c.p.name)}`, why: bits.join(' · '), btns: `<a href="#" class="btn sm" data-open="${t.id}">View context</a>` });
  });
  live().filter(t => !t.done && !t.meeting && !t.ce && (t.pc || 0) >= 3 && !(isPT(t) && hideEv()) && !sugOff('push:' + t.id + ':' + t.pc)).forEach(t => out.push({ pri: 3, key: 'push:' + t.id + ':' + t.pc, ms: 30 * DAY, tone: 'gray', icon: 'rep', title: `You have moved “${esc(t.title)}” ${t.pc} times`, why: wkList(t).length ? `You have logged ${wkMin(t) ? fmtMin(wkMin(t)) + ' of' : ''} effort on it, so it is moving, just not by date. Set a firm date or break it up?` : 'Set a firm date, break it up, or drop it?', btns: `<a href="#" class="btn sm" data-open="${t.id}">Open</a>` }));
  return out.sort((a, b) => a.pri - b.pri).slice(0, 4);
}
function sugCard() {
  const l = sugList(); if (!l.length) return '';
  return `<div class="card sug"><h3><span>${IC('bulb')} Suggestions</span> <span class="pill">${l.length}</span></h3>${l.map(x => `<div class="sg"><span class="sgi ${x.tone}">${IC(x.icon)}</span><div class="sgb">${x.title}<div class="hint">${x.why}</div></div><div class="sga">${x.btns}<button class="btn sm" data-act="sugx" data-id="${esc(x.key)}" data-ms="${x.ms}" aria-label="Dismiss" title="Dismiss">${IC('x')}</button></div></div>`).join('')}</div>`;
}

/* ================= drawer (task detail + prep brief) ================= */
const STOP = new Set('the and for with from that this have will your about meeting call sync review update follow send check please into over weekly daily team'.split(' '));
const words = t => new Set(((t.title + ' ' + t.tags.join(' ') + ' ' + ((t.meeting && t.meeting.attendees) || []).join(' ')).toLowerCase().match(/[a-z]{4,}/g) || []).filter(w => !STOP.has(w)));
const seriesKey = t => t.title.toLowerCase().replace(/\b(weekly|daily|monthly|re|fw|fwd)\b|\d+|[^a-z ]/g, '').replace(/\s+/g, ' ').trim();
function prepFor(t) {
  const mine = words(t), key = seriesKey(t);
  const related = live().filter(o => o.id !== t.id && !o.done).map(o => { const w = words(o); let s = 0; mine.forEach(x => { if (w.has(x)) s++; }); if (o.list === t.list) s += 0.2; return [o, s]; })
    .filter(([, s]) => s >= 1).sort((a, b) => b[1] - a[1]).slice(0, 5).map(x => x[0]);
  const previous = key.length > 3 ? live().filter(o => o.id !== t.id && seriesKey(o) === key && (o.done || (o.due && t.due && o.due < t.due))).sort((a, b) => (b.due || '').localeCompare(a.due || '')).slice(0, 3) : [];
  return { related, previous };
}
function prepHTML(t) {
  const m = t.meeting, { related, previous } = prepFor(t);
  let h = '';
  if (m) {
    const st = new Date(m.start), en = m.end ? new Date(m.end) : null;
    h += `<h4>When &amp; where</h4><div>${m.allDay ? fmtDay(ymd(st)) + ' (all day)' : fmtDT(st) + (en ? ' – ' + en.toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' }) : '')}${m.where ? `<br>${IC('pin')} ${esc(m.where)}` : ''}</div>`;
    if (m.link) h += `<div style="margin-top:6px"><a class="btn pri sm" href="${esc(m.link)}" target="_blank" rel="noopener">Join meeting</a></div>`;
    if (m.organizer) h += `<h4>Organizer</h4><div>${esc(m.organizer)}</div>`;
    if (m.attendees?.length) h += `<h4>Attendees (${m.attendees.length})</h4><div class="row">${m.attendees.map(a => `<span class="pill">${esc(a)}</span>`).join('')}</div>`;
    if (m.agenda?.length) h += `<h4>Agenda</h4><ul>${m.agenda.map(a => `<li>${esc(a)}</li>`).join('')}</ul>`;
  }
  if (previous.length) h += `<h4>Last time</h4>${previous.map(p => `<div style="margin-bottom:6px"><button class="rel" data-open="${p.id}">${esc(p.title)} · ${p.due ? fmtDay(p.due) : ''}</button>${p.notes ? `<div class="hint">${esc(p.notes.slice(0, 220))}${p.notes.length > 220 ? '…' : ''}</div>` : ''}</div>`).join('')}`;
  if (related.length) h += `<h4>Related open tasks</h4>${related.map(r => `<button class="rel" data-open="${r.id}">${esc(r.title)}${r.due ? ' · ' + fmtDay(r.due) : ''}</button>`).join('')}`;
  if (t.source) h += `<h4>Source</h4><div class="hint">${esc(t.source)}</div>`;
  if (!h) h = '<div class="hint">Nothing related yet. Add attendees, tags or notes and related tasks and earlier occurrences will show up here.</div>';
  if (!t.steps.length) h += `<div style="margin-top:10px"><button class="btn sm" data-act="addprep" data-id="${t.id}">＋ Add prep checklist</button></div>`;
  return h;
}
function autosize(ta, min = 84) { if (!ta) return; ta.style.height = 'auto'; ta.style.height = Math.max(min, ta.scrollHeight + 2) + 'px'; }
function openTask(id) { const tt = byId(id); if (!tt || tt.deleted) return; if (captureLinks(tt, tt.notes)) { touch(tt); gtHold(tt); persist(); scheduleSync(); } openId = id; $('#drawer').hidden = false; renderDrawer(); }
let syncPending = false; // a background sync that waited because a task was open
function closeDrawer() { openId = null; $('#drawer').hidden = true; if (syncPending) { syncPending = false; scheduleSync(); } }
function rmNoteLink(t, url) {
  if (!confirm(`Remove this link?\n\n${shortUrl(url, 80)}\n\nIt is removed from this task on all your devices and the link text is deleted from the task.`)) return;
  const norm = u => { u = u.replace(/(?:[.,;:!?)\]]|&quot;|&#39;)+$/, ''); return /^https?:/i.test(u) ? u : 'https://' + u; };
  const strip = x => String(x || '').replace(/https?:\/\/[^\s<>"]+|www\.[^\s<>"]+/gi, m => norm(m) === url ? '' : m).replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
  t.notes = strip(t.notes); t.title = strip(t.title) || t.title; (t.steps || []).forEach(x => { x.t = strip(x.t) || x.t; });
  t.links = (t.links || []).filter(x => x.u !== url); if (!t.links.length) delete t.links;
  t.nolinks = [...new Set([...(t.nolinks || []), url])];
  touch(t); gtHold(t); persist(); renderNav(); renderView(); scheduleSync(); renderDrawer();
}
function rmStoredLink(t, url) {
  const l = (t.links || []).find(x => x.u === url); if (!l) return;
  if (!confirm(`Remove this link?\n\n${lkInfo(l)[1]}\n${shortUrl(url, 80)}\n\nIt is removed from this task on all your devices and won't come back.`)) return;
  t.links = t.links.filter(x => x.u !== url); if (!t.links.length) delete t.links;
  t.nolinks = [...new Set([...(t.nolinks || []), url])];
  touch(t); gtHold(t); persist(); renderNav(); renderView(); scheduleSync(); renderDrawer();
}
function renderDrawer() {
  const t = byId(openId), el = $('#drawer');
  if (!t || t.deleted) { closeDrawer(); return; }
  const ae = document.activeElement, inD = ae && el.contains(ae), keep = inD ? (ae.id ? '#' + ae.id : ae.dataset.steptext != null ? `[data-steptext="${ae.dataset.steptext}"]` : '') : '';
  const live = keep && ae && 'value' in ae ? { v: ae.value, s: ae.selectionStart, e: ae.selectionEnd } : null; // text typed but not saved yet
  el.dataset.kind = kindOf(t);
  el.innerHTML = `<div class="dh"><button class="btn sm" data-act="closedrawer">← Close</button><div class="row"><button class="btn sm" data-done="${t.id}">${t.done ? 'Reopen' : 'Mark done'}</button><button class="btn sm danger" data-act="deltask" data-id="${t.id}">Delete</button></div></div>
  <div class="fld"><textarea class="titlein" id="f-title" rows="1" aria-label="Task title">${esc(t.title)}</textarea></div>
  ${t.ce ? `<p class="hint" style="margin-top:-6px">${IC('cal')} From Google Calendar${isRO(t) ? ' (read-only)' : ''} — details can’t be edited here; change them in Google Calendar. You can add tags, assign it to a project, mark it done, star it or delete it. <a href="${esc(calLink(t))}" target="_blank" rel="noopener">Open in Google Calendar ↗</a></p>` : ''}
  ${t.done ? `<div class="fld"><label>Completed on</label><input type="date" id="f-doneat" value="${t.doneAt ? doneDay(t) : ''}"></div>` : ''}
  <div class="row"><button class="btn sm ${t.star ? 'pri' : ''}" data-star="${t.id}">${t.star ? '★ Important' : '☆ Mark important'}</button>
    <button class="btn sm ${t.myDay ? 'pri' : ''}" data-act="myday" data-id="${t.id}">${IC('sun')} ${t.myDay ? 'In My Day' : 'Add to My Day'}</button></div>
  <div class="two"><div class="fld"><label>Due date</label><input type="date" id="f-due" value="${t.due}"></div>
    <div class="fld"><label>Time</label><input type="time" id="f-time" value="${t.time}"></div></div>
  ${t.ce ? '' : '<div class="row" style="margin:-2px 0 6px"><button type="button" class="btn sm" data-act="duenow" title="Set the date and time to right now">' + IC('clock') + ' Now</button></div>'}
  <div class="two"><div class="fld"><label>Reminder</label><select id="f-remind">${[['', 'None'], [0, 'At due time'], [5, '5 min before'], [15, '15 min before'], [30, '30 min before'], [60, '1 hour before'], [120, '2 hours before'], [1440, '1 day before']].map(([v, n]) => `<option value="${v}" ${(t.remind == null ? '' : String(t.remind)) === String(v) ? 'selected' : ''}>${n}</option>`).join('')}</select></div>
    <div class="fld"><label>Repeat</label><select id="f-repeat">${[['', 'Never'], ['daily', 'Daily'], ['weekdays', 'Weekdays'], ['weekly', 'Weekly'], ['monthly', 'Monthly'], ['yearly', 'Yearly']].map(([v, n]) => `<option value="${v}" ${t.repeat === v ? 'selected' : ''}>${n}</option>`).join('')}</select></div></div>
  <div class="two"><div class="fld"><label>Priority</label><select id="f-pri">${['None', 'Low', 'Medium', 'High'].map((n, i) => `<option value="${i}" ${t.priority === i ? 'selected' : ''}>${n}</option>`).join('')}</select></div>
    <div class="fld"><label>List</label><select id="f-list">${listOpts(t.list)}</select><div class="hint dkind"><i></i>${kindName(kindOf(t))} · set by the list, change it in the list’s own settings</div></div></div>
  ${projGuessHTML(t)}
  ${projects().length ? projFields(t, !!t.ce) : ''}
  ${meetCtxHTML(t)}
  <div class="fld"><label>Tags (comma separated)</label><input id="f-tags" value="${esc(t.tags.join(', '))}"></div>
  <div class="fld"><label>Notes</label><div id="f-notesv" class="notesv" hidden></div><textarea id="f-notes">${esc(t.notes)}</textarea></div>
  ${(() => { const cu = t.ce ? calLink(t) : (t.meeting && t.meeting.cal) || '', chips = linkChips(t, true); return cu || chips ? `<div class="fld"><label>Linked from Google</label><div class="lkrow">${cu ? `<a class="lk big" href="${esc(cu)}" target="_blank" rel="noopener noreferrer" title="Open this event in Google Calendar">${IC('cal')} Open Google Calendar event</a>` : ''}${chips}</div></div>` : ''; })()}
  <details class="linkbox" id="f-links" hidden><summary></summary><div class="linklist"></div></details>
  <div class="fld"><label>Steps</label><div id="steps">${t.steps.map((s, i) => `<div class="step ${s.done ? 'done' : ''}"><input type="checkbox" data-step="${i}" ${s.done ? 'checked' : ''}><input type="text" data-steptext="${i}" value="${esc(s.t)}"><button class="st" data-stepdel="${i}">✕</button></div>`).join('')}
    <div class="step"><span>＋</span><input type="text" id="f-newstep" placeholder="Add a step and press Enter"></div></div></div>
  ${effortHTML(t)}
  <details class="prep" ${t.meeting ? 'open' : ''}><summary>${t.meeting ? 'Meeting prep brief' : 'Prep brief'}</summary>${prepHTML(t)}</details>`;
  if (t.ce) { // calendar items are read-only here, except tags (which stay in your own data and are never sent to Google Calendar)
    $$('input,select,textarea', el).forEach(n => { if (!['f-tags', 'f-proj', 'f-ms'].includes(n.id)) n.disabled = true; });
    $$('[data-stepdel],[data-act=addprep]', el).forEach(n => n.remove());
  }
  { // notes with links show as readable, clickable text; tap anywhere else in them to edit
    const nv = $('#f-notesv', el), nt = $('#f-notes', el);
    const showView = () => { const lk = linkify(nt.value); if (lk.includes('<a ')) { nv.innerHTML = lk; nv.hidden = false; nt.hidden = true; return true; } return false; };
    const ld = $('#f-links', el);
    const fillLinks = () => { const ls = taskLinks({ ...t, notes: nt.value }); ld.hidden = !ls.length; if (!ls.length) return; $('summary', ld).textContent = `🔗 Links (${ls.length})`; $('.linklist', ld).innerHTML = linksHTML(ls); if (!ld.dataset.init) { ld.open = ls.length <= 3; ld.dataset.init = 1; } };
    ld.onclick = e => { const x = e.target.closest('[data-rmnote]'); if (x) { e.preventDefault(); rmNoteLink(t, x.dataset.rmnote); return; } const b = e.target.closest('[data-copy]'); if (b) { e.preventDefault(); navigator.clipboard.writeText(b.dataset.copy).then(() => toast('Link copied'), () => toast('Couldn’t copy — long-press the link instead')); } };
    fillLinks(); let lt; nt.addEventListener('input', () => { clearTimeout(lt); lt = setTimeout(fillLinks, 400); });
    showView();
    nv.onclick = e => { if (e.target.closest('a') || nt.disabled) return; nv.hidden = true; nt.hidden = false; autosize(nt); nt.focus(); };
    nt.addEventListener('blur', showView);
  }
  autosize($('#f-notes', el)); autosize($('#f-title', el), 0);
  if (keep) { const n = $(keep, el); if (n) { if (live && !n.disabled && n.value !== live.v) n.value = live.v; n.focus(); try { if (live && live.s != null) n.setSelectionRange(live.s, live.e); } catch {} if (n.id === 'f-notes') autosize(n); else if (n.id === 'f-title') autosize(n, 0); } }
}
function drawerChange(e) {
  const t = byId(openId); if (!t) return; const id = e.target.id;
  if (id === 'wk-pick') { if (wkDraft) wkDraft.pick = e.target.value; return; }
  if (t.ce && !['f-tags', 'f-proj', 'f-ms'].includes(id)) return;
  if (id === 'f-title') t.title = e.target.value.trim() || t.title;
  else if (id === 'f-due') { if (t.due && e.target.value > t.due && !t.done) t.pc = (t.pc || 0) + 1; t.due = e.target.value; if (t.due && t.remind == null) t.remind = db.prefs.remind; if (!t.due) { t.time = ''; t.remind = null; } }
  else if (id === 'f-doneat') { if (e.target.value) { const old = new Date(t.doneAt || Date.now()), n = dateOf(e.target.value); n.setHours(old.getHours(), old.getMinutes()); t.doneAt = n.getTime(); } }
  else if (id === 'f-time') t.time = e.target.value;
  else if (id === 'f-remind') t.remind = e.target.value === '' ? null : Number(e.target.value);
  else if (id === 'f-repeat') t.repeat = e.target.value;
  else if (id === 'f-pri') t.priority = Number(e.target.value);
  else if (id === 'f-list') t.list = e.target.value;
  else if (id === 'f-proj') { t.project = e.target.value; t.ms = ''; if (!projOf(t)) { t.status = ''; t.wait = ''; } }
  else if (id === 'f-ms') t.ms = e.target.value;
  else if (id === 'f-status') t.status = e.target.value;
  else if (id === 'f-wait') t.wait = e.target.value.trim();
  else if (id === 'f-tags') t.tags = e.target.value.split(',').map(x => x.trim().replace(/^@/, '').toLowerCase()).filter(Boolean);
  else if (id === 'f-notes') { const old = t.notes, nv = e.target.value; captureLinks(t, old); const oldU = new Set(taskLinks({ notes: old }, true).map(l => l.url)); if (t.nolinks) { const fresh = taskLinks({ notes: nv }, true).map(l => l.url).filter(u => !oldU.has(u)); t.nolinks = t.nolinks.filter(u => !fresh.includes(u)); if (!t.nolinks.length) delete t.nolinks; } if (nv.trim().length > old.trim().length) wkAutoMark(t, 'notes'); t.notes = nv; captureLinks(t, nv); }
  else if (e.target.dataset.step != null) { const st = t.steps[+e.target.dataset.step]; st.done = e.target.checked; if (st.done) wkAutoMark(t, 'step', st.t); }
  else if (e.target.dataset.steptext != null) t.steps[+e.target.dataset.steptext].t = e.target.value;
  else return;
  touch(t); persist(); renderNav(); renderView(); scheduleSync();
  if (e.target.dataset.step != null || id === 'f-list' || id === 'f-proj' || id === 'f-status') renderDrawer(); // the list decides the Work / Personal stripe
}

/* ================= dialogs ================= */
function modal(html) {
  const d = document.createElement('dialog'); d.innerHTML = `<div class="dlg">${html}</div>`;
  d.addEventListener('click', e => { if (e.target === d) d.close(); }); d.addEventListener('close', () => d.remove());
  document.body.appendChild(d); d.showModal(); return d;
}
function chipsFor(p) {
  const l = p.listName ? `#${p.listName}` : '';
  return [p.due ? '📅 ' + fmtDay(p.due) : '', p.time ? '⏰ ' + fmtTime(p.time) : '', p.priority ? '!'.repeat(p.priority) : '', l, p.repeat ? '⟳ ' + p.repeat : '', ...(p.tags || []).map(x => '@' + x)].filter(Boolean).join('  ');
}
function openBulk(text = '') {
  const d = modal(`<h2>Add many tasks</h2><p class="hint">One task per line. Bullets and checkboxes are fine. Smart words work in every task line: <code>fri 3pm</code> <code>tomorrow</code> <code>in 2 weeks</code> <code>12/15</code> <code>every monday</code> <code>#list</code> <code>@tag</code> <code>!</code>/<code>!!</code>/<code>!!!</code> (priority)</p>
    <p class="hint"><b>Steps and notes:</b> indent <code>- step</code> (or <code>- [x] done step</code>) under a task for its checklist, and start a line with <code>&gt;</code> for its notes.</p>
    <textarea id="bulkText" placeholder="- Draft Q1 plan fri&#10;- Book travel #trips next week&#10;- [ ] Review contract !! by 12/18"></textarea>
    <div class="row"><label class="hint">Add to list</label><select id="bulkList">${listOpts()}</select><button class="btn sm" id="bulkPaste">Paste from clipboard</button></div>
    <div class="prev" id="bulkPrev"></div><div class="row" style="justify-content:flex-end"><button class="btn" id="bulkCancel">Cancel</button><button class="btn pri" id="bulkAdd">Add</button></div>`);
  const ta = $('#bulkText', d), prev = $('#bulkPrev', d); ta.value = text;
  let parsed = [];
  const upd = () => {
    parsed = P.parseOutline(ta.value);
    prev.innerHTML = parsed.length ? parsed.map(p => `<div class="pr"><span>${p.done ? '☑' : '☐'}</span><div style="flex:1"><div>${esc(p.title)}</div><div class="hint">${esc(chipsFor(p))}${p.steps && p.steps.length ? '  ☑ ' + p.steps.length + ' step' + (p.steps.length > 1 ? 's' : '') : ''}${p.notes ? '  📝 notes' : ''}</div></div></div>`).join('') : '<div class="empty">Preview appears here</div>';
    $('#bulkAdd', d).textContent = parsed.length ? `Add ${parsed.length} task${parsed.length > 1 ? 's' : ''}` : 'Add';
  };
  ta.addEventListener('input', upd); upd(); ta.focus();
  $('#bulkCancel', d).onclick = () => d.close();
  $('#bulkPaste', d).onclick = async () => { try { ta.value = await navigator.clipboard.readText(); upd(); } catch { toast('Clipboard blocked — paste with Ctrl/⌘+V'); } };
  $('#bulkAdd', d).onclick = () => { if (!parsed.length) return; const made = addTasks(parsed, { list: $('#bulkList', d).value }); d.close(); toast(`Added ${made.length} task${made.length > 1 ? 's' : ''}`); };
}
/* ---------- smart add: pasted text or a screenshot -> one task, with an editable preview ---------- */
let tessP = null;
function loadTesseract() {
  if (window.Tesseract) return Promise.resolve(window.Tesseract);
  return tessP || (tessP = new Promise((res, rej) => {
    const s = document.createElement('script'); s.src = 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js';
    s.onload = () => res(window.Tesseract); s.onerror = () => { tessP = null; rej(new Error('offline')); }; document.head.appendChild(s);
  }));
}
// Make a screenshot easier to read: scale to a good size, greyscale, flip dark-mode screenshots to dark-on-light.
async function prepImage(file) {
  const bmp = await createImageBitmap(file);
  let sc = 1; if (bmp.width < 1500) sc = Math.min(3, 1500 / bmp.width); else if (bmp.width > 2800) sc = 2800 / bmp.width;
  const cv = document.createElement('canvas'); cv.width = Math.round(bmp.width * sc); cv.height = Math.round(bmp.height * sc);
  const cx = cv.getContext('2d', { willReadFrequently: true }); cx.drawImage(bmp, 0, 0, cv.width, cv.height);
  const im = cx.getImageData(0, 0, cv.width, cv.height), d = im.data; let sum = 0, n = 0;
  for (let i = 0; i < d.length; i += 4) { const g = (d[i] * 0.299 + d[i + 1] * 0.587 + d[i + 2] * 0.114); d[i] = d[i + 1] = d[i + 2] = g; if (i % 64 === 0) { sum += g; n++; } }
  if (sum / n < 110) for (let i = 0; i < d.length; i += 4) d[i] = d[i + 1] = d[i + 2] = 255 - d[i];
  cx.putImageData(im, 0, 0); return cv;
}
// The reader comes from a public CDN. If the first source stalls (blocked network, slow proxy), try a second host before giving up.
const OCR_SOURCES = [
  {},
  { workerPath: 'https://unpkg.com/tesseract.js@5.1.1/dist/worker.min.js', corePath: 'https://unpkg.com/tesseract.js-core@5', langPath: 'https://unpkg.com/@tesseract.js-data/eng@1.0.0/4.0.0_best_int' }
];
async function ocrImage(file, onProgress) {
  const T = await loadTesseract(); if (!T || !T.createWorker) throw new Error('offline'); const cv = await prepImage(file);
  let lastErr;
  for (let i = 0; i < OCR_SOURCES.length; i++) {
    let w = null, stallTimer, mark = Date.now();
    const ping = m => { mark = Date.now(); onProgress && onProgress({ ...m, src: i }); };
    try {
      const stalled = new Promise((_, rej) => { const chk = () => { if (Date.now() - mark > (window.__ocrStall || 30000)) rej(new Error('stall')); else stallTimer = setTimeout(chk, 1000); }; stallTimer = setTimeout(chk, 1000); });
      const run = (async () => { w = await T.createWorker('eng', 1, { ...OCR_SOURCES[i], logger: ping }); const r = await w.recognize(cv); return r.data.text || ''; })();
      run.catch(() => {}); // avoid an unhandled rejection if the stall wins
      const txt = await Promise.race([run, stalled]); clearTimeout(stallTimer);
      if (w) w.terminate().catch(() => {}); return txt;
    } catch (e) { clearTimeout(stallTimer); lastErr = e; if (w) w.terminate().catch(() => {}); console.warn('OCR source ' + i + ' failed:', e); }
  }
  throw lastErr || new Error('timeout');
}
function openSmart(text = '', defList) {
  const opts = (arr, v) => arr.map(([k, n]) => `<option value="${k}" ${String(k) === String(v) ? 'selected' : ''}>${n}</option>`).join('');
  const pickable = assignable();
  const d = modal(`<h2>Smart add</h2><p class="hint">Paste text (an email, a Teams or Slack message, notes, a list…) or add a screenshot. I pull out the title, due date and time, priority, steps, reference numbers and the likely list. Change anything below before adding.</p>
    <div class="row"><button class="btn sm" id="smPaste">Paste from clipboard</button><label class="btn sm">📷 Scan a screenshot<input type="file" id="smFile" accept="image/*" hidden></label></div>
    <div id="smStat" style="margin:6px 0;font-size:13px;min-height:1.2em"></div>
    <p class="hint" style="margin:0 0 6px">Tip: on a Mac or iPhone you can also select the text inside a screenshot (Live Text), copy it, and paste it here.</p>
    <div id="smProg" class="bar" style="display:none"><i style="width:0%"></i></div>
    <textarea id="smText" placeholder="Paste text here, or paste / drop a screenshot (Ctrl/⌘+V)…" style="min-height:110px"></textarea>
    <img id="smThumb" alt="" style="display:none;max-height:90px;border-radius:8px;border:1px solid var(--line);margin:4px 0">
    <div class="hint" id="smChips" style="margin:6px 0"></div>
    <div class="card" style="padding:12px;margin:6px 0">
      <div class="fld"><label>Task title</label><input type="text" id="smTitle"></div>
      <div class="two"><div class="fld"><label>List</label><select id="smList">${listOpts()}</select></div>
        <div class="fld"><label>Priority</label><select id="smPri">${opts([[0, 'None'], [1, 'Low'], [2, 'Medium'], [3, 'High']], 0)}</select></div></div>
      <div class="two"><div class="fld"><label>Due date</label><input type="date" id="smDue"></div><div class="fld"><label>Time</label><input type="time" id="smTime"></div></div>
      <div class="row" style="margin:-2px 0 6px"><button type="button" class="btn sm" data-now="1" title="Set the date and time to right now">' + IC('clock') + ' Now</button></div>
      <div class="two"><div class="fld"><label>Reminder</label><select id="smRem">${opts([['', 'None'], [0, 'At due time'], [5, '5 min before'], [15, '15 min before'], [30, '30 min before'], [60, '1 hour before'], [120, '2 hours before'], [1440, '1 day before']], db.prefs.remind ?? '')}</select></div>
        <div class="fld"><label>Repeat</label><select id="smRep">${opts([['', 'Never'], ['daily', 'Daily'], ['weekdays', 'Weekdays'], ['weekly', 'Weekly'], ['monthly', 'Monthly'], ['yearly', 'Yearly']], '')}</select></div></div>
      <div class="fld"><label>Tags (comma separated)</label><input type="text" id="smTags"></div>
      <div class="fld"><label>Steps (one per line; start with [x] if already done)</label><textarea id="smSteps" rows="3"></textarea></div>
      <div class="fld"><label>Notes</label><textarea id="smNotes" rows="4"></textarea></div></div>
    <div class="row" style="justify-content:flex-end"><button class="btn" id="smCancel">Cancel</button><button class="btn pri" id="smAdd" disabled>Add task</button></div>`);
  const $i = id => $('#' + id, d), ta = $i('smText'), dirty = new Set(), stat = $i('smStat');
  const normN = x => x.toLowerCase().replace(/[^a-z0-9]/g, '');
  const setF = (id, v) => { if (!dirty.has(id)) $i(id).value = v; };
  $i('smList').value = (pickable.find(l => l.id === defList) || pickable[0]).id;
  ['smTitle', 'smList', 'smPri', 'smDue', 'smTime', 'smRem', 'smRep', 'smTags', 'smSteps', 'smNotes'].forEach(id => $i(id).addEventListener('input', () => { dirty.add(id); $i('smAdd').disabled = !$i('smTitle').value.trim(); autosize($i('smNotes')); }));
  const upd = () => {
    const raw = ta.value, r = P.parseSmart(raw, new Date(), { lists: db.lists, tasks: db.tasks });
    $i('smAdd').disabled = !raw.trim();
    if (!raw.trim()) { $i('smChips').textContent = ''; return; }
    setF('smTitle', r.title); setF('smDue', r.due); setF('smTime', r.time); setF('smPri', r.priority); setF('smRep', r.repeat);
    setF('smTags', r.tags.join(', ')); setF('smSteps', r.steps.map(s => (s.done ? '[x] ' : '') + s.t).join('\n')); setF('smNotes', r.notes);
    if (r.due && !dirty.has('smRem')) $i('smRem').value = db.prefs.remind ?? '';
    const byName = r.listName && pickable.find(l => normN(l.name) === normN(r.listName));
    const g = byName ? { id: byName.id, why: 'you wrote #' + r.listName } : r.listGuess;
    if (g && !dirty.has('smList') && pickable.some(l => l.id === g.id)) $i('smList').value = g.id;
    $i('smChips').innerHTML = r.chips.length ? '✨ Found: ' + r.chips.map(c => `<span class="tagchip">${esc(c.replace(/^list: /, 'list ← '))}</span>`).join(' ') : 'No details found — just a title.';
    autosize($i('smNotes'));
  };
  ta.addEventListener('input', upd);
  const scan = async file => {
    if (!file) return;
    const url = URL.createObjectURL(file); $i('smThumb').src = url; $i('smThumb').style.display = 'block';
    const bar = $i('smProg'); bar.style.display = 'block'; const fill = $('i', bar); fill.style.width = '4%'; stat.style.color = ''; stat.textContent = 'Starting the screenshot reader…';
    let timer; const t0 = Date.now(); const tick = setInterval(() => { if (stat.dataset.lab) stat.textContent = stat.dataset.lab + ' · ' + Math.round((Date.now() - t0) / 1000) + 's'; }, 1000); stat.dataset.lab = '';
    try {
      const txt = await Promise.race([(window.__ocrStub || ocrImage)(file, m => { if (m && typeof m.progress === 'number') { fill.style.width = Math.max(4, Math.round(m.progress * 100)) + '%'; const lab = { 'loading tesseract core': 'Downloading the reader engine', 'initializing tesseract': 'Starting the reader', 'loading language traineddata': 'Downloading English language data', 'initializing api': 'Starting the reader', 'recognizing text': 'Reading text' }[m.status] || m.status; stat.dataset.lab = lab + ' ' + Math.round(m.progress * 100) + '%' + (m.src ? ' (second source)' : '') + (m.status === 'recognizing text' ? '' : ' — first time only, about 9 MB'); stat.textContent = stat.dataset.lab + ' · ' + Math.round((Date.now() - t0) / 1000) + 's'; } }),
        new Promise((_, rej) => { timer = setTimeout(() => rej(new Error('timeout')), window.__ocrTimeout || 240000); })]);
      clearTimeout(timer); clearInterval(tick);
      const clean = P.cleanOCR(txt);
      if (!clean.trim()) { stat.textContent = 'I couldn’t find any text in that image.'; }
      else { ta.value = (ta.value.trim() ? ta.value.trim() + '\n' : '') + clean; stat.textContent = 'Text read from the screenshot — fix anything that looks off.'; upd(); }
    } catch (e) {
      clearTimeout(timer); clearInterval(tick); console.warn('OCR failed', e); stat.style.color = 'var(--bad)';
      stat.textContent = e.message === 'offline' ? '⚠ The screenshot reader couldn’t be downloaded (cdn.jsdelivr.net). You need an internet connection the first time, and it can’t load inside some preview windows or on networks that block it. Paste the text instead, or try again from the installed app.'
        : (e.message === 'timeout' || e.message === 'stall') ? '⚠ The screenshot reader stopped loading' + (stat.dataset.lab ? ' at “' + stat.dataset.lab.replace(/ — first time.*/, '') + '”' : '') + '. Its files (from cdn.jsdelivr.net and unpkg.com) are probably blocked on this network, by an ad/content blocker, or inside a preview window. Try another network, or paste the text instead.'
        : '⚠ Couldn’t read that image: ' + (e && e.message || e);
    }
    bar.style.display = 'none';
  };
  $i('smFile').onchange = e => { scan(e.target.files[0]); e.target.value = ''; };
  const imgFrom = dt => [...(dt && dt.files || [])].find(f => /^image\//.test(f.type));
  d.addEventListener('paste', e => { const f = imgFrom(e.clipboardData); if (f) { e.preventDefault(); scan(f); } });
  d.addEventListener('dragover', e => e.preventDefault());
  d.addEventListener('drop', e => { const f = imgFrom(e.dataTransfer); if (f) { e.preventDefault(); scan(f); } });
  $i('smPaste').onclick = async () => {
    try {
      if (navigator.clipboard.read) { for (const it of await navigator.clipboard.read()) { const ty = it.types.find(x => x.startsWith('image/')); if (ty) { scan(new File([await it.getType(ty)], 'clip.png', { type: ty })); return; } } }
      ta.value = await navigator.clipboard.readText(); upd();
    } catch { toast('Clipboard blocked — paste with Ctrl/⌘+V'); }
  };
  $i('smCancel').onclick = () => d.close();
  $i('smAdd').onclick = () => {
    const title = $i('smTitle').value.trim(); if (!title) return;
    const steps = $i('smSteps').value.split('\n').map(l => l.trim()).filter(Boolean).map(l => ({ t: l.replace(/^\[[xX]\]\s*/, ''), done: /^\[[xX]\]/.test(l) }));
    const due = $i('smDue').value, rem = $i('smRem').value;
    const made = addTasks([{ title, due, time: due ? $i('smTime').value : '', priority: +$i('smPri').value, repeat: $i('smRep').value, steps, notes: $i('smNotes').value.trim(),
      tags: $i('smTags').value.split(',').map(x => x.trim().replace(/^@/, '').toLowerCase()).filter(Boolean),
      extra: { source: 'smart', remind: due ? (rem === '' ? null : +rem) : null } }], { list: $i('smList').value });
    d.close(); if (made[0]) toast('Added: ' + made[0].title, { label: 'Edit', fn: () => openTask(made[0].id) });
  };
  if (text) { ta.value = text; upd(); } ta.focus();
}
function openMessage(text = '') {
  const d = modal(`<h2>Add a meeting</h2><p class="hint">In Outlook (Microsoft 365) open the meeting invite, copy it (<b>Ctrl/⌘+A, Ctrl/⌘+C</b>) and paste below. Or drop an Outlook <code>.ics</code> invite file. On Android/desktop you can also use <b>Share → DennisDo</b>.</p>
    <textarea id="msgText" placeholder="Paste the email or invite here…"></textarea>
    <div class="row"><button class="btn sm" id="msgPaste">Paste from clipboard</button><label class="btn sm">Choose .ics file<input type="file" id="icsFile" accept=".ics,text/calendar" hidden></label></div>
    <div id="msgPrev"></div><div class="row" style="justify-content:flex-end"><button class="btn" id="msgCancel">Cancel</button><button class="btn pri" id="msgAdd" disabled>Add</button></div>`);
  const ta = $('#msgText', d), prev = $('#msgPrev', d), addBtn = $('#msgAdd', d); ta.value = text;
  let items = []; const invite0 = m => m.kind === 'invite';
  const show = list => {
    items = list; addBtn.disabled = !items.length;
    prev.innerHTML = items.map((m, mi) => {
      const invite = m.kind === 'invite';
      const when = m.when ? (m.when.allDay ? fmtDay(ymd(m.when.start)) : fmtDT(m.when.start)) : '';
      const whenFld = m.when ? '' : `<div class="two"><div class="fld"><label>Date (not found in the text)</label><input type="date" class="mdate"></div><div class="fld"><label>Start time</label><input type="time" class="mtime" value="09:00"></div></div><div class="row" style="margin:-2px 0 6px"><button type="button" class="btn sm" data-now="1" title="Set the date and time to right now">${IC('clock')} Now</button></div>`;
      return `<div class="card" style="margin-bottom:8px" data-mi="${mi}"><div class="row" style="justify-content:space-between"><span class="pill">${invite ? IC('users') + ' Meeting' : IC('mail') + ' Email'}</span><span class="hint">${esc(when)}</span></div>
      <div class="fld"><label>Meeting title</label><input type="text" class="mtitle" value="${esc((invite ? '' : 'Follow up: ') + m.subject)}"></div>${whenFld}
      ${invite ? `<div class="hint">${m.where ? IC('pin') + ' ' + esc(m.where) + ' · ' : ''}${m.people.length} attendee(s)${m.agenda.length ? ' · agenda found (' + m.agenda.length + ')' : ''}${m.link ? ' · join link found' : ' · no join link found'}</div>
      <label class="hint"><input type="checkbox" class="mprep" checked> Add prep checklist</label>` : `<div class="hint">${m.from ? 'From ' + esc(m.from.replace(/<[^>]*>/g, '').trim()) : ''}</div>`}
      ${m.actions.length ? `<div class="hint" style="margin-top:6px">Action items found — tick to add as separate tasks:</div>${m.actions.map((a, ai) => `<label class="pr" style="display:flex;gap:8px"><input type="checkbox" class="mact" data-ai="${ai}" checked><input type="text" class="mactt" data-ai="${ai}" value="${esc(a)}" style="flex:1;border:0;background:none"></label>`).join('')}` : ''}</div>`;
    }).join('') || '<div class="hint">Paste something to see what I find.</div>';
  };
  const parse = () => { const v = ta.value.trim(); if (!v) return show([]); if (/BEGIN:VEVENT/.test(v)) return show(P.parseICS(v)); show([P.parseMessage(v, undefined, true)]); };
  ta.addEventListener('input', parse); parse(); ta.focus();
  $('#msgCancel', d).onclick = () => d.close();
  $('#msgPaste', d).onclick = async () => { try { ta.value = await navigator.clipboard.readText(); parse(); } catch { toast('Clipboard blocked — paste with Ctrl/⌘+V'); } };
  $('#icsFile', d).onchange = async e => { const f = e.target.files[0]; if (!f) return; ta.value = await f.text(); parse(); };
  addBtn.onclick = () => { try {
    let n = 0;
    items.forEach((m, mi) => {
      const box = $(`[data-mi="${mi}"]`, d);
      if (invite0(m) && !m.when) { const dv = $('.mdate', box).value, tv = $('.mtime', box).value || '09:00'; if (!dv) throw new Error('pick a date for “' + m.subject + '”'); const st = new Date(dv + 'T' + tv); m.when = { start: st, end: new Date(st.getTime() + 3600e3), allDay: false }; }
      const title = $('.mtitle', box).value.trim() || m.subject, invite = m.kind === 'invite';
      const extra = { notes: invite ? '' : `From: ${(m.from || '').replace(/<[^>]*>/g, '').trim()}\n\n${m.body}`.trim(), source: invite ? 'Meeting invite' : 'Email: ' + m.subject };
      if (invite) {
        extra.meeting = { start: m.when.start.toISOString(), end: m.when.end ? m.when.end.toISOString() : '', allDay: m.when.allDay, where: m.where, link: m.link, organizer: m.organizer, attendees: m.people, agenda: m.agenda };
        if ($('.mprep', box)?.checked) extra.steps = db.prefs.steps.map(s => ({ t: s, done: false }));
        if (m.body && !m.agenda.length) extra.notes = m.body.slice(0, 800);
      }
      const p = { title, due: invite ? ymd(m.when.start) : '', time: invite && !m.when.allDay ? `${p2(m.when.start.getHours())}:${p2(m.when.start.getMinutes())}` : '', priority: 0, tags: [], repeat: '', remind: invite ? db.prefs.meetingRemind : null, extra };
      addTasks([p]); n++;
      $$('.mact', box).forEach(cb => { if (!cb.checked) return; const txt = $(`.mactt[data-ai="${cb.dataset.ai}"]`, box).value; const pl = P.parseLine(txt); pl.source = ''; pl.extra = { source: invite ? 'Meeting: ' + m.subject : 'Email: ' + m.subject }; addTasks([pl]); n++; });
    });
    d.close(); toast(`Added ${n} task${n > 1 ? 's' : ''}`);
  } catch (err) { console.warn(err); toast('Couldn’t add that — ' + err.message); } };
}
function askName(title, val, cb) {
  const d = modal(`<h2>${esc(title)}</h2><input id="nm" class="fld" style="border:1px solid var(--line);border-radius:9px;padding:9px" value="${esc(val)}"><div class="row" style="justify-content:flex-end"><button class="btn" id="c">Cancel</button><button class="btn pri" id="o">Save</button></div>`);
  const go = () => { const v = $('#nm', d).value.trim(); if (v) { cb(v); d.close(); } };
  $('#c', d).onclick = () => d.close(); $('#o', d).onclick = go; $('#nm', d).addEventListener('keydown', e => { if (e.key === 'Enter') go(); }); $('#nm', d).select();
}

/* ================= settings ================= */
function appearanceCard() {
  const dark = isDark(), cur = curStyle(), th = THEMES[settings.theme] ? settings.theme : 'auto';
  const sw = id => { const [, , ...m] = STYLES[id]; const c = m[dark ? 1 : 0];
    return `<div class="sw" style="background:${c[0]}"><i style="background:${c[1]}"></i><div><u style="background:${c[4]};width:46%"></u><u style="background:${c[2]};border:1px solid ${c[3]}33"></u><u style="background:${c[2]};border:1px solid ${c[3]}33"></u></div></div>`; };
  return `<div class="card sect"><h3>Appearance</h3>
    <div class="grp" style="margin-top:0">Style <span class="hint" style="text-transform:none;letter-spacing:0;font-weight:400">· syncs to all your devices</span></div>
    <div class="stylegrid">${Object.keys(STYLES).map(id => `<button class="stylebtn ${id === cur ? 'on' : ''}" data-act="setstyle" data-id="${id}" aria-pressed="${id === cur}">${sw(id)}<b>${STYLES[id][0]}${id === cur ? ' ✓' : ''}</b><span class="d">${STYLES[id][1]}</span></button>`).join('')}</div>
    <div class="grp">Work and personal colours <span class="hint" style="text-transform:none;letter-spacing:0;font-weight:400">· syncs to all your devices</span></div>
    <div class="kset"><label><input type="color" id="k-work" value="${kindColor('w')}"><span>Work</span></label><label><input type="color" id="k-pers" value="${kindColor('p')}"><span>Personal</span></label><button class="btn sm" data-act="kreset">Reset</button></div><div class="kset" style="margin-top:6px"><label class="hint" style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="k-shade" ${shadeOn() ? 'checked' : ''}> Use shades of these colours for each list’s dot</label></div><div class="kset" style="margin-top:6px"><label class="hint" style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="k-auto" ${wkAuto() ? 'checked' : ''}> Count checked steps and added notes as effort for the day</label></div><div class="kset" style="margin-top:6px"><label class="hint" style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="k-hideev" ${hideEv() ? 'checked' : ''}> Hide personal event details on the dashboard</label></div><div class="kset" style="margin-top:6px"><label class="hint" style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="k-zones" ${db.prefs.zones !== false ? 'checked' : ''}> Show the US time zones strip at the bottom of every screen</label></div>
    <p class="hint">The stripe on the left of every task. A task is Work when its list is included in the Weekly report and Personal when that box is unticked (set per list).</p>
    <div class="grp">Light or dark <span class="hint" style="text-transform:none;letter-spacing:0;font-weight:400">· this device only</span></div>
    <div class="seg">${[['auto', 'Auto'], ['light', 'Light'], ['dark', 'Dark']].map(([k, n]) => `<button class="${th === k ? 'on' : ''}" data-act="setmode" data-id="${k}">${n}</button>`).join('')}</div>
    <p class="hint">Every style has a light and a dark version. Auto follows the device. The ${'◐'} button at the top also switches light and dark.</p></div>`;
}
/* Settings sections: Personalization, Cloud sync, Backup, About (desktop: side menu; phone: short list, tap to open) */
const SETSECS = [['pers', 'Personalization', '◐', 'Name, style, colours, defaults'], ['sync', 'Cloud sync', '☁', ''], ['backup', 'Data &amp; backup', '⇩', 'Storage, export and import'], ['about', 'About', 'ⓘ', '']];
let setSec = (() => { try { return LSX.getItem('dennisdo.setsec'); } catch (e) { return null; } })() || 'pers', setOpen = false;
function setSection(k, open) { if (SETSECS.some(x => x[0] === k)) { setSec = k; try { LSX.setItem('dennisdo.setsec', k); } catch (e) {} } setOpen = !!open; }
function settingsNav() {
  const ago = ms => { const m = Math.round((Date.now() - ms) / 60000); return m < 1 ? 'just now' : m < 60 ? m + ' min ago' : new Date(ms).toLocaleString([], { weekday: 'short', hour: 'numeric', minute: '2-digit' }); };
  const bad = !!(settings.driveErr || settings.calErr || settings.gtErr || settings.cinErr || settings.arcErr);
  const sub = k => k === 'sync' ? (!settings.clientId || !settings.gConnected ? 'Not connected · this device only' : bad ? 'Needs attention' : 'Connected' + (settings.driveLast || settings.lastSync ? ' · synced ' + ago(settings.driveLast || settings.lastSync) : '')) : k === 'about' ? 'Version ' + APP_VERSION : (SETSECS.find(x => x[0] === k) || [])[3];
  const dot = k => (k === 'sync' && bad ? '<span class="sdotw" title="Needs attention"></span>' : '');
  return `<div class="snav">${SETSECS.map(([k, n, i]) => `<button class="${k === setSec ? 'on' : ''}" data-act="setsec" data-id="${k}"><span class="si">${i}</span>${n}${dot(k)}</button>`).join('')}</div>
  <div class="smenu ${setOpen ? 'open' : ''}">${SETSECS.map(([k, n, i]) => `<button data-act="setsec" data-id="${k}" data-drill="1"><span class="si">${i}</span><span class="sm"><b>${n}${dot(k)}</b><small>${esc(sub(k))}</small></span><span class="sc">›</span></button>`).join('')}</div>
  <button class="sback ${setOpen ? 'open' : ''}" data-act="setback">‹ Settings</button>`;
}

// ---- Storage usage (this app's data only) ----
let stor = null, storBusy = false, storAt = 0;
const fmtB = n => n == null ? '–' : n < 1024 ? n + ' B' : n < 1048576 ? Math.round(n / 1024) + ' KB' : (n / 1048576).toFixed(1) + ' MB';
const byteLen = v => { try { return new Blob([typeof v === 'string' ? v : JSON.stringify(v)]).size; } catch (e) { return 0; } };
async function storCalc(force) {
  if (storBusy || (!force && Date.now() - storAt < 20000)) return;
  storBusy = true; storAt = Date.now();
  const o = { local: { core: 0, arc: 0, app: null }, drive: null };
  try { [LS_DB, LS_SET, LS_FIRED, LS_CAL, LS_GT].forEach(k => { const v = LSX.getItem(k); if (v) o.local.core += byteLen(v); }); } catch (e) {}
  try { if (ARC.ok) { const [a, r, p] = await Promise.all([ARC.all(), ARC.all('reports'), ARC.all('projects')]); o.local.arc = byteLen(a) + byteLen(r) + byteLen(p); } } catch (e) {}
  try { if (navigator.storage && navigator.storage.estimate) { const u = (await navigator.storage.estimate()).usage; if (u != null) o.local.app = Math.max(0, u - o.local.core - o.local.arc); } } catch (e) {}
  if (settings.clientId && settings.gConnected) {
    try {
      await gToken(false);
      const r = await gfetch('https://www.googleapis.com/drive/v3/files?spaces=appDataFolder&pageSize=100&fields=files(name,size,modifiedTime)');
      if (r.ok) { const j = await r.json(), fs = j.files || []; o.drive = { data: 0, arc: 0, n: fs.length, at: fs.reduce((m, f) => Math.max(m, Date.parse(f.modifiedTime) || 0), 0) };
        fs.forEach(f => { const z = +f.size || 0; if (f.name === ARC_FILE) o.drive.arc += z; else o.drive.data += z; }); }
      else o.driveErr = 'Drive said ' + r.status;
    } catch (e) { o.driveErr = 'Reconnect Google to read this'; }
  }
  stor = o; storBusy = false;
  const el = document.getElementById('stor-body'); if (el) el.innerHTML = storBody();
}
function storBody() {
  if (!stor) return '<p class="hint">Calculating…</p>';
  const L = stor.local, lt = L.core + L.arc + (L.app || 0) || 1, D = stor.drive, dt = D ? D.data + D.arc || 1 : 1;
  const bar = (parts, tot) => `<div class="stbar">${parts.map(([c, v]) => `<i style="width:${(v / tot * 100).toFixed(1)}%;background:${c}"></i>`).join('')}</div>`;
  const leg = parts => `<p class="hint stleg">${parts.map(([c, v, n]) => `<span><b style="background:${c}"></b>${n} ${fmtB(v)}</span>`).join('')}</p>`;
  const lp = [['#378ADD', L.core, 'Tasks &amp; settings'], ['#1D9E75', L.arc, 'Archive']]; if (L.app != null) lp.push(['#B3B3B3', L.app, 'App files']);
  const dp = D ? [['#378ADD', D.data, 'Tasks'], ['#1D9E75', D.arc, 'Archive']] : [];
  return `<div class="strow"><span>This device</span><b>${fmtB(lt === 1 && !L.core ? 0 : L.core + L.arc + (L.app || 0))}</b></div>${bar(lp, lt)}${leg(lp)}
  <div class="stsep"></div>
  <div class="strow"><span>Google Drive</span><b>${D ? fmtB(D.data + D.arc) : '–'}</b></div>
  ${D ? bar(dp, dt) + leg(dp) + `<p class="hint">Hidden app folder · ${D.n} file${D.n === 1 ? '' : 's'}${D.at ? ' · updated ' + new Date(D.at).toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' }) : ''}</p>` : `<p class="hint">${esc(stor.driveErr || 'Not connected')}</p>`}
  <div class="row" style="margin-top:10px"><button class="btn" data-act="storcalc">Recalculate</button><span class="hint">Counts only DennisDo data.</span></div>`;
}
function viewSettings() {
  if (setSec === 'backup') setTimeout(() => storCalc(), 0);
  const origin = location.origin.startsWith('http') ? location.origin : '(host the app on https first)';
  const notif = 'Notification' in window ? Notification.permission : 'unsupported';
  return `<h2 class="vt">Settings &amp; sync</h2>${settingsNav()}<div class="sset ${setOpen ? 'open' : ''}" data-sec="${setSec}"><div class="grid sbody" style="max-width:760px">
  <div class="card sect" data-sec="pers" style="order:1"><h3>Personalize</h3><div class="fld"><label>Your name — the app is called “<span id="p-preview">${esc(userName())}</span>Do”</label><input id="p-name" maxlength="24" value="${esc(userName())}" placeholder="Dennis"></div><p class="hint">Shown in the header and your greeting. This setting syncs to your other devices. (The icon label on your home screen is set when you install the app.)</p></div>
  <div class="spw" data-sec="pers" style="order:2">${appearanceCard()}</div>
  <div class="card sect" data-sec="sync" style="order:1"><h3>Cloud sync · Google Drive</h3>
    <p class="hint">Your tasks sync as one private file in a hidden app folder of your Google Drive. Only this app can see it; it doesn't show in Drive's file list. Every device that signs in with the same Google account gets the same data.</p>
    <div class="fld"><label>Google OAuth Client ID</label><input id="s-client" placeholder="1234-abc.apps.googleusercontent.com" value="${esc(settings.clientId)}"></div>
    <label class="hint"><input type="checkbox" id="s-cal" ${settings.calendar ? 'checked' : ''}> Also put reminders on my Google Calendar (gives reliable phone notifications even when this app is closed)</label>
    <div class="row" style="margin-top:10px"><button class="btn pri" data-act="gconnect">${settings.gConnected ? 'Reconnect' : 'Connect Google'}</button><button class="btn" data-act="syncnow">Sync now</button>${settings.gConnected ? '<button class="btn danger" data-act="gdisconnect">Disconnect</button>' : ''}<span class="hint" id="s-status">${settings.lastSync ? 'Last sync ' + new Date(settings.lastSync).toLocaleString() : 'Not synced yet'}</span></div>
    <details style="margin-top:12px"><summary class="hint">One-time setup: how to get a Client ID (5 min, free)</summary><ol class="hint">
      <li>Go to <span class="code">console.cloud.google.com</span> → create a project.</li><li>APIs &amp; Services → Library → enable <b>Google Drive API</b> and <b>Google Calendar API</b>.</li>
      <li>OAuth consent screen → External → add yourself under <b>Test users</b>. Add scopes <span class="code">drive.appdata</span> and <span class="code">calendar.events</span>.</li>
      <li>Credentials → Create → OAuth client ID → <b>Web application</b>. Under Authorized JavaScript origins add: <span class="code">${esc(origin)}</span></li>
      <li>Copy the Client ID here, press Connect Google. On your other devices, install the app, paste the same Client ID and connect.</li></ol></details></div>
  <div class="card sect" data-sec="sync" style="order:2"><h3>Google Tasks · two-way sync</h3>
    <p class="hint">Keeps this app and the Google Tasks app (Gmail, Calendar side panel, phone) in step. Your lists become Google lists, steps become subtasks, and tasks you add in Google Tasks show up here. Needs the Cloud sync above to be connected first.</p>
    <p class="hint"><b>What travels:</b> title, notes, due <i>date</i>, done/not done, steps, list. <b>Stays only here:</b> due time, reminders, repeat, priority, ★, tags, My Day. (Google Tasks has no place for those. A repeating task here still creates its next copy here.) Deleting on either side deletes on the other. Changes made on both sides: the newest edit wins.</p>
    <div class="row"><button class="btn ${settings.gtasks ? '' : 'pri'}" data-act="gtoggle">${settings.gtasks ? 'Turn off Google Tasks sync' : 'Turn on Google Tasks sync'}</button>${settings.gtasks ? '<button class="btn" data-act="syncnow">Sync now</button>' : ''}<span class="hint">${settings.gtasks ? (settings.gtErr ? '⚠ ' + esc(settings.gtErr) : (settings.gtLast ? 'Last synced ' + new Date(settings.gtLast).toLocaleString() : 'Waiting for first sync')) : 'Off on this device'}</span></div>
    <p class="hint">Turning it on sends your open tasks (and ones finished in the last 30 days) to Google Tasks, and imports your open Google tasks. You'll be asked to approve one extra permission. Turn it on once per device.</p>
    <details style="margin-top:10px"><summary class="hint">One-time setup in your Google project</summary><ol class="hint"><li>console.cloud.google.com → APIs &amp; Services → Library → enable <b>Google Tasks API</b>.</li><li>OAuth consent screen → Data access / Scopes → add <span class="code">…/auth/tasks</span>.</li><li>Come back here and turn it on, then approve the new permission.</li></ol></details></div>
  <div class="card sect" data-sec="sync" style="order:3"><h3>Google Calendar · show my other calendars</h3>
    <p class="hint">Pulls events from the calendars you tick (your main one, Purdue, shared calendars…) into the <b>Meetings</b> view, the Next meeting card and the dashboard, with join links and a prep checklist. Each calendar gets its own list. Google stays in charge: changes there show up here, and nothing here is written back to those calendars. Ended meetings check themselves off. They don't clutter Today/Planned, and calendars other than your main one start out excluded from the Weekly report.</p>
    <div class="row"><button class="btn ${settings.calIn ? '' : 'pri'}" data-act="cintoggle">${settings.calIn ? 'Turn off' : 'Turn on'}</button>${settings.calIn ? '<button class="btn" data-act="syncnow">Sync now</button>' : ''}<span class="hint">${settings.calIn ? (settings.cinErr ? '⚠ ' + esc(settings.cinErr) : (settings.cinLast ? 'Last synced ' + new Date(settings.cinLast).toLocaleString() : 'Waiting for first sync')) : 'Off on this device'}</span></div>
    ${settings.calIn ? ((settings.calList || []).length ? `<div class="grp" style="margin-top:12px">Calendars to show</div>${settings.calList.map((c, i) => `<label class="hint" style="display:flex;gap:8px;align-items:center;padding:4px 0"><input type="checkbox" id="cs-${i}" ${(db.prefs.calSel || []).includes(c.id) ? 'checked' : ''}><span style="color:${esc(c.color || '#888')}">●</span> ${esc(c.name)}${c.primary ? ' <i>(main)</i>' : ''}</label>`).join('')}` : '<p class="hint">Your calendars will be listed here after the first sync.</p>') : ''}
    <p class="hint">Turning it on asks for one extra read-only permission (once per device). Reminder events the app creates on your main calendar are not imported back.</p>
    <details style="margin-top:10px"><summary class="hint">One-time setup in your Google project</summary><ol class="hint"><li>OAuth consent screen → Data access / Scopes → add <span class="code">…/auth/calendar.calendarlist.readonly</span> (the Calendar API is already enabled from Cloud sync).</li><li>Come back here, turn it on, and approve the new permission.</li></ol></details></div>
  <div class="card sect" data-sec="pers" style="order:3"><h3>Notifications</h3>
    <p class="hint">Status: <b>${notif}</b>. The app alerts you while it's open or running in the background. For alerts when it's fully closed, keep “Put reminders on my Google Calendar” on — the Google Calendar app delivers those on every device.</p>
    <div class="row"><button class="btn" data-act="notify">Enable notifications</button><button class="btn" data-act="testnotify">Send test</button></div></div>
  <div class="card sect" data-sec="pers" style="order:4"><h3>Defaults</h3><div class="two"><div class="fld"><label>Reminder for new dated tasks</label><select id="p-remind">${[[-1, 'None'], [0, 'At due time'], [15, '15 min before'], [60, '1 hour before'], [1440, '1 day before']].map(([v, n]) => `<option value="${v}" ${(db.prefs.remind ?? -1) === v ? 'selected' : ''}>${n}</option>`).join('')}</select></div>
    <div class="fld"><label>Reminder for meetings</label><select id="p-mremind">${[[0, 'At start'], [15, '15 min before'], [30, '30 min before'], [60, '1 hour before'], [1440, '1 day before']].map(([v, n]) => `<option value="${v}" ${db.prefs.meetingRemind === v ? 'selected' : ''}>${n}</option>`).join('')}</select></div></div>
    <div class="fld"><label>Time used when a task has a date but no time</label><input type="time" id="p-time" value="${db.prefs.defaultTime}"></div>
    <div class="fld"><label>Meeting prep checklist template (one step per line)</label><textarea id="p-steps">${esc(db.prefs.steps.join('\n'))}</textarea></div></div>
  <div class="card sect" data-sec="about" style="order:1"><h3>About</h3><p class="hint">Version <b>${APP_VERSION}</b>. If this doesn't match the newest version you uploaded, this device is still showing an older copy — close the app completely and reopen it.</p></div>
  <div class="card sect" data-sec="backup" style="order:0"><h3>Storage</h3><div id="stor-body">${storBody()}</div></div>
  <div class="card sect" data-sec="backup" style="order:2"><h3>Archive</h3><p class="hint">Completed tasks older than ${ARC_DAYS} days move here automatically, and you can archive everything completed from the Completed page. Archived tasks are read-only and are backed up (one way) to a single file in your Google Drive app folder.</p><p>${arcStatus()}</p><button class="btn" data-go="archive">Open the archive</button></div>
  <div class="card sect" data-sec="backup" style="order:1"><h3>Your data</h3><div class="row"><button class="btn" data-act="export">Export JSON backup</button><label class="btn">Import JSON backup<input type="file" id="importJson" accept="application/json,.json" hidden></label><label class="btn">Import .ics invites<input type="file" id="importIcs" accept=".ics,text/calendar" hidden></label></div></div></div></div>`;
}
function settingsChange(e) {
  const id = e.target.id;
  if (id === 'k-zones') { db.prefs.zones = e.target.checked; db.prefs.updated = Date.now(); persist(); scheduleSync(); zonesRender(); return; }
  if (id === 'k-hideev') { db.prefs.hideEv = e.target.checked; db.prefs.updated = Date.now(); evShow.clear(); persist(); scheduleSync(); render(); return; }
  if (id === 'k-shade') { db.prefs.shades = e.target.checked; db.prefs.updated = Date.now(); persist(); scheduleSync(); render(); return; }
  if (id === 'k-work' || id === 'k-pers') { if (!HEX.test(e.target.value)) return; db.prefs[id === 'k-work' ? 'workColor' : 'persColor'] = e.target.value; db.prefs.updated = Date.now(); persist(); scheduleSync(); applyTheme(); toast((id === 'k-work' ? 'Work' : 'Personal') + ' colour saved'); return; }
  if (id === 'p-health') { const p = projById(e.target.dataset.id); if (p) { const v = e.target.value; if (v === 'cont' || v === 'dated') { p.cont = v === 'cont'; if (p.cont) { msEdit = ''; p.start = ''; p.due = ''; } } else p.health = v; p.updated = Date.now(); commit(); } return; }
  if (id === 'p-addmtg') { const p = projById(e.target.dataset.id), x = byId(e.target.value); if (p && x) { x.project = p.id; x.ms = ''; touch(x); commit(); } return; }
  if (id === 'p-addlist') { const p = projById(e.target.dataset.id), l = db.lists.find(x => x.id === e.target.value); if (p && l) { l.project = p.id; l.updated = Date.now(); commit(); } return; }
  if (id === 'l-proj') { const l = db.lists.find(x => x.id === e.target.dataset.id); if (l) { l.project = e.target.value; l.updated = Date.now(); commit(); } return; }
  if (id === 'l-rep') { const l = db.lists.find(x => x.id === e.target.dataset.id); if (l) { l.noReport = !e.target.checked; l.updated = Date.now(); commit(); toast(l.noReport ? 'Hidden from the Weekly report' : 'Included in the Weekly report'); } return; }
  if (id.startsWith('cs-')) {
    const c = (settings.calList || [])[+id.slice(3)]; if (!c) return;
    const cl = db.lists.find(x => x.cal === c.id && !x.deleted), cn = cl && !e.target.checked ? db.tasks.filter(t => t.list === cl.id && !t.deleted && !t.arch).length : 0;
    if (cl && !e.target.checked && !confirm(`Stop importing “${c.name}”?\n\nThis removes its list and ${cn} imported item${cn === 1 ? '' : 's'} from DennisDo. Anything already archived stays in the Archive. Nothing changes in Google Calendar, and ticking it again brings the events back.`)) { e.target.checked = true; return; }
    const sel = new Set(db.prefs.calSel || []); e.target.checked ? sel.add(c.id) : sel.delete(c.id);
    db.prefs.calSel = [...sel]; db.prefs.updated = Date.now(); if (cl && !e.target.checked) dropCalList(cl);
    
    commit(); toast(e.target.checked ? 'Importing “' + c.name + '” on the next sync' : 'Stopped importing “' + c.name + '” and removed its list (archived items stay)'); return;
  }
  if (id === 's-client') { settings.clientId = e.target.value.trim(); saveSettings(); }
  else if (id === 's-cal') { settings.calendar = e.target.checked; saveSettings(); }
  else if (id.startsWith('p-')) {
    if (id === 'p-name') db.prefs.name = e.target.value.trim().slice(0, 24) || 'Dennis';
    if (id === 'p-remind') db.prefs.remind = Number(e.target.value) < 0 ? null : Number(e.target.value);
    if (id === 'p-mremind') db.prefs.meetingRemind = Number(e.target.value);
    if (id === 'p-time') db.prefs.defaultTime = e.target.value || '09:00';
    if (id === 'p-steps') db.prefs.steps = e.target.value.split('\n').map(s => s.trim()).filter(Boolean);
    db.prefs.updated = Date.now(); persist(); scheduleSync(); renderNav();
  } else if (id === 'importJson') {
    const f = e.target.files[0]; if (!f) return;
    f.text().then(txt => { try { const r = JSON.parse(txt); const m = merge(db, r); db = m.data; if (Array.isArray(r.archive) && r.archive.length) { ARC.put(r.archive.filter(x => x && x.id).map(x => ({ ...x, bk: 0 }))).then(() => { arcSet(r.archive.map(x => ({ ...x, bk: 0 }))); renderNav(); }).catch(() => {}); } if (Array.isArray(r.archiveReports) && r.archiveReports.length) { const rr = r.archiveReports.filter(x => x && x.id && x.text).map(x => ({ ...x, bk: 0 })); ARC.put(rr, 'reports').then(() => { const m = new Map(repCache.map(x => [x.id, x])); rr.forEach(x => { if (!m.has(x.id)) m.set(x.id, x); }); repCache = [...m.values()].sort((x, y) => (y.s > x.s ? 1 : -1)); }).catch(() => {}); } commit(); toast('Backup merged'); } catch { toast('That file is not a DennisDo backup'); } });
  } else if (id === 'importIcs') {
    const f = e.target.files[0]; if (!f) return;
    f.text().then(txt => { const ev = P.parseICS(txt); if (!ev.length) return toast('No events found in that file'); openMessage(txt); });
  }
}

/* ================= sync: merge ================= */
function merge(local, remote) {
  const out = { lists: [], tasks: [], projects: [], prefs: local.prefs };
  let localNewer = false, remoteNewer = false;
  const mergeArr = (a, b, key) => {
    const mb = new Map((b || []).map(x => [x.id, x])), ma = new Map(a.map(x => [x.id, x])), res = [];
    new Set([...ma.keys(), ...mb.keys()]).forEach(id => {
      const x = ma.get(id), y = mb.get(id);
      if (x && !y) { localNewer = true; res.push(x); } else if (y && !x) { remoteNewer = true; res.push(y); }
      else if ((x.updated || 0) >= (y.updated || 0)) { if ((x.updated || 0) > (y.updated || 0)) localNewer = true; res.push(x); } else { remoteNewer = true; res.push(y); }
    });
    return res;
  };
  out.projects = mergeArr(local.projects || [], remote && remote.projects); out.lists = mergeArr(local.lists, remote && remote.lists); out.tasks = mergeArr(local.tasks, remote && remote.tasks);
  if (remote && remote.prefs && (remote.prefs.updated || 0) > (local.prefs.updated || 0)) { out.prefs = { ...DEF_PREFS, ...remote.prefs }; remoteNewer = true; }
  else if (!remote || (local.prefs.updated || 0) > ((remote.prefs || {}).updated || 0)) localNewer = true;
  const cut = Date.now() - 30 * DAY;
  out.tasks = out.tasks.filter(t => !(t.deleted && t.updated < cut));
  if (!out.lists.some(l => !l.deleted)) out.lists.push({ id: 'tasks', name: 'Tasks', color: COLORS[0], updated: Date.now() });
  return { data: out, localNewer, remoteNewer };
}

/* ================= sync: Google ================= */
const SCOPES_BASE = 'https://www.googleapis.com/auth/drive.appdata https://www.googleapis.com/auth/calendar.events';
const scopes = () => SCOPES_BASE + (settings.gtasks ? ' https://www.googleapis.com/auth/tasks' : '') + (settings.calIn ? ' https://www.googleapis.com/auth/calendar.calendarlist.readonly' : '');
let tok = '', tokExp = 0, gClient = null, syncing = false, syncTimer = null, syncMsg = '';
const loadGIS = () => new Promise((res, rej) => {
  if (window.google && google.accounts && google.accounts.oauth2) return res();
  const s = document.createElement('script'); s.src = 'https://accounts.google.com/gsi/client'; s.onload = res; s.onerror = () => rej(new Error('Offline — can’t reach Google')); document.head.appendChild(s);
});
const LS_TOK = 'dennisdo.tok.v1'; // the one-hour Google token is kept on this device so reopening the app within the hour needs no sign-in
function tokLoad() { try { const j = JSON.parse(LSX.getItem(LS_TOK) || 'null'); if (j && j.t && j.e > Date.now() + 60000 && j.c === settings.clientId + scopes()) { tok = j.t; tokExp = j.e; } } catch (e) {} }
function tokSave() { try { LSX.setItem(LS_TOK, JSON.stringify({ t: tok, e: tokExp, c: settings.clientId + scopes() })); } catch (e) {} }
function tokClear() { tok = ''; tokExp = 0; try { LSX.removeItem(LS_TOK); } catch (e) {} }
async function gToken(interactive) {
  if (!tok) tokLoad();
  if (tok && Date.now() < tokExp - 60000) return tok;
  await loadGIS();
  return new Promise((res, rej) => {
    if (!gClient || gClient._cid !== settings.clientId + scopes()) { gClient = google.accounts.oauth2.initTokenClient({ client_id: settings.clientId, scope: scopes(), callback: () => {} }); gClient._cid = settings.clientId + scopes(); }
    gClient.callback = r => { if (r.error) return rej(new Error(r.error_description || r.error)); tok = r.access_token; tokExp = Date.now() + (r.expires_in || 3600) * 1000; tokSave();
      if (!settings.gConnected) { settings.gConnected = true; saveSettings(); } res(tok); };
    gClient.error_callback = e => rej(new Error(e.type === 'popup_closed' ? 'Sign-in cancelled' : (e.type || 'sign-in failed')));
    gClient.requestAccessToken({ prompt: interactive ? (settings.gConnected ? '' : 'consent') : 'none' });
  });
}
async function gfetch(url, opts = {}, retry = true) {
  const r = await fetch(url, { ...opts, headers: { ...(opts.headers || {}), Authorization: 'Bearer ' + tok } });
  if (r.status === 401 && retry) { tokClear(); await gToken(false); return gfetch(url, opts, false); }
  return r;
}
async function driveFind(name = 'dennisdo-data.json') {
  const r = await gfetch('https://www.googleapis.com/drive/v3/files?spaces=appDataFolder&q=' + encodeURIComponent(`name='${name}'`) + '&orderBy=createdTime&fields=files(id,modifiedTime)');
  if (!r.ok) throw new Error('Drive: ' + r.status + (r.status === 403 ? ' (enable the Drive API)' : ''));
  return ((await r.json()).files || [])[0] || null;
}
async function driveRead(id) { const r = await gfetch(`https://www.googleapis.com/drive/v3/files/${id}?alt=media`); if (!r.ok) throw new Error('Drive read ' + r.status); return r.json(); }
async function driveWrite(id, data, name = 'dennisdo-data.json') {
  const body = JSON.stringify(data);
  if (id) { const r = await gfetch(`https://www.googleapis.com/upload/drive/v3/files/${id}?uploadType=media`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body }); if (!r.ok) throw new Error('Drive write ' + r.status); return id; }
  const b = '-------dd' + uid(), meta = JSON.stringify({ name, parents: ['appDataFolder'], mimeType: 'application/json' });
  const r = await gfetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id', { method: 'POST', headers: { 'Content-Type': 'multipart/related; boundary=' + b },
    body: `--${b}\r\nContent-Type: application/json\r\n\r\n${meta}\r\n--${b}\r\nContent-Type: application/json\r\n\r\n${body}\r\n--${b}--` });
  if (!r.ok) throw new Error('Drive create ' + r.status); return (await r.json()).id;
}
async function syncNow(interactive = false) {
  if (!settings.clientId) { if (interactive) toast('Add your Google Client ID in Settings first'); return; }
  if (syncing) return;
  if (!interactive && !settings.gConnected) return;
  if (!interactive && openId) { syncPending = true; return; } // never sync (or redraw) while a task is open; it runs when you close it
  syncing = true; syncMsg = 'Syncing…'; renderSync();
  try {
    await gToken(interactive);
    const f = await driveFind();
    const remote = f ? await driveRead(f.id) : null;
    const m = merge(db, remote);
    db = m.data; persist();
    let gtChanged = false;
    try { if (await autoArchive(true)) gtChanged = true; await syncArchive(); settings.arcErr = ''; } // archive backup never blocks the other syncs
    catch (e) { console.warn(e); settings.arcErr = e.message; if (interactive) toast('Archive backup: ' + e.message); }
    saveSettings();
    if (settings.gtasks) { // Google Tasks problems never block Drive / Calendar sync
      try { const r = await syncGTasks(); gtChanged = r.changed; settings.gtErr = r.warn || ''; settings.gtLast = Date.now(); if (r.changed) { persist(); } }
      catch (e) { console.warn(e); settings.gtErr = e.message; if (interactive) toast(e.message); }
      saveSettings();
    }
    if (settings.calIn) { // reading your other calendars never blocks the other syncs either
      try { const r = await syncCalIn(); if (r.changed) { gtChanged = true; persist(); } settings.cinErr = r.warn || ''; settings.cinLast = Date.now(); }
      catch (e) { console.warn(e); settings.cinErr = e.message; if (interactive) toast(e.message); }
      saveSettings();
    }
    if (!f || m.localNewer || gtChanged) await driveWrite(f ? f.id : null, db);
    settings.driveLast = Date.now(); settings.driveErr = '';
    if (settings.calendar) { try { await syncCalendar(); settings.calLast = Date.now(); settings.calErr = ''; } catch (e) { console.warn(e); settings.calErr = e.message; if (interactive) toast(e.message); } }
    settings.lastSync = Date.now(); saveSettings(); syncMsg = '';
    render(); if (interactive) toast('Synced');
  } catch (e) { syncMsg = 'error'; console.warn(e); settings.driveErr = e.message; saveSettings(); if (!interactive) armReconnect(); if (interactive) toast('Sync problem: ' + e.message); renderSync(e.message); }
  finally { syncing = false; renderSync(); if (route()[0] === 'dash' && !document.querySelector('dialog[open]') && !openId) render(); }
}
function scheduleSync() { clearTimeout(syncTimer); if (settings.gConnected) syncTimer = setTimeout(() => syncNow(false), 2500); }
function renderSync(err) {
  const b = $('#sync'); if (!b) return;
  const set = (cls, text, title) => { b.className = 'chip ' + cls; b.innerHTML = '<span class="si">' + IC(cls === 'busy' ? 'refresh' : cls === 'ok' ? 'cloudok' : cls === 'bad' ? 'cloudbad' : 'cloudoff') + '</span><span class="sl"> ' + esc(text) + '</span>'; b.title = title || text; b.setAttribute('aria-label', title || text); };
  if (!settings.clientId || !settings.gConnected) return set('', 'Not syncing', 'Not syncing — tap to set up Google sync');
  if (syncing) return set('busy', 'Syncing…');
  if (syncMsg === 'error') return set('bad', 'Tap to reconnect', 'Sync stopped — tap to reconnect' + (err ? ' (' + err + ')' : ''));
  const t = settings.lastSync ? new Date(settings.lastSync).toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' }) : '';
  set('ok', 'Synced ' + t, 'Synced ' + t + ' — tap to sync now');
}
/* After a silent sign-in fails (browsers block pop-ups that aren't from a tap), the first tap anywhere reconnects. */
let reArm = false;
function armReconnect() {
  if (reArm || !settings.gConnected) return; reArm = true;
  const go = () => { reArm = false; document.removeEventListener('pointerup', go, true); if (syncMsg === 'error' && !syncing) syncNow(true); };
  document.addEventListener('pointerup', go, true);
}

/* ---- Google Calendar mirror: one deterministic event per reminder task ---- */
const calId = t => 'dd' + t.id; // hex only → valid Calendar event id, identical on every device
const calSig = t => JSON.stringify([t.title, t.due, t.time, t.remind, t.done, t.deleted, !!t.meeting, db.prefs.defaultTime]);
async function calWhy(r) { let j = {}; try { j = await r.json(); } catch {} const e = j.error || {}; return { reason: ((e.errors || [])[0] || {}).reason || e.status || '', msg: e.message || '' }; }
async function syncCalendar() {
  const map = jget(LS_CAL, {}), base = 'https://www.googleapis.com/calendar/v3/calendars/primary/events';
  let n = 0, calStop = '';
  for (const t of db.tasks) {
    if (n >= 40) break;
    const want = !t.done && !t.deleted && t.due && t.remind != null;
    const sig = want ? calSig(t) : 'none';
    if (map[t.id] === sig) continue;
    if (!want) {
      if (map[t.id] && map[t.id] !== 'none') { await gfetch(`${base}/${calId(t)}`, { method: 'DELETE' }); await new Promise(r => setTimeout(r, 120)); }
      map[t.id] = 'none'; n++; continue;
    }
    const st = dueDT(t), en = new Date(st.getTime() + 15 * 60000), tz = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const ev = { summary: (t.meeting ? 'Prep: ' : '☐ ') + t.title, description: (t.notes ? t.notes.slice(0, 600) + '\n\n' : '') + 'From ' + appName() + (t.meeting && t.meeting.link ? '\nJoin: ' + t.meeting.link : ''),
      start: { dateTime: st.toISOString(), timeZone: tz }, end: { dateTime: en.toISOString(), timeZone: tz }, status: 'confirmed',
      reminders: { useDefault: false, overrides: [{ method: 'popup', minutes: Math.min(t.remind, 40320) }] }, transparency: 'transparent' };
    let r = await gfetch(`${base}/${calId(t)}`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(ev) });
    if (r.status === 404) r = await gfetch(base, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ ...ev, id: calId(t) }) });
    if (r.ok) { map[t.id] = sig; n++; await new Promise(r => setTimeout(r, 120)); }
    else if (r.status === 403 || r.status === 401 || r.status === 429) {
      const w = await calWhy(r);
      if (r.status === 429 || /rate|quota|limit/i.test(w.reason + ' ' + w.msg)) { calStop = 'Google Calendar is busy (rate limit). The rest will sync automatically in a few minutes.'; break; }
      calStop = 'Google Calendar refused a reminder' + (w.msg || w.reason ? ': ' + (w.msg || w.reason) : ' (' + r.status + ')') + '. Check the Calendar API is enabled, and when approving permissions tick every box (re-connect on this device).'; break;
    }
  }
  LSX.setItem(LS_CAL, JSON.stringify(map));
  if (calStop) throw new Error(calStop);
}

/* ================= Google Tasks two-way sync ================= */
// Lists <-> Google task lists, tasks <-> tasks, steps <-> subtasks. Links (list.gl, task.gt, step.g) live in the synced data so every device agrees;
// the per-device map below remembers each task's state at the last sync so we know which side changed.
const GT = 'https://tasks.googleapis.com/tasks/v1';
const gtNorm = s => (s || '').toLowerCase().replace(/[^a-z0-9]/g, '');
const gtStamp = x => Date.parse((x && x.updated) || '') || 0;
async function gtReq(method, path, body) {
  const r = await gfetch(GT + path, { method, headers: body ? { 'Content-Type': 'application/json' } : {}, body: body ? JSON.stringify(body) : undefined });
  if (r.status === 401 || r.status === 403) {
    let raw = ''; try { raw = await r.text(); } catch {}
    if (/SERVICE_DISABLED|has not been used|is disabled/i.test(raw)) throw new Error('The Google Tasks API is not enabled in your Google project. Console → APIs & Services → Library → Google Tasks API → Enable, wait a minute, then Sync now.');
    if (/SCOPE_INSUFFICIENT|insufficient/i.test(raw)) throw new Error('Google didn’t grant the Tasks permission. Add the …/auth/tasks scope on the OAuth consent screen (Data access), then turn Google Tasks sync off and on again and approve it.');
    throw new Error('Google Tasks refused access (' + r.status + '). Check the Tasks API is enabled and the tasks scope is on the consent screen, then turn the switch off and on again.');
  }
  if (r.status === 404 || r.status === 410) return null;
  if (!r.ok) { let m = ''; try { m = ((await r.json()).error || {}).message || ''; } catch {} throw new Error('Google Tasks error ' + r.status + (m ? ': ' + m : '')); }
  return r.status === 204 ? {} : r.json();
}
async function gtAll(listId) {
  let out = [], pt = '';
  do {
    const j = await gtReq('GET', `/lists/${listId}/tasks?showCompleted=true&showHidden=true&showDeleted=true&maxResults=100${pt ? '&pageToken=' + encodeURIComponent(pt) : ''}`);
    if (!j) break; out = out.concat(j.items || []); pt = j.nextPageToken || '';
  } while (pt);
  return out;
}
const gtBody = (t, create) => {
  const b = { title: (t.title || '(untitled)').slice(0, 1000), notes: (t.notes || '').slice(0, 8000), status: t.done ? 'completed' : 'needsAction' };
  if (t.due) b.due = t.due + 'T00:00:00.000Z'; else if (!create) b.due = null;
  if (t.done) b.completed = new Date(t.doneAt || Date.now()).toISOString(); else if (!create) b.completed = null;
  return b;
};
/* Google Keep notes arrive as a task whose title is the whole note. For tasks that carry a Keep link, keep a short first part as the title and move the rest into the notes. */
const isKeepG = g => !!(g && (g.links || []).some(x => x && x.type === 'keep_note'));
function keepSplit(title) {
  const tt = String(title || '').trim(), MAX = 80;
  if (!tt) return null;
  const nl = tt.search(/\r?\n/);
  let head = nl >= 0 ? tt.slice(0, nl) : tt, rest = nl >= 0 ? tt.slice(nl).trim() : '';
  if (head.length > MAX) {
    const m = head.slice(0, MAX).match(/^(.{20,}?[.!?:])\s/) ; // prefer a sentence or label end
    let cut = m ? m[1].length : head.lastIndexOf(' ', 70);
    if (cut < 20) cut = 70;
    rest = (head.slice(cut).trim() + (rest ? '\n' + rest : '')).trim(); head = head.slice(0, cut).trim();
  }
  if (!rest) return null;
  return { title: head, rest };
}
const gtSkip = t => /^welcome\d/.test(t.id) || t.list === 'gs' || !!t.ce; // the built-in Getting started tips stay on this app
function gtApply(t, g, kids, flat, keep) {
  captureLinks(t, t.notes);
  t.title = g.title || t.title;
  let gn = g.notes || '';
  const ks = isKeepG(g) ? keepSplit(g.title) : null;
  if (ks) { t.title = ks.title; gn = ks.rest + (gn ? '\n\n' + gn : ''); }
  if (!(t.notes.length > 8000 && gn === t.notes.slice(0, 8000))) t.notes = gn;
  const d = g.due ? g.due.slice(0, 10) : '';
  if (d !== t.due) { t.due = d; if (!d) { t.time = ''; t.remind = null; } else if (t.remind == null) t.remind = db.prefs.remind ?? null; }
  const done = g.status === 'completed';
  if (done !== t.done) { t.done = done; t.doneAt = done ? (Date.parse(g.completed || '') || Date.now()) : 0; }
  if (keep) { touch(t); return; } // Google can't hold subtasks on a repeating task, so its steps live only here
  const steps = kids.filter(k => !k.deleted).sort((a, b) => (a.position || '').localeCompare(b.position || ''))
    .map(k => ({ t: k.title || '', done: k.status === 'completed', g: k.id }));
  (t.steps || []).forEach(s => { if (s.g && flat && flat.has(s.g) && !steps.some(x => x.g === s.g)) steps.push(s); }); // steps Google holds only as plain tasks (not nested yet) must not be dropped
  if (JSON.stringify(steps) !== JSON.stringify(t.steps)) t.steps = steps;
  touch(t);
}
const gLinkList = g => (g.links || []).filter(x => x && /^https?:\/\//i.test(x.link || '')).map(x => ({ type: x.type || 'generic', d: String(x.description || '').slice(0, 120), u: x.link }));
/* Links that come from Google are added to the task and stay: Google dropping one later never removes it. Only the X on the link does, and a removed link isn't added back. */
const gLinks = (t, g) => { const L = gLinkList(g), have = new Set((t.links || []).map(x => x.u)), gone = new Set(t.nolinks || []); const add = L.filter(x => !have.has(x.u) && !gone.has(x.u)); if (!add.length) return false; t.links = (t.links || []).concat(add); return true; };
const gHasLinks = g => gLinkList(g).length > 0;
/* a change made only to links must reach Drive but not be written back to the Google task */
function gtHold(t) { try { const m = JSON.parse(LSX.getItem(LS_GT) || '{}'); if (m[t.id]) { m[t.id].lu = t.updated; LSX.setItem(LS_GT, JSON.stringify(m)); } } catch {} }
async function syncGTasks() {
  const map = jget(LS_GT, {}); const ns = map.__ns || (map.__ns = {}); const noSteps = t => !!t.repeat || !!ns[t.id]; // Google refuses subtasks under a repeating task
  const now = Date.now(), recent = now - 30 * DAY, MAXW = 90;
  let changed = false, writes = 0, held = 0, warn = '';
  const bump = o => { o.updated = Date.now(); changed = true; };
  const w = async (...a) => { writes++; return gtReq(...a); };
  let soft = ''; const wt = async (...a) => { try { return await w(...a); } catch (e) { soft = soft || String(e.message || e); return null; } }; // a step that Google refuses must never stop the whole sync

  /* 1. lists */
  const gls = ((await gtReq('GET', '/users/@me/lists?maxResults=100')) || {}).items || [];
  const glIds = new Set(gls.map(x => x.id));
  db.lists.forEach(l => { // a linked Google list that no longer exists: unlink it (its tasks get re-created, never lost)
    if (l.gl && !glIds.has(l.gl)) {
      db.tasks.filter(t => t.list === l.id && t.gt).forEach(t => { delete map[t.id]; t.gt = ''; t.steps.forEach(s => delete s.g); bump(t); });
      delete l.gl; bump(l);
    }
  });
  for (const g of gls) {
    let l = db.lists.find(x => x.gl === g.id);
    if (!l) {
      const gn = gtNorm(g.title) === 'mytasks' ? 'tasks' : gtNorm(g.title);
      l = db.lists.find(x => !x.deleted && !x.gl && !x.cal && gtNorm(x.name) === gn);
      if (l) { l.gl = g.id; bump(l); }
      else { l = { id: uid(), name: g.title || 'Google Tasks', color: COLORS[lists().length % COLORS.length], updated: Date.now(), gl: g.id }; db.lists.push(l); changed = true; }
    }
  }
  for (const l of db.lists) if (!l.deleted && !l.gl && l.id !== 'gs' && !l.cal) {
    const r = await w('POST', '/users/@me/lists', { title: l.name.slice(0, 1000) });
    if (r && r.id) { l.gl = r.id; bump(l); }
  }

  /* 2. fetch every linked list */
  const active = db.lists.filter(l => !l.deleted && l.gl);
  const listOfG = new Map(), kidsOf = new Map(), gById = new Map(), fetched = new Set();
  for (const l of active) {
    const items = await gtAll(l.gl); fetched.add(l.gl);
    items.forEach(g => { gById.set(g.id, g); listOfG.set(g.id, l); if (g.parent) { if (!kidsOf.has(g.parent)) kidsOf.set(g.parent, []); kidsOf.get(g.parent).push(g); } });
  }
  const flatG = new Set([...gById.values()].filter(x => !x.parent && !x.deleted).map(x => x.id)); // plain Google tasks (a step living there un-nested is protected)
  const linked = new Map(db.tasks.filter(t => t.gt).map(t => [t.gt, t]));
  const live = new Set();
  const stampOf = g => Math.max(gtStamp(g), ...(kidsOf.get(g.id) || []).map(gtStamp));
  const liveKids = g => (kidsOf.get(g.id) || []).filter(k => !k.deleted);

  const have0 = g => new Set(liveKids(g).map(k => k.id));
  const pushSteps = async (t, g, lg) => {
    if (noSteps(t)) { // repeating task: Google can't nest steps under it, so they stay here; clear anything we left behind there
      for (const s of t.steps) { const fl = s.g && gById.get(s.g); if (fl && !fl.deleted && !fl.parent) await wt('DELETE', `/lists/${lg}/tasks/${fl.id}`); if (s.g && !(have0(g).has(s.g))) delete s.g; }
      return 0;
    }
    let st = 0; const kids = liveKids(g), have = new Map(kids.map(k => [k.id, k])), seen = new Set();
    const nest = async id => (await wt('POST', `/lists/${lg}/tasks/${id}/move?parent=${g.id}`)); // make an existing plain task a subtask
    const fresh = !kids.length && !t.steps.some(x => x.g);
    for (const s of (fresh ? [...t.steps].reverse() : t.steps)) { // Google puts a new subtask at the top, so a brand-new list is created last-to-first
      const k = s.g && have.get(s.g);
      if (k) {
        seen.add(k.id);
        if (k.title !== s.t || (k.status === 'completed') !== !!s.done) { const r = await wt('PATCH', `/lists/${lg}/tasks/${k.id}`, { title: s.t || '(step)', status: s.done ? 'completed' : 'needsAction', ...(s.done ? {} : { completed: null }) }); if (r) st = Math.max(st, gtStamp(r)); }
      } else {
        const fl = s.g && gById.get(s.g);
        if (fl && !fl.deleted && !fl.parent) { const m = await nest(fl.id); if (m && m.parent) { st = Math.max(st, gtStamp(m)); continue; } if (/recurren/i.test(soft)) { soft = ''; ns[t.id] = 1; await wt('DELETE', `/lists/${lg}/tasks/${fl.id}`); delete s.g; break; } continue; } // exists but as a plain task: put it under its task
        let r = await wt('POST', `/lists/${lg}/tasks?parent=${g.id}`, { title: s.t || '(step)', status: s.done ? 'completed' : 'needsAction' });
        if (r && r.id) {
          if (!r.parent) { const m = await nest(r.id); if (m && m.parent) r = m; else if (/recurren/i.test(soft)) { soft = ''; ns[t.id] = 1; await wt('DELETE', `/lists/${lg}/tasks/${r.id}`); break; } else { s.g = r.id; soft = soft || 'Google created a step as a normal task instead of a subtask'; continue; } }
          s.g = r.id; st = Math.max(st, gtStamp(r));
        }
      }
    }
    for (const k of kids) if (!seen.has(k.id)) await wt('DELETE', `/lists/${lg}/tasks/${k.id}`);
    return st;
  };

  /* 2b. repair: a step that reached Google as a plain task (and came back as a separate task) goes back under its task */
  const strayG = new Set(), plain = x => !x.notes && !x.due && !(x.steps && x.steps.length);
  const owners = db.tasks.filter(t => t.gt && !t.deleted && gById.has(t.gt) && t.steps.length);
  const ownerFor = (listId, title, gid) => owners.find(o => o.list === listId && o.steps.some(s => (gid && s.g === gid) || gtNorm(s.t) === gtNorm(title)));
  for (const g of [...gById.values()].filter(x => !x.parent && !x.deleted && !linked.has(x.id))) {
    const gl = listOfG.get(g.id), o = ownerFor(gl.id, g.title, g.id);
    if (!o || g.notes || g.due) continue;
    strayG.add(g.id);
    const mine = o.steps.some(s => s.g === g.id) && !noSteps(o);
    if (writes >= MAXW) continue;
    if (noSteps(o)) o.steps.forEach(s => { if (s.g === g.id) delete s.g; });
    if (mine) await wt('POST', `/lists/${gl.gl}/tasks/${g.id}/move?parent=${o.gt}`); else await wt('DELETE', `/lists/${gl.gl}/tasks/${g.id}`);
    changed = true;
  }
  for (const t of db.tasks) if (!t.deleted && t.source === 'google' && plain(t) && ownerFor(t.list, t.title, t.gt) && ownerFor(t.list, t.title, t.gt) !== t) { t.deleted = true; bump(t); } // already imported as separate tasks

  /* 3. Google -> local, and local -> Google for tasks that exist on both sides */
  for (const g of [...gById.values()].filter(x => !x.parent && !x.deleted && !strayG.has(x.id))) {
    const gl = listOfG.get(g.id);
    let t = linked.get(g.id), first = false;
    if (!t) {
      const isDone = g.status === 'completed';
      if (isDone && (Date.parse(g.completed || '') || 0) < recent) continue; // don't import old finished history
      t = db.tasks.find(x => !x.gt && !x.deleted && x.list === gl.id && gtNorm(x.title) === gtNorm(g.title) && x.done === isDone);
      if (t) { t.gt = g.id; first = true; }
      else {
        if (!(g.title || '').trim()) continue;
        t = newTask({ title: g.title, list: gl.id, source: 'google', gt: g.id }); db.tasks.push(t); gtApply(t, g, kidsOf.get(g.id) || [], flatG, noSteps(t));
        live.add(g.id); gLinks(t, g); map[t.id] = { gu: stampOf(g), lu: t.updated, gl: gl.gl }; changed = true; continue;
      }
    }
    live.add(g.id);
    if (!t.arch && !t.deleted && isKeepG(g)) { const ks = keepSplit(t.title); if (ks) { t.title = ks.title; t.notes = ks.rest + (t.notes ? '\n\n' + t.notes : ''); t.updated = Date.now(); changed = true; map[t.id] = Object.assign({ gu: stampOf(g), gl: gl.gl }, map[t.id], { lu: t.updated }); } } // existing long Keep titles are split here once; the Google task and the Keep note are left as they are
    if (!t.arch && !t.deleted && gLinks(t, g)) { t.updated = Date.now(); if (map[t.id]) map[t.id].lu = t.updated; changed = true; } // Keep / email links (read-only); no timestamp bump, so nothing is written back to Google
    if (t.arch) continue; // archived here: leave the Google task exactly as it is, no more syncing
    if (t.deleted) { // deleted here -> delete there
      if (writes < MAXW) { await w('DELETE', `/lists/${gl.gl}/tasks/${g.id}`); map[t.id] = { gu: 0, lu: t.updated, gl: gl.gl }; } else held++;
      continue;
    }
    const myList = db.lists.find(x => x.id === t.list);
    if (myList && myList.gl && myList.gl !== gl.gl) { // moved to another list here -> re-create it in that list
      if (writes < MAXW) { await w('DELETE', `/lists/${gl.gl}/tasks/${g.id}`); delete map[t.id]; t.gt = ''; t.steps.forEach(s => delete s.g); bump(t); } else held++;
      continue;
    }
    const e = map[t.id], gs = stampOf(g);
    let win = '';
    if (!e || first) win = gs > t.updated ? 'g' : 'l';
    else {
      const gch = gs !== e.gu, lch = t.updated > e.lu;
      win = gch && lch ? (gs > t.updated ? 'g' : 'l') : gch ? 'g' : lch ? 'l' : '';
    }
    if (win === 'l' && (isKeepG(g) || gHasLinks(g)) && (!e || first)) win = ''; // no sync record yet for a Keep-linked task: don't overwrite it on Google (an edit there can drop the Keep link)
    if (win === 'g') { gtApply(t, g, kidsOf.get(g.id) || [], flatG, noSteps(t)); map[t.id] = { gu: gs, lu: t.updated, gl: gl.gl }; changed = true; }
    else if (win === 'l') {
      if (writes >= MAXW) { held++; continue; }
      const r = await w('PATCH', `/lists/${gl.gl}/tasks/${g.id}`, gtBody(t));
      let st = r ? gtStamp(r) : gs; st = Math.max(st, await pushSteps(t, g, gl.gl));
      bump(t); map[t.id] = { gu: st, lu: t.updated, gl: gl.gl };
    } else map[t.id] = { gu: gs, lu: t.updated, gl: gl.gl };
  }

  /* 4. linked here but gone from Google -> deleted there; guard against mass deletes */
  const gone = [];
  for (const t of db.tasks) {
    if (!t.gt || t.deleted || live.has(t.gt)) continue;
    const e = map[t.id], lst = db.lists.find(x => x.id === t.list), gid = (e && e.gl) || (lst && lst.gl);
    if (!gid || !fetched.has(gid)) continue;
    if (!e || t.updated > e.lu) { delete map[t.id]; t.gt = ''; t.steps.forEach(s => delete s.g); bump(t); } // edited here since: keep it and re-create
    else gone.push(t);
  }
  const nLinked = db.tasks.filter(t => t.gt && !t.deleted).length;
  if (gone.length > Math.max(5, Math.round(nLinked * 0.4))) warn = `Google Tasks: ${gone.length} tasks vanished on the Google side, so I kept them here. If you really deleted them, delete them here too.`;
  else gone.forEach(t => { t.deleted = true; bump(t); delete map[t.id]; });

  /* 5. local tasks that don't exist on Google yet */
  for (const t of db.tasks) {
    if (t.gt || t.deleted || gtSkip(t) || (t.done && (t.doneAt || 0) < recent)) continue;
    const lst = db.lists.find(x => x.id === t.list); if (!lst || lst.deleted || !lst.gl) continue;
    if (writes >= MAXW) { held++; continue; }
    const r = await w('POST', `/lists/${lst.gl}/tasks`, gtBody(t, true)); if (!r || !r.id) continue;
    t.gt = r.id; let st = gtStamp(r); const fake = { id: r.id };
    if (t.steps.length) st = Math.max(st, await pushSteps(t, fake, lst.gl));
    bump(t); map[t.id] = { gu: st, lu: t.updated, gl: lst.gl };
  }
  // anything else we linked: forget map entries for tasks that no longer exist
  const ids = new Set(db.tasks.map(t => t.id)); Object.keys(map).forEach(k => { if (k !== '__ns' && !ids.has(k)) delete map[k]; });
  LSX.setItem(LS_GT, JSON.stringify(map));
  if (soft && !warn) warn = `Google Tasks: some steps couldn’t be placed as subtasks (${soft}). Everything else synced.`;
  if (held && !warn) warn = `Google Tasks: ${held} more changes will sync on the next round.`;
  return { changed, warn };
}

/* ================= Google Calendar -> app (read-only import of chosen calendars) ================= */
// Each chosen calendar becomes a list (list.cal = calendar id); each event becomes a meeting item (task.ce = "calendarId|eventId").
// Google is the source of truth for title/time/place/link. Prep steps and notes stay in the app. Nothing is ever written back to those calendars.
const CAL = 'https://www.googleapis.com/calendar/v3';
const MIRROR_ID = /^dd[0-9a-f]{12}$/; // reminder events this app creates itself — never imported back
async function calGet(path) {
  const r = await gfetch(CAL + path);
  if (r.status === 401 || r.status === 403) {
    let raw = ''; try { raw = await r.text(); } catch {}
    if (/SCOPE_INSUFFICIENT|insufficient/i.test(raw)) throw new Error('Google didn’t grant the calendar-list permission. Add the …/auth/calendar.calendarlist.readonly scope on the OAuth consent screen, then turn this off and on again and approve it.');
    throw new Error('Google Calendar refused access (' + r.status + '). Check the Calendar API is enabled and the scope is on the consent screen, then turn this off and on again.');
  }
  if (r.status === 404 || r.status === 410) return null;
  if (!r.ok) throw new Error('Google Calendar error ' + r.status);
  return r.json();
}
const stripHtml = h => (h || '').replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li)>/gi, '\n').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/\n{3,}/g, '\n\n').trim();
function evFields(ev) {
  const allDay = !ev.start.dateTime, st = allDay ? new Date(ev.start.date + 'T00:00:00') : new Date(ev.start.dateTime);
  let en = ev.end ? (allDay ? new Date(new Date(ev.end.date + 'T00:00:00').getTime() - 1) : new Date(ev.end.dateTime)) : null;
  if (en && en < st) en = st;
  const desc = stripHtml(ev.description), where = (ev.location || '').trim();
  const ep = ((ev.conferenceData || {}).entryPoints || []).find(x => x.entryPointType === 'video');
  const link = ev.hangoutLink || (ep && ep.uri) || ((where + ' ' + desc).match(/https?:\/\/[^\s<>")\]]*(teams\.microsoft\.com|teams\.live\.com|zoom\.us|webex\.com|meet\.google\.com)[^\s<>")\]]*/i) || [''])[0];
  const attendees = (ev.attendees || []).filter(a => !a.resource).map(a => a.displayName || a.email).slice(0, 25);
  const org = ev.organizer ? (ev.organizer.displayName || ev.organizer.email || '') : '';
  const me = (ev.attendees || []).find(a => a.self), rs = me ? me.responseStatus || '' : '', fr = ev.transparency === 'transparent'; // my reply, and 'show as free'
  return { title: ev.summary || '(no title)', due: ymd(st), time: allDay ? '' : `${p2(st.getHours())}:${p2(st.getMinutes())}`, desc,
    meeting: { start: st.toISOString(), end: en ? en.toISOString() : '', allDay, where, link, organizer: org, attendees, agenda: [], cal: ev.htmlLink || '', rs, fr } };
}
const evSig = (title, due, time, m) => JSON.stringify([title, due, time, m.start, m.end, m.allDay, m.where, m.link, (m.attendees || []).length, m.organizer, m.cal || '', m.rs || '', !!m.fr]);
/* Unticking a calendar removes its list and the items imported from it (archived items stay in the Archive). Google Calendar itself is never touched. */
function dropCalList(l) {
  const now = Date.now(); let n = 0;
  db.tasks.forEach(t => { if (t.list === l.id && !t.deleted && !t.arch) { t.deleted = true; t.ce = ''; t.updated = now; n++; if (openId === t.id) closeDrawer(); } });
  if (!l.deleted) { l.deleted = true; l.updated = now; }
  return n;
}
async function syncCalIn() {
  const now = Date.now(); let changed = false, warn = '';
  const cl = await calGet('/users/me/calendarList?minAccessRole=reader&maxResults=250'); if (!cl) throw new Error('Couldn’t read your calendar list');
  const cals = (cl.items || []).filter(c => !c.deleted).map(c => ({ id: c.id, name: c.summaryOverride || c.summary || c.id, color: c.backgroundColor || '', primary: !!c.primary, ro: !['owner', 'writer'].includes(c.accessRole) }));
  settings.calList = cals; saveSettings();
  let selNew = false; if (!Array.isArray(db.prefs.calSel)) { const pr = cals.find(c => c.primary); db.prefs.calSel = pr ? [pr.id] : []; db.prefs.updated = now; changed = true; selNew = true; }
  const byCe = new Map(db.tasks.filter(t => t.ce).map(t => [t.ce, t]));
  const tMin = new Date(now - 7 * DAY).toISOString(), tMax = new Date(now + 60 * DAY).toISOString(), gone = [];
  let inWin = 0;
  for (const cal of cals.filter(c => db.prefs.calSel.includes(c.id))) {
    let l = db.lists.find(x => x.cal === cal.id);
    if (!l) { l = { id: uid(), name: cal.primary ? 'Calendar' : cal.name, color: cal.color || COLORS[lists().length % COLORS.length], updated: now, cal: cal.id, noReport: !cal.primary }; db.lists.push(l); changed = true; }
    if (l.ro !== cal.ro) { l.ro = cal.ro; l.updated = now; changed = true; }
    const nm = cal.primary ? 'Calendar' : cal.name; if (l.name !== nm) { l.name = nm; l.updated = now; changed = true; } // the name follows Google
    if (l.deleted) { l.deleted = false; l.updated = now; changed = true; } // calendar lists can't be deleted; unticking the calendar is how you stop it
    let pt = '', pages = 0;
    do {
      const j = await calGet(`/calendars/${encodeURIComponent(cal.id)}/events?singleEvents=true&showDeleted=true&orderBy=startTime&maxResults=250&timeMin=${encodeURIComponent(tMin)}&timeMax=${encodeURIComponent(tMax)}${pt ? '&pageToken=' + encodeURIComponent(pt) : ''}`);
      if (!j) break; pt = j.nextPageToken || ''; pages++;
      for (const ev of j.items || []) {
        if (MIRROR_ID.test(ev.id || '')) continue;
        const key = cal.id + '|' + ev.id, t = byCe.get(key);
        const me = (ev.attendees || []).find(a => a.self), cancelled = ev.status === 'cancelled' || (me && me.responseStatus === 'declined');
        if (cancelled) { if (t && !t.deleted) gone.push(t); continue; }
        if (!ev.start) continue;
        inWin++;
        const f = evFields(ev);
        if (!t) {
          const nt = newTask({ title: f.title, list: l.id, due: f.due, time: f.time, remind: null, source: 'Calendar: ' + l.name, ce: key, notes: f.desc.slice(0, 800), meeting: f.meeting });
          db.tasks.push(nt); byCe.set(key, nt); changed = true;
        } else if (!t.deleted) {
          if (t.list !== l.id) { t.list = l.id; touch(t); changed = true; } // imported items always stay on their calendar's list
          if (evSig(t.title, t.due, t.time, t.meeting || {}) !== evSig(f.title, f.due, f.time, f.meeting)) {
            t.title = f.title; t.due = f.due; t.time = f.time; t.meeting = { ...(t.meeting || {}), ...f.meeting, agenda: (t.meeting && t.meeting.agenda) || [] };
            if (t.ad && new Date(f.meeting.end || f.meeting.start) > now) { t.done = false; t.doneAt = 0; t.ad = false; } // rescheduled into the future
            touch(t); changed = true;
          }
        }
      }
    } while (pt && pages < 4);
    if (pt) warn = 'Some calendars have more events than I load at once; showing the earliest ones.';
  }
  if (!selNew && cals.length) { let rm = 0, rl = 0; db.lists.forEach(l => { if (l.cal && !l.deleted && !db.prefs.calSel.includes(l.cal)) { rm += dropCalList(l); rl++; } }); if (rl) { changed = true; toast(`Removed ${rl} calendar list${rl === 1 ? '' : 's'} you stopped importing (${rm} item${rm === 1 ? '' : 's'}; archived items stay)`); } }
  const nLinked = db.tasks.filter(t => t.ce && !t.deleted).length;
  if (gone.length > Math.max(5, Math.round(nLinked * 0.4))) warn = `${gone.length} calendar events look cancelled at once, so I kept them here. If that's right, delete them here too.`;
  else gone.forEach(t => { t.deleted = true; touch(t); changed = true; });
  // meetings that already ended are checked off automatically
  db.tasks.forEach(t => { if (t.ce && !t.done && !t.deleted && t.meeting) { const e = +new Date(t.meeting.end || t.meeting.start); if (e < now) { t.done = true; t.doneAt = e; t.ad = true; touch(t); changed = true; } } });
  return { changed, warn };
}

/* ================= notifications (while the app is open / backgrounded) ================= */
async function notify(title, body, id) {
  try {
    if ('Notification' in window && Notification.permission === 'granted') {
      const reg = navigator.serviceWorker && (await navigator.serviceWorker.getRegistration());
      if (reg) return reg.showNotification(title, { body, tag: id || title, data: { id }, icon: 'icon-192.png', badge: 'icon-192.png' });
      return new Notification(title, { body });
    }
  } catch (e) { console.warn(e); }
  toast('🔔 ' + title + (body ? ' — ' + body : ''));
}
function checkReminders() {
  const fired = jget(LS_FIRED, {}), now = Date.now(); let ch = false;
  live().forEach(t => {
    if (t.done || !t.due || t.remind == null) return;
    const at = dueDT(t).getTime() - t.remind * 60000, key = t.id + ':' + at;
    if (at <= now && now - at < DAY && !fired[key]) {
      fired[key] = now; ch = true;
      const due = dueDT(t);
      notify(t.meeting ? 'Meeting soon: ' + t.title : t.title, `${t.remind ? 'Due ' : 'Due now · '}${fmtDay(t.due)}${t.time ? ' ' + fmtTime(t.time) : ''}`, t.id);
    }
  });
  if (ch) { Object.keys(fired).forEach(k => { if (now - fired[k] > 3 * DAY) delete fired[k]; }); LSX.setItem(LS_FIRED, JSON.stringify(fired)); }
}

/* ================= events ================= */
document.addEventListener('click', e => { // "Now" button in the add dialogs: fills the date and time boxes next to it
  const nb = e.target.closest('[data-now]'); if (!nb) return;
  const two = nb.closest('.row')?.previousElementSibling; if (!two) return;
  const d = two.querySelector('input[type=date]'), tm = two.querySelector('input[type=time]'), n = new Date(); if (!d || !tm) return;
  d.value = ymd(n); tm.value = `${p2(n.getHours())}:${p2(n.getMinutes())}`;
  [d, tm].forEach(i => { i.dispatchEvent(new Event('input', { bubbles: true })); i.dispatchEvent(new Event('change', { bubbles: true })); });
});
document.addEventListener('click', e => {
  const t = e.target;
  const done = t.closest('[data-done]'); if (done) { e.stopPropagation(); toggleDone(done.dataset.done); return; }
  const star = t.closest('[data-star]'); if (star) { e.stopPropagation(); const x = byId(star.dataset.star); x.star = !x.star; touch(x); commit(); return; }
  const wkb = t.closest('[data-wk]'); if (wkb) { e.stopPropagation(); wkAct('wkquick', wkb.dataset.wk); return; }
  const stepdel = t.closest('[data-stepdel]'); if (stepdel) { const x = byId(openId); if (x.ce) return; x.steps.splice(+stepdel.dataset.stepdel, 1); touch(x); commit(); return; }
  if (t.closest('#sqClear')) { q = ''; const el = $('#sq'); if (el) { el.value = ''; el.focus(); } $('#sres').innerHTML = resultsHTML(); return; }
  const ctl = t.closest('[data-act=ptog],[data-act=pjdtog],[data-act=projsec]');
  if (ctl) { e.preventDefault(); e.stopPropagation(); const ca = ctl.dataset.act, k = ctl.dataset.id;
    if (ca === 'ptog') { evShow.has(k) ? evShow.delete(k) : evShow.add(k); renderNav(); renderView(); }
    else if (ca === 'pjdtog') { dashPj.has(k) ? dashPj.delete(k) : dashPj.add(k); renderView(); }
    else { projSec = !projSecOpen(); renderNav(); }
    return; }
  const go = t.closest('[data-go]'); if (go) { e.preventDefault(); $('#qa').value = ''; if (go.dataset.go === 'search') return goSearch(); closeDrawer(); if (go.dataset.go === 'settings') { if (t.closest('.sync')) setSection('sync', true); else setOpen = false; } navTo(go.dataset.go); return; }
  if (t.closest('a.lk')) { e.stopPropagation(); return; } // links to Keep / email open in a new tab without opening the task
  if (syncOpen && !t.closest('.schipw')) { syncOpen = false; if (route()[0] === 'dash') renderView(); }
  const stg = t.closest('[data-act=synctog]'); if (stg) { e.preventDefault(); e.stopPropagation(); syncOpen = !syncOpen; renderView(); return; }
  const op = t.closest('[data-open]'); if (op) { e.preventDefault(); openTask(op.dataset.open); return; }
  const rl = t.closest('[data-rmlink]'); if (rl) { e.preventDefault(); e.stopPropagation(); const tk = byId(openId); if (tk) rmStoredLink(tk, rl.dataset.rmlink); return; }
  const ar = t.closest('[data-act=archiveDone],[data-act=arcsync],[data-act=arcmore],[data-act=arctab],[data-act=arccopy],[data-act=mtgtog],[data-act=evtog],[data-act=tkprev],[data-act=tknext]');
  if (ar) { const a = ar.dataset.act;
    if (a === 'arcmore') { arcMax += 100; renderView(); }
    else if (a === 'arctab') { arcTab = ar.dataset.id; renderView(); }
    else if (a === 'evtog') { const k = ar.dataset.id; evShow.has(k) ? evShow.delete(k) : evShow.add(k); renderView(); }
    else if (a === 'mtgtog') { const k = ar.dataset.id; mtgOpen.has(k) ? mtgOpen.delete(k) : mtgOpen.add(k); renderView(); }
    else if (a === 'tkprev' || a === 'tknext') { tkIdx += a === 'tknext' ? 1 : -1; tkPause = Date.now() + 15000; tkRefresh(); }
    else if (a === 'arccopy') { const r = repCache.find(x => x.id === ar.dataset.id); if (r) navigator.clipboard.writeText(r.text).then(() => toast('Report copied'), () => toast('Copy was blocked — select the text and copy it')); }
    else if (a === 'arcsync') { if (!settings.gConnected) toast('Connect Google in Settings → Cloud sync first'); else syncNow(true); }
    else { const items = live().filter(x => x.done); if (!items.length) return toast('Nothing completed to archive'); if (!confirm(`Archive ${items.length} completed task${items.length === 1 ? '' : 's'}?\n\nThey move to the Archive as read-only, keep all their details, and stop syncing with Google Tasks and Calendar. A copy is backed up to Google Drive.`)) return;
      closeDrawer(); archiveTasks(items).then(n => { if (n) toast(`Archived ${n} task${n === 1 ? '' : 's'}`); }).catch(e => toast(e.message)); }
    return; }
  const av = t.closest('[data-act^="av"]'); if (av) { const a = av.dataset.act; if (a === 'avprev') { if (avOff > avMinOff()) avOff--; } else if (a === 'avnext') avOff++; else if (a === 'avthis') avOff = avMinOff(); else if (a === 'avcopy') { avCopy(av.dataset.id); return; } renderView(); return; }
  const ss = t.closest('[data-act="setsec"]'); if (ss) { setSection(ss.dataset.id, ss.dataset.drill); renderView(); window.scrollTo(0, 0); return; }
  if (t.closest('[data-act="setback"]')) { setOpen = false; renderView(); return; }
  const ns = t.closest('[data-ns]'); if (ns) { e.stopPropagation(); setDue(ns.dataset.ns, addDaysStr(todayStr(), +ns.dataset.when)); return; }
  const act = t.closest('[data-act]'); if (act) { actEl = act; doAct(act.dataset.act, act.dataset.id); }
});
function doAct(a, id) {
  if (a.startsWith('wk')) return wkAct(a, id);
  if (a.startsWith('rep')) return reportAct(a, id);
  if (a === 'closedrawer') closeDrawer();
  else if (a === 'deltask') deleteTask(id);
  else if (a === 'myday') { const x = byId(id); x.myDay = !x.myDay; touch(x); commit(); }
  else if (a === 'duenow') { const x = byId(openId); if (!x || x.ce) return; const n = new Date(); x.due = ymd(n); x.time = `${p2(n.getHours())}:${p2(n.getMinutes())}`; x.remind = null; touch(x); commit(); toast('Set to now'); } // no reminder: it is already "now"
  else if (a === 'addprep') { const x = byId(id); if (x.ce) return; x.steps = db.prefs.steps.map(s => ({ t: s, done: false })); touch(x); commit(); }
  else if (a === 'newproj') projDialog(null);
  else if (a === 'projarch') { arcTab = 'projects'; navTo('archive'); }
  else if (a === 'doneproj') { const p = projById(id); if (p && confirm(`Mark “${p.name}” complete and move it to the Archive?\n\nIt becomes read-only and is backed up once, then it no longer syncs as a live project.`)) archiveProject(p); }
  else if (a === 'copyproj') { const p = projById(id); if (p) copyDialog(p); }
  else if (a === 'msedit') { const p = projById(id); if (p) { msEdit = p.id; msDraft = JSON.parse(JSON.stringify(p.ms || [])); renderView(); } }
  else if (a === 'mscancel') { msEdit = ''; msDraft = []; renderView(); }
  else if (a === 'mssave') { const p = projById(msEdit); if (p) { p.ms = msDraft.filter(m => m.name.trim()).map(m => ({ ...m, name: m.name.trim(), pct: m.done ? 100 : msPct(m) })); p.updated = Date.now(); msEdit = ''; msDraft = []; commit(); toast('Milestones saved'); } }
  else if (a === 'msadd') { msDraft.push({ id: uid(), name: '', due: '', done: false, pct: 0 }); renderView(); const r = document.querySelectorAll('.msname'); if (r.length) r[r.length - 1].focus(); }
  else if (a === 'msdel') { const m = msDraft[+id]; if (m && (!m.name.trim() || confirm('Delete this milestone?'))) { msDraft.splice(+id, 1); renderView(); } }
  else if (a === 'msup' || a === 'msdn') { const i = +id, j = a === 'msup' ? i - 1 : i + 1; if (msDraft[i] && msDraft[j]) { [msDraft[i], msDraft[j]] = [msDraft[j], msDraft[i]]; renderView(); } }
  else if (a === 'addnote') { const p = projById(id), v = ($('#p-note') || {}).value || ''; if (p && v.trim()) { (p.comments = p.comments || []).push({ id: uid(), at: Date.now(), text: v.trim() }); p.updated = Date.now(); noteDraft = ''; commit(); } }
  else if (a === 'delnote') { const [pid, nid] = id.split('|'), p = projById(pid); if (p && confirm('Delete this note?')) { p.comments = (p.comments || []).filter(n => n.id !== nid); p.updated = Date.now(); commit(); } }
  else if (a === 'sugx') sugDismiss(id, +(actEl && actEl.dataset.ms) || 7 * DAY);
  else if (a === 'sugrisk') { const p = projById(id); if (p) { p.health = 'risk'; p.updated = Date.now(); commit(); toast('Marked At risk'); } }
  else if (a === 'sugmove') { const to = actEl.dataset.to; id.split(',').forEach(i => { const x = byId(i); if (x && !x.ce) { x.due = to; touch(x); } }); commit(); toast('Moved to ' + fmtDay(to)); }
  else if (a === 'pgassign') { const x = byId(id), g = projGuess(x); if (x && g) { x.project = g.p.id; x.ms = ''; touch(x); commit(); toast('Added to ' + g.p.name); } }
  else if (a === 'pgno') sugDismiss('proj:' + id, 3650 * DAY);
  else if (a === 'ctxcopy') { const x = byId(id), c = meetCtxData(x); if (c) { const L = [x.title + ' — ' + c.p.name, ...ctxLines(x)]; if (c.prev) L.push('Last meeting: ' + shortDay(c.prev.due) + ', ' + c.prev.title); if (c.note) L.push('Last note: ' + c.note.text); try { navigator.clipboard.writeText(L.join('\n')).then(() => toast('Agenda copied')); } catch (e) { toast('Could not copy'); } } }
  else if (a === 'ctxsteps') { const x = byId(id); if (x && !x.ce) { const have = new Set(x.steps.map(z => z.t)), add = ctxLines(x).filter(z => !have.has(z)); add.forEach(z => x.steps.push({ t: z, done: false })); if (add.length) { touch(x); commit(); toast('Added ' + add.length + ' prep step' + (add.length === 1 ? '' : 's')); } else toast('Already in the prep steps'); } }
  else if (a === 'mtgrm') { const x = byId(id); if (x) { x.project = ''; x.ms = ''; touch(x); commit(); } }
  else if (a === 'editproj') projDialog(projById(id));
  else if (a === 'pftab') { projFilter = id; renderView(); }
  else if (a === 'projtog') { projOpen.has(id) ? projOpen.delete(id) : projOpen.add(id); renderNav(); }
  else if (a === 'othertog') { otherOpen = !otherOpen; renderNav(); }
  else if (a === 'pjunlist') { const l = db.lists.find(x => x.id === id); if (l) { l.project = ''; l.updated = Date.now(); commit(); } }
  else if (a === 'pjnewlist') askName('New list in this project', '', v => { const l = { id: uid(), name: v, color: COLORS[lists().length % COLORS.length], project: id, updated: Date.now() }; db.lists.push(l); commit(); });
  else if (a === 'newlist') askName('New list', '', v => { const l = { id: uid(), name: v, color: COLORS[lists().length % COLORS.length], updated: Date.now() }; db.lists.push(l); commit(); navTo('list/' + l.id); });
  else if (a === 'renlist') { if (listById(id).cal) return toast('Calendar lists can’t be renamed here'); askName('Rename list', listById(id).name, v => { const l = listById(id); l.name = v; l.updated = Date.now(); commit(); }); }
  else if (a === 'dellist') {
    if (lists().length < 2) return toast('Keep at least one list');
    const l = listById(id), n = live().filter(t => t.list === l.id).length;
    if (l.cal) return toast('Calendar lists can’t be deleted here — untick the calendar in Settings instead');
    if (!confirm(`Delete “${l.name}”${n ? ` and its ${n} task(s)` : ''}?`)) return;
    live().filter(t => t.list === l.id).forEach(t => { t.deleted = true; touch(t); }); l.deleted = true; l.updated = Date.now(); commit(); navTo('dash');
  } else if (a === 'clearDone') { if (!confirm('Delete all completed tasks?')) return; live().filter(t => t.done).forEach(t => { t.deleted = true; touch(t); }); commit(); }
  else if (a === 'gconnect') { settings.clientId = ($('#s-client')?.value || settings.clientId).trim(); saveSettings(); syncNow(true); }
  else if (a === 'mtab') { meetTab = id; renderView(); }
  else if (a === 'mprev') { meetOff--; renderView(); } else if (a === 'mnext') { meetOff++; renderView(); } else if (a === 'mthis') { meetOff = 0; renderView(); }
  else if (a === 'kreset') { db.prefs.workColor = DEF_PREFS.workColor; db.prefs.persColor = DEF_PREFS.persColor; db.prefs.updated = Date.now(); persist(); scheduleSync(); applyTheme(); renderView(); toast('Colours reset'); }
  else if (a === 'setstyle') { if (!STYLES[id]) return; settings.style = id; saveSettings(); applyTheme(); renderView(); renderNav(); toast('Style: ' + STYLES[id][0]); }
  else if (a === 'setmode') { settings.theme = THEMES[id] ? id : 'auto'; saveSettings(); applyTheme(); renderView(); }
  else if (a === 'syncnow') syncNow(true);
  else if (a === 'cintoggle') {
    if (!settings.calIn && (!settings.clientId || !settings.gConnected)) return toast('Connect Google sync first (card above)');
    settings.calIn = !settings.calIn; settings.cinErr = ''; saveSettings(); tok = ''; gClient = null; render();
    if (settings.calIn) syncNow(true); else toast('Calendar import is off. Items already imported stay.');
  }
  else if (a === 'gtoggle') {
    if (!settings.gtasks && (!settings.clientId || !settings.gConnected)) return toast('Connect Google sync first (card above)');
    settings.gtasks = !settings.gtasks; settings.gtErr = ''; saveSettings(); tok = ''; gClient = null; render();
    if (settings.gtasks) syncNow(true); else toast('Google Tasks sync is off. Nothing was deleted anywhere.');
  }
  else if (a === 'gdisconnect') { const old = tok; tokClear(); settings.gConnected = false; saveSettings(); try { google.accounts.oauth2.revoke(old); } catch {} render(); toast('Disconnected. Your local data is kept.'); }
  else if (a === 'notify') { if (!('Notification' in window)) return toast('Notifications aren’t supported here — on iPhone, add the app to the Home Screen first'); Notification.requestPermission().then(() => render()); }
  else if (a === 'testnotify') notify('DennisDo test', 'If you can see this, alerts work on this device.');
  else if (a === 'storcalc') { storCalc(true); toast('Recalculating…'); }
  else if (a === 'export') Promise.all([ARC.all(), ARC.all('reports')]).then(([arc, rps]) => { const b = new Blob([JSON.stringify({ ...db, archive: arc.map(({ bk, ...o }) => o), archiveReports: rps.map(({ bk, ...o }) => o) }, null, 2)], { type: 'application/json' }), u = URL.createObjectURL(b), l = document.createElement('a'); l.href = u; l.download = `dennisdo-backup-${todayStr()}.json`; l.click(); setTimeout(() => URL.revokeObjectURL(u), 2000); });
}
document.addEventListener('input', e => { const ds = e.target.dataset; if (ds && ds.msi != null && msDraft[+ds.msi]) { const m = msDraft[+ds.msi], f = ds.msf; if (f === 'done') { m.done = e.target.checked; renderView(); return; } m[f] = f === 'pct' ? Math.max(0, Math.min(100, Math.round(+e.target.value || 0))) : e.target.value; return; } if (e.target.id === 'p-note') { noteDraft = e.target.value; return; } if (e.target.id === 'sq') { q = e.target.value; $('#sres').innerHTML = resultsHTML(); } if (e.target.id === 'f-notes') autosize(e.target); if (e.target.id === 'f-title') autosize(e.target, 0); if (e.target.id === 'p-name') { const v = $('#p-preview'); if (v) v.textContent = e.target.value.trim() || 'Dennis'; } });
window.addEventListener('resize', () => { autosize($('#f-notes')); autosize($('#f-title'), 0); });
document.addEventListener('change', e => { if (e.target.dataset && e.target.dataset.av) { avChange(e.target); return; } if (e.target.dataset && e.target.dataset.nspick) { if (e.target.value) setDue(e.target.dataset.nspick, e.target.value); return; } if (e.target.id === 'repfmt') { settings.reportFmt = e.target.value; saveSettings(); return; } if (e.target.id === 'rp-notes' || e.target.id === 'rp-times') { settings[e.target.id === 'rp-notes' ? 'repNotes' : 'repTimes'] = e.target.checked; saveSettings(); return; } if (e.target.id === 'k-auto') { db.prefs.autoEffort = e.target.checked; db.prefs.updated = Date.now(); persist(); scheduleSync(); document.querySelectorAll('#k-auto').forEach(n => { n.checked = e.target.checked; }); return; } handleChange(e); });
function handleChange(e) { if ($('#drawer').contains(e.target)) drawerChange(e); else if ($('#view').contains(e.target)) settingsChange(e); }
document.addEventListener('keydown', e => {
  if (e.target.id === 'wk-note' && e.key === 'Enter') { e.preventDefault(); wkLog(); return; }
  if (e.target.id === 'f-newstep' && e.key === 'Enter' && e.target.value.trim()) { const t = byId(openId); if (t.ce) return; t.steps.push({ t: e.target.value.trim(), done: false }); touch(t); commit(); setTimeout(() => $('#f-newstep')?.focus(), 0); }
  else if (e.target.id === 'p-add' && e.key === 'Enter' && e.target.value.trim()) { const p = projById(e.target.dataset.id); if (p) { const pl = projLists(p.id)[0]; const t = newTask({ title: e.target.value.trim(), list: pl ? pl.id : assignable()[0].id, project: pl ? '' : p.id, source: 'project' }); db.tasks.push(t); e.target.value = ''; commit(); } }
  else if (e.target.id === 'f-title' && e.key === 'Enter') { e.preventDefault(); e.target.blur(); }
  else if (e.target.id === 'sq' && e.key === 'Escape') { q = ''; e.target.value = ''; $('#sres').innerHTML = resultsHTML(); }
  else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'k') { e.preventDefault(); goSearch(); }
  else if (e.key === 'Escape' && openId && !document.querySelector('dialog[open]')) closeDrawer();
  else if (e.key === '/' && !/INPUT|TEXTAREA|SELECT/.test(e.target.tagName)) { e.preventDefault(); $('#qa').focus(); }
});
const qa = $('#qa');
qa.addEventListener('focus', () => $('#qawrap').classList.add('typing'));
qa.addEventListener('blur', () => setTimeout(() => { if (document.activeElement !== qa) $('#qawrap').classList.remove('typing'); }, 120));
qa.addEventListener('keydown', e => {
  if (e.key === 'Enter' && qa.value.trim()) {
    const v = qa.value.trim();
    if (v.startsWith('?')) { q = v.slice(1).trim(); qa.value = ''; return goSearch(); }
    const r = route(), defList = r[0] === 'list' ? r[1] : undefined, p = P.parseLine(v);
    if (r[0] === 'today' && !p.due) p.due = todayStr();
    const made = addTasks([p], { list: defList }); qa.value = ''; if (made[0]) toast('Added: ' + made[0].title, { label: 'Edit', fn: () => openTask(made[0].id) });
  } else if (e.key === 'Escape') { qa.value = ''; }
});
qa.addEventListener('paste', e => {
  const txt = (e.clipboardData || window.clipboardData).getData('text');
  if (/\n/.test(txt.trim())) { e.preventDefault(); if (/^(from|subject|when|sent)\s*:/im.test(txt) || /BEGIN:VEVENT/.test(txt)) openMessage(txt); else openBulk(txt); }
});
$('#searchBtn').onclick = () => goSearch();
$('#bulkBtn').onclick = () => openBulk();
$('#msgBtn').onclick = () => openMessage();
$('#smartBtn').onclick = () => { const r = route(); openSmart('', r[0] === 'list' ? r[1] : undefined); };
$('#sync').onclick = () => { if (!settings.clientId || !settings.gConnected) { setSection('sync', true); navTo('settings'); } else syncNow(true); };
window.addEventListener('hashchange', () => { const h = location.hash || ''; if (!h.startsWith('#/')) return; const m = h.match(/^#\/task\/(\w+)/); if (m) { if (byId(m[1])) openTask(m[1]); rs(location.pathname + '#/dash'); curHash = '#/dash'; } else curHash = h; render(); });
document.addEventListener('visibilitychange', () => { if (!document.hidden) { checkReminders(); if (settings.gConnected) syncNow(false); } });
window.addEventListener('online', () => settings.gConnected && syncNow(false));
['dragover', 'drop'].forEach(ev => document.addEventListener(ev, async e => {
  e.preventDefault(); if (ev !== 'drop') return;
  const f = [...(e.dataTransfer.files || [])].find(f => /\.ics$/i.test(f.name)); if (f) openMessage(await f.text());
}));

/* ===== visual style (synced) + light / dark / auto (per device) ===== */
const THEMES = { auto: ['◐', 'Auto (follows your device)'], light: ['☀', 'Light'], dark: ['☾', 'Dark'] };
// name, blurb, [page, sidebar, card, ink, accent] for light and dark (used for the previews and the browser bar colour)
const STYLES = {
  classic: ['Classic', 'Today’s look', ['#f5f6f8', '#ffffff', '#ffffff', '#16181d', '#2563eb'], ['#0f1115', '#171a21', '#171a21', '#e8eaf0', '#6b9bff']],
  paper: ['Calm Paper', 'Warm, soft, serif titles', ['#f6f1e7', '#efe8da', '#fffdf8', '#2b2a26', '#3f6b57'], ['#1b1915', '#211e19', '#24211c', '#ece6d8', '#8fc4a8']],
  graphite: ['Graphite Focus', 'Dense, quick, amber', ['#f4f4f5', '#f4f4f5', '#ffffff', '#18181b', '#b45309'], ['#0b0c0e', '#0b0c0e', '#101114', '#f1f1f3', '#f5a524']],
  bold: ['Bold Color', 'Big banners, rounded cards', ['#f5f4fb', '#231a4a', '#ffffff', '#1b1740', '#6a3df0'], ['#14102b', '#0e0a22', '#1f1a40', '#f0edff', '#a58bff']],
  editorial: ['Editorial Ink', 'Black and white, ruled', ['#ffffff', '#ffffff', '#ffffff', '#111111', '#c8321e'], ['#121212', '#121212', '#121212', '#f2f2ee', '#ff6b55']],
  broadsheet: ['The Daily', 'Broadsheet on grey recycled paper', ['#e4e4e0', '#dadad5', '#ececE8', '#151515', '#b3261e'], ['#1c1c1b', '#161615', '#232322', '#ecebe6', '#ff7a6b']],
  tabloid: ['The Times', 'Loud headlines, numbered stories', ['#fbfaf6', '#151515', '#ffffff', '#151515', '#b3261e'], ['#121212', '#000000', '#1b1b1b', '#f5f4ef', '#ff6b5e']]
};
const STYLE_FONTS = { paper: 'family=Fraunces:wght@600;700&family=Inter:wght@400;500;600;700', graphite: 'family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500', bold: 'family=Space+Grotesk:wght@500;700&family=Inter:wght@400;500;600;700', editorial: 'family=Source+Serif+4:wght@600;700&family=Inter:wght@400;500;600;700', broadsheet: 'family=Playfair+Display:wght@700;900&family=Source+Serif+4:wght@400;600&family=Inter:wght@400;500;600;700', tabloid: 'family=Oswald:wght@600;700&family=Inter:wght@400;500;600;700' };
/* the visual style is kept per device (settings), not in the synced prefs; the first run on a device adopts whatever was synced before */
if (settings.style === undefined) { settings.style = db.prefs.style || 'classic'; saveSettings(); }
const curStyle = () => (STYLES[settings.style] ? settings.style : 'classic');
const isDark = () => { const th = THEMES[settings.theme] ? settings.theme : 'auto'; return th === 'dark' || (th === 'auto' && !!window.matchMedia && matchMedia('(prefers-color-scheme: dark)').matches); };
function applyTheme() {
  const th = THEMES[settings.theme] ? settings.theme : 'auto', r = document.documentElement, st = curStyle(), dark = isDark();
  if (th === 'auto') r.removeAttribute('data-theme'); else r.setAttribute('data-theme', th);
  r.setAttribute('data-mode', dark ? 'dark' : 'light');
  r.style.setProperty('--kw', kindColor('w')); r.style.setProperty('--kp', kindColor('p'));
  if (st === 'classic') r.removeAttribute('data-style'); else r.setAttribute('data-style', st);
  if (STYLE_FONTS[st]) { // fonts come from Google Fonts only when a style that uses them is chosen; offline it falls back to system fonts
    let l = document.getElementById('stylefonts'); if (!l) { l = document.createElement('link'); l.id = 'stylefonts'; l.rel = 'stylesheet'; document.head.appendChild(l); }
    const h = 'https://fonts.googleapis.com/css2?' + STYLE_FONTS[st] + '&display=swap'; if (l.getAttribute('href') !== h) l.setAttribute('href', h);
  }
  const c = STYLES[st][dark ? 3 : 2], mt = document.querySelector('meta[name=theme-color]'); if (mt) mt.content = st === 'classic' ? (dark ? '#0f1115' : '#2563eb') : c[1];
  const b = $('#theme'); if (b) { b.innerHTML = IC({ auto: 'contrast', light: 'sun', dark: 'moon' }[th], 'big'); b.title = 'Light / dark: ' + THEMES[th][1] + ' — tap to change'; }
}
$('#theme').onclick = () => { const o = ['auto', 'light', 'dark']; settings.theme = o[(o.indexOf(settings.theme) + 1) % 3]; saveSettings(); applyTheme(); toast('Theme: ' + THEMES[settings.theme][1]); };
if (window.matchMedia) matchMedia('(prefers-color-scheme: dark)').addEventListener?.('change', applyTheme);
applyTheme();

/* ===== touch: no pinch / double-tap zoom, lock page behind drawer ===== */
['gesturestart', 'gesturechange', 'gestureend'].forEach(ev => document.addEventListener(ev, e => e.preventDefault()));
document.addEventListener('touchmove', e => { if (e.touches && e.touches.length > 1) e.preventDefault(); }, { passive: false });
let lastTouchEnd = 0;
document.addEventListener('touchend', e => { const n = Date.now(); if (n - lastTouchEnd < 300 && !/INPUT|TEXTAREA|SELECT/.test(e.target.tagName)) e.preventDefault(); lastTouchEnd = n; }, { passive: false });

/* ================= boot ================= */
(function boot() {
  const url = new URL(location.href), st = url.searchParams;
  if (st.has('text') || st.has('title') || st.has('url')) { // Web Share Target
    const txt = [st.get('title'), st.get('text'), st.get('url')].filter(Boolean).join('\n');
    rs(location.pathname + '#/dash'); setTimeout(() => (/\n/.test(txt) ? openMessage(txt) : openMessage(txt)), 300);
  } else if (st.get('add')) { rs(location.pathname + '#/dash'); setTimeout(() => qa.focus(), 200); }
  const m = location.hash.match(/^#\/task\/(\w+)/); if (m && byId(m[1])) { openTask(m[1]); rs('#/dash'); }
  render(); checkReminders(); setInterval(checkReminders, 30000); setInterval(tickCountdowns, 20000); setInterval(() => { if (!document.hidden && Date.now() > tkPause && !document.querySelector('#tkr:hover, #tkr:focus-within')) { tkIdx++; tkRefresh(); } }, 5000);
  loadArc().then(() => autoArchive()); setInterval(() => autoArchive(), 3600000);
  setInterval(() => { if (!document.hidden && settings.gConnected) syncNow(false); }, 120000);
  if (settings.gConnected) syncNow(false);
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) navigator.serviceWorker.register('sw.js').catch(() => {});
  if (!db.tasks.length && !LSX.getItem('dennisdo.welcomed')) {
    LSX.setItem('dennisdo.welcomed', '1');
    db.lists.push({ id: 'gs', name: 'Getting started', color: COLORS[1], updated: 1 }); // fixed ids + epoch timestamps: identical on every device, any real edit/delete wins
    ['Try quick add: type in the box above and press Enter', 'Use the ＋≡ button to paste a whole list of tasks', 'Use the ✉ button to turn an email or meeting invite into tasks', 'Set up Google sync in Settings to use this on all your devices']
      .forEach((title, i) => db.tasks.push(newTask({ id: 'welcome' + i, title, list: 'gs', created: 1 + i, updated: 1 })));
    persist(); render();
  }
/* ================= US time zones strip (always on, bottom of every screen) ================= */
const US_ZONES = [['PT', 'America/Los_Angeles'], ['MT', 'America/Denver'], ['CT', 'America/Chicago'], ['ET', 'America/New_York']]; // west to east, like a map
function zonesRender() {
  const el = $('#zones'); if (!el) return;
  const on = db.prefs.zones !== false;
  document.documentElement.classList.toggle('zones-on', on); el.hidden = !on;
  if (!on) return;
  const now = new Date(), off = z => { const p = new Intl.DateTimeFormat('en-US', { timeZone: z, timeZoneName: 'longOffset' }).formatToParts(now).find(x => x.type === 'timeZoneName'); return p ? p.value : ''; };
  const here = new Intl.DateTimeFormat('en-US', { timeZoneName: 'longOffset' }).formatToParts(now).find(x => x.type === 'timeZoneName');
  const day = z => new Intl.DateTimeFormat('en-CA', { timeZone: z }).format(now), d0 = new Intl.DateTimeFormat('en-CA').format(now);
  el.innerHTML = US_ZONES.map(([n, z]) => {
    const t = new Intl.DateTimeFormat('en-US', { timeZone: z, hour: 'numeric', minute: '2-digit' }).format(now), dd = day(z);
    const me = here && off(z) === here.value, nx = dd > d0 ? '+1' : dd < d0 ? '−1' : '';
    return `<span class="zn ${me ? 'me' : ''}" title="${esc(z.replace('America/', '').replace('_', ' '))}"><b>${n}</b> ${t}${nx ? `<sup>${nx}</sup>` : ''}</span>`;
  }).join('');
}
/* keep --tabh equal to the phone tab bar's height so the strip and panels can sit above it */
(function tabH() { const t = $('#tabs'); if (!t) return; const set = () => document.documentElement.style.setProperty('--tabh', (t.offsetHeight || 0) + 'px'); set(); if (window.ResizeObserver) new ResizeObserver(set).observe(t); ['resize','orientationchange','pageshow','visibilitychange'].forEach(e => addEventListener(e, () => { set(); setTimeout(set, 300); })); })();
zonesRender();
(function zTick() { setTimeout(() => { zonesRender(); zTick(); }, 60000 - (Date.now() % 60000) + 50); })();
document.addEventListener('visibilitychange', () => { if (!document.hidden) zonesRender(); });
  window.__dd = { get db() { return db; }, P, addTasks, merge };
})();
})();

/* t12 marker */

/* t12 marker */

/* t12 marker */

/* t12 marker */

/* t12 marker */

/* t12 marker */

/* t12 marker */

/* t12 marker */

/* t12 marker */

/* t12 marker */

/* t12 marker */

/* t12 marker */

/* t12 marker */
