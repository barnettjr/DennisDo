/* DennisDo parsers: quick-add lines, pasted emails / invites, .ics files.
   Pure functions, no DOM. Works in the browser (window.DD_Parse) and in node. */
(function (root) {
  'use strict';
  const DAYN = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
  const MONTHS = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, sept: 8, oct: 9, nov: 10, dec: 11,
    january: 0, february: 1, march: 2, april: 3, june: 5, july: 6, august: 7, september: 8, october: 9, november: 10, december: 11 };
  const MON_RE = '(january|february|march|april|may|june|july|august|september|october|november|december|jan|feb|mar|apr|jun|jul|aug|sept|sep|oct|nov|dec)';
  const NUMW = { a: 1, an: 1, one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10 };
  const p2 = n => String(n).padStart(2, '0');
  const ymd = d => d.getFullYear() + '-' + p2(d.getMonth() + 1) + '-' + p2(d.getDate());
  const sod = d => new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const addDays = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
  const wdIndex = s => { s = s.toLowerCase(); if (s.length < 3) return -1; for (let i = 0; i < 7; i++) if (DAYN[i].startsWith(s)) return i; return -1; };
  const nextWd = (from, wd, inclusive) => { let diff = (wd - from.getDay() + 7) % 7; if (diff === 0 && !inclusive) diff = 7; return addDays(from, diff); };
  const yearFor = (today, m, d, y) => { if (y) return y < 100 ? 2000 + y : y; let yy = today.getFullYear(); if (new Date(yy, m, d) < today) yy++; return yy; };

  /* ---------- one quick-add line ---------- */
  function parseLine(raw, now) {
    now = now || new Date();
    const today = sod(now);
    let s = String(raw).replace(/\s+/g, ' ').trim();
    let m, done = false;
    while ((m = s.match(/^(?:[-*•▪◦☐□☑✓]|\d{1,3}[.)]|\[[ xX]?\])\s*/)) && m[0].length) {
      if (/[xX☑✓]/.test(m[0])) done = true;
      s = s.slice(m[0].length);
    }
    let priority = 0, listName = '', tags = [], repeat = '', repDay = -1, time = '', due = '';

    s = s.replace(/(^|\s)!(high|med|medium|low)\b/i, (a, b, c) => { priority = { low: 1, med: 2, medium: 2, high: 3 }[c.toLowerCase()]; return b; });
    s = s.replace(/(^|\s)(!{1,3})(?=\s|$)/, (a, b, c) => { priority = c.length; return b; });
    s = s.replace(/(^|\s)p([123])(?=\s|$)/i, (a, b, c) => { priority = 4 - Number(c); return b; });
    s = s.replace(/(^|\s)#([A-Za-z][\w-]*)/, (a, b, c) => { listName = c.replace(/-/g, ' '); return b; }); // #123 (ticket numbers) is not a list
    s = s.replace(/(^|\s)@([\w-]+)/g, (a, b, c) => { tags.push(c.toLowerCase()); return b; });

    s = s.replace(/\b(?:every|each)\s+(weekdays?|days?|weeks?|months?|years?|(?:mon|tues?|wed(?:nes)?|thu(?:rs?)?|fri|sat(?:ur)?|sun)[a-z]*)\b/i, (a, w) => {
      w = w.toLowerCase();
      if (/^weekday/.test(w)) repeat = 'weekdays';
      else if (/^day/.test(w)) repeat = 'daily';
      else if (/^week/.test(w)) repeat = 'weekly';
      else if (/^month/.test(w)) repeat = 'monthly';
      else if (/^year/.test(w)) repeat = 'yearly';
      else { repeat = 'weekly'; repDay = wdIndex(w); }
      return ' ';
    });

    const setT = (h, mi, ap) => {
      h = +h; mi = +(mi || 0);
      if (ap) { ap = ap.toLowerCase(); if (ap === 'pm' && h < 12) h += 12; if (ap === 'am' && h === 12) h = 0; }
      if (h > 23 || mi > 59) return false;
      time = p2(h) + ':' + p2(mi); return true;
    };
    s = s.replace(/\b(?:at\s+)?(\d{1,2}):(\d{2})\s*(am|pm)?(?![\w:])/i, (a, h, mi, ap) => setT(h, mi, ap) ? ' ' : a);
    if (!time) s = s.replace(/\b(?:at\s+)?(\d{1,2})\s*(am|pm)\b/i, (a, h, ap) => setT(h, 0, ap) ? ' ' : a);
    if (!time) s = s.replace(/\b(?:at\s+)?noon\b/i, () => { time = '12:00'; return ' '; });

    const PRE = '(?:(?:by|on|due|before|until)\\s+)?';
    const set = d => { due = ymd(d); return ' '; };
    s = s.replace(new RegExp('\\b' + PRE + '(\\d{4})-(\\d{2})-(\\d{2})\\b', 'i'), (a, y, mo, d) => set(new Date(+y, mo - 1, +d)));
    if (!due) s = s.replace(new RegExp('\\b' + PRE + '(\\d{1,2})/(\\d{1,2})(?:/(\\d{2,4}))?(?![\\w/])', 'i'), (a, mo, d, y) => {
      mo = +mo - 1; d = +d; if (mo > 11 || d > 31 || d < 1) return a; return set(new Date(yearFor(today, mo, d, y && +y), mo, d));
    });
    if (!due) s = s.replace(new RegExp('\\b' + PRE + MON_RE + '\\.?\\s+(\\d{1,2})(?:st|nd|rd|th)?(?![\\d:])(?:,?\\s+(\\d{4}))?', 'i'), (a, mn, d, y) => {
      const mo = MONTHS[mn.toLowerCase()]; d = +d; if (d < 1 || d > 31) return a; return set(new Date(yearFor(today, mo, d, y && +y), mo, d));
    });
    if (!due) s = s.replace(new RegExp('\\b' + PRE + '(\\d{1,2})(?:st|nd|rd|th)?\\s+' + MON_RE + '\\b(?:,?\\s+(\\d{4}))?', 'i'), (a, d, mn, y) => {
      const mo = MONTHS[mn.toLowerCase()]; d = +d; if (d < 1 || d > 31) return a; return set(new Date(yearFor(today, mo, d, y && +y), mo, d));
    });
    if (!due) s = s.replace(/\b(?:by |on |due |before )?(today|tonight|tomorrow|tmrw|tmr)\b/i, (a, w) => {
      w = w.toLowerCase();
      if (w === 'today' || w === 'tonight') { if (w === 'tonight' && !time) time = '19:00'; return set(today); }
      return set(addDays(today, 1));
    });
    if (!due) s = s.replace(/\bin (\d+|a|an|one|two|three|four|five|six|seven|eight|nine|ten) (hours?|days?|weeks?|months?)\b/i, (a, n, u) => {
      n = NUMW[n.toLowerCase()] || +n; u = u.toLowerCase();
      if (u.startsWith('hour')) { const t = new Date(now.getTime() + n * 3600e3); time = p2(t.getHours()) + ':' + p2(Math.round(t.getMinutes() / 5) * 5 % 60); return set(sod(t)); }
      if (u.startsWith('day')) return set(addDays(today, n));
      if (u.startsWith('week')) return set(addDays(today, 7 * n));
      return set(new Date(today.getFullYear(), today.getMonth() + n, today.getDate()));
    });
    if (!due) s = s.replace(/\bnext week\b/i, () => set(nextWd(today, 1, false)));
    if (!due) s = s.replace(/\bnext month\b/i, () => set(new Date(today.getFullYear(), today.getMonth() + 1, 1)));
    if (!due) s = s.replace(/\b(?:eow|end of (?:the )?week)\b/i, () => set(nextWd(today, 5, true)));
    if (!due) s = s.replace(/\b(?:eom|end of (?:the )?month)\b/i, () => set(new Date(today.getFullYear(), today.getMonth() + 1, 0)));
    if (!due) s = s.replace(/\b(?:(next|this|on|by|due|before)\s+)?(sunday|monday|tuesday|wednesday|thursday|friday|saturday|sun|mon|tues?|wed|thur?s?|fri|sat)\b/i, (a, pre, w) => {
      const lw = w.toLowerCase();
      if (!pre && (lw === 'sat' || lw === 'sun')) return a; // common words: only with on/by/next/this
      const wd = wdIndex(w); if (wd < 0) return a;
      return set(nextWd(today, wd, (pre || '').toLowerCase() === 'this'));
    });
    if (repDay >= 0 && !due) set(nextWd(today, repDay, true));
    if ((time || repeat) && !due) {
      let d0 = today;
      if (time) { const [h, mi] = time.split(':').map(Number); if (new Date(now.getFullYear(), now.getMonth(), now.getDate(), h, mi) <= now) d0 = addDays(today, 1); }
      if (repeat === 'weekdays') while (d0.getDay() === 0 || d0.getDay() === 6) d0 = addDays(d0, 1);
      set(d0);
    }

    let title = s.replace(/\s+/g, ' ').replace(/\b(?:by|on|at|due|before|from)\s*$/i, '').replace(/^[\s,;:.-]+|[\s,;:-]+$/g, '').trim();
    if (!title) title = String(raw).replace(/^[\s\-*•\d.)\[\]xX☐□☑✓]+/, '').trim();
    return { title, due, time, priority, listName, tags, repeat, done };
  }


  /* ---------- pasted outline: tasks with steps and notes ----------
     task line                      (not indented)  -> new task, smart words work
       - step / - [ ] step / [x]    (indented)      -> checklist step ([x] = done)
       > note text                  (any indent)    -> note line for the task above ('>' alone = blank line)
       plain indented text                          -> note line                                         */
  function parseOutline(text, now) {
    const rows = String(text || '').replace(/\r/g, '').split('\n').filter(l => l.trim() !== '').map(l => l.replace(/\t/g, '    '));
    if (!rows.length) return [];
    const indentOf = l => l.match(/^ */)[0].length, base = Math.min(...rows.map(indentOf));
    const out = []; let cur = null;
    for (const l of rows) {
      const ind = indentOf(l) - base, t = l.trim();
      if (cur && /^>/.test(t)) { cur.noteLines.push(t.replace(/^>\s?/, '')); continue; }
      if (cur && ind > 0) {
        let s = t, done = false, m, isStep = false;
        while ((m = s.match(/^(?:[-*•▪◦☐□☑✓]|\[[ xX]?\])\s*/)) && m[0].length) { isStep = true; if (/[xX☑✓]/.test(m[0])) done = true; s = s.slice(m[0].length); }
        if (isStep) { if (s.trim()) cur.steps.push({ t: s.trim(), done }); } else cur.noteLines.push(t);
        continue;
      }
      cur = parseLine(t, now); cur.steps = []; cur.noteLines = []; out.push(cur);
    }
    out.forEach(p => { p.notes = p.noteLines.join('\n').replace(/\n{3,}/g, '\n\n').trim(); delete p.noteLines; });
    return out;
  }

  /* ---------- dates inside invites / emails ---------- */
  function parseDateTimeText(str, now) {
    now = now || new Date();
    const t = String(str || '').replace(/\(UTC[^)]*\)[^\n]*/i, '').replace(/\b(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\.?,?\s+(?=[A-Za-z0-9])/i, '');
    let y, mo, d, m;
    if ((m = t.match(new RegExp(MON_RE + '[a-z]*\\.?\\s+(\\d{1,2})(?:st|nd|rd|th)?,?\\s+(\\d{4})', 'i')))) { mo = MONTHS[m[1].toLowerCase()]; d = +m[2]; y = +m[3]; }
    else if ((m = t.match(new RegExp('(\\d{1,2})(?:st|nd|rd|th)?\\s+' + MON_RE + '[a-z]*\\.?,?\\s+(\\d{4})', 'i')))) { d = +m[1]; mo = MONTHS[m[2].toLowerCase()]; y = +m[3]; }
    else if ((m = t.match(/(\d{4})-(\d{2})-(\d{2})/))) { y = +m[1]; mo = +m[2] - 1; d = +m[3]; }
    else if ((m = t.match(/(\d{1,2})\/(\d{1,2})\/(\d{2,4})/))) { mo = +m[1] - 1; d = +m[2]; y = +m[3] < 100 ? 2000 + +m[3] : +m[3]; }
    else return null;
    const times = [];
    const re = /(\d{1,2}):(\d{2})\s*([AaPp]\.?[Mm]\.?)?/g;
    while ((m = re.exec(t))) {
      let h = +m[1]; const mi = +m[2]; const ap = (m[3] || '').toLowerCase().replace(/\./g, '');
      if (ap === 'pm' && h < 12) h += 12; if (ap === 'am' && h === 12) h = 0;
      times.push([h, mi]);
    }
    if (!times.length) return { start: new Date(y, mo, d), end: null, allDay: true };
    const start = new Date(y, mo, d, times[0][0], times[0][1]);
    let end = times[1] ? new Date(y, mo, d, times[1][0], times[1][1]) : null;
    if (end && end <= start) end = new Date(end.getTime() + 12 * 3600e3 > start ? end.getTime() + 0 : end);
    return { start, end, allDay: false };
  }

  const LINK_RE = /https?:\/\/[^\s<>")\]]+/g;
  const MEET_RE = /teams\.microsoft\.com|teams\.live\.com|zoom\.us\/|webex\.com|meet\.google\.com|gotomeeting|bluejeans/i;
  const ACTION_RE = /\b(please|action items?|todo|to-do|to do|need(?:s)? (?:you )?to|can you|could you|would you|follow[- ]?up|deadline|due|by (?:eod|eow|cob|tomorrow|today|monday|tuesday|wednesday|thursday|friday|next week|\d{1,2}\/\d{1,2})|ASAP|let me know|send me|share with|reminder)\b/i;
  const bulletStrip = l => l.replace(/^\s*(?:[-*•▪◦·]|\d{1,2}[.)]|\[[ xX]?\])\s*/, '').trim();
  const splitPeople = v => (v || '').split(/;|\n/).flatMap(x => x.includes('<') || x.includes(';') || !/,/.test(x) ? [x] : x.split(',')).map(x => x.replace(/<[^>]*>/g, '').replace(/["']/g, '').replace(/\(.*?\)/g, '').trim()).filter(x => x && !/^(none|n\/a)$/i.test(x));

  function parseMessage(text, now, asMeeting) {
    now = now || new Date();
    text = String(text || '').replace(/\r/g, '').trim();
    const lines = text.split('\n');
    const h = {};
    const bodyLines = [];
    const HDR = /^\s*(From|To|Cc|Subject|Sent|Date|When|Where|Location|Start|End|Required(?:\s+Attendees)?|Optional(?:\s+Attendees)?|Organizer|Attendees|Time)\s*:\s*(.*)$/i;
    let inHeader = true;
    lines.forEach(l => {
      const m = l.match(HDR);
      if (m && (inHeader || /^(when|where|location|start|end|required|optional|organizer)/i.test(m[1]))) {
        const k = m[1].toLowerCase().replace(/\s+attendees$/, ''); if (!(k in h)) h[k] = m[2].trim(); else if (/to|cc|required|optional/.test(k)) h[k] += '; ' + m[2].trim();
      } else { if (l.trim()) inHeader = false; bodyLines.push(l); }
    });
    const body = bodyLines.join('\n').trim();
    let subject = (h.subject || '').trim();
    if (!subject) subject = (bodyLines.find(l => l.trim()) || 'Untitled').trim().slice(0, 100);
    subject = subject.replace(/^((re|fw|fwd)\s*:\s*)+/i, '').trim();

    const unSafe = u => { try { const x = new URL(u); if (/safelinks\.protection\.outlook\.com$/i.test(x.hostname) && x.searchParams.get('url')) return x.searchParams.get('url'); } catch {} return u; };
    const links = (text.match(LINK_RE) || []).map(u => unSafe(u.replace(/[.,;]+$/, '')));
    const link = links.find(u => MEET_RE.test(u)) || '';
    const where = (h.where || h.location || '').trim();
    const people = [...new Set([...splitPeople(h.required), ...splitPeople(h.optional), ...splitPeople(h.attendees), ...splitPeople(h.to), ...splitPeople(h.cc)])].slice(0, 25);
    const organizer = (splitPeople(h.organizer)[0] || splitPeople(h.from)[0] || '');

    let when = null;
    if (h.when || h.start) {
      when = parseDateTimeText(h.when || h.start, now);
      if (when && h.end && !when.end) { const e = parseDateTimeText(h.end, now); if (e) when.end = e.start; }
    }
    if (!when) { // no When:/Start: header — look for a date+time line anywhere near the top (e.g. a forwarded Teams invite)
      for (const l of lines.slice(0, 40)) {
        if (/^\s*(from|to|cc|sent|date|subject)\s*:/i.test(l)) continue;
        if (!/\d{1,2}:\d{2}|\d\s?(am|pm)\b/i.test(l) || !/(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|mon|tue|wed|thu|fri|sat|sun|\d{1,2}\/\d{1,2})/i.test(l)) continue;
        const w = parseDateTimeText(l.replace(/^[^:]{0,20}:\s+(?=[A-Za-z]{3,9},?\s)/, ''), now); if (w) { when = w; break; }
      }
    }
    const isInvite = !!asMeeting || !!when;
    const sent = !isInvite ? parseDateTimeText(h.sent || h.date, now) : null;

    // agenda
    let agenda = [];
    const ai = bodyLines.findIndex(l => /^\s*agenda\s*:?\s*(.*)$/i.test(l));
    if (ai >= 0) {
      const first = bodyLines[ai].replace(/^\s*agenda\s*:?\s*/i, '').trim();
      if (first) agenda.push(first);
      for (let i = ai + 1; i < bodyLines.length && agenda.length < 12; i++) {
        const l = bodyLines[i].trim(); if (!l) { if (agenda.length) break; else continue; }
        if (/^https?:\/\//i.test(bulletStrip(l))) break;
        agenda.push(bulletStrip(l));
      }
    }
    // action items
    const skip = /^(thanks|thank you|regards|best|cheers|sent from|hi |hello |dear |-----|from:|to:|subject:|microsoft teams|join |meeting id|passcode|need help|dial in|click here|learn more)/i;
    const actions = [];
    bodyLines.forEach(l => {
      const t = bulletStrip(l);
      if (t.length < 12 || t.length > 220 || skip.test(t) || /^https?:/i.test(t)) return;
      if (ACTION_RE.test(t) && actions.length < 8) actions.push(t.length > 140 ? t.slice(0, 137) + '…' : t);
    });
    return {
      kind: isInvite ? 'invite' : 'email', subject, from: h.from || '', organizer, people, when, sent, where, link, links: links.slice(0, 6),
      agenda: agenda.filter(Boolean), actions: isInvite ? actions.filter(a => !agenda.includes(a)).slice(0, 5) : actions,
      body: body.length > 1500 ? body.slice(0, 1500) + '…' : body
    };
  }

  /* ---------- .ics ---------- */
  function parseICS(text) {
    const unesc = v => v.replace(/\\n/gi, '\n').replace(/\\,/g, ',').replace(/\\;/g, ';').replace(/\\\\/g, '\\');
    const lines = String(text).replace(/\r/g, '').replace(/\n[ \t]/g, '').split('\n');
    const events = []; let cur = null;
    const pd = v => {
      const m = v.match(/^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})?(Z)?)?$/); if (!m) return null;
      if (m[4] === undefined) return { date: new Date(+m[1], m[2] - 1, +m[3]), allDay: true };
      const a = [+m[1], m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0)];
      return { date: m[7] ? new Date(Date.UTC(...a)) : new Date(...a), allDay: false };
    };
    for (const ln of lines) {
      if (ln === 'BEGIN:VEVENT') { cur = { attendees: [] }; continue; }
      if (ln === 'END:VEVENT') { if (cur) events.push(cur); cur = null; continue; }
      if (!cur) continue;
      const i = ln.indexOf(':'); if (i < 0) continue;
      const key = ln.slice(0, i), val = ln.slice(i + 1), name = key.split(';')[0].toUpperCase();
      const cn = (key.match(/CN=("[^"]*"|[^;:]*)/i) || [])[1];
      const who = () => (cn ? cn.replace(/"/g, '') : val.replace(/^mailto:/i, ''));
      if (name === 'SUMMARY') cur.subject = unesc(val);
      else if (name === 'DTSTART') cur.s = pd(val);
      else if (name === 'DTEND') cur.e = pd(val);
      else if (name === 'LOCATION') cur.where = unesc(val);
      else if (name === 'DESCRIPTION') cur.body = unesc(val);
      else if (name === 'URL') cur.url = val;
      else if (name === 'ORGANIZER') cur.organizer = who();
      else if (name === 'ATTENDEE') cur.attendees.push(who());
    }
    return events.filter(e => e.s).map(e => {
      const body = e.body || '';
      const links = ((body + ' ' + (e.where || '') + ' ' + (e.url || '')).match(LINK_RE) || []).map(u => u.replace(/[.,;]+$/, ''));
      const m = parseMessage(body, new Date());
      return {
        kind: 'invite', subject: e.subject || 'Meeting', from: e.organizer || '', organizer: e.organizer || '',
        people: [...new Set(e.attendees)].slice(0, 25), when: { start: e.s.date, end: e.e ? e.e.date : null, allDay: e.s.allDay },
        where: /^https?:/.test(e.where || '') ? '' : (e.where || ''), link: links.find(u => MEET_RE.test(u)) || '', links: links.slice(0, 6),
        agenda: m.agenda, actions: [], body: body.length > 1500 ? body.slice(0, 1500) + '…' : body
      };
    });
  }

  const api = { parseLine, parseOutline, parseMessage, parseICS, parseDateTimeText, ymd, addDays, sod, nextWd };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.DD_Parse = api;
})(typeof window !== 'undefined' ? window : globalThis);
