/**
 * Ics.gs: download and read iCalendar (.ics) feeds.
 *
 * Only fetchIcs_ uses Apps Script services. Everything else is plain
 * JavaScript, so tests/run-tests.js can check it against saved copies of the
 * real feeds.
 *
 * Times: a time with a TZID (or no zone) is read in the script's time zone,
 * America/New_York (set in appsscript.json). Both feeds use Eastern time.
 */

/** Release of this file. Menu.gs checks that all six files have the same one (see RELEASE_). */
const RELEASE_ICS_ = 3;

const WEEKDAYS_ = { SU: 0, MO: 1, TU: 2, WE: 3, TH: 4, FR: 5, SA: 6 };
const MAX_OCCURRENCES_ = 1000;
const MAX_RRULE_PERIODS_ = 5000;
const DAY_MS_ = 24 * 60 * 60 * 1000;

/**
 * Downloads a feed. Accepts webcal:// links. `name` ("website", "ParentSquare")
 * is used in error messages; the link itself never is, because the
 * ParentSquare link contains a private token.
 */
function fetchIcs_(url, name) {
  const label = 'the ' + (name || 'calendar') + ' feed';
  const response = UrlFetchApp.fetch(freshFeedUrl_(url), { muteHttpExceptions: true, followRedirects: true });
  const code = response.getResponseCode();
  if (code !== 200) throw new Error('Could not download ' + label + ' (HTTP ' + code + ').');
  const text = response.getContentText('UTF-8');
  if (text.indexOf('BEGIN:VCALENDAR') === -1) {
    throw new Error(label.charAt(0).toUpperCase() + label.substring(1) + ' sent back something that isn\'t a calendar: "' +
      (text.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim().substring(0, 100) || 'an empty page') + '"');
  }
  return text;
}

/** webcal:// → https://, and refreshes Edlio's "cb" cache-buster so we never get a stale copy. */
function freshFeedUrl_(url) {
  return String(url || '').trim()
    .replace(/^webcal:\/\//i, 'https://')
    .replace(/([?&]cb=)\d+/, '$1' + Date.now());
}

/**
 * Parses ICS text into a list of VEVENTs. Each VEVENT maps a property name
 * ("DTSTART", "SUMMARY", ...) to an array of { name, params, value }.
 */
function parseIcs_(text) {
  const lines = String(text || '')
    .replace(/\r\n?/g, '\n')
    .replace(/\n[ \t]/g, '') // unfold continuation lines (RFC 5545 section 3.1)
    .split('\n');
  const events = [];
  let current = null;
  let nested = 0; // components inside a VEVENT, e.g. VALARM, are skipped
  lines.forEach(raw => {
    const line = raw.trim();
    if (!line) return;
    const upper = line.toUpperCase();
    if (upper === 'BEGIN:VEVENT') { current = {}; nested = 0; return; }
    if (!current) return;
    if (upper === 'END:VEVENT') { events.push(current); current = null; return; }
    if (upper.indexOf('BEGIN:') === 0) { nested++; return; }
    if (upper.indexOf('END:') === 0) { nested = Math.max(0, nested - 1); return; }
    if (nested) return;
    const prop = parseContentLine_(line);
    if (prop) (current[prop.name] = current[prop.name] || []).push(prop);
  });
  return events;
}

/** "DTSTART;TZID=US/Eastern:20261209T100000" → { name, params: { TZID }, value } */
function parseContentLine_(line) {
  let inQuotes = false;
  let colon = -1;
  for (let i = 0; i < line.length; i++) {
    const ch = line.charAt(i);
    if (ch === '"') inQuotes = !inQuotes;
    else if (ch === ':' && !inQuotes) { colon = i; break; }
  }
  if (colon < 1) return null;
  const head = line.substring(0, colon).split(';');
  const params = {};
  head.slice(1).forEach(p => {
    const eq = p.indexOf('=');
    if (eq > 0) params[p.substring(0, eq).toUpperCase()] = p.substring(eq + 1).replace(/^"|"$/g, '');
  });
  return { name: head[0].toUpperCase(), params: params, value: line.substring(colon + 1) };
}

function firstProp_(vevent, name) {
  const list = vevent[name];
  return list && list.length ? list[0] : null;
}

/** Text value of a property with ICS escapes (\n \, \; \\) undone. */
function propText_(vevent, name) {
  const p = firstProp_(vevent, name);
  return p ? unescapeIcsText_(p.value) : '';
}

function unescapeIcsText_(value) {
  return String(value || '').replace(/\\([nN,;\\])/g, (m, ch) => (ch === 'n' || ch === 'N') ? '\n' : ch);
}

/**
 * All CATEGORIES values. Edlio escapes the commas between categories
 * ("P94M Events\, P94M @ P15M"), so both "," and "\," count as separators.
 */
function propCategories_(vevent) {
  const out = [];
  (vevent.CATEGORIES || []).forEach(p => {
    String(p.value).split(/\\?,/).forEach(c => {
      const name = unescapeIcsText_(c).trim();
      if (name && out.indexOf(name) === -1) out.push(name);
    });
  });
  return out;
}

/** Parses a DATE or DATE-TIME value. Returns { date, allDay } or null. */
function parseIcsDateValue_(value, params) {
  const v = String(value || '').trim();
  const isDate = /^\d{8}$/.test(v) || (params && String(params.VALUE || '').toUpperCase() === 'DATE');
  if (isDate) {
    const d = v.match(/^(\d{4})(\d{2})(\d{2})/);
    return d ? { date: new Date(+d[1], +d[2] - 1, +d[3]), allDay: true } : null;
  }
  const m = v.match(/^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})?(Z)?$/i);
  if (!m) return null;
  const parts = [+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0)];
  if (m[7]) return { date: new Date(Date.UTC(...parts)), allDay: false };
  return { date: new Date(...parts), allDay: false };
}

/** Adds an ICS DURATION ("P1D", "PT1H30M", "P1W") to a date. Returns null if unreadable. */
function addIcsDuration_(start, duration) {
  const m = String(duration || '').trim()
    .match(/^([+-])?P(?:(\d+)W)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$/i);
  if (!m) return null;
  const sign = m[1] === '-' ? -1 : 1;
  const end = new Date(start.getTime());
  // Days are added on the calendar so a duration of P1D stays one day across a DST change.
  end.setDate(end.getDate() + sign * ((+m[2] || 0) * 7 + (+m[3] || 0)));
  end.setTime(end.getTime() + sign * (((+m[4] || 0) * 60 + (+m[5] || 0)) * 60 + (+m[6] || 0)) * 1000);
  return end;
}

function parseRrule_(value) {
  if (!value) return null;
  const rule = {};
  String(value).split(';').forEach(part => {
    const eq = part.indexOf('=');
    if (eq > 0) rule[part.substring(0, eq).trim().toUpperCase()] = part.substring(eq + 1).trim();
  });
  return rule.FREQ ? rule : null;
}

/** "2TU" → { ord: 2, day: 2 }, "-1FR" → { ord: -1, day: 5 }, "MO" → { ord: 0, day: 1 } */
function parseByDay_(token) {
  const m = String(token).trim().toUpperCase().match(/^([+-]?\d+)?(SU|MO|TU|WE|TH|FR|SA)$/);
  return m ? { ord: m[1] ? parseInt(m[1], 10) : 0, day: WEEKDAYS_[m[2]] } : null;
}

/** UNTIL as a Date. A date-only UNTIL includes that whole day. */
function parseUntil_(value) {
  const v = String(value).trim();
  if (/^\d{8}$/.test(v)) {
    return new Date(+v.substring(0, 4), +v.substring(4, 6) - 1, +v.substring(6, 8), 23, 59, 59, 999);
  }
  const parsed = parseIcsDateValue_(v, {});
  return parsed ? parsed.date : null;
}

/**
 * Start times of a repeating event, oldest first.
 *
 * Supports FREQ=DAILY/WEEKLY/MONTHLY/YEARLY with INTERVAL, COUNT, UNTIL,
 * BYDAY (including "2TU"/"-1FR" for monthly and yearly), BYMONTHDAY,
 * BYMONTH and WKST.
 *
 * As in most calendar apps, a DTSTART that does not fit the rule is not an
 * occurrence. Edlio sometimes sends one, e.g. a "Saturdays" workshop whose
 * DTSTART is a Tuesday.
 *
 * Stops at `horizon`, at UNTIL/COUNT, or after MAX_OCCURRENCES_.
 */
function expandRrule_(dtstart, rule, horizon) {
  const freq = String(rule.FREQ || '').toUpperCase();
  const interval = Math.max(1, parseInt(rule.INTERVAL, 10) || 1);
  const count = rule.COUNT ? parseInt(rule.COUNT, 10) : 0;
  const until = rule.UNTIL ? parseUntil_(rule.UNTIL) : null;
  const byDay = rule.BYDAY ? rule.BYDAY.split(',').map(parseByDay_).filter(Boolean) : [];
  const byMonthDay = rule.BYMONTHDAY ? rule.BYMONTHDAY.split(',').map(n => parseInt(n, 10)).filter(n => n) : [];
  const byMonth = rule.BYMONTH ? rule.BYMONTH.split(',').map(n => parseInt(n, 10)).filter(n => n >= 1 && n <= 12) : [];
  const wkstToken = String(rule.WKST || 'MO').toUpperCase();
  const wkst = Object.prototype.hasOwnProperty.call(WEEKDAYS_, wkstToken) ? WEEKDAYS_[wkstToken] : 1;

  const h = dtstart.getHours(), mi = dtstart.getMinutes(), s = dtstart.getSeconds();
  const at = (y, mo, d) => new Date(y, mo, d, h, mi, s);
  const results = [];

  // Adds one candidate. Returns false when expansion should stop.
  const emit = occ => {
    if (occ < dtstart) return true;
    if (until && occ > until) return false;
    if (horizon && occ > horizon) return false;
    results.push(occ);
    if (count && results.length >= count) return false;
    return results.length < MAX_OCCURRENCES_;
  };
  // Candidates inside one period must be emitted in time order.
  const emitDays = (y, mo, days) => {
    const sorted = days.filter((d, i) => days.indexOf(d) === i).sort((a, b) => a - b);
    for (let i = 0; i < sorted.length; i++) {
      if (!emit(at(y, mo, sorted[i]))) return false;
    }
    return true;
  };
  const daysInMonth = (y, mo) => new Date(y, mo + 1, 0).getDate();
  // Days of month mo matching BYDAY entries ("2TU" → second Tuesday, "TU" → every Tuesday).
  const byDayDates = (y, mo) => {
    const dim = daysInMonth(y, mo);
    const first = new Date(y, mo, 1).getDay();
    const days = [];
    byDay.forEach(b => {
      const firstMatch = 1 + ((b.day - first + 7) % 7);
      if (b.ord > 0) {
        const d = firstMatch + (b.ord - 1) * 7;
        if (d <= dim) days.push(d);
      } else if (b.ord < 0) {
        const last = new Date(y, mo, dim).getDay();
        const d = dim - ((last - b.day + 7) % 7) + (b.ord + 1) * 7;
        if (d >= 1) days.push(d);
      } else {
        for (let d = firstMatch; d <= dim; d += 7) days.push(d);
      }
    });
    return days;
  };
  const monthDayDates = (y, mo) => {
    const dim = daysInMonth(y, mo);
    return byMonthDay.map(n => n > 0 ? n : dim + n + 1).filter(d => d >= 1 && d <= dim);
  };

  const y0 = dtstart.getFullYear(), m0 = dtstart.getMonth(), d0 = dtstart.getDate();

  if (freq === 'DAILY') {
    const allowed = byDay.map(b => b.day);
    for (let k = 0; k < MAX_RRULE_PERIODS_ * 7; k++) {
      const occ = at(y0, m0, d0 + k * interval);
      if (byMonth.length && byMonth.indexOf(occ.getMonth() + 1) === -1) continue;
      if (allowed.length && allowed.indexOf(occ.getDay()) === -1) {
        if ((until && occ > until) || (horizon && occ > horizon)) break;
        continue;
      }
      if (!emit(occ)) break;
    }
  } else if (freq === 'WEEKLY') {
    const days = byDay.length ? byDay.map(b => b.day) : [dtstart.getDay()];
    const offsets = days.map(d => (d - wkst + 7) % 7);
    const weekStart = d0 - ((dtstart.getDay() - wkst + 7) % 7);
    for (let k = 0; k < MAX_RRULE_PERIODS_; k++) {
      const base = weekStart + k * 7 * interval;
      if (!emitDays(y0, m0, offsets.map(o => base + o))) break;
    }
  } else if (freq === 'MONTHLY') {
    for (let k = 0; k < MAX_RRULE_PERIODS_; k++) {
      const first = new Date(y0, m0 + k * interval, 1);
      const y = first.getFullYear(), mo = first.getMonth();
      if (byMonth.length && byMonth.indexOf(mo + 1) === -1) continue;
      let days;
      if (byMonthDay.length) days = monthDayDates(y, mo);
      else if (byDay.length) days = byDayDates(y, mo);
      else days = d0 <= daysInMonth(y, mo) ? [d0] : [];
      if (!emitDays(y, mo, days)) break;
      if (horizon && first > horizon) break;
    }
  } else if (freq === 'YEARLY') {
    const months = byMonth.length ? byMonth.map(n => n - 1).sort((a, b) => a - b) : [m0];
    outer:
    for (let k = 0; k < MAX_RRULE_PERIODS_; k++) {
      const y = y0 + k * interval;
      for (let i = 0; i < months.length; i++) {
        const mo = months[i];
        let days;
        if (byMonthDay.length) days = monthDayDates(y, mo);
        else if (byDay.length) days = byDayDates(y, mo);
        else days = d0 <= daysInMonth(y, mo) ? [d0] : [];
        if (!emitDays(y, mo, days)) break outer;
      }
      if (horizon && new Date(y, 0, 1) > horizon) break;
    }
  } else {
    // Unsupported frequency (e.g. HOURLY): keep just the first occurrence.
    results.push(new Date(dtstart.getTime()));
  }
  return results;
}
