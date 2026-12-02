/**
 * Events.gs: works out which events go on which calendar.
 *
 *   Website (Edlio) feed ──┐
 *                          ├─► planSync_ ─► events per calendar + rows for the tabs
 *   ParentSquare feed ─────┘
 *
 * The General calendar is imported into ParentSquare, so ParentSquare's feed
 * holds two kinds of events:
 *   - copies of our General calendar: ignored, since we made them;
 *   - ParentSquare's own posts (UID "…@parentsquare.com").
 * When one of ParentSquare's own posts is the same event as a website event,
 * the website event is left off General. Otherwise ParentSquare would show it twice.
 *
 * Plain JavaScript only (no Apps Script services), so tests/run-tests.js covers it.
 */

/** Release of this file. Menu.gs checks that all six files have the same one (see RELEASE_). */
const RELEASE_EVENTS_ = 3;

const GENERAL_ = 'General';
const SOURCE_WEBSITE_ = 'Website';
const SOURCE_PARENTSQUARE_ = 'ParentSquare';

const STATUS_ = {
  onCalendar: 'On calendar',
  duplicate: 'Duplicate of ParentSquare post',
  hidden: 'Hidden',
  post: 'ParentSquare post',
};

/** Share of title words two events need in common to count as the same event. */
const MATCH_MIN_SCORE_ = 0.6;

/** Words ignored when comparing titles. */
const TITLE_STOP_WORDS_ = [
  'a', 'an', 'the', 'and', 'or', 'of', 'for', 'to', 'in', 'on', 'at', 'with', 'by', 'from',
  'our', 'your', 'you', 'is', 'are', 'district', '75', 'd75', 'p94m', '94m',
];

/**
 * Everything a sync needs.
 *   input.websiteVevents, input.psVevents  parsed feeds (parseIcs_)
 *   input.config                           readConfig_() result
 *   input.window                           { start, end } (syncWindow_)
 *   input.hiddenIds                        Set of IDs from the Hidden tab
 * Returns { calendars: { name: [events] }, rows, posts, website, copies }.
 */
function planSync_(input) {
  const config = input.config;
  const hidden = input.hiddenIds || new Set();
  const website = expandEvents_(input.websiteVevents || [], input.window, SOURCE_WEBSITE_);
  const fromParentSquare = expandEvents_(input.psVevents || [], input.window, SOURCE_PARENTSQUARE_);
  const posts = fromParentSquare.filter(isParentSquarePost_);
  posts.forEach(p => { p.key = 'ps:' + p.key; });

  matchParentSquarePosts_(posts, website, config.matchMinutes);

  const isHidden = e => hidden.has(e.key) || hidden.has(e.uid) ||
    (e.occurrence > 1 && hidden.has(e.uid + '::' + e.occurrence)); // "UID::2" = old Deleted tab format
  const calendars = {};
  const addTo = (name, e) => (calendars[name] = calendars[name] || []).push(e);
  const rows = [];

  website.forEach(e => {
    const sites = detectSites_(e, config.sites);
    let targets = calendarsFor_(sites, config);
    let status = STATUS_.onCalendar;
    let pushed = e;
    e.wasOnGeneral = targets.indexOf(GENERAL_) !== -1;
    if (isHidden(e)) {
      targets = [];
      status = STATUS_.hidden;
    } else if (e.replacedBy) {
      targets = targets.filter(t => t !== GENERAL_);
      status = STATUS_.duplicate;
      if (targets.length) pushed = mergeWithPost_(e, e.replacedBy);
    }
    e.targets = targets;
    targets.forEach(t => addTo(t, pushed));
    rows.push(sheetRow_(e, sites, targets, status, config));
  });

  posts.forEach(p => {
    let sites = [];
    let targets = [];
    if (!p.matches.length) {
      // Unmatched posts can go on a site calendar, never on General:
      // ParentSquare already shows its own posts, so a General copy would show up twice.
      sites = detectSites_(p, config.sites);
      targets = sites.length ? calendarsFor_(sites, config).filter(t => t !== GENERAL_) : [];
    }
    p.isHidden = isHidden(p);
    if (p.isHidden) targets = [];
    p.targets = targets;
    targets.forEach(t => addTo(t, p));
    rows.push(sheetRow_(p, sites, targets, STATUS_.post, config));
  });

  rows.sort((a, b) => (a.start - b.start) || a.title.localeCompare(b.title));
  return {
    calendars: calendars,
    rows: rows,
    posts: posts.slice().sort((a, b) => a.start - b.start),
    website: website,
    copies: fromParentSquare.length - posts.length,
  };
}

/** Sync range: from `pastDays` before today to `futureDays` after. */
function syncWindow_(config, now) {
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  return { start: addDays_(today, -config.pastDays), end: addDays_(today, config.futureDays + 1), now: now };
}

/** Turns VEVENTs into single occurrences that overlap the window (repeats expanded). */
function expandEvents_(vevents, window, source) {
  // Edited single occurrences (RECURRENCE-ID) replace the matching occurrence of their series.
  const overridden = {};
  vevents.forEach(v => {
    const rid = firstProp_(v, 'RECURRENCE-ID');
    const parsed = rid && parseIcsDateValue_(rid.value, rid.params);
    if (parsed) overridden[propText_(v, 'UID') + '|' + dayStamp_(parsed.date)] = true;
  });

  const out = [];
  const seen = {};
  vevents.forEach(v => {
    if (propText_(v, 'STATUS').toUpperCase() === 'CANCELLED') return;
    const startProp = firstProp_(v, 'DTSTART');
    const start = startProp && parseIcsDateValue_(startProp.value, startProp.params);
    if (!start) return;
    const allDay = start.allDay;
    const uid = propText_(v, 'UID').trim() || (source + ':' + propText_(v, 'SUMMARY') + ':' + startProp.value);

    const endProp = firstProp_(v, 'DTEND');
    const durationProp = firstProp_(v, 'DURATION');
    let end = null;
    if (endProp) {
      const parsed = parseIcsDateValue_(endProp.value, endProp.params);
      end = parsed && parsed.date;
    } else if (durationProp) {
      end = addIcsDuration_(start.date, durationProp.value);
    }
    const hasEnd = !!(end && end > start.date);
    if (!hasEnd) end = allDay ? addDays_(start.date, 1) : new Date(start.date.getTime() + 60 * 60 * 1000);
    const lengthDays = allDay ? Math.max(1, Math.round((end - start.date) / DAY_MS_)) : 0;
    const lengthMs = end - start.date;

    const url = propText_(v, 'URL').trim();
    const rawDescription = propText_(v, 'DESCRIPTION');
    const conference = firstProp_(v, 'CONFERENCE');
    const details = {
      uid: uid,
      source: source,
      title: cleanText_(propText_(v, 'SUMMARY')) || '(untitled)',
      location: cleanText_(propText_(v, 'LOCATION')),
      url: url,
      rawDescription: rawDescription,
      description: buildDescription_(rawDescription, url, conference ? conference.value : ''),
      categories: propCategories_(v),
      allDay: allDay,
      hasEnd: hasEnd,
    };

    const rid = firstProp_(v, 'RECURRENCE-ID');
    const ridParsed = rid && parseIcsDateValue_(rid.value, rid.params);
    const rruleProp = firstProp_(v, 'RRULE');
    const rule = !rid && rruleProp ? parseRrule_(rruleProp.value) : null;

    let starts;
    if (rule) {
      const excluded = exdateSet_(v);
      starts = expandRrule_(start.date, rule, window.end)
        .map((d, i) => ({ date: d, index: i + 1 }))
        .filter(o => !excluded.has('T' + o.date.getTime()) &&
          !excluded.has('D' + dayStamp_(o.date)) &&
          !overridden[uid + '|' + dayStamp_(o.date)]);
    } else {
      starts = [{ date: start.date, index: 1 }];
    }

    starts.forEach(o => {
      const occEnd = allDay ? addDays_(o.date, lengthDays) : new Date(o.date.getTime() + lengthMs);
      if (occEnd <= window.start || o.date >= window.end) return;
      let key = uid;
      if (rule) key += '|' + dayStamp_(o.date);
      else if (ridParsed) key += '|' + dayStamp_(ridParsed.date);
      if (seen[key]) return; // same event listed twice in the feed
      seen[key] = true;
      out.push(Object.assign({}, details, {
        key: key,
        occurrence: o.index,
        repeating: !!rule,
        start: o.date,
        end: occEnd,
      }));
    });
  });
  return out;
}

function exdateSet_(vevent) {
  const set = new Set();
  (vevent.EXDATE || []).forEach(p => {
    String(p.value).split(',').forEach(value => {
      const parsed = parseIcsDateValue_(value, p.params);
      if (parsed) set.add(parsed.allDay ? 'D' + dayStamp_(parsed.date) : 'T' + parsed.date.getTime());
    });
  });
  return set;
}

/** ParentSquare's own posts, as opposed to its copies of our General calendar. */
function isParentSquarePost_(event) {
  return /@parentsquare\.com$/i.test(event.uid) && !/p94m\.org\/apps\/events\//i.test(event.rawDescription);
}

/**
 * Pairs each ParentSquare post with the website event it duplicates: same
 * day, start times within `matchMinutes`, and mostly the same title words.
 * Sets post.matches = [websiteEvent…] and websiteEvent.replacedBy = [post…].
 */
function matchParentSquarePosts_(posts, websiteEvents, matchMinutes) {
  const byDay = {};
  websiteEvents.forEach(e => {
    const day = dayStamp_(e.start);
    (byDay[day] = byDay[day] || []).push(e);
  });
  posts.forEach(post => {
    post.matches = [];
    const days = post.allDay ? daysCovered_(post.start, post.end) : [dayStamp_(post.start)];
    days.forEach(day => {
      let best = null;
      (byDay[day] || []).forEach(e => {
        if (!timesCompatible_(post, e, matchMinutes)) return;
        const score = titleSimilarity_(post.title, e.title);
        if (score < MATCH_MIN_SCORE_) return;
        const gap = Math.abs(e.start - post.start);
        if (!best || score > best.score || (score === best.score && gap < best.gap)) {
          best = { event: e, score: score, gap: gap };
        }
      });
      if (best) post.matches.push(best.event);
    });
    post.matches.forEach(e => { (e.replacedBy = e.replacedBy || []).push(post); });
  });
}

function timesCompatible_(a, b, matchMinutes) {
  if (a.allDay || b.allDay) return true; // same day already checked
  return Math.abs(a.start - b.start) <= matchMinutes * 60 * 1000;
}

/** Share of the shorter title's words found in the other title (0 to 1). */
function titleSimilarity_(a, b) {
  const wordsA = titleWords_(a);
  const wordsB = titleWords_(b);
  if (!wordsA.length || !wordsB.length) return 0;
  const common = wordsA.filter(w => wordsB.indexOf(w) !== -1).length;
  return common / Math.min(wordsA.length, wordsB.length);
}

/** "District 75 Stress Free Saturdays!" → ["stress", "free", "saturday"] */
function titleWords_(title) {
  const words = String(title || '')
    .toLowerCase()
    .replace(/[‘’ʼ`´]/g, "'")
    .replace(/'s\b/g, '')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim()
    .split(' ')
    .filter(w => w && TITLE_STOP_WORDS_.indexOf(w) === -1)
    .map(w => (w.length > 3 && /[^s]s$/.test(w)) ? w.slice(0, -1) : w);
  return words.filter((w, i) => words.indexOf(w) === i);
}

/**
 * Sites an event is for. Edlio's site categories ("P94M @ P188M") decide;
 * if it has none, a site code in the title or location counts, e.g.
 * "(15: Grades 3-5) …", "P276M", "@ 188", "Clinton".
 */
function detectSites_(event, sites) {
  const categories = (event.categories || []).map(c => c.toLowerCase());
  const tagged = sites.filter(s => s.category && categories.indexOf(s.category.toLowerCase()) !== -1);
  if (tagged.length) return tagged;
  const text = event.title + ' ' + (event.location || '');
  const named = sites.filter(s => s.code && siteCodePattern_(s.code).test(text));
  return named.length ? [named[0]] : [];
}

function siteCodePattern_(code) {
  const c = String(code).trim().toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  if (/^\d+$/.test(c)) return new RegExp('\\b(p?' + c + 'm)\\b|@\\s*p?' + c + '\\b|\\(\\s*' + c + '\\s*[:)]', 'i');
  return new RegExp('\\b' + c + '\\b', 'i');
}

/**
 * Calendars for an event, given its sites:
 *   - no site, or every site with a calendar (school-wide) → General;
 *   - otherwise each site's own calendar;
 *   - a site without a calendar of its own (Clinton) → General.
 * Settings can add General to site events and site calendars to school-wide events.
 */
function calendarsFor_(sites, config) {
  const allWithCalendar = config.sites.filter(s => s.calendarId);
  const withCalendar = sites.filter(s => s.calendarId);
  const withoutCalendar = sites.filter(s => !s.calendarId);
  const schoolWide = allWithCalendar.length > 0 && withCalendar.length === allWithCalendar.length;
  const names = [];
  if (!sites.length || schoolWide) {
    names.push(GENERAL_);
    if (schoolWide && config.schoolWideOnSiteCalendars) withCalendar.forEach(s => names.push(s.name));
  } else {
    if (withoutCalendar.length || config.siteEventsOnGeneral) names.push(GENERAL_);
    withCalendar.forEach(s => names.push(s.name));
  }
  return names;
}

/**
 * The version of a website event put on site calendars when ParentSquare has
 * a post for it: ParentSquare's title and time, the website's other details.
 */
function mergeWithPost_(e, posts) {
  const post = posts[0];
  const merged = Object.assign({}, e, { title: post.title });
  if (posts.length === 1 && post.matches.length === 1 && post.allDay === e.allDay) {
    merged.start = post.start;
    merged.end = (post.hasEnd && post.end > post.start) ? post.end : new Date(post.start.getTime() + (e.end - e.start));
  }
  return merged;
}

/** Plain-text description: Edlio's HTML cleaned up, plus video call and "Read more" links. */
function buildDescription_(raw, url, conferenceUrl) {
  let text = htmlToText_(raw)
    .replace(/Read more:?\s*https?:\/\/(www\.)?p94m\.org\/apps\/events\/\d+\/?/gi, '')
    .trim();
  const call = String(conferenceUrl || '').trim();
  if (call && text.indexOf(call) === -1) text += (text ? '\n\n' : '') + 'Video call: ' + call;
  if (url) text += (text ? '\n\n' : '') + 'Read more: ' + url;
  return text.length > 8000 ? text.substring(0, 7997) + '...' : text;
}

function htmlToText_(raw) {
  let t = String(raw || '');
  t = t.replace(/<a\b[^>]*>\s*read\s*mo[a-z]*\s*(<\/a>)?/gi, ''); // Edlio's "Read more" link, sometimes cut off
  t = t.replace(/<br\s*\/?>|<\/(p|div|li|h[1-6]|tr)>/gi, '\n');
  t = t.replace(/<li\b[^>]*>/gi, '\n• ');
  t = t.replace(/<[^>]*>/g, '');
  t = t.replace(/<[a-z/][^>]*$/i, ''); // a tag cut off at the end of Edlio's shortened text
  return cleanText_(t, true);
}

/** Decodes HTML entities, drops zero-width characters, tidies spaces. */
function cleanText_(value, keepNewlines) {
  let t = decodeEntities_(String(value || ''))
    .replace(/[​-‍﻿]/g, '')
    .replace(/Offi ce/g, 'Office');
  if (keepNewlines) {
    return t.replace(/[ \t ]+/g, ' ').replace(/ *\n */g, '\n').replace(/\n{3,}/g, '\n\n').trim();
  }
  return t.replace(/\s+/g, ' ').trim();
}

const NAMED_ENTITIES_ = {
  amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', rsquo: '’', lsquo: '‘',
  rdquo: '”', ldquo: '“', ndash: '–', mdash: '—', hellip: '…', bull: '•',
};

function decodeEntities_(text) {
  return text.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, code) => {
    if (code.charAt(0) === '#') {
      const n = code.charAt(1).toLowerCase() === 'x' ? parseInt(code.substring(2), 16) : parseInt(code.substring(1), 10);
      return n > 0 && n < 0x110000 ? String.fromCodePoint(n) : m;
    }
    const named = NAMED_ENTITIES_[code.toLowerCase()];
    return named === undefined ? m : named;
  });
}

/** What the sync did about one ParentSquare post, in plain words. */
function postOutcome_(post) {
  if (post.isHidden) return 'Hidden by you.';
  if (post.matches.length) {
    const kept = [];
    post.matches.forEach(e => (e.targets || []).forEach(t => { if (kept.indexOf(t) === -1) kept.push(t); }));
    let text = post.matches.some(e => e.wasOnGeneral)
      ? 'Website copy left off General, so ParentSquare shows this event once.'
      : 'The website event isn\'t on General, so there was nothing to remove.';
    if (kept.length) text += ' Still on ' + kept.join(', ') + ', with ParentSquare\'s title and time.';
    return text;
  }
  if (post.targets.length) return 'No matching website event. Added to ' + post.targets.join(', ') + '.';
  return 'No matching website event. Nothing to do: it\'s already in ParentSquare.';
}

/** One row for the Events tab. */
function sheetRow_(e, sites, calendars, status, config) {
  return {
    start: e.start,
    when: timeLabel_(e),
    title: e.title,
    calendars: calendars.join(', '),
    status: status,
    source: e.source,
    sites: sitesLabel_(sites, config),
    location: e.location,
    description: e.description,
    link: e.url,
    key: e.key,
  };
}

function sitesLabel_(sites, config) {
  if (!sites.length) return '';
  if (sites.length === config.sites.length) return 'All sites';
  return sites.map(s => s.name.replace(/^P94M @\s*/i, '')).join(', ');
}

/** "All day", "All day (3 days)", "10:00 AM – 12:00 PM", "6:00 PM" (no end given) */
function timeLabel_(e) {
  if (e.allDay) {
    const days = Math.round((e.end - e.start) / DAY_MS_);
    return days > 1 ? 'All day (' + days + ' days)' : 'All day';
  }
  if (!e.hasEnd) return clockLabel_(e.start);
  let label = clockLabel_(e.start) + ' – ' + clockLabel_(e.end);
  if (dayStamp_(e.end) !== dayStamp_(e.start) && e.end - addDays_(startOfDay_(e.start), 1) > 0) label += ' (next day)';
  return label;
}

function clockLabel_(d) {
  const h = d.getHours();
  const m = d.getMinutes();
  return ((h % 12) || 12) + ':' + (m < 10 ? '0' : '') + m + ' ' + (h < 12 ? 'AM' : 'PM');
}

/** Text that identifies a calendar event, used to notice when it needs updating. */
function eventSignature_(e) {
  const when = e.allDay
    ? 'D' + dayStamp_(e.start) + '-' + dayStamp_(e.end)
    : e.start.toISOString() + '/' + e.end.toISOString();
  return [e.title, when, e.location || '', e.description || ''].join('\n§\n');
}

/** Title + start, loose enough to recognise events made by the old version of this script. */
function legacyFingerprint_(title, start, allDay) {
  const t = String(title || '').toLowerCase().replace(/[‘’]/g, "'").replace(/[“”]/g, '"')
    .replace(/[​-‍﻿]/g, '').replace(/\s+/g, ' ').trim();
  return t + '|' + (allDay ? 'D' + dayStamp_(start) : 'T' + Math.round(start.getTime() / 60000));
}

function addDays_(date, days) {
  const d = new Date(date.getTime());
  d.setDate(d.getDate() + days);
  return d;
}

function startOfDay_(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

/** "20261224" in the script's time zone. */
function dayStamp_(date) {
  const m = date.getMonth() + 1;
  const d = date.getDate();
  return date.getFullYear() + (m < 10 ? '0' : '') + m + (d < 10 ? '0' : '') + d;
}

/** Each day an all-day event covers (end is exclusive), at most 60. */
function daysCovered_(start, end) {
  const days = [];
  for (let d = startOfDay_(start); d < end && days.length < 60; d = addDays_(d, 1)) days.push(dayStamp_(d));
  return days.length ? days : [dayStamp_(start)];
}
