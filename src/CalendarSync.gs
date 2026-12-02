/**
 * CalendarSync.gs: brings each Google Calendar in line with the plan.
 *
 * Every event this script creates carries two private tags:
 *   p94mKey  the event's ID in the feed, the same on every run
 *   p94mSig  a fingerprint of its title, time, location and description
 * Each run adds what's new, updates what changed and removes what's gone.
 * Nothing is deleted and re-created, so event IDs stay the same and
 * ParentSquare's copy of the General calendar stays stable.
 *
 * Events without a p94mKey tag (added by hand) are left alone, with one
 * exception. The first run on each of the nine calendars the old script
 * managed (LEGACY_CALENDAR_IDS_) cleans up after it. The old script deleted
 * and re-created everything in range, so its events have no tags. That run
 * takes over old events that match a planned event (same title and start),
 * keeping their IDs, and removes the other untagged events in range, as the
 * old script would have.
 */

/** Release of this file. Menu.gs checks that all six files have the same one (see RELEASE_). */
const RELEASE_CALENDAR_SYNC_ = 3;

const TAG_KEY_ = 'p94mKey';
const TAG_SIG_ = 'p94mSig';
const MIGRATED_PREFIX_ = 'MIGRATED_';

/** The calendars to sync: General plus each site with its own calendar ID, grouped by ID. */
function calendarTargets_(config) {
  const byId = {};
  const order = [];
  const add = (name, id) => {
    if (!id) return;
    if (!byId[id]) { byId[id] = { calendarId: id, names: [] }; order.push(id); }
    byId[id].names.push(name);
  };
  add(GENERAL_, config.generalCalendarId);
  config.sites.forEach(s => add(s.name, s.calendarId));
  return order.map(id => byId[id]);
}

/**
 * Syncs one calendar. `desired` is the list of events that should be on it.
 * With preview=true nothing is changed; the counts say what would happen.
 */
function syncCalendar_(target, desired, window, preview) {
  const result = {
    calendar: target.names.join(' + '),
    events: 0, added: 0, updated: 0, removed: 0, cleanedUp: 0, skippedPast: 0, errors: [],
  };
  const calendar = CalendarApp.getCalendarById(target.calendarId);
  if (!calendar) {
    throw new Error('Cannot open the calendar for "' + result.calendar + '". Check its ID on the Settings tab ' +
      'and that this Google account can make changes to it.');
  }

  const wanted = new Map();
  desired.forEach(e => { if (!wanted.has(e.key)) wanted.set(e.key, e); });
  result.events = wanted.size;

  const props = PropertiesService.getScriptProperties();
  const migratedProp = MIGRATED_PREFIX_ + target.calendarId;
  // Calendars added later never get the cleanup.
  const migrated = LEGACY_CALENDAR_IDS_.indexOf(target.calendarId) === -1 || props.getProperty(migratedProp) === 'yes';

  const attempt = (what, e, fn) => {
    try {
      if (!preview) { fn(); Utilities.sleep(100); }
      return true;
    } catch (err) {
      result.errors.push(what + ' "' + (e && e.title) + '": ' + err.message);
      return false;
    }
  };
  const remove = (ev, counter) => {
    if (attempt('Remove', { title: ev.getTitle() }, () => ev.deleteEvent())) result[counter]++;
  };
  const update = (ev, want, sig) => {
    if (attempt('Update', want, () => applyEvent_(ev, want, sig))) result.updated++;
  };

  const found = new Set();
  const legacy = [];
  calendar.getEvents(window.start, window.end).forEach(ev => {
    const key = ev.getTag(TAG_KEY_);
    if (!key) {
      if (!migrated) legacy.push(ev);
      return;
    }
    const want = wanted.get(key);
    if (!want || found.has(key)) { remove(ev, 'removed'); return; }
    found.add(key);
    const sig = signatureHash_(want);
    if (ev.getTag(TAG_SIG_) !== sig) update(ev, want, sig);
  });

  if (legacy.length) {
    const byFingerprint = new Map();
    wanted.forEach(want => {
      if (found.has(want.key)) return;
      const fp = legacyFingerprint_(want.title, want.start, want.allDay);
      if (!byFingerprint.has(fp)) byFingerprint.set(fp, want);
    });
    legacy.forEach(ev => {
      const allDay = ev.isAllDayEvent();
      const fp = legacyFingerprint_(ev.getTitle(), allDay ? ev.getAllDayStartDate() : ev.getStartTime(), allDay);
      const want = byFingerprint.get(fp);
      if (want && !found.has(want.key)) {
        found.add(want.key);
        update(ev, want, signatureHash_(want));
      } else {
        remove(ev, 'cleanedUp');
      }
    });
  }

  wanted.forEach(want => {
    if (found.has(want.key)) return;
    // Events that are already over are never added. When a ParentSquare post
    // drops out of ParentSquare's feed after its day passes, the website event
    // it replaced must not reappear on General (and so in ParentSquare).
    if (want.end <= window.now) { result.skippedPast++; return; }
    if (attempt('Add', want, () => createEvent_(calendar, want))) result.added++;
  });

  if (!preview && !migrated) props.setProperty(migratedProp, 'yes');
  return result;
}

function createEvent_(calendar, e) {
  const options = { description: e.description || '', location: e.location || '' };
  let ev;
  if (e.allDay) {
    const days = Math.round((e.end - e.start) / DAY_MS_);
    // For all-day events the end date is exclusive, as in the .ics feed.
    ev = days <= 1
      ? calendar.createAllDayEvent(e.title, e.start, options)
      : calendar.createAllDayEvent(e.title, e.start, e.end, options);
  } else {
    ev = calendar.createEvent(e.title, e.start, e.end, options);
  }
  ev.setTag(TAG_KEY_, e.key);
  ev.setTag(TAG_SIG_, signatureHash_(e));
}

function applyEvent_(ev, e, sig) {
  ev.setTitle(e.title);
  ev.setDescription(e.description || '');
  ev.setLocation(e.location || '');
  if (e.allDay) {
    const days = Math.round((e.end - e.start) / DAY_MS_);
    if (days <= 1) ev.setAllDayDate(e.start);
    else ev.setAllDayDates(e.start, e.end);
  } else {
    ev.setTime(e.start, e.end);
  }
  ev.setTag(TAG_KEY_, e.key);
  ev.setTag(TAG_SIG_, sig);
}

function signatureHash_(e) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, eventSignature_(e), Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}
