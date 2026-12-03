/**
 * Menu.gs: the Calendar Tools menu and the sync run itself.
 */

/**
 * The code's release, shown on the Dashboard. Every other file declares its
 * own (RELEASE_CONFIG_, ...), and FILE_RELEASES_ lists the release each one
 * must have. The project is updated by pasting files into the Apps Script
 * editor, so this catches a file that was missed. When a file changes, bump
 * its RELEASE_… constant, its entry here, and RELEASE_.
 */
const RELEASE_ = 5;
const FILE_RELEASES_ = { Config: 3, Ics: 3, Events: 4, CalendarSync: 3, Sheets: 5 };

/** Files that aren't the release this Menu.gs expects, e.g. ["Config.gs"]. */
function outdatedFiles_(releases) {
  const found = releases || {
    Config: typeof RELEASE_CONFIG_ === 'undefined' ? 0 : RELEASE_CONFIG_,
    Ics: typeof RELEASE_ICS_ === 'undefined' ? 0 : RELEASE_ICS_,
    Events: typeof RELEASE_EVENTS_ === 'undefined' ? 0 : RELEASE_EVENTS_,
    CalendarSync: typeof RELEASE_CALENDAR_SYNC_ === 'undefined' ? 0 : RELEASE_CALENDAR_SYNC_,
    Sheets: typeof RELEASE_SHEETS_ === 'undefined' ? 0 : RELEASE_SHEETS_,
  };
  return Object.keys(FILE_RELEASES_).filter(f => found[f] !== FILE_RELEASES_[f]).map(f => f + '.gs');
}

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Calendar Tools')
    .addItem('Sync now', 'syncNow')
    .addItem('Preview (no calendar changes)', 'previewSync')
    .addSeparator()
    .addItem('Hide selected events', 'hideSelectedEvents')
    .addSeparator()
    .addItem('Set ParentSquare feed link…', 'setParentSquareLink')
    .addItem('Check ParentSquare link', 'checkParentSquareLink')
    .addSeparator()
    .addItem('Turn on hourly auto-sync', 'turnOnAutoSync')
    .addItem('Turn off auto-sync', 'turnOffAutoSync')
    .addSeparator()
    .addSubMenu(ui.createMenu('Settings')
      .addItem('Open Settings tab', 'openSettings')
      .addItem('Delete old tabs from the previous version…', 'deleteOldTabs'))
    .addToUi();
}

function syncNow() {
  if (askForParentSquareLinkIfMissing_()) runSync_({ preview: false, interactive: true });
}
function previewSync() {
  if (askForParentSquareLinkIfMissing_()) runSync_({ preview: true, interactive: true });
}

/**
 * Before a sync started from the menu: if no ParentSquare link is saved, ask
 * for it. Returns false if the sync should not go ahead.
 */
function askForParentSquareLinkIfMissing_() {
  if (getParentSquareUrl_()) return true;
  try { readConfig_(); } catch (err) { /* reported by the sync itself */ } // picks up a link pasted on Settings
  if (getParentSquareUrl_()) return true;
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt('ParentSquare link needed',
    'To stop ParentSquare showing events twice, the script reads ParentSquare\'s calendar feed. It needs the ' +
    'link once. (Subscribing to it in Google Calendar doesn\'t give it to the script.)\n\n' +
    'Paste the ParentSquare calendar link: webcal://parentsquare.com/schools/…/calendar.ics',
    ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) {
    toast_('Sync cancelled.', 5);
    return false;
  }
  const url = normalizeParentSquareLink_(response.getResponseText());
  if (!url) {
    ui.alert('ParentSquare link needed', 'That isn\'t a ParentSquare calendar link (it should contain ' +
      'parentsquare.com/). Nothing was synced.', ui.ButtonSet.OK);
    return false;
  }
  PropertiesService.getScriptProperties().setProperty(PS_URL_PROPERTY_, url);
  updateParentSquareStatus_();
  return true;
}
/**
 * Google Sheets sometimes refuses a call for a moment ("Service Spreadsheets
 * failed while accessing document …"). Tries fn up to three times, pausing
 * in between. `what` names the step in the error if every try fails.
 */
function withSheetRetry_(what, fn) {
  const pauses = [2000, 6000];
  for (let attempt = 0; ; attempt++) {
    try {
      return fn();
    } catch (err) {
      if (attempt >= pauses.length) throw new Error(what + ': ' + err.message);
      Utilities.sleep(pauses[attempt]);
      try { SpreadsheetApp.flush(); } catch (e) { /* only a nudge */ }
    }
  }
}

/** Run by the hourly trigger. */
function scheduledSync() { runSync_({ preview: false, interactive: false }); }

function runSync_(opts) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15 * 1000)) {
    notify_(opts, 'A sync is already running. Try again in a minute.');
    return;
  }
  const summary = { mode: opts.preview ? 'Preview' : 'Sync', startedAt: new Date(), errors: [], warnings: [], calendars: [] };
  try {
    toast_(opts.preview ? 'Building a preview…' : 'Syncing calendars…', -1);
    const outdated = outdatedFiles_();
    if (outdated.length) {
      throw new Error('Out of date: ' + outdated.join(', ') + '. Nothing was changed. In Extensions ▸ Apps Script, ' +
        'replace all six files (Config, Ics, Events, CalendarSync, Sheets, Menu) with the latest versions from GitHub.');
    }
    // Old triggers would fail every hour now that their functions are gone.
    if (removeTriggersFor_(OLD_TRIGGER_FUNCTIONS_)) {
      summary.warnings.push('Removed a scheduled run left from the previous version. Use Calendar Tools ▸ Turn on hourly auto-sync to schedule syncs again.');
    }
    const config = withSheetRetry_('Could not read the Settings tab', readConfig_);
    const tz = Session.getScriptTimeZone();
    if (tz !== 'America/New_York') {
      summary.warnings.push('The script\'s time zone is ' + tz + ', not America/New_York, so event times may be off. ' +
        'Fix it in Extensions ▸ Apps Script ▸ Project Settings ▸ Time zone.');
    }
    const window = syncWindow_(config, summary.startedAt);

    const websiteVevents = parseIcs_(fetchIcs_(config.websiteFeedUrl, 'website'));
    if (!websiteVevents.length) {
      throw new Error('The website feed came back empty, so nothing was changed. Check the feed link on the Settings tab.');
    }
    // If ParentSquare can't be read the whole sync stops: going ahead without it
    // would put the duplicates back on General until the next run.
    const psUrl = getParentSquareUrl_();
    const psVevents = psUrl ? parseIcs_(fetchIcs_(psUrl, 'ParentSquare')) : [];
    if (psUrl && !psVevents.length) {
      throw new Error('The ParentSquare feed came back with no events at all. It normally lists our General ' +
        'calendar\'s events too, so something is wrong. Nothing was changed. ' +
        'Calendar Tools ▸ Check ParentSquare link shows what ParentSquare sent.');
    }
    if (!psUrl) {
      summary.warnings.push('The ParentSquare feed link isn\'t set, so ParentSquare duplicates are not being removed. ' +
        'Set it with Calendar Tools ▸ Set ParentSquare feed link.');
    }

    const plan = planSync_({
      websiteVevents: websiteVevents,
      psVevents: psVevents,
      config: config,
      window: window,
      hiddenIds: withSheetRetry_('Could not read the Hidden tab', readHiddenIds_),
    });

    calendarTargets_(config).forEach(target => {
      const desired = [];
      target.names.forEach(name => (plan.calendars[name] || []).forEach(e => desired.push(e)));
      try {
        const r = syncCalendar_(target, desired, window, opts.preview);
        summary.calendars.push(r);
        r.errors.forEach(msg => summary.errors.push(r.calendar + ': ' + msg));
      } catch (err) {
        summary.calendars.push({ calendar: target.names.join(' + '), failed: err.message });
        summary.errors.push(err.message);
      }
    });

    // The calendars are done at this point, so a tab that can't be written is
    // a problem to report, not a failed sync.
    [
      ['The Events tab could not be updated', () => writeEventsSheet_(plan.rows)],
      ['The ParentSquare tab could not be updated', () => writeParentSquareSheet_(plan, !!psUrl)],
    ].forEach(([what, write]) => {
      try {
        withSheetRetry_(what, write);
      } catch (err) {
        summary.errors.push(err.message + ' (the calendars were updated). It will be rewritten at the next sync.');
      }
    });
    summary.counts = {
      website: plan.website.length,
      posts: plan.posts.length,
      matched: plan.posts.filter(p => p.matches.length).length,
      copies: plan.copies,
    };
  } catch (err) {
    summary.fatal = err.message;
    console.error(err.stack || err);
    try { markParentSquareTabStale_(err.message); } catch (e) { /* Sheets.gs older than release 4 */ }
  } finally {
    summary.finishedAt = new Date();
    try {
      withSheetRetry_('Could not write the Dashboard', () => writeDashboard_(summary));
      arrangeTabs_();
    } catch (err) {
      console.error('Could not write the Dashboard: ' + err);
    }
    lock.releaseLock();
  }

  if (summary.fatal) {
    toast_('Sync failed. See the Dashboard tab.', 10);
    if (opts.interactive) {
      SpreadsheetApp.getUi().alert('Calendar sync failed', summary.fatal, SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    throw new Error(summary.fatal); // Google emails the owner when a scheduled run fails
  }
  const msg = opts.preview
    ? 'Preview ready. Nothing was changed. See the Dashboard and Events tabs.'
    : (summary.errors.length ? 'Finished with problems. See the Dashboard tab.' : 'Calendars are up to date.');
  toast_(msg, 8);
}

function hideSelectedEvents() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== SHEETS_.events) {
    ui.alert('Hide events', 'Go to the Events tab, select the rows of the events to hide, then choose this again.', ui.ButtonSet.OK);
    return;
  }
  const rowNumbers = [];
  const list = sheet.getActiveRangeList();
  (list ? list.getRanges() : [sheet.getActiveRange()]).forEach(range => {
    for (let r = range.getRow(); r <= range.getLastRow(); r++) {
      if (r > 1 && rowNumbers.indexOf(r) === -1) rowNumbers.push(r);
    }
  });
  if (!rowNumbers.length) {
    ui.alert('Hide events', 'Select one or more event rows first (not the header).', ui.ButtonSet.OK);
    return;
  }
  const data = sheet.getDataRange().getValues();
  const header = data[0];
  const col = name => header.indexOf(name);
  const hidden = hiddenSheet_();
  const already = readHiddenIds_();
  const add = [];
  rowNumbers.sort((a, b) => a - b).forEach(r => {
    const row = data[r - 1];
    if (!row) return;
    const id = String(row[col('Event ID')]).trim();
    if (!id || already.has(id)) return;
    already.add(id);
    add.push([id, row[col('Event')], row[col('Date')], new Date()].map(safeCell_));
  });
  if (add.length) {
    const start = hidden.getLastRow() + 1;
    hidden.getRange(start, 1, add.length, 4).setValues(add);
    hidden.getRange(start, 3, add.length, 1).setNumberFormat('ddd, mmm d, yyyy');
    hidden.getRange(start, 4, add.length, 1).setNumberFormat('mmm d, yyyy h:mm am/pm');
  }
  ui.alert('Hide events',
    add.length
      ? add.length + ' event(s) added to the Hidden tab. They come off the calendars at the next sync.\n\n' +
        'To bring one back, delete its row on the Hidden tab.'
      : 'Those events are already hidden.',
    ui.ButtonSet.OK);
}

function turnOnAutoSync() {
  removeSyncTriggers_();
  ScriptApp.newTrigger('scheduledSync').timeBased().everyHours(1).create();
  SpreadsheetApp.getUi().alert('Auto-sync is on', 'The calendars will sync every hour. ' +
    'If a scheduled sync fails, Google emails you and the Dashboard tab says why.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function turnOffAutoSync() {
  const removed = removeSyncTriggers_();
  SpreadsheetApp.getUi().alert('Auto-sync is off',
    removed ? 'Scheduled syncs are turned off. Use Calendar Tools ▸ Sync now when needed.' : 'Auto-sync was not on.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

/** Functions from the previous version that old triggers may still call. */
const OLD_TRIGGER_FUNCTIONS_ = ['syncAllCalendars', 'parseICS_to_OUTPUT', 'distributeToSites'];

/** Removes the hourly trigger and any left from the previous version. Returns how many were removed. */
function removeSyncTriggers_() {
  return removeTriggersFor_(['scheduledSync'].concat(OLD_TRIGGER_FUNCTIONS_));
}

function removeTriggersFor_(functionNames) {
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach(t => {
    if (functionNames.indexOf(t.getHandlerFunction()) !== -1) {
      ScriptApp.deleteTrigger(t);
      removed++;
    }
  });
  return removed;
}

function openSettings() {
  settingsSheet_().activate();
}

function setParentSquareLink() {
  const ui = SpreadsheetApp.getUi();
  const saved = !!getParentSquareUrl_();
  const response = ui.prompt('ParentSquare feed link',
    'Paste the ParentSquare calendar link (webcal://parentsquare.com/…/calendar.ics).\n' +
    'It is stored privately in the script, not in this sheet.' +
    (saved ? '\n\nA link is already saved. A new one replaces it; leave this empty and click OK to remove it.' : ''),
    ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const typed = response.getResponseText().trim();
  const url = normalizeParentSquareLink_(typed);
  const props = PropertiesService.getScriptProperties();
  if (!typed) {
    if (saved) props.deleteProperty(PS_URL_PROPERTY_);
  } else if (!url) {
    ui.alert('That doesn\'t look like a ParentSquare calendar link (it should contain parentsquare.com/). Nothing was changed.');
    return;
  } else {
    props.setProperty(PS_URL_PROPERTY_, url);
  }
  settingsSheet_();
  updateParentSquareStatus_();
  ui.alert(url ? 'Saved. Use Calendar Tools ▸ Check ParentSquare link to test it, then Sync now.' : 'Removed.');
}

/** Downloads the saved ParentSquare feed and says what's in it. */
function checkParentSquareLink() {
  const ui = SpreadsheetApp.getUi();
  const url = getParentSquareUrl_();
  if (!url) {
    ui.alert('Check ParentSquare link', 'No ParentSquare link is saved. Paste it into the "ParentSquare feed" row ' +
      'on the Settings tab, or use Calendar Tools ▸ Set ParentSquare feed link.', ui.ButtonSet.OK);
    return;
  }
  let text;
  try {
    text = fetchIcs_(url, 'ParentSquare');
  } catch (err) {
    ui.alert('Check ParentSquare link', 'The saved link didn\'t work.\n\n' + err.message, ui.ButtonSet.OK);
    return;
  }
  const config = withSheetRetry_('Could not read the Settings tab', readConfig_);
  const all = expandEvents_(parseIcs_(text), syncWindow_(config, new Date()), SOURCE_PARENTSQUARE_);
  const posts = all.filter(isParentSquarePost_);
  const tz = Session.getScriptTimeZone();
  const lines = [
    'The link works. In the sync range, ParentSquare\'s feed has:',
    '',
    '• ' + posts.length + ' ParentSquare post(s) with a calendar date' + (posts.length ? ':' : ''),
  ];
  posts.slice(0, 15).forEach(p => lines.push('     ' + Utilities.formatDate(p.start, tz, 'EEE MMM d') + ', ' +
    timeLabel_(p) + ': ' + p.title));
  lines.push('• ' + (all.length - posts.length) + ' copies of our General calendar (ignored)');
  if (!all.length) lines.push('', 'No events at all is unusual: the feed normally includes our General calendar\'s events.');
  ui.alert('Check ParentSquare link', lines.join('\n'), ui.ButtonSet.OK);
}

/** Removes the tabs the previous version used (OUTPUT and one per site). */
function deleteOldTabs() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ours = Object.keys(SHEETS_).map(k => SHEETS_[k]);
  const names = ['OUTPUT', 'General / Unassigned'].concat(DEFAULTS_.sites.map(s => s.name));
  const found = names.filter(n => ours.indexOf(n) === -1).map(n => ss.getSheetByName(n)).filter(Boolean);
  if (!found.length) {
    ui.alert('There are no old tabs to delete.');
    return;
  }
  const answer = ui.alert('Delete old tabs?',
    'These tabs were used by the previous version and are no longer needed:\n\n' +
    found.map(s => '• ' + s.getName()).join('\n') +
    '\n\nThe Events tab now shows every event and which calendar it goes on. Delete them?',
    ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;
  found.forEach(s => ss.deleteSheet(s));
  ui.alert(found.length + ' tab(s) deleted.');
}

function toast_(message, seconds) {
  try { SpreadsheetApp.getActiveSpreadsheet().toast(message, 'Calendar Tools', seconds); } catch (err) { /* no UI */ }
}

function notify_(opts, message) {
  if (opts.interactive) SpreadsheetApp.getUi().alert(message);
  else console.log(message);
}
