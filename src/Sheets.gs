/**
 * Sheets.gs: the spreadsheet tabs.
 *
 *   Dashboard     last run, counts per calendar, problems
 *   Events        every event in range: where it goes and why
 *   ParentSquare  ParentSquare's own posts and what each one replaced
 *   Hidden        events you've taken off the calendars (replaces "Deleted")
 *   Settings      feed links, calendar IDs, options (Config.gs)
 */

/** Release of this file. Menu.gs checks that all six files have the same one (see RELEASE_). */
const RELEASE_SHEETS_ = 5;

const EVENTS_HEADER_ = ['Date', 'Time', 'Event', 'Calendars', 'Status', 'Source', 'Sites', 'Location', 'Details', 'Link', 'Event ID'];
const HIDDEN_HEADER_ = ['Event ID', 'Event', 'Date', 'Hidden on'];
const HEADER_BG_ = '#e8eef6';
const MUTED_ = '#5f6368';

function insertSheet_(name, position, tabColor) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.insertSheet(name, Math.min(position, ss.getNumSheets()));
  if (tabColor) sheet.setTabColor(tabColor);
  return sheet;
}

function sheetNamed_(name, position, tabColor) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name) || insertSheet_(name, position, tabColor);
}

/** Text starting with = + - @ would be read as a formula or number; a leading ' keeps it as text. */
function safeCell_(v) {
  return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v;
}

/** Noon on the event's day, so the date reads the same whatever the sheet's time zone. */
function sheetDate_(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate(), 12);
}

function styleHeaderRow_(sheet, row, width) {
  sheet.getRange(row, 1, 1, width).setFontWeight('bold').setBackground(HEADER_BG_).setVerticalAlignment('middle');
  sheet.setFrozenRows(row);
}

/** Puts this project's tabs first, in order. Leaves the tab you were on selected. */
function arrangeTabs_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const names = ss.getSheets().map(s => s.getName());
  const order = [SHEETS_.dashboard, SHEETS_.events, SHEETS_.parentSquare, SHEETS_.hidden, SHEETS_.settings]
    .filter(n => names.indexOf(n) !== -1);
  if (names.slice(0, order.length).join('\n') === order.join('\n')) return;
  const active = ss.getActiveSheet();
  order.forEach((name, i) => {
    ss.setActiveSheet(ss.getSheetByName(name));
    ss.moveActiveSheet(i + 1);
  });
  if (active) ss.setActiveSheet(active);
}

function setColumnWidths_(sheet, widths) {
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
}

function writeEventsSheet_(rows) {
  const sheet = sheetNamed_(SHEETS_.events, 1, '#34a853');
  const filter = sheet.getFilter();
  if (filter) filter.remove();
  sheet.clear();
  sheet.clearConditionalFormatRules();
  const width = EVENTS_HEADER_.length;
  sheet.getRange(1, 1, 1, width).setValues([EVENTS_HEADER_]);
  if (rows.length) {
    const values = rows.map(r => [
      sheetDate_(r.start), r.when, r.title, r.calendars || '—', r.status, r.source,
      r.sites, r.location, r.description, r.link, r.key,
    ].map(safeCell_));
    const body = sheet.getRange(2, 1, values.length, width);
    sheet.getRange(2, 2, values.length, width - 1).setNumberFormat('@');
    body.setValues(values);
    sheet.getRange(2, 1, values.length, 1).setNumberFormat('ddd, mmm d, yyyy');
    body.setVerticalAlignment('top').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    sheet.getRange(2, 11, values.length, 1).setFontColor(MUTED_);

    const all = sheet.getRange(2, 1, values.length, width);
    const rule = (formula, bg, color) => SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(formula).setBackground(bg).setFontColor(color).setRanges([all]).build();
    sheet.setConditionalFormatRules([
      rule('=$E2="' + STATUS_.hidden + '"', '#f1f3f4', '#9aa0a6'),
      rule('=$E2="' + STATUS_.duplicate + '"', '#f8f9fa', '#80868b'),
      rule('=$F2="' + SOURCE_PARENTSQUARE_ + '"', '#f3e8fd', '#202124'),
    ]);
  }
  styleHeaderRow_(sheet, 1, width);
  setColumnWidths_(sheet, [125, 150, 330, 190, 215, 100, 120, 200, 320, 110, 110]);
  sheet.getRange(1, 1, Math.max(rows.length, 1) + 1, width).createFilter();
}

function writeParentSquareSheet_(plan, checked) {
  const sheet = sheetNamed_(SHEETS_.parentSquare, 2, '#8e44ad');
  sheet.clear();
  const header = ['Date', 'Time', 'ParentSquare post', 'Same event on the website', 'What happened'];
  let intro;
  if (!checked) {
    intro = '⚠ ParentSquare was NOT checked: no ParentSquare feed link is saved. Use Calendar Tools ▸ ' +
      'Set ParentSquare feed link… (or paste the link anywhere on the Settings tab), then sync again.';
  } else if (plan.posts.length) {
    intro = 'ParentSquare\'s own posts with a calendar date. When one matches a website event, the website copy is left off our calendars so ParentSquare doesn\'t show it twice.';
  } else {
    intro = 'ParentSquare was checked: it has no posts of its own with a calendar date in range.';
  }
  sheet.getRange(1, 1).setValue(intro).setFontColor(checked ? MUTED_ : '#c5221f');
  if (checked) {
    sheet.getRange(2, 1).setValue('The ParentSquare feed also had ' + plan.copies +
      ' copies of our own General calendar. Those are ignored.').setFontColor(MUTED_);
  }
  sheet.getRange(3, 1, 1, header.length).setValues([header]);
  if (plan.posts.length) {
    const values = plan.posts.map(p => [
      sheetDate_(p.start),
      timeLabel_(p),
      p.title,
      p.matches.map(e => e.title + ' (' + timeLabel_(e) + ')').join('\n') || '—',
      postOutcome_(p),
    ].map(safeCell_));
    sheet.getRange(4, 2, values.length, header.length - 1).setNumberFormat('@');
    sheet.getRange(4, 1, values.length, header.length).setValues(values)
      .setVerticalAlignment('top').setWrap(true);
    sheet.getRange(4, 1, values.length, 1).setNumberFormat('ddd, mmm d, yyyy');
  }
  styleHeaderRow_(sheet, 3, header.length);
  setColumnWidths_(sheet, [125, 150, 300, 300, 420]);
}

/** After a failed sync, says at the top of the ParentSquare tab that its contents are out of date. */
function markParentSquareTabStale_(message) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS_.parentSquare);
  if (!sheet) return;
  sheet.getRange(1, 1).setValue(safeCell_('⚠ The last sync failed, so this tab is out of date: ' + message))
    .setFontColor('#c5221f');
  sheet.getRange(2, 1).setValue('See the Dashboard tab.').setFontColor('#c5221f');
}

/** The Hidden tab. On first use it takes over the old "Deleted" tab and the IDs in it. */
function hiddenSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEETS_.hidden);
  if (!sheet) {
    sheet = ss.getSheetByName('Deleted');
    if (sheet) sheet.setName(SHEETS_.hidden);
    else sheet = insertSheet_(SHEETS_.hidden, 3, '#9aa0a6');
  }
  const a1 = String(sheet.getRange('A1').getValue()).trim();
  if (a1 !== HIDDEN_HEADER_[0]) {
    if (a1 && a1 !== 'UID') sheet.insertRowBefore(1); // old tab had IDs from row 1
    sheet.getRange(1, 1, 1, HIDDEN_HEADER_.length).setValues([HIDDEN_HEADER_]);
    styleHeaderRow_(sheet, 1, HIDDEN_HEADER_.length);
    sheet.getRange('A:A').setNumberFormat('@');
    setColumnWidths_(sheet, [260, 330, 125, 150]);
    sheet.getRange('F1').setValue('Events listed here stay off every calendar. Delete a row to bring the event back.')
      .setFontColor(MUTED_);
  }
  return sheet;
}

function readHiddenIds_() {
  const sheet = hiddenSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return new Set();
  return new Set(sheet.getRange(2, 1, last - 1, 1).getValues()
    .map(r => String(r[0]).trim()).filter(Boolean));
}

/**
 * summary: { mode, startedAt, finishedAt, fatal, errors[], warnings[],
 *            counts: { website, posts, matched, copies }, calendars: [syncCalendar_ results] }
 */
function writeDashboard_(summary) {
  const sheet = sheetNamed_(SHEETS_.dashboard, 0, '#1a73e8');
  sheet.clear();
  const tz = Session.getScriptTimeZone();
  const preview = summary.mode === 'Preview';
  const autoSync = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'scheduledSync');
  const psSet = !!getParentSquareUrl_();
  const problems = (summary.errors || []).concat(summary.warnings || []);

  let result;
  if (summary.fatal) result = '✗ Failed: ' + summary.fatal;
  else if ((summary.errors || []).length) result = '⚠ Finished with problems (see below)';
  else result = preview ? '✓ Preview ready. No calendars were changed.' : '✓ Finished';

  const rows = [];
  const push = (...cells) => rows.push(cells.concat(['', '', '', '', '']).slice(0, 5));
  push('P94M Calendar Sync');
  push('Website (Edlio) + ParentSquare → Google Calendars');
  push();
  push('Last run', Utilities.formatDate(summary.finishedAt || new Date(), tz, 'EEE, MMM d, yyyy h:mm a') +
    (preview ? '  (preview)' : ''));
  push('Result', result);
  push('Auto-sync', autoSync ? 'On, every hour' : 'Off. Turn on with Calendar Tools ▸ Turn on hourly auto-sync');
  push('ParentSquare duplicate check', psSet ? 'On' : 'Off: ParentSquare feed link not set (Calendar Tools ▸ Set ParentSquare feed link…)');
  push('Version', 'Release ' + (typeof RELEASE_ === 'undefined' ? '?' : RELEASE_));
  const labelRows = [4, 5, 6, 7, 8];
  let sectionRows = [];
  let tableHeaderRow = 0;

  if (summary.counts) {
    push();
    push('Feeds'); sectionRows.push(rows.length);
    push('Website events in range', summary.counts.website);
    push('ParentSquare posts', summary.counts.posts + (summary.counts.posts
      ? ' (' + summary.counts.matched + ' matched a website event)' : ''));
    push('ParentSquare copies of General (ignored)', summary.counts.copies);
    labelRows.push(rows.length - 2, rows.length - 1, rows.length);
  }
  if ((summary.calendars || []).length) {
    push();
    push('Calendars'); sectionRows.push(rows.length);
    push('Calendar', 'Events', preview ? 'Would add' : 'Added', preview ? 'Would change' : 'Changed',
      preview ? 'Would remove' : 'Removed');
    tableHeaderRow = rows.length;
    summary.calendars.forEach(c => {
      if (c.failed) { push(c.calendar, 'Failed: ' + c.failed); return; }
      push(c.calendar, c.events, c.added, c.updated, c.removed + c.cleanedUp);
    });
    const cleaned = summary.calendars.reduce((n, c) => n + (c.cleanedUp || 0), 0);
    if (cleaned) {
      push();
      push((preview ? 'One-time cleanup will remove ' : 'One-time cleanup removed ') + cleaned +
        ' leftover event(s) from the old version of this script (included in Removed).');
    }
  }
  if (problems.length) {
    push();
    push('Problems'); sectionRows.push(rows.length);
    problems.slice(0, 30).forEach(p => push('• ' + p));
    if (problems.length > 30) push('…and ' + (problems.length - 30) + ' more. See Extensions ▸ Apps Script ▸ Executions.');
  }
  push();
  push('How it works'); sectionRows.push(rows.length);
  [
    'Each sync reads the website calendar and ParentSquare, then updates the Google calendars: adds new events, changes edited ones, removes deleted ones.',
    'Sites come from the website\'s categories (P94M @ P15M, …). Events for every site, or for no site, go on General; Clinton events go on General.',
    'ParentSquare imports General and the site calendars. When ParentSquare has its own post for an event, the website copy is left off all of them so families don\'t see it twice. See the ParentSquare tab.',
    'To take an event off the calendars: select its row on the Events tab, then Calendar Tools ▸ Hide selected events.',
    'Events added to these calendars by hand are never touched.',
  ].forEach(t => push('• ' + t));

  sheet.getRange(1, 1, rows.length, 5).setValues(rows.map(r => r.map(safeCell_)));
  sheet.getRange('A1').setFontSize(18).setFontWeight('bold');
  sheet.getRange('A2').setFontColor(MUTED_);
  labelRows.forEach(r => sheet.getRange(r, 1).setFontWeight('bold'));
  sectionRows.forEach(r => sheet.getRange(r, 1).setFontSize(13).setFontWeight('bold'));
  if (tableHeaderRow) sheet.getRange(tableHeaderRow, 1, 1, 5).setFontWeight('bold').setBackground(HEADER_BG_);
  const resultCell = sheet.getRange(5, 2);
  resultCell.setFontWeight('bold').setFontColor(summary.fatal ? '#c5221f' : (summary.errors || []).length ? '#b06000' : '#188038');
  sheet.getRange(1, 2, rows.length, 4).setHorizontalAlignment('left');
  setColumnWidths_(sheet, [300, 110, 110, 110, 110]);
  sheet.setFrozenRows(0);
}
