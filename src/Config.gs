/**
 * Config.gs: settings and their defaults.
 *
 * The defaults below fill in the Settings tab the first time it is created.
 * After that, the Settings tab is what counts.
 *
 * The ParentSquare feed link is NOT here. It contains a personal access
 * token and this repository is public, so it is kept in the script's private
 * Script Properties (Calendar Tools ▸ Set ParentSquare feed link).
 */

/** Release of this file. Menu.gs checks that all six files have the same one (see RELEASE_). */
const RELEASE_CONFIG_ = 3;

const SHEETS_ = {
  dashboard: 'Dashboard',
  events: 'Events',
  parentSquare: 'ParentSquare',
  hidden: 'Hidden',
  settings: 'Settings',
};

const PS_URL_PROPERTY_ = 'PARENTSQUARE_FEED_URL';

const DEFAULTS_ = {
  websiteFeedUrl: 'https://www.p94m.org/apps/events/ical/?id=0&id=10&id=11&id=12&id=13&id=15&id=16&id=17&id=18&id=2&id=3&id=4&id=5&id=6&id=7&id=8&id=9&cb=1776258875739',
  // Also the calendar ParentSquare imports.
  generalCalendarId: 'c_353ce2919b1d1120857c452710ba491a8277be71b0698ae45b8043f55747e7ab@group.calendar.google.com',
  pastDays: 15,
  futureDays: 400,
  matchMinutes: 60,
  siteEventsOnGeneral: false,
  schoolWideOnSiteCalendars: false,
  // category: the site's category on the website (Edlio). code: how titles name the site, e.g. "(15: …)" or "P15M".
  sites: [
    { name: 'P94M @ 15', calendarId: 'c_6665f3ed8ae9f11e136ec32bfdfe320f9b789327600908dd09b71f0a8c88d042@group.calendar.google.com', category: 'P94M @ P15M', code: '15' },
    { name: 'P94M @ 51', calendarId: 'c_81d022231dcdc498837559491ea1e8650bf6cb3883afd0d90ad66e9395fcf47e@group.calendar.google.com', category: 'P94M @ P51M', code: '51' },
    { name: 'P94M @ 188', calendarId: 'c_8d1d813ce64be365ea40d62f2172ee1b10d3da4ab368321db590379e5ec2f197@group.calendar.google.com', category: 'P94M @ P188M', code: '188' },
    { name: 'P94M @ 276', calendarId: 'c_49186aee7b428d2b9360c27b7cf74fbdee073148a27505ea7be9e922532a105b@group.calendar.google.com', category: 'P94M @ P276M', code: '276' },
    { name: 'P94M @ 281', calendarId: 'c_1cdc1264af996ee5ae67b754276231b857eb064c8606c8480d281cc4573a6201@group.calendar.google.com', category: 'P94M @ P281M', code: '281' },
    { name: 'P94M @ 340', calendarId: 'c_781f45f6c74eef0e4a440a3ad871c3142db4722c54e1ea13a818758d04d0f353@group.calendar.google.com', category: 'P94M @ P340M', code: '340' },
    { name: 'P94M @ 361', calendarId: 'c_f96fb8b4ca70254f12d9a1681a51223484c521bd3fd3a7497f4a2d977c28abe4@group.calendar.google.com', category: 'P94M @ P361M', code: '361' },
    { name: 'P94M @ 397', calendarId: 'c_e97a7b63a15888222b7ab6f674410c28d97f7e7fa6a08a19001b24a1fe5b0739@group.calendar.google.com', category: 'P94M @ P397M', code: '397' },
    // No calendar of its own: Clinton events go on General.
    { name: 'Clinton', calendarId: '', category: 'P94M @ Clinton High School', code: 'clinton' },
  ],
};

/** The calendars the old version of this script managed (see CalendarSync.gs). */
const LEGACY_CALENDAR_IDS_ = [DEFAULTS_.generalCalendarId]
  .concat(DEFAULTS_.sites.map(s => s.calendarId).filter(Boolean));

/** Rows of the Settings tab's first table, in order. */
const SETTING_ROWS_ = [
  { key: 'websiteFeedUrl', label: 'Website (Edlio) feed', type: 'text',
    help: 'The p94m.org calendar feed. webcal:// links work too.' },
  { key: 'parentSquare', label: 'ParentSquare feed', type: 'status',
    help: 'Use Calendar Tools ▸ Set ParentSquare feed link, or paste the link anywhere on this tab: at the next sync it is moved into the script\'s private storage and removed from the sheet.' },
  { key: 'generalCalendarId', label: 'General calendar ID', type: 'text',
    help: 'The calendar ParentSquare imports. School-wide and unassigned events go here.' },
  { key: 'pastDays', label: 'Days of past events to keep in sync', type: 'number',
    help: 'Older events are left as they are.' },
  { key: 'futureDays', label: 'Days ahead to sync', type: 'number', help: '' },
  { key: 'matchMinutes', label: 'ParentSquare match: start times within (minutes)', type: 'number',
    help: 'A ParentSquare post and a website event on the same day, with similar titles and start times this close, count as the same event.' },
  { key: 'siteEventsOnGeneral', label: 'Also put site events on General', type: 'boolean',
    help: 'Off: an event for some sites goes only on those sites\' calendars.' },
  { key: 'schoolWideOnSiteCalendars', label: 'Also put school-wide events on site calendars', type: 'boolean',
    help: 'Off: an event for every site goes only on General.' },
];

const SETTINGS_HEADER_ = ['Setting', 'Value', 'Notes'];
const SITES_HEADER_ = ['Site', 'Calendar ID', 'Website category', 'Title code'];

/** Reads the Settings tab (creating it from the defaults if needed). */
function readConfig_() {
  const sheet = settingsSheet_();
  const values = sheet.getDataRange().getValues();
  const config = JSON.parse(JSON.stringify(DEFAULTS_));
  const settingsAt = values.findIndex(r => String(r[0]).trim() === SETTINGS_HEADER_[0] && String(r[1]).trim() === SETTINGS_HEADER_[1]);
  const sitesAt = values.findIndex(r => String(r[0]).trim() === SITES_HEADER_[0] && String(r[1]).trim() === SITES_HEADER_[1]);

  captureParentSquareLink_(sheet, values);

  if (settingsAt >= 0) {
    for (let i = settingsAt + 1; i < values.length && String(values[i][0]).trim(); i++) {
      const row = SETTING_ROWS_.find(s => s.label === String(values[i][0]).trim());
      if (!row || row.type === 'status') continue;
      const v = values[i][1];
      if (row.type === 'number') {
        const n = parseInt(v, 10);
        if (n >= 0) config[row.key] = n;
      } else if (row.type === 'boolean') {
        config[row.key] = v === true || String(v).toUpperCase() === 'TRUE';
      } else if (String(v).trim()) {
        config[row.key] = String(v).trim();
      }
    }
  }
  if (sitesAt >= 0) {
    const sites = [];
    for (let i = sitesAt + 1; i < values.length && String(values[i][0]).trim(); i++) {
      sites.push({
        name: String(values[i][0]).trim(),
        calendarId: String(values[i][1]).trim(),
        category: String(values[i][2]).trim(),
        code: String(values[i][3]).trim(),
      });
    }
    config.sites = sites;
  }
  if (!config.generalCalendarId) throw new Error('The General calendar ID on the Settings tab is empty.');
  updateParentSquareStatus_();
  return config;
}

function getParentSquareUrl_() {
  return PropertiesService.getScriptProperties().getProperty(PS_URL_PROPERTY_) || '';
}

const PS_LINK_PATTERN_ = /(?:(?:webcal|https?):\/\/)?(?:[a-z0-9-]+\.)*parentsquare\.com\/[^\s"'<>]+/i;

/**
 * The ParentSquare feed link found in `value` (webcal://, https:// or no
 * scheme; surrounding text is ignored), or '' if there is none.
 */
function normalizeParentSquareLink_(value) {
  const m = String(value || '').match(PS_LINK_PATTERN_);
  if (!m) return '';
  const link = m[0].replace(/[.,;:)\]]+$/, '');
  return /^(webcal|https?):\/\//i.test(link) ? link : 'https://' + link;
}

/**
 * A ParentSquare link typed or pasted anywhere on the Settings tab is saved
 * in Script Properties and removed from the sheet. Returns true if one was found.
 */
function captureParentSquareLink_(sheet, values) {
  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[r].length; c++) {
      const text = String(values[r][c]);
      const m = text.match(PS_LINK_PATTERN_);
      const link = m && normalizeParentSquareLink_(text);
      if (!link) continue;
      PropertiesService.getScriptProperties().setProperty(PS_URL_PROPERTY_, link);
      const rest = text.replace(m[0], '').trim();
      values[r][c] = rest ? text.replace(m[0], '(saved privately)') : '';
      sheet.getRange(r + 1, c + 1).setValue(safeCell_(values[r][c]));
      return true;
    }
  }
  return false;
}

function settingsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const existing = ss.getSheetByName(SHEETS_.settings);
  if (existing) return existing;
  const sheet = insertSheet_(SHEETS_.settings, 4, '#5f6368');
  const d = DEFAULTS_;
  const rows = [['Settings', '', ''], ['Changes apply at the next sync.', '', ''], SETTINGS_HEADER_];
  SETTING_ROWS_.forEach(s => rows.push([s.label, s.type === 'status' ? '' : d[s.key], s.help]));
  const firstSettingRow = 4;
  sheet.getRange(1, 1, rows.length, 3).setValues(rows.map(r => r.map(safeCell_)));
  SETTING_ROWS_.forEach((s, i) => {
    if (s.type === 'boolean') sheet.getRange(firstSettingRow + i, 2).insertCheckboxes().setValue(d[s.key]);
  });

  const sitesTitleRow = rows.length + 2;
  sheet.getRange(sitesTitleRow, 1, 2, 4).setValues([
    ['Sites', 'Leave Calendar ID blank to send that site\'s events to General.', '', ''],
    SITES_HEADER_,
  ]);
  const siteRows = d.sites.map(s => [s.name, s.calendarId, s.category, s.code]);
  sheet.getRange(sitesTitleRow + 2, 1, siteRows.length, 4).setNumberFormat('@').setValues(siteRows);
  sheet.getRange(sitesTitleRow + 3 + siteRows.length, 1, 3, 1).setValues([
    ['Website category: the site\'s category name on the website (Edlio), exactly as spelled there.'],
    ['Title code: how event titles name the site, e.g. 15 matches "(15: Grades 3-5)", "P15M" and "@ 15". Used only when an event has no site category.'],
    ['An event tagged for every site that has a calendar counts as school-wide and goes on General.'],
  ]).setFontColor('#5f6368');

  sheet.getRange('A1').setFontSize(16).setFontWeight('bold');
  sheet.getRange('A2').setFontColor('#5f6368');
  sheet.getRange(sitesTitleRow, 1).setFontSize(13).setFontWeight('bold');
  sheet.getRange(sitesTitleRow, 2).setFontColor('#5f6368');
  [3, sitesTitleRow + 1].forEach(r => sheet.getRange(r, 1, 1, r === 3 ? 3 : 4)
    .setFontWeight('bold').setBackground('#e8eef6'));
  sheet.getRange(firstSettingRow, 1, SETTING_ROWS_.length, 1).setFontWeight('bold');
  sheet.getRange(firstSettingRow, 3, SETTING_ROWS_.length, 1).setFontColor('#5f6368').setWrap(true);
  sheet.setColumnWidth(1, 300);
  sheet.setColumnWidth(2, 330);
  sheet.setColumnWidth(3, 260);
  sheet.setColumnWidth(4, 110);
  sheet.setFrozenRows(0);
  updateParentSquareStatus_();
  return sheet;
}

/** Shows on the Settings tab whether a ParentSquare link is saved (never the link itself). */
function updateParentSquareStatus_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS_.settings);
  if (!sheet) return;
  const label = SETTING_ROWS_.find(s => s.key === 'parentSquare').label;
  const values = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  const row = values.findIndex(r => String(r[0]).trim() === label);
  if (row < 0) return;
  const saved = !!getParentSquareUrl_();
  const help = SETTING_ROWS_.find(s => s.key === 'parentSquare').help;
  sheet.getRange(row + 1, 3).setValue(help);
  sheet.getRange(row + 1, 2)
    .setValue(saved ? '✓ Saved' : 'Not set: duplicates are not checked')
    .setFontColor(saved ? '#188038' : '#c5221f');
}
