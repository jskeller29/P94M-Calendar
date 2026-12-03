'use strict';
// Upgrading the way it happened on Dec 2, 2026: the new code synced before
// the ParentSquare link was given to the script (subscribing to the feed in
// Google Calendar doesn't do that). Sync now now asks for the link; a link
// pasted anywhere on the Settings tab also works.
// Run: node tests/upgrade-path-test.js
const assert = require('assert');
const { loadSources, fixture, freezeNow, test, done } = require('./helpers');
const { installMocks, seedFromOldVersion } = require('./apps-script-mock');

freezeNow();
const env = installMocks({ 'www.p94m.org': fixture('website.ics'), 'parentsquare.com': fixture('parentsquare.ics') });
console.error = () => {};
loadSources(['Config.gs', 'Ics.gs', 'Events.gs', 'CalendarSync.gs', 'Sheets.gs', 'Menu.gs']);
const general = seedFromOldVersion(env, fixture('general.ics'));
const ss = env.ss;
const has = id => general.events.some(e => e.id === id);
const STRESS_FREE = 'ltm0rk3fs79kfrbqehjbq2l8kk'; // website copy of ParentSquare's "District 75 Stress Free Saturday"
const IEP = '4na1solmlpr1atnqgmgsg0p848'; // website copy of ParentSquare's IEP workshop (today, already over)
const LINK = 'webcal://parentsquare.com/schools/47541/users/someone/calendar.ics';

test('an hourly run with no link: syncs, but says ParentSquare was NOT checked', () => {
  scheduledSync();
  const tab = ss.getSheetByName('ParentSquare').text();
  assert.ok(/ParentSquare was NOT checked: no ParentSquare feed link is saved/.test(tab), tab);
  assert.ok(/duplicate check \| Off/.test(ss.getSheetByName('Dashboard').text()));
  assert.ok(has(STRESS_FREE) && has(IEP), 'duplicates still on General');
});

test('Sync now asks for the missing link; Cancel syncs nothing', () => {
  env.ui.promptAnswer = { button: 'CANCEL', text: '' };
  const before = general.writes;
  syncNow();
  assert.strictEqual(general.writes, before);
  assert.strictEqual(env.ss.toasts.pop(), 'Sync cancelled.');
});

test('Sync now: a wrong link (e.g. the Google one) is refused and nothing syncs', () => {
  env.ui.promptAnswer = { button: 'OK', text: 'https://calendar.google.com/calendar/ical/c_353ce%40group.calendar.google.com/public/basic.ics' };
  syncNow();
  assert.ok(/isn't a ParentSquare calendar link/.test(env.ui.alerts.pop()));
  assert.strictEqual(env.props.PARENTSQUARE_FEED_URL, undefined);
});

test('Sync now: the link pasted into the prompt is saved and the duplicates come off General', () => {
  env.ui.promptAnswer = { button: 'OK', text: LINK };
  syncNow();
  assert.strictEqual(env.props.PARENTSQUARE_FEED_URL, LINK);
  assert.ok(!has(STRESS_FREE), 'Stress Free Saturdays removed');
  assert.ok(!has(IEP), 'IEP workshop removed, even though it is already over');
  const tab = ss.getSheetByName('ParentSquare').text();
  assert.strictEqual((tab.match(/Website copy left off General,/g) || []).length, 2, tab);
  const row = ss.getSheetByName('Dashboard').data.find(r => r[0] === 'General');
  assert.strictEqual(row[4], 2, 'General: 2 removed');
  const settings = ss.getSheetByName('Settings');
  assert.strictEqual(settings.data.find(r => r[0] === 'ParentSquare feed')[1], '✓ Saved');
  assert.ok(settings.text().indexOf('parentsquare.com/schools') === -1, 'link not in the sheet');
});

test('with the link saved, Sync now doesn\'t ask again', () => {
  env.ui.promptAnswer = { button: 'CANCEL', text: '' };
  const toasts = env.ss.toasts.length;
  syncNow();
  assert.ok(env.ss.toasts.slice(toasts).indexOf('Sync cancelled.') === -1);
});

test('a link pasted into any other cell of the Settings tab is picked up too', () => {
  delete env.props.PARENTSQUARE_FEED_URL;
  const settings = ss.getSheetByName('Settings');
  const notesRow = settings.data.findIndex(r => r[0] === 'ParentSquare feed') + 1;
  settings.getRange(notesRow, 3).setValue('ParentSquare link: ' + LINK + '.'); // the Notes column, with text around it
  syncNow();
  assert.strictEqual(env.props.PARENTSQUARE_FEED_URL, LINK);
  assert.ok(settings.text().indexOf('parentsquare.com/schools') === -1, 'link removed from the sheet');
  const elsewhere = ss.getSheetByName('Settings').getLastRow() + 2;
  delete env.props.PARENTSQUARE_FEED_URL;
  settings.getRange(elsewhere, 1).setValue(LINK); // below everything else
  syncNow();
  assert.strictEqual(env.props.PARENTSQUARE_FEED_URL, LINK);
  assert.strictEqual(settings.getRange(elsewhere, 1).getValue(), '');
  assert.ok(/duplicate check \| On/.test(ss.getSheetByName('Dashboard').text()));
});

test('links are found with or without webcal:// or https://, ignoring text around them', () => {
  assert.strictEqual(normalizeParentSquareLink_('parentsquare.com/schools/1/users/x/calendar.ics'),
    'https://parentsquare.com/schools/1/users/x/calendar.ics');
  assert.strictEqual(normalizeParentSquareLink_('this is the link: ' + LINK + ', thanks'), LINK);
  assert.strictEqual(normalizeParentSquareLink_('https://example.com/calendar.ics'), '');
  assert.strictEqual(normalizeParentSquareLink_('https://calendar.google.com/calendar/ical/c_353ce%40group.calendar.google.com/public/basic.ics'), '');
  assert.strictEqual(normalizeParentSquareLink_('✓ Saved'), '');
});

test('a Google Sheets error while writing a tab is retried, and never undoes a calendar sync', () => {
  const real = writeEventsSheet_;
  const sheetsError = () => new Error('Service Spreadsheets failed while accessing document with id 1abc.');
  try {
    let calls = 0;
    globalThis.writeEventsSheet_ = rows => { if (++calls === 1) throw sheetsError(); return real(rows); };
    syncNow();
    assert.strictEqual(calls, 2, 'retried once');
    assert.ok(/Result \| ✓ Finished/.test(ss.getSheetByName('Dashboard').text()));

    globalThis.writeEventsSheet_ = () => { throw sheetsError(); };
    delete general.events.find(e => e.id !== STRESS_FREE && e.getTag('p94mKey'));
    const before = general.writes;
    syncNow();
    const dash = ss.getSheetByName('Dashboard').text();
    assert.ok(/Finished with problems/.test(dash), dash);
    assert.ok(/The Events tab could not be updated: Service Spreadsheets failed.*the calendars were updated/.test(dash), dash);
    assert.strictEqual(env.ui.alerts.filter(a => /sync failed/i.test(a)).length, 0, 'no failure alert');
    assert.ok(general.writes >= before);
  } finally {
    globalThis.writeEventsSheet_ = real;
  }
});

test('all six files are the same release, and the Dashboard shows it', () => {
  assert.deepStrictEqual(outdatedFiles_(), []);
  assert.deepStrictEqual(outdatedFiles_(Object.assign({}, FILE_RELEASES_, { Config: 0, CalendarSync: 2 })),
    ['Config.gs', 'CalendarSync.gs']);
  assert.ok(new RegExp('Version \\| Release ' + RELEASE_).test(ss.getSheetByName('Dashboard').text()));
});

done();
