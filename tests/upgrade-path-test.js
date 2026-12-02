'use strict';
// Upgrading the way it happened on Dec 2, 2026: the new code is pasted in and
// synced once before the ParentSquare link is saved, then the link is pasted
// straight into the Settings tab and synced again.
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

test('first sync with no link: works, but the ParentSquare tab says it was NOT checked', () => {
  syncNow();
  const tab = ss.getSheetByName('ParentSquare').text();
  assert.ok(/ParentSquare was NOT checked: no ParentSquare feed link is saved/.test(tab), tab);
  assert.ok(/duplicate check \| Off/.test(ss.getSheetByName('Dashboard').text()));
  assert.ok(has(STRESS_FREE) && has(IEP), 'duplicates still on General');
});

test('a link pasted into the Settings tab is saved privately and used', () => {
  const settings = ss.getSheetByName('Settings');
  const row = settings.data.findIndex(r => r[0] === 'ParentSquare feed') + 1;
  assert.strictEqual(settings.data[row - 1][1], 'Not set: duplicates are not checked');
  settings.getRange(row, 2).setValue(LINK);
  syncNow();
  assert.strictEqual(env.props.PARENTSQUARE_FEED_URL, LINK);
  assert.strictEqual(settings.data[row - 1][1], '✓ Saved');
  assert.ok(settings.text().indexOf('parentsquare.com/schools') === -1, 'link no longer visible in the sheet');
});

test('...and the second sync removes both duplicates from General', () => {
  assert.ok(!has(STRESS_FREE), 'Stress Free Saturdays removed');
  assert.ok(!has(IEP), 'IEP workshop removed, even though it is already over');
  const tab = ss.getSheetByName('ParentSquare').text();
  assert.strictEqual((tab.match(/Website copy left off General/g) || []).length, 2, tab);
  assert.ok(/Removed\n?/.test(ss.getSheetByName('Dashboard').text()));
  const row = ss.getSheetByName('Dashboard').data.find(r => r[0] === 'General');
  assert.strictEqual(row[4], 2, 'General: 2 removed');
});

test('a link pasted without webcal:// or https:// also works', () => {
  assert.strictEqual(normalizeParentSquareLink_('parentsquare.com/schools/1/users/x/calendar.ics'),
    'https://parentsquare.com/schools/1/users/x/calendar.ics');
  assert.strictEqual(normalizeParentSquareLink_('https://example.com/calendar.ics'), '');
  assert.strictEqual(normalizeParentSquareLink_('✓ Saved'), '');
});

done();
