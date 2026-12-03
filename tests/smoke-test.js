'use strict';
// End-to-end test of the menu functions against mock Apps Script services.
// The General calendar starts with its real contents (fixtures/general.ics,
// saved Dec 2, 2026), i.e. events made by the old version of the script.
// Run: node tests/smoke-test.js
const assert = require('assert');
const { loadSources, fixture, freezeNow, test, done } = require('./helpers');
const { installMocks, seedFromOldVersion } = require('./apps-script-mock');

freezeNow();

const feeds = {
  'www.p94m.org': fixture('website.ics'),
  'parentsquare.com': fixture('parentsquare.ics'),
};
const env = installMocks(feeds);
const logged = [];
console.error = (...args) => logged.push(args.join(' ')); // runSync_ logs failures; the tests check them
loadSources(['Config.gs', 'Ics.gs', 'Events.gs', 'CalendarSync.gs', 'Sheets.gs', 'Menu.gs']);

// --- Starting state: what the old version left behind -----------------------
const general = seedFromOldVersion(env, fixture('general.ics'));
const seeded = general.events.length;

const ss = env.ss;
['OUTPUT', 'General / Unassigned', 'P94M @ 15', 'Clinton'].forEach(n => ss.insertSheet(n));
const deleted = ss.insertSheet('Deleted');
deleted.getRange(1, 1, 2, 1).setValues([['UID'], ['63604647@www.p94m.org#20261215']]); // Dec 15 SLT meeting
env.props.PARENTSQUARE_FEED_URL = 'webcal://parentsquare.com/schools/1/users/x/calendar.ics';

const generalIds = () => general.events.map(e => e.id);
const dashboard = () => ss.getSheetByName('Dashboard').text();
const totalWrites = () => Object.keys(env.calendars).reduce((n, id) => n + env.calendars[id].writes, 0);
const resetWrites = () => Object.keys(env.calendars).forEach(id => { env.calendars[id].writes = 0; });

console.log('Menu: Preview');

test('Preview changes no calendar and fills in the tabs', () => {
  previewSync();
  assert.strictEqual(totalWrites(), 0);
  assert.deepStrictEqual(ss.names().slice(0, 5), ['Dashboard', 'Events', 'ParentSquare', 'Hidden', 'Settings']);
  assert.ok(/Preview ready/.test(dashboard()), dashboard());
  const events = ss.getSheetByName('Events');
  assert.strictEqual(events.getLastRow() - 1, 31, '29 website events + 2 ParentSquare posts');
  assert.deepStrictEqual(events.data[0], EVENTS_HEADER_);
  assert.ok(events.getFilter(), 'filter on the Events tab');
});

test('the old Deleted tab becomes Hidden and keeps its IDs', () => {
  assert.strictEqual(ss.getSheetByName('Deleted'), null);
  const hidden = ss.getSheetByName('Hidden');
  assert.deepStrictEqual(hidden.data[0].slice(0, 4), HIDDEN_HEADER_);
  assert.strictEqual(hidden.data[1][0], '63604647@www.p94m.org#20261215');
});

test('Settings tab: defaults written, read back the same, link never shown', () => {
  const cfg = readConfig_();
  assert.deepStrictEqual(cfg, JSON.parse(JSON.stringify(DEFAULTS_)));
  const text = ss.getSheetByName('Settings').text();
  assert.ok(text.indexOf('✓ Saved') !== -1);
  assert.ok(text.indexOf('parentsquare.com/schools') === -1);
});

test('ParentSquare tab explains both posts', () => {
  const text = ss.getSheetByName('ParentSquare').text();
  assert.ok(/20 copies of our own General calendar/.test(text));
  assert.strictEqual((text.match(/Website copy left off General,/g) || []).length, 2, text);
});

console.log('\nMenu: Sync now (first run after upgrading)');

let firstRun;
test('removes the ParentSquare duplicates and hidden events from General', () => {
  syncNow();
  firstRun = dashboard();
  assert.ok(/✓ Finished/.test(firstRun), firstRun);
  const ids = generalIds();
  assert.ok(ids.indexOf('ltm0rk3fs79kfrbqehjbq2l8kk') === -1, 'Stress Free Saturdays (ParentSquare has its own post)');
  assert.ok(ids.indexOf('4na1solmlpr1atnqgmgsg0p848') === -1, 'IEP workshop (ParentSquare has its own post)');
  assert.ok(ids.indexOf('a4phopjagpu2d12oqqv33jj0k8') === -1, 'Dec 15 SLT meeting (hidden)');
});

test('keeps the existing events and their IDs, so ParentSquare sees no change', () => {
  const ids = generalIds();
  ['lsabirn5pfqqgedju0b007prko', 'mb5f0c6cuirgebsro052cef5i0', '4kcp3n93cmb5j5gadpkreksqk8', 'mih84o3553l2efbbvc9icmge4k',
    'toh7krofac19viqd38tsr3shhs', 'otduv46u9hp9jatb6isjraeg00'].forEach(id => assert.ok(ids.indexOf(id) !== -1, id));
  const routines = general.events.find(e => e.id === 'lsabirn5pfqqgedju0b007prko');
  assert.strictEqual(routines.getTag('p94mKey'), '63594525@www.p94m.org#20261209');
  assert.ok(/\n\nRead more: https:\/\/www\.p94m\.org\/apps\/events\/63594525\/$/.test(routines.description));
  const added = general.events.filter(e => /^new/.test(e.id)).map(e => e.title);
  assert.deepStrictEqual(added, [], 'nothing needed re-creating');
});

test('every General event in range is tagged once; older events are untouched', () => {
  const window = syncWindow_(readConfig_(), new Date());
  const inRange = general.getEvents(window.start, window.end);
  const keys = inRange.map(e => e.getTag('p94mKey'));
  assert.ok(keys.every(Boolean), 'all tagged');
  assert.strictEqual(new Set(keys).size, keys.length, 'no duplicates');
  const before = general.events.filter(e => e.end <= window.start).length;
  assert.strictEqual(before + inRange.length + 3, seeded, '3 removed, nothing else lost');
});

test('the second run changes nothing', () => {
  resetWrites();
  syncNow();
  assert.strictEqual(totalWrites(), 0);
});

test('events added by hand are left alone after the first run', () => {
  general.add('Bake sale (added by hand)', new Date(2026, 11, 20), new Date(2026, 11, 21), true, {}, 'manual1');
  resetWrites();
  syncNow();
  assert.strictEqual(totalWrites(), 0);
  assert.ok(generalIds().indexOf('manual1') !== -1);
});

console.log('\nMenu: Hide selected events');

test('hiding a row takes the event off its calendar at the next sync', () => {
  const events = ss.getSheetByName('Events');
  const row = events.data.findIndex(r => r[2] === 'P94M\'s January PTA Meeting') + 1;
  events.selection = [events.getRange(row, 3)];
  events.activate();
  hideSelectedEvents();
  assert.ok(/1 event\(s\) added to the Hidden tab/.test(env.ui.alerts.pop()));
  assert.strictEqual(ss.getSheetByName('Hidden').data[2][0], '54534834@www.p94m.org#20270114');
  syncNow();
  assert.ok(generalIds().indexOf('tqtdoc03vd26l7b3n3v8hhq9e0') === -1);
  const status = ss.getSheetByName('Events').data.find(r => r[2] === 'P94M\'s January PTA Meeting')[4];
  assert.strictEqual(status, 'Hidden');
});

test('hiding from another tab explains what to do', () => {
  ss.getSheetByName('Dashboard').activate();
  hideSelectedEvents();
  assert.ok(/Go to the Events tab/.test(env.ui.alerts.pop()));
});

console.log('\nSafety');

/** Runs fn with a feed temporarily replaced (undefined = the download fails). */
function withFeed(host, text, fn) {
  const saved = feeds[host];
  if (text === undefined) delete feeds[host]; else feeds[host] = text;
  try { fn(); } finally { feeds[host] = saved; env.ui.alerts.length = 0; }
}

test('if ParentSquare can\'t be read, nothing changes (and scheduled runs report failure)', () => {
  withFeed('parentsquare.com', undefined, () => {
    resetWrites();
    syncNow();
    assert.strictEqual(totalWrites(), 0);
    assert.ok(/✗ Failed: Could not download the ParentSquare feed \(HTTP 404\)/.test(dashboard()), dashboard());
    assert.ok(/The last sync failed, so this tab is out of date/.test(ss.getSheetByName('ParentSquare').text()));
    assert.ok(/Calendar sync failed/.test(env.ui.alerts.pop()));
    assert.throws(() => scheduledSync(), /Could not download the ParentSquare feed/);
  });
});

test('ParentSquare sending a web page, or no events, stops the sync', () => {
  resetWrites();
  withFeed('parentsquare.com', '<html><body><h1>Please sign in</h1></body></html>', () => {
    syncNow();
    assert.ok(/The ParentSquare feed sent back something that isn't a calendar: "Please sign in"/.test(dashboard()), dashboard());
  });
  withFeed('parentsquare.com', 'BEGIN:VCALENDAR\nVERSION:2.0\nEND:VCALENDAR', () => {
    syncNow();
    assert.ok(/ParentSquare feed came back with no events at all/.test(dashboard()), dashboard());
  });
  assert.strictEqual(totalWrites(), 0);
});

test('an empty website feed changes nothing', () => {
  resetWrites();
  withFeed('www.p94m.org', 'BEGIN:VCALENDAR\nEND:VCALENDAR', () => {
    syncNow();
    assert.ok(/website feed came back empty/.test(dashboard()));
  });
  assert.strictEqual(totalWrites(), 0);
});

test('without a ParentSquare link it still syncs, and says duplicates aren\'t checked', () => {
  const link = env.props.PARENTSQUARE_FEED_URL;
  delete env.props.PARENTSQUARE_FEED_URL;
  scheduledSync(); // an hourly run can't ask for the link
  assert.ok(/ParentSquare feed link isn't set/.test(dashboard()));
  assert.ok(generalIds().some(id => /^new/.test(id)), 'the duplicates come back on General');
  env.props.PARENTSQUARE_FEED_URL = link;
  syncNow();
  assert.ok(!general.events.some(e => e.getTag('p94mKey') === '62565001@www.p94m.org#20261212'));
});

test('events that are already over are never added', () => {
  const cal = env.addCalendar('test-cal');
  const window = { start: new Date(2026, 10, 1), end: new Date(2027, 0, 1), now: new Date() };
  const past = { key: 'k1', title: 'Yesterday', allDay: true, start: new Date(2026, 11, 1), end: new Date(2026, 11, 2), description: '', location: '' };
  const future = Object.assign({}, past, { key: 'k2', title: 'Tomorrow', start: new Date(2026, 11, 3), end: new Date(2026, 11, 4) });
  const r = syncCalendar_({ calendarId: 'test-cal', names: ['Test'] }, [past, future], window, false);
  assert.deepStrictEqual([r.added, r.skippedPast], [1, 1]);
  assert.deepStrictEqual(cal.events.map(e => e.title), ['Tomorrow']);
});

test('a calendar added later never gets the one-time cleanup', () => {
  const cal = env.addCalendar('another-cal');
  cal.add('Someone\'s own event', new Date(2026, 11, 5), new Date(2026, 11, 6), true, {}, 'theirs');
  const window = { start: new Date(2026, 10, 1), end: new Date(2027, 0, 1), now: new Date() };
  syncCalendar_({ calendarId: 'another-cal', names: ['X'] }, [], window, false);
  assert.deepStrictEqual(cal.events.map(e => e.id), ['theirs']);
});

console.log('\nOther menu items');

test('Delete old tabs removes only the previous version\'s tabs', () => {
  deleteOldTabs();
  assert.deepStrictEqual(ss.names(), ['Dashboard', 'Events', 'ParentSquare', 'Hidden', 'Settings']);
  env.ui.alerts.length = 0;
  deleteOldTabs();
  assert.ok(/no old tabs/.test(env.ui.alerts.pop()));
});

test('Check ParentSquare link reports what the feed holds', () => {
  checkParentSquareLink();
  const report = env.ui.alerts.pop();
  assert.ok(/The link works/.test(report), report);
  assert.ok(/2 ParentSquare post\(s\)/.test(report), report);
  assert.ok(/D75 MPC: Understanding Your Child's IEP/.test(report), report);
  assert.ok(/20 copies of our General calendar/.test(report), report);
});

test('Set ParentSquare feed link: rejects other links, saves a real one, can remove it', () => {
  env.ui.promptAnswer = { button: 'OK', text: 'https://example.com/calendar.ics' };
  setParentSquareLink();
  assert.ok(/doesn't look like a ParentSquare/.test(env.ui.alerts.pop()));
  env.ui.promptAnswer = { button: 'OK', text: '  webcal://parentsquare.com/schools/9/users/abc/calendar.ics ' };
  setParentSquareLink();
  assert.strictEqual(env.props.PARENTSQUARE_FEED_URL, 'webcal://parentsquare.com/schools/9/users/abc/calendar.ics');
  assert.ok(/Saved/.test(env.ui.alerts.pop()));
  env.ui.promptAnswer = { button: 'OK', text: '' };
  setParentSquareLink();
  assert.strictEqual(env.props.PARENTSQUARE_FEED_URL, undefined);
  assert.ok(/Not set/.test(ss.getSheetByName('Settings').text()));
});

test('triggers left by the previous version are removed', () => {
  env.triggers.push({ getHandlerFunction: () => 'syncAllCalendars' });
  scheduledSync(); // the link was removed above; an hourly run doesn't ask for it
  assert.strictEqual(env.triggers.length, 0);
  assert.ok(/Removed a scheduled run left from the previous version/.test(dashboard()));
});

test('auto-sync on/off, and the hourly run works without a UI', () => {
  turnOnAutoSync();
  turnOnAutoSync();
  assert.strictEqual(env.triggers.length, 1);
  scheduledSync();
  assert.ok(/On, every hour/.test(dashboard()));
  turnOffAutoSync();
  assert.strictEqual(env.triggers.length, 0);
});

test('Settings edits apply: a site with a blank calendar ID goes to General', () => {
  const settings = ss.getSheetByName('Settings');
  const row = settings.data.findIndex(r => r[0] === 'P94M @ 397') + 1;
  settings.getRange(row, 2).setValue('');
  const cfg = readConfig_();
  assert.strictEqual(cfg.sites.find(s => s.name === 'P94M @ 397').calendarId, '');
  assert.deepStrictEqual(calendarsFor_([cfg.sites.find(s => s.name === 'P94M @ 397')], cfg), ['General']);
});

console.log('\nFirst-run dashboard:\n' + firstRun.split('\n').filter(l => /\|/.test(l) && !/^ \|/.test(l)).slice(3, 24).join('\n'));
done();
