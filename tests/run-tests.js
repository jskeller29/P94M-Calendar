'use strict';
// Unit tests for the feed parsing, matching and routing.
// Run: node tests/run-tests.js   (fixtures are real feeds saved on Dec 2, 2026)
const assert = require('assert');
const { loadSources, fixture, testConfig, FIXTURE_NOW, test, done } = require('./helpers');

loadSources(['Config.gs', 'Ics.gs', 'Events.gs']);

const local = (y, m, d, h, mi) => new Date(y, m - 1, d, h || 0, mi || 0);
const days = list => list.map(d => dayStamp_(d));
const vevent = lines => parseIcs_('BEGIN:VCALENDAR\nBEGIN:VEVENT\n' + lines.join('\n') + '\nEND:VEVENT\nEND:VCALENDAR')[0];
const occurrencesOf = (lines, from, to) =>
  expandEvents_([vevent(lines)], { start: from || local(2020, 1, 1), end: to || local(2030, 1, 1) }, 'Website');

const website = parseIcs_(fixture('website.ics'));
const parentSquare = parseIcs_(fixture('parentsquare.ics'));
const fixturePlan = (overrides, hiddenIds) => {
  const config = testConfig(overrides);
  return planSync_({
    websiteVevents: website, psVevents: parentSquare, config,
    window: syncWindow_(config, FIXTURE_NOW), hiddenIds: hiddenIds || new Set(),
  });
};
const byKeyPrefix = (events, prefix) => events.filter(e => e.key.indexOf(prefix) === 0);

console.log('Parsing');

test('unfolds lines, undoes escapes, reads Edlio-style categories', () => {
  const v = vevent([
    'UID:1@x',
    'SUMMARY:Wear Red\\, White\\, and Blue',
    'DESCRIPTION:line one\\nline two \\; done',
    'CATEGORIES:P94M Events\\, P94M @ P15M\\, P94M @ Cl',
    ' inton High School',
    'DTSTART;VALUE=DATE:20261110',
  ]);
  assert.strictEqual(propText_(v, 'SUMMARY'), 'Wear Red, White, and Blue');
  assert.strictEqual(propText_(v, 'DESCRIPTION'), 'line one\nline two ; done');
  assert.deepStrictEqual(propCategories_(v), ['P94M Events', 'P94M @ P15M', 'P94M @ Clinton High School']);
});

test('reads quoted parameters containing a colon', () => {
  const p = parseContentLine_('ORGANIZER;CN="Edlio: Calendar":MAILTO:noreply@www.p94m.org');
  assert.strictEqual(p.name, 'ORGANIZER');
  assert.strictEqual(p.params.CN, 'Edlio: Calendar');
  assert.strictEqual(p.value, 'MAILTO:noreply@www.p94m.org');
});

test('dates: TZID is Eastern, Z is UTC, VALUE=DATE is all-day', () => {
  const tz = parseIcsDateValue_('20261209T100000', { TZID: 'US/Eastern' });
  assert.strictEqual(tz.date.toISOString(), '2026-12-09T15:00:00.000Z');
  assert.strictEqual(parseIcsDateValue_('20261209T150000Z', {}).date.toISOString(), '2026-12-09T15:00:00.000Z');
  const d = parseIcsDateValue_('20261224', { VALUE: 'DATE' });
  assert.strictEqual(d.allDay, true);
  assert.strictEqual(dayStamp_(d.date), '20261224');
  assert.strictEqual(parseIcsDateValue_('garbage', {}), null);
});

test('DURATION: P1D stays one calendar day across the DST change', () => {
  assert.strictEqual(dayStamp_(addIcsDuration_(local(2026, 11, 1), 'P1D')), '20261102');
  assert.strictEqual(addIcsDuration_(local(2026, 12, 9, 10), 'PT1H30M').getHours(), 11);
  assert.strictEqual(addIcsDuration_(local(2026, 12, 9, 10), 'PT1H30M').getMinutes(), 30);
});

console.log('\nRepeating events');

test('DAILY with COUNT (Winter Recess 2026: 9 days)', () => {
  const occ = website.filter(v => propText_(v, 'UID').indexOf('63604321@') === 0);
  assert.strictEqual(occ.length, 1);
  const list = expandEvents_(occ, { start: local(2026, 1, 1), end: local(2028, 1, 1) }, 'Website');
  assert.deepStrictEqual(days(list.map(e => e.start)),
    ['20261224', '20261225', '20261226', '20261227', '20261228', '20261229', '20261230', '20261231', '20270101']);
  assert.ok(list.every(e => e.allDay && dayStamp_(e.end) === dayStamp_(addDays_(e.start, 1))));
  assert.strictEqual(list[3].key, '63604321@www.p94m.org#20261224|20261227');
});

test('WEEKLY BYDAY=SA with a Tuesday DTSTART and an EXDATE (Travel Training Workshop)', () => {
  const v = website.filter(x => propText_(x, 'UID') === '39945343@www.p94m.org#20260414');
  const list = expandEvents_(v, { start: local(2026, 1, 1), end: local(2027, 1, 1) }, 'Website');
  // The description says: "Saturday, April 18, April 25, May 2, and May 16".
  assert.deepStrictEqual(days(list.map(e => e.start)), ['20260418', '20260425', '20260502', '20260516']);
  assert.ok(list.every(e => e.start.getHours() === 10 && e.end.getHours() === 13));
});

test('EXDATE on every day leaves nothing (Hannukah 2025)', () => {
  const v = website.filter(x => propText_(x, 'UID') === '35739325@www.p94m.org#20251214');
  assert.strictEqual(expandEvents_(v, { start: local(2025, 1, 1), end: local(2027, 1, 1) }, 'Website').length, 0);
});

test('WEEKLY INTERVAL=2 with UNTIL', () => {
  const list = occurrencesOf(['UID:w2', 'SUMMARY:x', 'DTSTART;VALUE=DATE:20260209', 'DURATION:P1D',
    'RRULE:FREQ=WEEKLY;INTERVAL=2;BYDAY=MO;UNTIL=20260224T045959Z;WKST=SU']);
  assert.deepStrictEqual(days(list.map(e => e.start)), ['20260209', '20260223']);
});

test('WEEKLY on two days, COUNT counts occurrences', () => {
  const list = occurrencesOf(['UID:w', 'SUMMARY:x', 'DTSTART;TZID=America/New_York:20261201T150000',
    'DTEND;TZID=America/New_York:20261201T160000', 'RRULE:FREQ=WEEKLY;BYDAY=TU,TH;COUNT=5']);
  assert.deepStrictEqual(days(list.map(e => e.start)), ['20261201', '20261203', '20261208', '20261210', '20261215']);
});

test('MONTHLY on the 2nd Tuesday and on the last Friday', () => {
  const second = occurrencesOf(['UID:m', 'SUMMARY:x', 'DTSTART:20260908T220000Z', 'RRULE:FREQ=MONTHLY;BYDAY=2TU;COUNT=3']);
  assert.deepStrictEqual(days(second.map(e => e.start)), ['20260908', '20261013', '20261110']);
  const last = occurrencesOf(['UID:l', 'SUMMARY:x', 'DTSTART;VALUE=DATE:20260925', 'RRULE:FREQ=MONTHLY;BYDAY=-1FR;COUNT=3']);
  assert.deepStrictEqual(days(last.map(e => e.start)), ['20260925', '20261030', '20261127']);
});

test('times stay at 6 PM across the DST change', () => {
  const list = occurrencesOf(['UID:d', 'SUMMARY:x', 'DTSTART;TZID=US/Eastern:20261029T180000',
    'DTEND;TZID=US/Eastern:20261029T200000', 'RRULE:FREQ=WEEKLY;COUNT=3']);
  assert.ok(list.every(e => e.start.getHours() === 18 && e.end.getHours() === 20));
});

test('RECURRENCE-ID replaces one occurrence', () => {
  const vs = parseIcs_([
    'BEGIN:VEVENT', 'UID:r', 'SUMMARY:Club', 'DTSTART;VALUE=DATE:20261201', 'RRULE:FREQ=WEEKLY;COUNT=3', 'END:VEVENT',
    'BEGIN:VEVENT', 'UID:r', 'RECURRENCE-ID;VALUE=DATE:20261208', 'SUMMARY:Club (moved)', 'DTSTART;VALUE=DATE:20261209', 'END:VEVENT',
  ].join('\n'));
  const list = expandEvents_(vs, { start: local(2026, 1, 1), end: local(2027, 1, 1) }, 'Website');
  assert.deepStrictEqual(list.map(e => e.title + '@' + dayStamp_(e.start)).sort(),
    ['Club (moved)@20261209', 'Club@20261201', 'Club@20261215']);
  assert.strictEqual(list.find(e => e.title === 'Club (moved)').key, 'r|20261208');
});

test('cancelled events are skipped; events without an end get one', () => {
  assert.strictEqual(occurrencesOf(['UID:c', 'SUMMARY:x', 'STATUS:CANCELLED', 'DTSTART:20261201T150000Z']).length, 0);
  const [timed] = occurrencesOf(['UID:t', 'SUMMARY:x', 'DTSTART;TZID=US/Eastern:20261202T100000']);
  assert.strictEqual(timed.hasEnd, false);
  assert.strictEqual(timed.end - timed.start, 60 * 60 * 1000);
});

console.log('\nDescriptions');

test('Edlio HTML becomes plain text with one "Read more" link', () => {
  const v = website.find(x => propText_(x, 'UID') === '39945343@www.p94m.org#20260414');
  const [e] = expandEvents_([v], { start: local(2026, 4, 1), end: local(2026, 4, 20) }, 'Website');
  assert.ok(e.description.indexOf('<') === -1, e.description);
  assert.ok(/^Join District 75 at their Travel Training Workshop/.test(e.description));
  assert.strictEqual(e.description.match(/Read more/g).length, 1);
  assert.ok(/\n\nRead more: https:\/\/www\.p94m\.org\/apps\/events\/39945343\/$/.test(e.description));
});

test('HTML entities, zero-width spaces and cut-off tags are cleaned', () => {
  assert.strictEqual(htmlToText_('Tom &amp; Jerry&#8217;s <b>show</b>​<span s'), 'Tom & Jerry’s show');
  assert.strictEqual(cleanText_('P94M @ 188\\, The Island School. NY 10002​​'), 'P94M @ 188\\, The Island School. NY 10002');
});

console.log('\nParentSquare');

test('the feed has 2 ParentSquare posts and 20 copies of General', () => {
  const all = expandEvents_(parentSquare, { start: local(2026, 1, 1), end: local(2028, 1, 1) }, 'ParentSquare');
  assert.strictEqual(all.length, 22);
  const posts = all.filter(isParentSquarePost_);
  assert.deepStrictEqual(posts.map(p => p.uid).sort(), ['97507590@parentsquare.com', '98239992@parentsquare.com']);
});

test('title similarity ignores "District 75", punctuation, curly quotes and plurals', () => {
  assert.strictEqual(titleSimilarity_('District 75 Stress Free Saturday', 'Stress Free Saturdays'), 1);
  assert.strictEqual(titleSimilarity_("D75 MPC: Understanding Your Child's IEP", 'D75 MPC: Understanding Your Child’s IEP'), 1);
  assert.ok(titleSimilarity_('D75 MPC: Easy Evening Routines', 'D75 MPC: Understanding Your Child’s IEP') < MATCH_MIN_SCORE_);
  assert.ok(titleSimilarity_('P94M SLT Meeting', 'P94M\'s December PTA Meeting') < MATCH_MIN_SCORE_);
});

test('both real ParentSquare posts match the right website events', () => {
  const plan = fixturePlan();
  const pairs = plan.posts.map(p => p.uid + ' -> ' + p.matches.map(m => m.key).join(','));
  assert.deepStrictEqual(pairs, [
    '98239992@parentsquare.com -> 63594513@www.p94m.org#20261202',
    '97507590@parentsquare.com -> 62565001@www.p94m.org#20261212',
  ]);
});

test('start times decide between two sessions with the same title', () => {
  const sessionA = { title: 'GOLES Housing Workshop (Session A)', start: local(2026, 11, 24, 10), allDay: false };
  const sessionB = { title: 'GOLES Housing Workshop (Session B)', start: local(2026, 11, 24, 17), allDay: false };
  const post = { title: 'GOLES Housing Workshop', start: local(2026, 11, 24, 17), end: local(2026, 11, 24, 18), allDay: false };
  matchParentSquarePosts_([post], [sessionA, sessionB], 60);
  assert.deepStrictEqual(post.matches, [sessionB]);
  assert.strictEqual(sessionA.replacedBy, undefined);
});

test('no match on a different day or a far-off start time', () => {
  const e = { title: 'Stress Free Saturdays', start: local(2026, 12, 12, 10), allDay: false };
  const otherDay = { title: 'Stress Free Saturday', start: local(2026, 12, 13, 10), end: local(2026, 12, 13, 11), allDay: false };
  const late = { title: 'Stress Free Saturday', start: local(2026, 12, 12, 14), end: local(2026, 12, 12, 15), allDay: false };
  matchParentSquarePosts_([otherDay, late], [e], 60);
  assert.strictEqual(otherDay.matches.length + late.matches.length, 0);
});

console.log('\nRouting');

const config = testConfig();
const site = name => config.sites.find(s => s.name === name);

test('website categories decide the sites; Clinton has no calendar so goes to General', () => {
  const everySite = { title: 'x', categories: config.sites.map(s => s.category) };
  assert.deepStrictEqual(calendarsFor_(detectSites_(everySite, config.sites), config), ['General']);
  const clinic = { title: 'Disability Rights and Social Justice Clinic', categories: ['P94M Events', 'P94M @ P188M', 'P94M @ Clinton High School'] };
  assert.deepStrictEqual(calendarsFor_(detectSites_(clinic, config.sites), config), ['General', 'P94M @ 188']);
  const oneSite = { title: '(276) Roo Visits', categories: ['P94M Events', 'P94M @ P276M'] };
  assert.deepStrictEqual(calendarsFor_(detectSites_(oneSite, config.sites), config), ['P94M @ 276']);
  const none = { title: 'CCD75 busing committee meeting', categories: ['District 75 Events'] };
  assert.deepStrictEqual(calendarsFor_(detectSites_(none, config.sites), config), ['General']);
});

test('without site categories, the title or location names the site', () => {
  const cases = {
    '(15: X01, X13) Trip to the New Victory Theatre': 'P94M @ 15',
    'P397M Spring Concert': 'P94M @ 397',
    'Field day @ 281': 'P94M @ 281',
    '(188) Picnic': 'P94M @ 188',
    'Clinton graduation': 'Clinton',
    'P94M\'s December PTA Meeting': '',
    'Grade 15 assembly': '',
  };
  Object.keys(cases).forEach(title => {
    const found = detectSites_({ title, location: '', categories: [] }, config.sites).map(s => s.name).join();
    assert.strictEqual(found, cases[title], title);
  });
  assert.deepStrictEqual(detectSites_({ title: 'Clinic', location: 'P94M @ 188, The Island School', categories: [] }, config.sites)
    .map(s => s.name), ['P94M @ 188']);
});

test('options: site events also on General; school-wide events also on site calendars', () => {
  const on = Object.assign({}, config, { siteEventsOnGeneral: true, schoolWideOnSiteCalendars: true });
  assert.deepStrictEqual(calendarsFor_([site('P94M @ 15')], on), ['General', 'P94M @ 15']);
  const schoolWide = calendarsFor_(config.sites.slice(), on);
  assert.strictEqual(schoolWide[0], 'General');
  assert.strictEqual(schoolWide.length, 9);
});

console.log('\nThe whole plan, using the real feeds');

test('ParentSquare duplicates are left off General, and nothing else is', () => {
  const plan = fixturePlan();
  const general = plan.calendars.General.map(e => e.key);
  assert.ok(general.indexOf('63594513@www.p94m.org#20261202') === -1, 'IEP workshop should be off General');
  assert.ok(general.indexOf('62565001@www.p94m.org#20261212') === -1, 'Stress Free Saturdays should be off General');
  assert.ok(general.indexOf('63594525@www.p94m.org#20261209') !== -1, 'Easy Evening Routines stays');
  assert.strictEqual(byKeyPrefix(plan.calendars.General, '63604321@').length, 9, 'Winter Recess, 9 days');
  assert.ok(!Object.keys(plan.calendars).some(name => plan.calendars[name].some(e => e.source === 'ParentSquare')),
    'ParentSquare posts with no site go on no calendar');
  const statuses = plan.rows.filter(r => r.status === STATUS_.duplicate).map(r => r.key);
  assert.deepStrictEqual(statuses, ['63594513@www.p94m.org#20261202', '62565001@www.p94m.org#20261212']);
  assert.strictEqual(plan.copies, 20);
});

test('the routing of every upcoming event (Nov 17, 2026 onward)', () => {
  const plan = fixturePlan();
  const general = plan.rows.filter(r => r.calendars === 'General').length;
  assert.strictEqual(plan.website.length, 29);
  assert.strictEqual(general, 27);
  assert.ok(plan.rows.every(r => r.calendars.indexOf('P94M @') === -1), 'no site-only events in this range');
});

test('hiding: a whole series by UID, one day by Event ID, old "UID::n" entries', () => {
  const series = fixturePlan({}, new Set(['63604321@www.p94m.org#20261224']));
  assert.strictEqual(byKeyPrefix(series.calendars.General, '63604321@').length, 0);
  const oneDay = fixturePlan({}, new Set(['63604321@www.p94m.org#20261224|20261225']));
  assert.strictEqual(byKeyPrefix(oneDay.calendars.General, '63604321@').length, 8);
  const legacy = fixturePlan({}, new Set(['63604321@www.p94m.org#20261224::3']));
  assert.deepStrictEqual(days(byKeyPrefix(legacy.calendars.General, '63604321@').map(e => e.start)).slice(0, 3),
    ['20261224', '20261225', '20261227']);
  assert.strictEqual(series.rows.filter(r => r.status === STATUS_.hidden).length, 9);
});

test('a site event with a ParentSquare post comes off its site calendar too (ParentSquare imports it)', () => {
  // Dec 3, 2026: ParentSquare showed "397 Circus Performance December 9th!" twice, its own post
  // plus the copy it imports from the P94M @ 397 calendar.
  const ics = [
    'BEGIN:VEVENT', 'UID:64136790@www.p94m.org#20261209', 'SUMMARY:(397) Circus Performance',
    'URL:https://www.p94m.org/apps/events/64136790/', 'CATEGORIES:P94M Events\\, P94M @ P397M',
    'DTSTART;TZID=US/Eastern:20261209T093000', 'DTEND;TZID=US/Eastern:20261209T103000', 'END:VEVENT',
    'BEGIN:VEVENT', 'UID:500@www.p94m.org#20261216', 'SUMMARY:(276) Winter Wonderland',
    'CATEGORIES:P94M Events\\, P94M @ P276M',
    'DTSTART;TZID=US/Eastern:20261216T100000', 'DTEND;TZID=US/Eastern:20261216T120000', 'END:VEVENT',
  ].join('\n');
  const ps = ['BEGIN:VEVENT', 'UID:98697490@parentsquare.com', 'SUMMARY:397 Circus Performance December 9th!',
    'DTSTART;TZID=America/New_York:20261209T093000', 'DTEND;TZID=America/New_York:20261209T103000', 'END:VEVENT'].join('\n');
  const cfg = testConfig();
  const plan = planSync_({ websiteVevents: parseIcs_(ics), psVevents: parseIcs_(ps), config: cfg,
    window: syncWindow_(cfg, FIXTURE_NOW), hiddenIds: new Set() });
  assert.deepStrictEqual(Object.keys(plan.calendars), ['P94M @ 276'], 'only Winter Wonderland is on a calendar');
  assert.strictEqual(postOutcome_(plan.posts[0]), 'Website copy left off P94M @ 397, so ParentSquare shows this event once.');
  assert.strictEqual(plan.rows.find(r => r.title === '(397) Circus Performance').status, STATUS_.duplicate);
});

test('ParentSquare posts are never copied onto our calendars, even when they name a site', () => {
  const ps = [
    'BEGIN:VEVENT', 'UID:222@parentsquare.com', 'SUMMARY:(15) Pizza party', 'DTSTART;VALUE=DATE:20261218', 'END:VEVENT',
    'BEGIN:VEVENT', 'UID:333@parentsquare.com', 'SUMMARY:Bake sale', 'DTSTART;VALUE=DATE:20261219', 'END:VEVENT',
  ].join('\n');
  const cfg = testConfig();
  const plan = planSync_({ websiteVevents: [], psVevents: parseIcs_(ps), config: cfg,
    window: syncWindow_(cfg, FIXTURE_NOW), hiddenIds: new Set() });
  assert.deepStrictEqual(Object.keys(plan.calendars), []);
  assert.strictEqual(plan.rows.find(r => r.title === '(15) Pizza party').sites, '15');
  plan.posts.forEach(p => assert.ok(/already in ParentSquare/.test(postOutcome_(p))));
});

test('labels for the Events tab', () => {
  assert.strictEqual(timeLabel_({ allDay: true, start: local(2026, 12, 24), end: local(2026, 12, 25) }), 'All day');
  assert.strictEqual(timeLabel_({ allDay: true, start: local(2026, 12, 24), end: local(2026, 12, 27) }), 'All day (3 days)');
  assert.strictEqual(timeLabel_({ allDay: false, hasEnd: true, start: local(2026, 12, 10, 18), end: local(2026, 12, 10, 20) }), '6:00 PM – 8:00 PM');
  assert.strictEqual(timeLabel_({ allDay: false, hasEnd: false, start: local(2026, 12, 2, 10) }), '10:00 AM');
  assert.strictEqual(sitesLabel_(config.sites, config), 'All sites');
  assert.strictEqual(sitesLabel_([site('P94M @ 188'), site('Clinton')], config), '188, Clinton');
});

test('old events are recognised despite curly quotes and spacing', () => {
  assert.strictEqual(
    legacyFingerprint_('D75 MPC: Understanding Your Child’s IEP ', local(2026, 12, 2, 10), false),
    legacyFingerprint_("D75 MPC:  Understanding your child's IEP", local(2026, 12, 2, 10), false));
});

done();
