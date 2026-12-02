'use strict';
// Shared test helpers. Loads the Apps Script files into this Node context, the
// same way Apps Script puts every file in one global scope.
process.env.TZ = 'America/New_York';

const fs = require('fs');
const path = require('path');
const vm = require('vm');

const ROOT = path.join(__dirname, '..');
const loaded = new Set();

function loadSources(files) {
  files.forEach(f => {
    if (loaded.has(f)) return;
    loaded.add(f);
    vm.runInThisContext(fs.readFileSync(path.join(ROOT, 'src', f), 'utf8'), { filename: 'src/' + f });
  });
}

function fixture(name) {
  return fs.readFileSync(path.join(__dirname, 'fixtures', name), 'utf8');
}

/** The real settings, with "now" fixed to when the fixtures were saved. */
function testConfig(overrides) {
  return Object.assign(JSON.parse(JSON.stringify(DEFAULTS_)), overrides || {});
}

const FIXTURE_NOW = new Date(2026, 11, 2, 13, 0); // Dec 2, 2026 1:00 PM Eastern

/** Makes `new Date()` and Date.now() return Dec 2, 2026 1:30 PM Eastern, when the fixtures were saved. */
function freezeNow() {
  const RealDate = Date;
  const now = new RealDate(2026, 11, 2, 13, 30).getTime();
  globalThis.Date = class extends RealDate {
    constructor(...args) { if (args.length) super(...args); else super(now); }
    static now() { return now; }
  };
}

let failures = 0;
let passes = 0;
function test(name, fn) {
  try {
    fn();
    passes++;
    console.log('  ok   ' + name);
  } catch (err) {
    failures++;
    console.log('  FAIL ' + name + '\n       ' + String(err.stack || err).split('\n').slice(0, 4).join('\n       '));
  }
}
function done() {
  console.log('\n' + passes + ' passed, ' + failures + ' failed');
  if (failures) process.exitCode = 1;
}

module.exports = { loadSources, fixture, testConfig, FIXTURE_NOW, freezeNow, test, done };
