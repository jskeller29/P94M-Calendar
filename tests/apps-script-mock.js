'use strict';
// A small in-memory stand-in for the Apps Script services this project uses
// (SpreadsheetApp, CalendarApp, UrlFetchApp, ...). Enough to run the real
// menu functions end to end in Node. Formatting calls are accepted and ignored.
const crypto = require('crypto');

/** Wraps `target` so unknown methods (setFontWeight, setBackground, ...) are chainable no-ops. */
function chain(target) {
  const proxy = new Proxy(target, {
    get(obj, prop) {
      if (prop in obj) return obj[prop];
      if (typeof prop === 'symbol') return undefined;
      return () => proxy;
    },
  });
  return proxy;
}

function colNumber(letters) {
  return letters.toUpperCase().split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
}

class MockSheet {
  constructor(ss, name) {
    this.ss = ss;
    this.name = name;
    this.data = [];
    this.filter = null;
    this.selection = null;
  }
  getName() { return this.name; }
  setName(n) { this.name = n; return this; }
  cell(r, c) { return (this.data[r - 1] && this.data[r - 1][c - 1] !== undefined) ? this.data[r - 1][c - 1] : ''; }
  put(r, c, v) {
    while (this.data.length < r) this.data.push([]);
    const row = this.data[r - 1];
    while (row.length < c) row.push('');
    // Like Sheets: a leading apostrophe marks text and is not part of the value.
    row[c - 1] = (typeof v === 'string' && v.charAt(0) === "'") ? v.substring(1) : v;
  }
  getLastRow() {
    for (let r = this.data.length; r >= 1; r--) {
      if ((this.data[r - 1] || []).some(v => v !== '' && v !== null && v !== undefined)) return r;
    }
    return 0;
  }
  getLastColumn() { return this.data.reduce((m, row) => Math.max(m, row.length), 0); }
  getRange(a, b, c, d) {
    if (typeof a === 'string') {
      const whole = a.match(/^([A-Z]+):([A-Z]+)$/i);
      if (whole) return this.getRange(1, colNumber(whole[1]), 1000, colNumber(whole[2]) - colNumber(whole[1]) + 1);
      const m = a.match(/^([A-Z]+)(\d+)$/i);
      return this.getRange(+m[2], colNumber(m[1]), 1, 1);
    }
    return new MockRange(this, a, b, c || 1, d || 1).proxy;
  }
  getDataRange() { return this.getRange(1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
  clear() { this.data = []; return this; }
  insertRowBefore(r) { this.data.splice(r - 1, 0, []); return this; }
  getFilter() { return this.filter; }
  getActiveRangeList() { return this.selection ? { getRanges: () => this.selection } : null; }
  getActiveRange() { return this.selection ? this.selection[0] : this.getRange(1, 1); }
  activate() { this.ss.activeSheet = this; return this; }
  /** Text of the sheet, for assertions. */
  text() { return this.data.map(r => r.join(' | ')).join('\n'); }
}

class MockRange {
  constructor(sheet, row, col, rows, cols) {
    Object.assign(this, { sheet, row, col, rows, cols });
    this.proxy = chain(this);
  }
  getRow() { return this.row; }
  getLastRow() { return this.row + this.rows - 1; }
  getValues() {
    const out = [];
    for (let r = 0; r < this.rows; r++) {
      const row = [];
      for (let c = 0; c < this.cols; c++) row.push(this.sheet.cell(this.row + r, this.col + c));
      out.push(row);
    }
    return out;
  }
  getValue() { return this.sheet.cell(this.row, this.col); }
  setValues(values) {
    if (values.length !== this.rows || values.some(r => r.length !== this.cols)) {
      throw new Error('setValues: data is ' + values.length + 'x' + (values[0] || []).length +
        ' but the range is ' + this.rows + 'x' + this.cols);
    }
    values.forEach((r, i) => r.forEach((v, j) => {
      if (v instanceof Date && isNaN(v)) throw new Error('setValues: invalid date');
      this.sheet.put(this.row + i, this.col + j, v);
    }));
    return this.proxy;
  }
  setValue(v) { this.sheet.put(this.row, this.col, v); return this.proxy; }
  createFilter() {
    const sheet = this.sheet;
    sheet.filter = { remove() { sheet.filter = null; } };
    return sheet.filter;
  }
}

class MockSpreadsheet {
  constructor() { this.sheets = []; this.toasts = []; this.activeSheet = null; }
  getSheetByName(name) { return this.sheets.find(s => s.name === name) || null; }
  insertSheet(name, index) {
    if (this.getSheetByName(name)) throw new Error('A sheet named "' + name + '" already exists');
    const sheet = chain(new MockSheet(this, name));
    this.sheets.splice(index === undefined ? this.sheets.length : index, 0, sheet);
    return sheet;
  }
  getNumSheets() { return this.sheets.length; }
  getSheets() { return this.sheets.slice(); }
  getActiveSheet() { return this.activeSheet; }
  setActiveSheet(sheet) { this.activeSheet = sheet; return sheet; }
  moveActiveSheet(position) {
    this.sheets = this.sheets.filter(s => s !== this.activeSheet);
    this.sheets.splice(position - 1, 0, this.activeSheet);
  }
  deleteSheet(sheet) { this.sheets = this.sheets.filter(s => s.name !== sheet.getName()); }
  toast(message) { this.toasts.push(message); }
  names() { return this.sheets.map(s => s.name); }
}

class MockEvent {
  constructor(cal, id, title, start, end, allDay, options) {
    Object.assign(this, { cal, id, title, start, end, allDay, tags: {} });
    this.description = (options && options.description) || '';
    this.location = (options && options.location) || '';
  }
  getId() { return this.id; }
  getTitle() { return this.title; }
  getDescription() { return this.description; }
  getLocation() { return this.location; }
  getStartTime() { return new Date(this.start); }
  getEndTime() { return new Date(this.end); }
  isAllDayEvent() { return this.allDay; }
  getAllDayStartDate() { return new Date(this.start); }
  getTag(k) { return Object.prototype.hasOwnProperty.call(this.tags, k) ? this.tags[k] : null; }
  setTag(k, v) { this.tags[k] = String(v); this.cal.writes++; return this; }
  setTitle(t) { this.title = t; this.cal.writes++; return this; }
  setDescription(t) { this.description = t; this.cal.writes++; return this; }
  setLocation(t) { this.location = t; this.cal.writes++; return this; }
  setTime(s, e) { Object.assign(this, { start: new Date(s), end: new Date(e), allDay: false }); this.cal.writes++; return this; }
  setAllDayDate(d) { return this.setAllDayDates(d, null); }
  setAllDayDates(s, e) {
    const start = midnight(s);
    Object.assign(this, { start, end: e ? midnight(e) : addDay(start), allDay: true });
    this.cal.writes++;
    return this;
  }
  deleteEvent() { this.cal.events = this.cal.events.filter(ev => ev !== this); this.cal.writes++; }
}

function midnight(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function addDay(d) { const x = new Date(d); x.setDate(x.getDate() + 1); return x; }

class MockCalendar {
  constructor(id) { this.id = id; this.events = []; this.writes = 0; this.nextId = 1; }
  getEvents(start, end) { return this.events.filter(e => e.start < end && e.end > start); }
  add(title, start, end, allDay, options, id) {
    const ev = new MockEvent(this, id || ('new' + this.nextId++), title, start, end, allDay, options);
    this.events.push(ev);
    this.writes++;
    return ev;
  }
  createEvent(title, start, end, options) { return this.add(title, new Date(start), new Date(end), false, options); }
  createAllDayEvent(title, start, endOrOptions, options) {
    const s = midnight(start);
    const e = endOrOptions instanceof Date ? midnight(endOrOptions) : addDay(s);
    return this.add(title, s, e, true, endOrOptions instanceof Date ? options : endOrOptions);
  }
}

/** Installs the mocks as globals. `feeds` maps a host substring to .ics text. */
function installMocks(feeds) {
  const ss = new MockSpreadsheet();
  const calendars = {};
  const props = {};
  const triggers = [];
  const ui = {
    alerts: [],
    promptAnswer: { button: 'OK', text: '' },
    confirmAnswer: 'YES',
    ButtonSet: { OK: 'OK', OK_CANCEL: 'OK_CANCEL', YES_NO: 'YES_NO' },
    Button: { OK: 'OK', YES: 'YES', NO: 'NO', CANCEL: 'CANCEL' },
    alert(...args) {
      ui.alerts.push(args.filter(a => typeof a === 'string' && !/^(OK|OK_CANCEL|YES_NO)$/.test(a)).join(': '));
      return args.indexOf('YES_NO') !== -1 ? ui.confirmAnswer : 'OK';
    },
    prompt() {
      return { getSelectedButton: () => ui.promptAnswer.button, getResponseText: () => ui.promptAnswer.text };
    },
    createMenu() { return chain({}); },
  };

  Object.assign(globalThis, {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      getActiveSheet: () => ss.activeSheet,
      getUi: () => ui,
      WrapStrategy: { CLIP: 'CLIP' },
      newConditionalFormatRule: () => chain({ build: () => ({}) }),
      flush: () => {},
    },
    CalendarApp: { getCalendarById: id => calendars[id] || null },
    UrlFetchApp: {
      fetch(url) {
        const host = Object.keys(feeds).find(h => url.indexOf(h) !== -1);
        return {
          getResponseCode: () => (host ? 200 : 404),
          getContentText: () => (host ? feeds[host] : 'Not found'),
        };
      },
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: k => (k in props ? props[k] : null),
        setProperty: (k, v) => { props[k] = String(v); },
        deleteProperty: k => { delete props[k]; },
        getProperties: () => Object.assign({}, props),
      }),
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    Session: { getScriptTimeZone: () => 'America/New_York' },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: t => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: fn => chain({
        create: () => { const t = { getHandlerFunction: () => fn }; triggers.push(t); return t; },
      }),
    },
    Utilities: {
      DigestAlgorithm: { MD5: 'md5' },
      Charset: { UTF_8: 'utf8' },
      computeDigest: (alg, text) => Array.from(crypto.createHash(alg).update(text, 'utf8').digest()),
      base64Encode: bytes => Buffer.from(bytes).toString('base64'),
      formatDate: d => d.toString(),
      sleep: () => {},
    },
  });

  return {
    ss, ui, props, triggers, calendars,
    addCalendar(id) { calendars[id] = new MockCalendar(id); return calendars[id]; },
  };
}

/**
 * Sets up the state the previous version of the script left: the nine
 * calendars, with General holding its real contents (fixtures/general.ics)
 * as untagged events. Call after loading the src files.
 */
function seedFromOldVersion(env, generalIcs) {
  const general = env.addCalendar(DEFAULTS_.generalCalendarId);
  DEFAULTS_.sites.filter(s => s.calendarId).forEach(s => env.addCalendar(s.calendarId));
  parseIcs_(generalIcs).forEach(v => {
    const s = firstProp_(v, 'DTSTART');
    const e = firstProp_(v, 'DTEND');
    const start = parseIcsDateValue_(s.value, s.params);
    const end = e ? parseIcsDateValue_(e.value, e.params).date : new Date(start.date.getTime());
    general.add(propText_(v, 'SUMMARY'), start.date, end, start.allDay,
      { description: propText_(v, 'DESCRIPTION'), location: propText_(v, 'LOCATION') },
      propText_(v, 'UID').replace(/@google\.com$/, ''));
  });
  general.writes = 0;
  return general;
}

module.exports = { installMocks, seedFromOldVersion };
