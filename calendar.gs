function syncAllCalendars() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // === CONFIGURATION MAPPING ===
  const CALENDAR_MAPPING = [
    { sheet: "P94M @ 15", calId: "c_6665f3ed8ae9f11e136ec32bfdfe320f9b789327600908dd09b71f0a8c88d042@group.calendar.google.com" },
    { sheet: "P94M @ 51", calId: "c_81d022231dcdc498837559491ea1e8650bf6cb3883afd0d90ad66e9395fcf47e@group.calendar.google.com" },
    { sheet: "P94M @ 188", calId: "c_8d1d813ce64be365ea40d62f2172ee1b10d3da4ab368321db590379e5ec2f197@group.calendar.google.com" },
    { sheet: "P94M @ 276", calId: "c_49186aee7b428d2b9360c27b7cf74fbdee073148a27505ea7be9e922532a105b@group.calendar.google.com" },
    { sheet: "P94M @ 281", calId: "c_1cdc1264af996ee5ae67b754276231b857eb064c8606c8480d281cc4573a6201@group.calendar.google.com" },
    { sheet: "P94M @ 340", calId: "c_781f45f6c74eef0e4a440a3ad871c3142db4722c54e1ea13a818758d04d0f353@group.calendar.google.com" },
    { sheet: "P94M @ 361", calId: "c_f96fb8b4ca70254f12d9a1681a51223484c521bd3fd3a7497f4a2d977c28abe4@group.calendar.google.com" },
    { sheet: "P94M @ 397", calId: "c_e97a7b63a15888222b7ab6f674410c28d97f7e7fa6a08a19001b24a1fe5b0739@group.calendar.google.com" },
    { sheet: "General / Unassigned", calId: "c_353ce2919b1d1120857c452710ba491a8277be71b0698ae45b8043f55747e7ab@group.calendar.google.com" }
  ];

  ss.toast("Starting Multi-Calendar Sync. This may take a minute...", "Running", -1);
  let totalEventsCreated = 0;

  CALENDAR_MAPPING.forEach(config => {
    if (!config.calId) return; // Skip if no Calendar ID is provided

    const sheet = ss.getSheetByName(config.sheet);
    if (!sheet) return; // Skip if sheet doesn't exist

    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return; 

    const header = values[0];
    const idxSummary = header.indexOf('Summary');
    const idxStart = header.indexOf('Start');
    const idxEnd = header.indexOf('End');
    const idxAllDay = header.indexOf('All-day');
    const idxLocation = header.indexOf('Location');
    const idxDescription = header.indexOf('Description');

    if (idxSummary === -1 || idxStart === -1 || idxEnd === -1) return;

    const rows = values.slice(1).filter(r => r[idxSummary] && r[idxStart]);
    if (!rows.length) return;

    let minDate = null, maxDate = null;

    rows.forEach(r => {
      const s = new Date(r[idxStart]);
      const e = r[idxEnd] ? new Date(r[idxEnd]) : new Date(r[idxStart]);
      if (!isNaN(s)) {
        if (!minDate || s < minDate) minDate = s;
        if (!maxDate || s > maxDate) maxDate = s;
      }
      if (!isNaN(e)) {
        if (!minDate || e < minDate) minDate = e;
        if (!maxDate || e > maxDate) maxDate = e;
      }
    });

    if (!minDate || !maxDate) return;

    const fromDate = new Date(minDate);
    fromDate.setDate(fromDate.getDate() - 1);
    const toDate = new Date(maxDate);
    toDate.setDate(toDate.getDate() + 1);

    const calendar = CalendarApp.getCalendarById(config.calId);
    if (!calendar) return;

    // Delete existing events to prevent duplicates
    const existingEvents = calendar.getEvents(fromDate, toDate);
    for (let i = 0; i < existingEvents.length; i++) {
      existingEvents[i].deleteEvent();
      Utilities.sleep(20); 
    }

    // Create new events
    rows.forEach(r => {
      const summary = String(r[idxSummary] || '');
      const start = new Date(r[idxStart]);
      let end = r[idxEnd] ? new Date(r[idxEnd]) : new Date(r[idxStart]);
      const allRaw = (idxAllDay !== -1) ? r[idxAllDay] : false;
      const location = (idxLocation !== -1 && r[idxLocation]) ? String(r[idxLocation]) : '';
      const description = (idxDescription !== -1 && r[idxDescription]) ? String(r[idxDescription]) : '';

      if (isNaN(start)) return;
      if (isNaN(end)) end = new Date(start);

      const allDay = (allRaw === true) || (allRaw === 1) || (String(allRaw).toUpperCase() === 'TRUE');
      const options = { description: description, location: location };

      if (allDay) {
        if (start.getTime() === end.getTime()) calendar.createAllDayEvent(summary, start, options);
        else calendar.createAllDayEvent(summary, start, end, options);
      } else {
        calendar.createEvent(summary, start, end, options);
      }
      
      totalEventsCreated++;
      Utilities.sleep(50); 
    });
  });

  ss.toast('Successfully synced ' + totalEventsCreated + ' total events across all calendars!', 'Done!', 8);
}
