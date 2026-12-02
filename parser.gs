const ICS_URL = "https://calendar.google.com/calendar/ical/r7gve8ghn1flb8og6pj6r4eip4dsuo39%40import.calendar.google.com/public/basic.ics";

function parseICS_to_OUTPUT() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let OUT = ss.getSheetByName("OUTPUT");
  if (!OUT) OUT = ss.insertSheet("OUTPUT");
  OUT.clearContents();

  const response = UrlFetchApp.fetch(ICS_URL, { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) throw new Error("Failed to fetch calendar.");
  
  let text = response.getContentText();
  text = text.replace(/BEGIN:VEVENT/ig, "\r\nBEGIN:VEVENT\r\n");
  text = text.replace(/END:VEVENT/ig, "\r\nEND:VEVENT\r\n");

  const rawLines = text.split(/\r?\n/);
  const lines = [];
  for (let i = 0; i < rawLines.length; i++) {
    let line = rawLines[i];
    if (line.match(/^[ \t]/)) {
      if (lines.length > 0) lines[lines.length - 1] += line.substring(1);
    } else {
      lines.push(line.trim());
    }
  }

  const events = [];
  let current = null;
  const ICS_KEYS = ["BEGIN", "END", "DTSTART", "DTEND", "DTSTAMP", "UID", "URL", "CREATED", "DESCRIPTION", "LAST-MODIFIED", "SEQUENCE", "STATUS", "SUMMARY", "TRANSP", "RRULE", "LOCATION", "EXDATE"];

  for (let i = 0; i < lines.length; i++) {
    let line = lines[i];
    if (!line) continue;
    if (line === "BEGIN:VEVENT") { current = {}; continue; }
    if (line === "END:VEVENT") { if (current) events.push(current); current = null; continue; }
    if (!current) continue;

    const idx = line.indexOf(":");
    if (idx < 0) continue;
    const fullKey = line.substring(0, idx);
    const value = line.substring(idx + 1);
    const keyBase = fullKey.split(";")[0];

    if (ICS_KEYS.indexOf(keyBase) !== -1) {
      if (keyBase === "EXDATE") {
        if (!current.EXDATES) current.EXDATES = [];
        current.EXDATES.push(...value.split(","));
      } else {
        current[keyBase] = value;
      }
    }
  }

  const output = [];
  output.push(["UID", "Summary", "Start", "End", "All-day", "Location", "Description", "Site"]);

  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - 15);

  events.forEach(ev => {
    const dtStartRaw = ev["DTSTART"] || "";
    let dtEndRaw = ev["DTEND"] || "";
    if (!dtStartRaw) return;
    if (!dtEndRaw) dtEndRaw = dtStartRaw;

    const hasAllDay = /^\d{8}$/.test(dtStartRaw);
    const start0 = parseICSDate(dtStartRaw, hasAllDay);
    const end0 = parseICSDate(dtEndRaw, hasAllDay);
    if (!(start0 instanceof Date) || !(end0 instanceof Date)) return;

    const summary = unescapeICS(ev["SUMMARY"]);
    const location = unescapeICS(ev["LOCATION"]);
    let desc = cleanDescription(ev["DESCRIPTION"] || "");
    const url = ev["URL"] || "";
    if (url) desc += (desc ? " " : "") + "Read more: " + url;

    // Detect the site!
    const site = detectSite(summary, location);

    let exDates = [];
    if (ev.EXDATES) {
      ev.EXDATES.forEach(ex => {
        let exD = parseICSDate(ex, hasAllDay);
        if (exD instanceof Date) exDates.push(exD.getTime());
      });
    }

    const rule = parseRRULE(ev["RRULE"] || "");
    let maxOccurrences = 1, freq = "DAILY", interval = 1, untilDate = null, byDayTarget = null;

    if (rule) {
      freq = rule.FREQ || "DAILY";
      if (rule.INTERVAL) interval = parseInt(rule.INTERVAL, 10) || 1;
      if (rule.COUNT) maxOccurrences = parseInt(rule.COUNT, 10) || 1;
      else if (rule.UNTIL) {
        maxOccurrences = 730;
        let parsedUntil = parseICSDate(rule.UNTIL, false);
        if (parsedUntil instanceof Date) untilDate = parsedUntil;
      } else maxOccurrences = 365;

      if (rule.BYDAY) {
        const dayMap = { "SU":0, "MO":1, "TU":2, "WE":3, "TH":4, "FR":5, "SA":6 };
        byDayTarget = rule.BYDAY.split(",").map(d => dayMap[d.trim().slice(-2).toUpperCase()]).filter(n => n !== undefined);
      }
    }

    let currentStart = new Date(start0.getTime());
    let currentEnd = new Date(end0.getTime());
    let count = 0, loopCount = 0;

    while (count < maxOccurrences && loopCount < 2000) {
      loopCount++;
      if (untilDate && currentStart > untilDate) break;

      let isDayOfWeekMatch = true;
      if (byDayTarget && byDayTarget.length > 0 && freq === "WEEKLY") {
         if (!byDayTarget.includes(currentStart.getDay()) && currentStart.getTime() !== start0.getTime()) {
             isDayOfWeekMatch = false; 
         }
      }

      if (isDayOfWeekMatch) {
        if (!exDates.includes(currentStart.getTime())) {
          if (currentEnd >= cutoff) {
            output.push([
              (ev["UID"] || "") + (count > 0 ? ("::" + (count + 1)) : ""),
              summary, new Date(currentStart.getTime()), new Date(currentEnd.getTime()), hasAllDay, location, desc, site
            ]);
          }
        }
        count++; 
      }

      if (freq === "DAILY") {
        currentStart.setDate(currentStart.getDate() + interval);
        currentEnd.setDate(currentEnd.getDate() + interval);
      } else if (freq === "WEEKLY") {
        if (byDayTarget && byDayTarget.length > 0) {
          currentStart.setDate(currentStart.getDate() + 1);
          currentEnd.setDate(currentEnd.getDate() + 1);
          if (currentStart.getDay() === 0 && interval > 1) { 
            currentStart.setDate(currentStart.getDate() + (interval - 1) * 7);
            currentEnd.setDate(currentEnd.getDate() + (interval - 1) * 7);
          }
        } else {
          currentStart.setDate(currentStart.getDate() + (7 * interval));
          currentEnd.setDate(currentEnd.getDate() + (7 * interval));
        }
      } else if (freq === "MONTHLY") {
        currentStart.setMonth(currentStart.getMonth() + interval);
        currentEnd.setMonth(currentEnd.getMonth() + interval);
      } else if (freq === "YEARLY") {
        currentStart.setFullYear(currentStart.getFullYear() + interval);
        currentEnd.setFullYear(currentEnd.getFullYear() + interval);
      } else break; 
    }
  });

  if (output.length <= 1) {
    OUT.getRange("A1").setValue("No recent/future events found.");
    return;
  }

  OUT.getRange(1, 1, output.length, output[0].length).setValues(output);
  OUT.getRange(2, 3, output.length - 1, 2).setNumberFormat("yyyy-mm-dd hh:mm");
  OUT.getRange(2, 1, output.length - 1, output[0].length).sort({ column: 3, ascending: true });
}

// --- HELPERS ---
function detectSite(summary, location) {
  const text = (summary + " " + location).toLowerCase();
  
  // Upgraded regex: Now catches "15M", "P15M", "@ 15", "(15:", and "(15)"
  if (/\b(15m|p15m)\b|@\s*15\b|\(\s*15\s*[:\)]/i.test(text)) return "P94M @ 15";
  if (/\b(51m|p51m)\b|@\s*51\b|\(\s*51\s*[:\)]/i.test(text)) return "P94M @ 51";
  if (/\b(188m|p188m)\b|@\s*188\b|\(\s*188\s*[:\)]/i.test(text)) return "P94M @ 188";
  if (/\b(276m|p276m)\b|@\s*276\b|\(\s*276\s*[:\)]/i.test(text)) return "P94M @ 276";
  if (/\b(281m|p281m)\b|@\s*281\b|\(\s*281\s*[:\)]/i.test(text)) return "P94M @ 281";
  if (/\b(340m|p340m)\b|@\s*340\b|\(\s*340\s*[:\)]/i.test(text)) return "P94M @ 340";
  if (/\b(361m|p361m)\b|@\s*361\b|\(\s*361\s*[:\)]/i.test(text)) return "P94M @ 361";
  if (/\b(397m|p397m)\b|@\s*397\b|\(\s*397\s*[:\)]/i.test(text)) return "P94M @ 397";
  if (/\bclinton\b/i.test(text)) return "Clinton";
  
  return "General / Unassigned";
}

function unescapeICS(str) {
  if (!str) return "";
  let res = str.replace(/\\,/g, ",").replace(/\\;/g, ";").replace(/\\n/gi, " ");
  return res.replace(/&#8217;/g, "’").replace(/&#8216;/g, "‘").replace(/&#8220;/g, "“").replace(/&#8221;/g, "”").replace(/&#39;/g, "'").replace(/&quot;/g, '"').replace(/&amp;/g, '&').replace(/&nbsp;/g, ' ');
}

function cleanDescription(raw) {
  if (!raw) return "";
  let desc = raw.replace(/\\n/g, " ").replace(/\\,/g, ",").replace(/\\;/g, ";").replace(/\\\t/g, " ").replace(/\\\s*/g, " ");
  desc = desc.replace(/^<div[^>]*>/i, "").replace(/<[^>]*>/g, " ").replace(/&#8217;/g, "’").replace(/&#8216;/g, "‘").replace(/&#8220;/g, "“").replace(/&#8221;/g, "”").replace(/&#39;/g, "'").replace(/&quot;/g, '"').replace(/&amp;/g, '&').replace(/&nbsp;/g, ' ');
  return desc.replace(/\\/g, "").replace(/Offi ce/gi, "Office").replace(/read\s*mo\s*re/gi, "").replace(/read\s*more/gi, "").replace(/\s+/g, " ").trim().replace(/(\w{1,4})\s+([A-Za-z0-9._%+-]+@)/g, "$1$2");
}

function parseRRULE(rrule) {
  if (!rrule) return null;
  const out = {};
  String(rrule).split(";").forEach(p => {
    const idx = p.indexOf("=");
    if (idx > -1) out[p.substring(0, idx).trim().toUpperCase()] = p.substring(idx + 1).trim();
  });
  return Object.keys(out).length ? out : null;
}

function parseICSDate(str, allDay) {
  if (!str) return "";
  if (allDay || /^\d{8}$/.test(str)) {
    return new Date(parseInt(str.substring(0, 4), 10), parseInt(str.substring(4, 6), 10) - 1, parseInt(str.substring(6, 8), 10), 12, 0, 0); 
  }
  let m = str.match(/^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})Z$/);
  if (m) return new Date(Date.UTC(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10), parseInt(m[4], 10), parseInt(m[5], 10), parseInt(m[6], 10)));
  m = str.match(/^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})$/);
  if (m) return new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10), parseInt(m[4], 10), parseInt(m[5], 10), parseInt(m[6], 10));
  return str;
}
