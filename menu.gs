function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Calendar Tools")
    .addItem("1. Parse ICS → OUTPUT", "parseICS_to_OUTPUT")
    .addItem("2. Route to Site Sheets", "distributeToSites")
    .addSeparator()
    .addItem("3. Sync All Sites to Calendars", "syncAllCalendars")
    .addToUi();
}
