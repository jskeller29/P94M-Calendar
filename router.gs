function distributeToSites() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const outputSheet = ss.getSheetByName("OUTPUT");
  if (!outputSheet) throw new Error("Run the Parser first to generate the OUTPUT sheet.");

  ss.toast("Applying filters and routing to sites...", "Running", -1);

  // 1. Get Deleted UIDs
  let deletedSheet = ss.getSheetByName("Deleted");
  if (!deletedSheet) {
    deletedSheet = ss.insertSheet("Deleted");
    deletedSheet.appendRow(["UID"]);
  }
  const deletedData = deletedSheet.getRange("A:A").getValues();
  const deletedUIDs = new Set(deletedData.map(r => String(r[0]).trim()).filter(String));

  // 2. Get OUTPUT Data
  const data = outputSheet.getDataRange().getValues();
  if (data.length < 2) return;
  const headers = data.shift(); // Remove and save headers
  
  const idxUID = headers.indexOf("UID");
  const idxStart = headers.indexOf("Start");
  const idxSite = headers.indexOf("Site");

  // 3. Set Date Cutoff (Today - 15 days)
  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - 15);

  // 4. Filter and Group by Site
  const siteData = {};

  data.forEach(row => {
    const uid = String(row[idxUID]).trim();
    const start = new Date(row[idxStart]);
    const site = row[idxSite] || "General / Unassigned";

    // Only keep it if it is NOT deleted AND is recent/future
    if (!deletedUIDs.has(uid) && start >= cutoff) {
      if (!siteData[site]) siteData[site] = [];
      siteData[site].push(row);
    }
  });

  // 5. Write to Individual Site Sheets
  Object.keys(siteData).forEach(site => {
    let sheet = ss.getSheetByName(site);
    if (!sheet) sheet = ss.insertSheet(site);
    
    sheet.clearContents();
    sheet.appendRow(headers);
    
    if (siteData[site].length > 0) {
      sheet.getRange(2, 1, siteData[site].length, headers.length).setValues(siteData[site]);
      sheet.getRange(2, 3, siteData[site].length, 2).setNumberFormat("yyyy-mm-dd hh:mm"); // Format dates
    }
  });

  ss.toast("Successfully routed events to site sheets!", "Done", 5);
}
