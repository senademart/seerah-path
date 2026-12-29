/**
 * SEERAH PATH — Google Apps Script for Orders & Donations
 * Sheet name: "seerah path sysio orders"
 *
 * Setup (1 minute, one-time):
 * 1. Open your Google Sheet: "seerah path sysio orders"
 * 2. Click Extensions > Apps Script
 * 3. Delete any existing code in Code.gs and paste this entire file
 * 4. Click Save, then Deploy > New deployment
 * 5. Select type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 6. Click Deploy, authorize access, and copy the Web app URL (ends with /exec)
 * 7. Paste that URL into `orderWebhookUrl` inside window.SEERAH_CONFIG (or send it in chat)
 */

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var data = JSON.parse(e.postData.contents);
    var now = data.date || new Date().toLocaleString("fr-DZ", { timeZone: "Africa/Algiers" });

    if (data.type === "donation") {
      var donSheet = ss.getSheetByName("Donations") || ss.getSheets()[1];
      donSheet.appendRow([
        now,
        data.ref || "",
        data.name || "",
        data.contact || "",
        Number(data.amount) || 0,
        data.notes || "",
        data.lang || "",
        data.status || "Pledged"
      ]);
      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, type: "donation", ref: data.ref || "" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var orderSheet = ss.getSheetByName("Orders") || ss.getSheets()[0];
    orderSheet.appendRow([
      now,
      data.ref || "",
      data.name || "",
      data.contact || "",
      data.stories || "",
      Number(data.qty) || 0,
      Number(data.total) || 0,
      data.prefLang || "",
      data.notes || "",
      data.channel || "Website",
      data.status || "New"
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, type: "order", ref: data.ref || "" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, service: "Seerah Path Orders & Donations Webhook" }))
    .setMimeType(ContentService.MimeType.JSON);
}
