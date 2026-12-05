// ============================================================================
// GOOGLE APPS SCRIPT FOR SSLC ENGLISH QUIZ TRACKER & LEADERBOARD
// Sheet: SSLC English Quiz Tracker & Leaderboard (English Teachers Hub Theni)
// Author: T.S.RAMACHANDRAN, ELT, GHSS ERASAKKANAYAKANUR
//
// HOW TO DEPLOY (2 MINUTES):
// 1. Open your Google Sheet -> click Extensions -> Apps Script.
// 2. Delete any code in Code.gs and paste this entire script.
// 3. Click Deploy -> New deployment -> Select type: Web app.
// 4. Execute as: Me | Who has access: Anyone -> click Deploy.
// 5. Copy the Web App URL and paste it into `googleScriptUrl` inside `config.js`.
// ============================================================================

function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Responses");
    if (!sheet) {
      sheet = ss.insertSheet("Responses");
    }

    var data = JSON.parse(e.postData.contents);
    sheet.appendRow([
      data.timestamp || new Date().toISOString(),
      data.date || new Date().toLocaleDateString("en-IN"),
      data.name || "",
      data.classSection || "",
      data.school || "",
      data.category || "",
      Number(data.score || 0),
      Number(data.total || 0),
      Number(data.percentage || 0),
      Number(data.bestStreak || 0),
      data.rankEarned || "",
      data.questionSummary || ""
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Responses");
    if (!sheet || sheet.getLastRow() < 2) {
      return ContentService
        .createTextOutput(JSON.stringify([]))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 12).getValues();
    var rows = values
      .filter(function(r) { return r[2] && String(r[2]).trim() !== ""; })
      .map(function(r) {
        return {
          timestamp: r[0],
          date: r[1],
          name: r[2],
          classSection: r[3],
          school: r[4],
          mode: r[5],
          score: Number(r[6]) || 0,
          total: Number(r[7]) || 0,
          percentage: Number(r[8]) || 0,
          streak: Number(r[9]) || 0,
          rankTitle: r[10] || ""
        };
      });

    // Sort by Percentage DESC, Score DESC, Best Streak DESC
    rows.sort(function(a, b) {
      return (b.percentage - a.percentage) || (b.score - a.score) || (b.streak - a.streak);
    });

    return ContentService
      .createTextOutput(JSON.stringify(rows.slice(0, 10)))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify([]))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
