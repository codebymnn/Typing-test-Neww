/*
Setup steps:
1. Create a new Google Sheet.
2. Open Extensions → Apps Script.
3. Paste this code into the script editor.
4. Deploy → New deployment → Web app.
5. Execute as: Me, Who has access: Anyone.
6. Copy the /exec URL and paste it into CONFIG.SHEET_API_URL in index.html.
*/

function doPost(e) {
  const data = JSON.parse(e.postData.getDataAsString());
  const action = data.action || "";
  const sheet = SpreadsheetApp.getActiveSpreadsheet();

  let usersSheet = sheet.getSheetByName("Users");
  if (!usersSheet) {
    usersSheet = sheet.insertSheet("Users");
    usersSheet.appendRow(["username", "passwordHash", "createdAt"]);
  }

  let historySheet = sheet.getSheetByName("History");
  if (!historySheet) {
    historySheet = sheet.insertSheet("History");
    historySheet.appendRow(["username", "date", "mode", "wpm", "acc", "errors"]);
  }

  let certSheet = sheet.getSheetByName("CertRequests");
  if (!certSheet) {
    certSheet = sheet.insertSheet("CertRequests");
    certSheet.appendRow(["id", "username", "name", "wpm", "level", "xp", "status", "requestedAt"]);
  }

  if (action === "signup") {
    const existing = usersSheet.getDataRange().getDisplayValues().slice(1).find(r => r[0] === data.username);
    if (existing) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, message: "Username already exists." }));
    }
    const hash = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, data.password, Utilities.Charset.UTF_8);
    const hashHex = hash.map(b => (b < 0 ? b + 256 : b).toString(16).padStart(2, "0")).join("");
    usersSheet.appendRow([data.username, hashHex, new Date().toISOString()]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true, message: "Signed up" }));
  }

  if (action === "login") {
    const rows = usersSheet.getDataRange().getDisplayValues().slice(1);
    const userRow = rows.find(r => r[0] === data.username);
    if (!userRow) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, message: "Invalid credentials." }));
    }
    const hash = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, data.password, Utilities.Charset.UTF_8);
    const hashHex = hash.map(b => (b < 0 ? b + 256 : b).toString(16).padStart(2, "0")).join("");
    if (userRow[1] !== hashHex) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, message: "Invalid credentials." }));
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: true, message: "Signed in", user: { username: data.username } }));
  }

  if (action === "saveHistory") {
    historySheet.appendRow([data.entry.username, data.entry.date, data.entry.mode, data.entry.wpm, data.entry.acc, data.entry.errors]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }));
  }

  if (action === "getHistory") {
    const rows = historySheet.getDataRange().getDisplayValues().slice(1);
    const history = rows.map(r => ({ username: r[0], date: r[1], mode: r[2], wpm: Number(r[3]), acc: Number(r[4]), errors: Number(r[5]) }));
    return ContentService.createTextOutput(JSON.stringify({ ok: true, history }));
  }

  if (action === "certRequest") {
    certSheet.appendRow([data.entry.id, data.entry.username, data.entry.name, data.entry.wpm, data.entry.level, data.entry.xp, data.entry.status, data.entry.requestedAt]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }));
  }

  if (action === "certStatus") {
    const rows = certSheet.getDataRange().getDisplayValues().slice(1);
    const request = rows.find(r => r[1] === data.username);
    return ContentService.createTextOutput(JSON.stringify({ ok: true, request: request ? { id: request[0], username: request[1], name: request[2], wpm: Number(request[3]), level: Number(request[4]), xp: Number(request[5]), status: request[6], requestedAt: request[7] } : null }));
  }

  if (action === "certList") {
    const rows = certSheet.getDataRange().getDisplayValues().slice(1);
    const requests = rows.map(r => ({ id: r[0], username: r[1], name: r[2], wpm: Number(r[3]), level: Number(r[4]), xp: Number(r[5]), status: r[6], requestedAt: r[7] }));
    return ContentService.createTextOutput(JSON.stringify({ ok: true, requests }));
  }

  if (action === "certDecision") {
    const rows = certSheet.getDataRange().getDisplayValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] === data.id) {
        certSheet.getRange(i + 1, 7).setValue(data.status);
        break;
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: true }));
  }

  return ContentService.createTextOutput(JSON.stringify({ ok: true }));
}
