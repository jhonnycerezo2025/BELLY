const SPREADSHEET_ID = "1cVv6t3KVh3RB3nzI2CXMmNoiKl-Q8QfcygAsMb0lkd4";
const SHEET_NAME = "Respuestas cumpleaños Anabelly";

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, message: "Conectado" }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents || "{}");
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  const now = new Date();
  const phone = String(data.phone || "").replace(/\D/g, "");
  const name = String(data.name || "").trim();
  const state = String(data.state || "pending");
  const origin = String(data.origin || "Página simple");

  if (!phone || !name) {
    return json({ ok: false, error: "Faltan datos" });
  }

  const values = sheet.getDataRange().getValues();
  let rowIndex = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][1]).replace(/\D/g, "") === phone) {
      rowIndex = i + 1;
      break;
    }
  }

  const sentAt = data.sentAt ? new Date(data.sentAt) : now;
  const respondedAt = state === "pending" ? "" : now;

  if (rowIndex === -1) {
    sheet.appendRow([name, phone, state, sentAt, respondedAt, origin]);
  } else {
    sheet.getRange(rowIndex, 1, 1, 6).setValues([
      [name, phone, state, values[rowIndex - 1][3] || sentAt, respondedAt, origin],
    ]);
  }

  return json({ ok: true });
}

function json(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
