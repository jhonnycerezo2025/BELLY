const SPREADSHEET_ID = "1cVv6t3KVh3RB3nzI2CXMmNoiKl-Q8QfcygAsMb0lkd4";
const SHEET_NAME = "Respuestas cumpleaños Anabelly";

function doGet() {
  return json({ ok: true, message: "Conectado" });
}

function doPost(e) {
  const data = JSON.parse((e.postData && e.postData.contents) || "{}");
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  ensureHeaders(sheet);

  if (data.action === "respond") {
    return saveResponse(sheet, data);
  }

  return saveInvitation(sheet, data);
}

function ensureHeaders(sheet) {
  const headers = [
    "Token",
    "Nombre",
    "WhatsApp",
    "Estado",
    "Fecha cumpleaños",
    "Lugar",
    "Link invitación",
    "Fecha de envío",
    "Fecha de respuesta",
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
}

function saveInvitation(sheet, data) {
  const now = new Date();
  const token = String(data.token || "").trim();
  const name = String(data.name || "").trim();
  const phone = String(data.phone || "").replace(/\D/g, "");

  if (!token || !name || !phone) {
    return json({ ok: false, error: "Faltan datos" });
  }

  const rowIndex = findRowByToken(sheet, token);
  const row = [
    token,
    name,
    phone,
    "Pendiente",
    String(data.eventDate || "15 de julio"),
    String(data.place || "Camiri"),
    String(data.inviteUrl || ""),
    now,
    "",
  ];

  if (rowIndex === -1) {
    sheet.appendRow(row);
  } else {
    sheet.getRange(rowIndex, 1, 1, row.length).setValues([row]);
  }

  return json({ ok: true });
}

function saveResponse(sheet, data) {
  const token = String(data.token || "").trim();
  const response = data.response === "yes" ? "Asistirá" : "No podrá";
  const rowIndex = findRowByToken(sheet, token);

  if (rowIndex === -1) {
    return json({ ok: false, error: "Invitación no encontrada" });
  }

  sheet.getRange(rowIndex, 4).setValue(response);
  sheet.getRange(rowIndex, 9).setValue(new Date());
  return json({ ok: true });
}

function findRowByToken(sheet, token) {
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === token) return i + 1;
  }
  return -1;
}

function json(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
