function doGet(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var values = sheet.getDataRange().getValues();
    var inscritos = [];

    for (var i = 1; i < values.length; i++) {
      var row = values[i];
      if (!row[1] && !row[5]) continue;
      inscritos.push({
        id: i,
        dataHora: String(row[0] || ""),
        nome: String(row[1] || ""),
        cargo: String(row[2] || ""),
        funcao: String(row[3] || ""),
        contato: String(row[4] || ""),
        email: String(row[5] || "")
      });
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, inscritos: inscritos }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["Data/Hora", "Nome completo", "Cargo", "Função", "Contato", "E-mail"]);
    }

    var p = e.parameter || {};
    var dataHora = Utilities.formatDate(new Date(), "America/Fortaleza", "dd/MM/yyyy HH:mm:ss");

    sheet.appendRow([
      dataHora,
      p.nome || "",
      p.cargo || "",
      p.funcao || "",
      p.contato || "",
      p.email || ""
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
