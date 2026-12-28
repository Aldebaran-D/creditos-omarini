// Créditos Omarini - Backend Google Apps Script (API REST)
const SPREADSHEET_ID = '1Aukt2i73YwX7hF2_J6u9EeGKtEkInRV-s_yj5sP7QfM';

function doGet(e) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'all';
  if (action === 'all') {
    const sheets = ['1_Prestamo_Banco','2_Indicadores','3_Clientes','4_Creditos','5_Pagos','6_Usuarios'];
    const result = {};
    sheets.forEach(name => {
      const sh = ss.getSheetByName(name);
      result[name] = sh ? sheetToJson(sh) : [];
    });
    return jsonResponse({ ok: true, data: result });
  }
  const sh = ss.getSheetByName(action);
  return jsonResponse({ ok: !!sh, data: sh ? sheetToJson(sh) : [] });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(body.sheet);
    if (!sheet) return jsonResponse({ ok: false, error: 'Pestaña no encontrada: ' + body.sheet });

    if (body.action === 'append') {
      // Para 4_Creditos usa las columnas:
      // ID_Credito, ID_Cliente, Fecha_De_Prestamo, Valor_Prestamo, Porcentaje_Interes,
      // Total_Cuotas_Meses, Total_Intereses, Interes_Recuperado, Total_A_Pagar, Valor_Cuota,
      // Total_Abonado, Fecha_ult_Abono, Saldo_Pendiente, Fecha_Proxima_Cuota, Estado
      const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      const row = headers.map(h => body.row[h] !== undefined ? body.row[h] : '');
      sheet.appendRow(row);
      return jsonResponse({ ok: true });
    }
    return jsonResponse({ ok: false, error: 'Acción no soportada' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function sheetToJson(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}