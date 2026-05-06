// ================ Ayarlar ================
const SHEET_ID = '1qFjFQJCn0sSUxH473sE4vaG8wy2z6bjcFloTMotU9_Y';
const SHEET_NAME = 'Sevkler';
const VERSION = 'row-per-batch-v2'; // dağıtım doğrulama için

// ================ Util ================
function getSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  
  // Sheet yoksa oluştur
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  
  ensureHeaderAndMigrate(sheet);
  return sheet;
}

function ensureHeaderAndMigrate(sheet) {
  const HEADER = ['Tarih','Saat','Ürün Kodu','Palet No','Şarjlar','Adetler','Açıklama'];

  // Hiç satır yoksa yeni başlık yaz
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADER);
    return;
  }

  // 8. kolon ve sonrası NE OLURSA OLSUN sil (H,I,...)
  const lastCol = sheet.getLastColumn();
  if (lastCol > HEADER.length) {
    for (let c = lastCol; c > HEADER.length; c--) {
      sheet.deleteColumn(c);
    }
  }

  // Başlığı sabitle (eksikse kolon ekle, farklıysa üzerine yaz)
  const nowCols = sheet.getLastColumn();
  if (nowCols < HEADER.length) {
    sheet.insertColumnsAfter(nowCols, HEADER.length - nowCols);
  }
  sheet.getRange(1, 1, 1, HEADER.length).setValues([HEADER]);
}

function buildHtmlResponse(message, ok) {
  const color = ok ? '#16a34a' : '#dc2626';
  const html = `
<html><head><meta charset="UTF-8"></head>
<body style="font-family:Segoe UI,Arial;background:#111;color:#eee;padding:20px">
  <div style="padding:12px 16px;border-radius:8px;background:#222;border:1px solid #333">
    <div style="font-weight:600;margin-bottom:8px;color:${color}">${ok?'OK':'HATA'}</div>
    <div style="white-space:pre-wrap;font-size:13px">${message}</div>
  </div>
</body></html>`;
  return HtmlService.createHtmlOutput(html).setTitle('Yanıt');
}

function buildJsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function parseIncoming(e) {
  let raw = (e && e.parameter && e.parameter.data) ? e.parameter.data : null;
  if (!raw && e && e.postData && e.postData.contents) raw = e.postData.contents;
  if (!raw) return { error: 'Gönderide veri yok (data veya ham body yok).' };

  try {
    const obj = JSON.parse(raw);
    return { data: obj };
  } catch (err) {
    return { error: 'JSON parse hatası: ' + err.message };
  }
}

function makeRows(payload) {
  const productCode = payload.productCode || '';
  const palletNo = payload.palletNo || '';
  const description = payload.description || '';
  const ts = payload.timestamp || new Date().toISOString();
  const dt = new Date(ts);
  const tarih = Utilities.formatDate(dt, 'Europe/Istanbul', 'yyyy-MM-dd');
  const saat  = Utilities.formatDate(dt, 'Europe/Istanbul', 'HH:mm:ss');

  const list = Array.isArray(payload.batches) ? payload.batches : [];
  if (list.length === 0) {
    return [[tarih, saat, productCode, palletNo, '', '', description]];
  }
  return list.map(b => [
    tarih,
    saat,
    productCode,
    palletNo,
    (b.batchNo || '').trim(),
    String(b.quantity ?? '').trim(),
    description
  ]);
}

function appendPayload(sheet, payloadObj) {
  const rows = makeRows(payloadObj);
  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, 7).setValues(rows);
  return rows.length;
}

// ================ HTTP Handlers ================
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';
  if (action === 'ping') return ContentService.createTextOutput('pong').setMimeType(ContentService.MimeType.TEXT);
  if (action === 'json_ping') return buildJsonResponse({ status: 'ok', version: VERSION, time: new Date().toISOString() });
  if (action === 'fix_header') {
    const sheet = getSheet(); // ensureHeaderAndMigrate çağrısı zaten içinde çalışır
    return buildHtmlResponse('Başlık ve kolonlar sabitlendi (7 kolona düşürüldü).', true);
  }
  if (action === 'save_get') {
    const sheet = getSheet();
    const raw = (e && e.parameter && e.parameter.data) ? e.parameter.data : null;
    if (!raw) return buildHtmlResponse('GET data parametresi yok', false);
    let obj; try { obj = JSON.parse(raw); } catch(err) { return buildHtmlResponse('GET JSON parse hatası: ' + err.message, false); }
    const count = appendPayload(sheet, obj);
    return buildHtmlResponse(`GET: ${count} satır eklendi.`, true);
  }
  return buildHtmlResponse('Geçerli endpoint. ?action=ping / ?action=json_ping / ?action=save_get / ?action=fix_header', true);
}

function doPost(e) {
  const sheet = getSheet();
  const parsed = parseIncoming(e);
  if (parsed.error) return buildHtmlResponse('Hata: ' + parsed.error, false);
  try {
    const count = appendPayload(sheet, parsed.data);
    return buildHtmlResponse(`POST: ${count} satır eklendi.`, true);
  } catch(err) {
    return buildHtmlResponse('Satır ekleme hatası: ' + err.message, false);
  }
}
