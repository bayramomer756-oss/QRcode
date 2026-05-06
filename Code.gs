const VERSION        = 'v20-dual-write';
const SPREADSHEET_ID = '1y-OAK2vXbbkL4cCgxSqL1KOV-RvvOEAW-INkvinABgY';
const SHEET_NAME     = 'FRENBU Palet Sistemi';
const QR_DATA_SHEET  = 'QRData';
const QR_BASE_URL    = 'https://quickchart.io/qr';
const LINK_TEXT      = 'QR kod fotoğraf linki';

function jsonOut(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet_(name) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(name || SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(name || SHEET_NAME);
    if (name === QR_DATA_SHEET) {
      sh.getRange(1, 1, 1, 5).setValues([['ID', 'Urun Kodu', 'Palet No', 'Sarjlar (JSON)', 'Olusturma Tarihi']]);
      sh.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#1a1a1a').setFontColor('#ffffff').setHorizontalAlignment('center');
      [120, 100, 120, 300, 180].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    } else {
      sh.getRange(1, 1, 1, 7).setValues([['Tarih', 'Saat', 'Urun Kodu', 'Palet No', 'Sarj No', 'Adet', 'QR Kod fotografı linki']]);
      sh.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#1a1a1a').setFontColor('#ffffff').setHorizontalAlignment('center');
      [100, 80, 100, 120, 120, 80, 260].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    }
  }
  return sh;
}

function doGet(e) {
  const a = (e && e.parameter && e.parameter.action) || 'ping';

  if (a === 'get') {
    const id = e.parameter.id;
    if (!id) return jsonOut({ success: false, error: 'ID eksik', version: VERSION });
    const sh = getOrCreateSheet_(QR_DATA_SHEET);
    const data = sh.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        return jsonOut({
          success: true,
          id: data[i][0],
          productCode: data[i][1],
          palletNo: data[i][2],
          batches: JSON.parse(data[i][3] || '[]'),
          timestamp: data[i][4]
        });
      }
    }
    return jsonOut({ success: false, error: 'QR ID bulunamadi: ' + id, version: VERSION });
  }

  if (a === 'getByPaletNo') {
    const palletNo = (e.parameter.palletNo || '').trim();
    const productCode = (e.parameter.productCode || '').trim();
    
    if (!palletNo) return jsonOut({ success: false, error: 'Palet No eksik', version: VERSION });
    
    const sh = getOrCreateSheet_(QR_DATA_SHEET);
    const data = sh.getDataRange().getValues();

    const prodCodeUpper = productCode.toUpperCase();
    const foundPallets = [];
    
    for (let i = 1; i < data.length; i++) {
      const rowPaletNo = String(data[i][2] || '').trim();
      const rowProductCode = String(data[i][1] || '').trim();
      
      if (rowPaletNo === palletNo) {
        foundPallets.push(rowProductCode);
        if (productCode && rowProductCode.toUpperCase() !== prodCodeUpper) continue;
        return jsonOut({
          success: true,
          id: data[i][0],
          productCode: data[i][1],
          palletNo: data[i][2],
          batches: JSON.parse(data[i][3] || '[]'),
          timestamp: data[i][4]
        });
      }
    }
    
    if (foundPallets.length > 0) {
      return jsonOut({ success: false, error: 'Palet ' + palletNo + ' bulundu ama urun kodu eslesmiyor. Bulunan: ' + foundPallets.join(', '), version: VERSION });
    }
    return jsonOut({ success: false, error: 'Palet bulunamadi: ' + palletNo, version: VERSION });
  }

  if (a === 'create') {
    const raw = e.parameter.data || '';
    if (!raw) return jsonOut({ success: false, message: 'data parametresi eksik', version: VERSION });

    let data;
    try {
      data = JSON.parse(raw);
    } catch {
      return jsonOut({ success: false, message: 'Gecersiz JSON', version: VERSION });
    }

    let id = data.id;
    if (!id) {
      const now = new Date();
      const dateStr = Utilities.formatDate(now, 'GMT+3', 'yyMMdd');
      const random = Math.random().toString(36).substr(2, 4).toUpperCase();
      id = dateStr + random;
    }

    const now = new Date();
    const timestamp = Utilities.formatDate(now, 'GMT+3', 'dd.MM.yyyy HH:mm:ss');
    const tarih = Utilities.formatDate(now, 'GMT+3', 'dd.MM.yyyy');
    const saat = Utilities.formatDate(now, 'GMT+3', 'HH:mm');

    const shQR = getOrCreateSheet_(QR_DATA_SHEET);
    const batchesJson = JSON.stringify(data.batches || []);
    if (shQR.getLastRow() === 0) {
      shQR.appendRow(['ID', 'Urun Kodu', 'Palet No', 'Sarjlar (JSON)', 'Olusturma Tarihi']);
    }
    shQR.appendRow([id, data.productCode || '', data.palletNo || '', batchesJson, timestamp]);

    const shMain = getOrCreateSheet_(SHEET_NAME);
    const batches = data.batches || [];
    const qrUrl = QR_BASE_URL + '?text=' + encodeURIComponent(id) + '&size=300&margin=2&ecLevel=H';

    if (batches.length > 0) {
      const startRow = shMain.getLastRow() + 1;
      const rows = batches.map(b => [
        tarih,
        saat,
        data.productCode || '',
        data.palletNo || '',
        b.batchNo || '',
        parseInt(b.quantity, 10) || 0
      ]);

      shMain.getRange(startRow, 1, rows.length, 6).setValues(rows);

      for (let i = 0; i < rows.length; i++) {
        const cell = shMain.getRange(startRow + i, 7);
        ensurePlainUrlThenRich(cell, qrUrl, LINK_TEXT);
      }
    }

    return jsonOut({ success: true, id: id, version: VERSION });
  }

  if (a === 'selftest') {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = getOrCreateSheet_();
    return jsonOut({ ok: true, version: VERSION, lastRow: sh.getLastRow(), locale: ss.getSpreadsheetLocale && ss.getSpreadsheetLocale() });
  }

  if (a === 'migrate') return jsonOut(migrateFixAllG());

  return jsonOut({ ok: true, version: VERSION });
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || (e && e.parameter && e.parameter.data) || '';
    if (!raw) return jsonOut({ success: false, message: 'Bos govde', version: VERSION });
    let data;
    try {
      data = JSON.parse(raw);
    } catch {
      return jsonOut({ success: false, message: 'Gecersiz JSON', version: VERSION });
    }

    const a = data.action || (e && e.parameter && e.parameter.action) || 'save';

    if (a === 'create') {
      let id = data.id;
      if (!id) {
        const now = new Date();
        const dateStr = Utilities.formatDate(now, 'GMT+3', 'yyMMdd');
        const random = Math.random().toString(36).substr(2, 4).toUpperCase();
        id = dateStr + random;
      }

      const now = new Date();
      const timestamp = Utilities.formatDate(now, 'GMT+3', 'dd.MM.yyyy HH:mm:ss');
      const tarih = Utilities.formatDate(now, 'GMT+3', 'dd.MM.yyyy');
      const saat = Utilities.formatDate(now, 'GMT+3', 'HH:mm');

      const shQR = getOrCreateSheet_(QR_DATA_SHEET);
      const batchesJson = JSON.stringify(data.batches || []);
      if (shQR.getLastRow() === 0) {
        shQR.appendRow(['ID', 'Urun Kodu', 'Palet No', 'Sarjlar (JSON)', 'Olusturma Tarihi']);
      }
      shQR.appendRow([id, data.productCode || '', data.palletNo || '', batchesJson, timestamp]);

      const shMain = getOrCreateSheet_(SHEET_NAME);
      const batches = data.batches || [];
      const qrUrl = QR_BASE_URL + '?text=' + encodeURIComponent(id) + '&size=300&margin=2&ecLevel=H';

      if (batches.length > 0) {
        const startRow = shMain.getLastRow() + 1;
        const rows = batches.map(b => [
          tarih,
          saat,
          data.productCode || '',
          data.palletNo || '',
          b.batchNo || '',
          parseInt(b.quantity, 10) || 0
        ]);

        shMain.getRange(startRow, 1, rows.length, 6).setValues(rows);

        for (let i = 0; i < rows.length; i++) {
          const cell = shMain.getRange(startRow + i, 7);
          ensurePlainUrlThenRich(cell, qrUrl, LINK_TEXT);
        }
      }

      return jsonOut({ success: true, id: id, version: VERSION });
    }

    if (a === 'decode') return jsonOut(decodeQRData(data.qrCode));
    if (a === 'search') return jsonOut(searchByPalletNo(data.palletNo));
    if (a === 'getByPaletNo') return jsonOut(getByPaletNo(data.palletNo, data.productCode));
    if (a === 'stats') return jsonOut(getStatistics());
    return jsonOut({ success: false, message: 'Gecersiz action', version: VERSION });
  } catch (err) {
    return jsonOut({ success: false, message: String(err), version: VERSION });
  }
}

function ensurePlainUrlThenRich(cell, url, text) {
  cell.clearContent();
  cell.setFormula('');
  cell.setNumberFormat('@');
  cell.setValue(url);
  SpreadsheetApp.flush();

  try {
    const rt = SpreadsheetApp.newRichTextValue().setText(text).setLinkUrl(url).build();
    cell.setRichTextValue(rt);
  } catch (e) { }

  SpreadsheetApp.flush();

  if (cell.getFormula() || cell.getDisplayValue() === '#ERROR!') {
    cell.clearContent();
    cell.setFormula('');
    cell.setNumberFormat('@');
    cell.setValue(url);
  }

  cell.setNote('by ' + VERSION);
}

function migrateFixAllG() {
  const sh = getOrCreateSheet_();
  const lr = sh.getLastRow();
  if (lr < 2) return { ok: true, fixed: 0, version: VERSION };
  let fixed = 0;
  for (let r = 2; r <= lr; r++) {
    const cell = sh.getRange(r, 7);
    const v = String(cell.getValue() || '');
    const f = cell.getFormula();
    if (f || /^=\s*HYPERLINK\(/i.test(v) || v === '#ERROR!') {
      const m = v.match(/^=\s*HYPERLINK\(\s*"([^"]+)"/i) || (f ? f.match(/^=\s*HYPERLINK\(\s*"([^"]+)"/i) : null);
      const url = m ? m[1] : v;
      ensurePlainUrlThenRich(cell, url, LINK_TEXT);
      fixed++;
    }
  }
  return { ok: true, fixed, version: VERSION };
}

function decodeQRData(qrCode) {
  try {
    const parts = (qrCode || '').split('|');
    const r = { productCode: '', palletNo: '', batches: [] };
    parts.forEach(p => {
      if (p.startsWith('P:')) r.productCode = p.substring(2);
      else if (p.startsWith('L:')) r.palletNo = p.substring(2);
      else if (p.startsWith('B:')) {
        p.substring(2).split(',').forEach(b => {
          let qty = '', bn = b;
          for (let i = b.length - 1; i >= 0; i--) {
            if (/[0-9]/.test(b[i])) qty = b[i] + qty;
            else { bn = b.substring(0, i + 1); break; }
          }
          r.batches.push({ batchNo: bn, quantity: qty || '0' });
        });
      }
    });
    return { success: true, data: r, version: VERSION };
  } catch (err) {
    return { success: false, message: 'QR cozilemedi: ' + err, version: VERSION };
  }
}

function searchByPalletNo(palletNo) {
  try {
    const sh = getOrCreateSheet_();
    const d = sh.getDataRange().getValues();
    const out = [];
    for (let i = 1; i < d.length; i++) {
      if (d[i][3] === palletNo) {
        out.push({
          tarih: d[i][0],
          saat: d[i][1],
          urunKodu: d[i][2],
          paletNo: d[i][3],
          sarjNo: d[i][4],
          adet: d[i][5],
          qrLink: d[i][6]
        });
      }
    }
    return out.length ? { success: true, data: out, version: VERSION } : { success: false, message: 'Palet bulunamadi', version: VERSION };
  } catch (err) {
    return { success: false, message: 'Arama hatasi: ' + err, version: VERSION };
  }
}

function getByPaletNo(palletNo, productCode) {
  try {
    const sh = getOrCreateSheet_(QR_DATA_SHEET);
    const data = sh.getDataRange().getValues();
    const prodCodeTrimmed = (productCode || '').trim().toUpperCase();
    const paletNoTrimmed = (palletNo || '').trim();

    const foundPallets = [];
    for (let i = 1; i < data.length; i++) {
      const rowPaletNo = String(data[i][2] || '').trim();
      const rowProductCode = String(data[i][1] || '').trim().toUpperCase();
      
      if (rowPaletNo === paletNoTrimmed) {
        foundPallets.push(rowProductCode);
        if (prodCodeTrimmed && rowProductCode !== prodCodeTrimmed) continue;
        return {
          success: true,
          id: data[i][0],
          productCode: data[i][1],
          palletNo: data[i][2],
          batches: JSON.parse(data[i][3] || '[]'),
          timestamp: data[i][4]
        };
      }
    }
    
    if (foundPallets.length > 0) {
      return { success: false, message: 'Palet ' + paletNoTrimmed + ' bulundu ama urun kodu eslesmiyor. Bulunan kodlar: ' + foundPallets.join(', '), version: VERSION };
    }
    return { success: false, message: 'Palet bulunamadi: ' + paletNoTrimmed, version: VERSION };
  } catch (err) {
    return { success: false, message: 'Hata: ' + err, version: VERSION };
  }
}

function getStatistics() {
  try {
    const sh = getOrCreateSheet_();
    const d = sh.getDataRange().getValues();
    const toplamKayit = Math.max(0, d.length - 1);
    let toplamAdet = 0, bugunKayit = 0, bugunAdet = 0;
    const bugun = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd.MM.yyyy');
    for (let i = 1; i < d.length; i++) {
      const adet = parseInt(d[i][5]) || 0;
      toplamAdet += adet;
      if (d[i][0] === bugun) {
        bugunKayit++;
        bugunAdet += adet;
      }
    }
    return { success: true, data: { toplamKayit, toplamAdet, bugunKayit, bugunAdet }, version: VERSION };
  } catch (err) {
    return { success: false, message: 'Istatistik alinamadi: ' + err, version: VERSION };
  }
}

function testWrite() {
  const sh = getOrCreateSheet_();
  const cell = sh.getRange(2, 7);
  ensurePlainUrlThenRich(cell, 'https://google.com', 'TEST link');
}
