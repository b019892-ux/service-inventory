// =========================================================
// IT PRO ACTIVIST — Code.gs-এর একদম শেষে যোগ করুন
// তারপর Deploy → New deployment → Web app করুন
// Execute as: Me  |  Who has access: Anyone
// =========================================================

/**
 * GET handler — ping ও সব রেকর্ড আনার জন্য
 */
function doGet(e) {
  const action   = (e && e.parameter && e.parameter.action)   || '';
  const callback = (e && e.parameter && e.parameter.callback) || '';

  let output = {};

  if (action === 'ping') {
    output = { status: 'ok', sheet: 'Database' };
  } else if (action === 'getAll') {
    output = { records: _getAllRecords() };
  } else if (action === 'save' && e.parameter.d) {
    try { const p = JSON.parse(e.parameter.d); _saveRecord(p.data); output = { success: true }; }
    catch (err) { output = { error: err.toString() }; }
  } else if (action === 'delete') {
    if (e.parameter.sl) { _deleteRecord({sl: e.parameter.sl}); }
    else if (e.parameter.d) { try { const p = JSON.parse(e.parameter.d); _deleteRecord(p.data || p); } catch (e) {} }
    output = { success: true };
  } else {
    output = { status: 'ok' };
  }

  if (callback) {
    return ContentService.createTextOutput(callback + '(' + JSON.stringify(output) + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return _json(output);
}

/**
 * POST handler — রেকর্ড সেভ / আপডেট করার জন্য (fallback)
 */
function doPost(e) {
  try {
    const raw = (e.parameter && e.parameter.data) || e.postData.contents;
    const p = JSON.parse(raw);
    if (p.action === 'save' || p.action === 'update') {
      _saveRecord(p.data);
    }
    if (p.action === 'delete') {
      _deleteRecord(p.data);
    }
    return _json({ success: true });
  } catch (err) {
    return _json({ error: err.toString() });
  }
}

// ─── Database শীট থেকে সব রেকর্ড পড়া ──────────────────────
function _getAllRecords() {
  const db   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Database');
  const rows = db.getDataRange().getValues();
  const out  = [];

  // HEADERS: A:SL, B:Date, C:Name, D:Phone, E:Model, F:Problem,
  // G:Note, H:ReceivedBy, I:Engineer, J:EngNote, K:Report,
  // L:Cost, M:BillNo, N:PayDate, O:DeliveryDate, P:DeliveryBy,
  // Q:CommAgent, R:CommDiscount, S:SubmittedOn, T:User

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;

    out.push({
      id:          String(r[0]) + '_' + (r[18] instanceof Date ? r[18].getTime() : i),
      sl:          String(r[0]  || ''),
      date:        _fmtD(r[1]),
      name:        String(r[2]  || ''),
      phone:       String(r[3]  || ''),
      model:       String(r[4]  || ''),
      problem:     String(r[5]  || ''),
      note:        String(r[6]  || ''),
      receivedBy:  String(r[7]  || ''),
      engineer:    String(r[8]  || ''),
      engNote:     String(r[9]  || ''),
      report:      String(r[10] || ''),
      cost:        String(r[11] || ''),
      billNo:      String(r[12] || ''),
      payDate:     _fmtD(r[13]),
      deliveryDate:_fmtD(r[14]),
      deliveryBy:  String(r[15] || ''),
      commAgent:   String(r[16] || ''),
      commDiscount:String(r[17] || ''),
    });
  }
  return out;
}

// ─── রেকর্ড সেভ বা আপডেট ────────────────────────────────────
function _saveRecord(d) {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const home = ss.getSheetByName('Home');

  home.getRange('D4').setValue(d.sl    || '');
  home.getRange('D5').setValue(d.date  ? _parseDate(d.date)    : '');
  home.getRange('D6').setValue(d.name  || '');
  home.getRange('D7').setValue(d.phone || '');
  home.getRange('D8').setValue(d.model || '');
  home.getRange('D9').setValue(d.problem    || '');
  home.getRange('D10').setValue(d.note      || '');
  home.getRange('D11').setValue(d.receivedBy|| '');
  home.getRange('D12').setValue(d.commAgent || '');

  home.getRange('H4').setValue(d.engineer    || '');
  home.getRange('H5').setValue(d.engNote     || '');
  home.getRange('H6').setValue(d.report      || '');
  home.getRange('H7').setValue(d.cost        || 0);
  home.getRange('H8').setValue(d.billNo      || '');
  home.getRange('H9').setValue(d.payDate     ? _parseDate(d.payDate)     : '');
  home.getRange('H10').setValue(d.deliveryDate? _parseDate(d.deliveryDate): '');
  home.getRange('H11').setValue(d.deliveryBy || '');
  home.getRange('H12').setValue(d.commDiscount|| '');

  saveReceived();
  updatePendingDeliverySheet();
}

// ─── Home শীট → Database শীটে রেকর্ড যোগ ────────────────
function saveReceived() {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const home = ss.getSheetByName('Home');
  const db   = ss.getSheetByName('Database');
  if (!db) { console.error('Database sheet not found'); return; }

  const row = [
    home.getRange('D4').getValue(),   // A:SL
    home.getRange('D5').getValue(),   // B:Date
    home.getRange('D6').getValue(),   // C:Name
    home.getRange('D7').getValue(),   // D:Phone
    home.getRange('D8').getValue(),   // E:Model
    home.getRange('D9').getValue(),   // F:Problem
    home.getRange('D10').getValue(),  // G:Note
    home.getRange('D11').getValue(),  // H:ReceivedBy
    home.getRange('H4').getValue(),   // I:Engineer
    home.getRange('H5').getValue(),   // J:EngNote
    home.getRange('H6').getValue(),   // K:Report
    home.getRange('H7').getValue(),   // L:Cost
    home.getRange('H8').getValue(),   // M:BillNo
    home.getRange('H9').getValue(),   // N:PayDate
    home.getRange('H10').getValue(),  // O:DeliveryDate
    home.getRange('H11').getValue(),  // P:DeliveryBy
    home.getRange('D12').getValue(),  // Q:CommAgent
    home.getRange('H12').getValue(),  // R:CommDiscount
    new Date(),                        // S:SubmittedOn
    Session.getActiveUser().getEmail() // T:User
  ];
  db.appendRow(row);
}

function updatePendingDeliverySheet() {
  // আপনার প্রয়োজন অনুযায়ী এখানে কোড দিন (ঐচ্ছিক)
}

// ─── রেকর্ড ডিলিট ────────────────────────────────────────
function _deleteRecord(d) {
  if (!d || typeof d !== 'object' || !d.sl) { console.error('_deleteRecord: invalid param', JSON.stringify(d)); return; }
  const db = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Database');
  if (!db) { console.error('Database sheet not found'); return; }
  const rows = db.getDataRange().getValues();
  const targetSl = String(d.sl).trim();
  for (let i = rows.length - 1; i > 0; i--) {
    if (String(rows[i][0]).trim() === targetSl) {
      db.deleteRow(i + 1);
      console.log('_deleteRecord: deleted row ' + (i+1) + ' with SL=' + targetSl);
      return;
    }
  }
  console.warn('_deleteRecord: SL not found:', targetSl);
}

// ─── Date parse helper (noon = safe against timezone shift) ──
function _parseDate(v) {
  if (!v) return '';
  const d = new Date(v);
  if (isNaN(d)) return '';
  d.setHours(12, 0, 0, 0);
  return d;
}

// ─── তারিখ ফরম্যাটার ────────────────────────────────────────
function _fmtD(val) {
  if (!val) return '';
  if (val instanceof Date) {
    if (isNaN(val)) return '';
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return val.toString().trim();
}

// ─── JSON Response helper ────────────────────────────────────
function _json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
