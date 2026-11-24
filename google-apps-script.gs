/**
 * Database pendaftaran Learning Session -> Google Spreadsheet
 *
 * Cara pakai:
 * 1. Buat Google Sheet baru, lalu buka Extensions > Apps Script.
 * 2. Tempel seluruh kode ini, simpan.
 * 3. Deploy > New deployment > jenis "Web app".
 *      Execute as : Me
 *      Who has access : Anyone
 * 4. Salin URL Web app (berakhiran /exec) dan tempel ke variabel SCRIPT_URL
 *    pada <script id="learning-session"> di index.html.
 * 5. Sheet `Project Requests` menyimpan brief project yang menyetujui pengiriman.
 * 6. (Opsional) Tambahkan Script Property `GEMINI_API_KEY` untuk mengaktifkan Gemini chatbot.
 * 7. Setiap kali kode ini diubah, deploy versi baru Web app.
 */
var SHEET_NAME = 'Pendaftar';
var HEADERS = ['Timestamp', 'Kursus', 'Nama', 'Email', 'WhatsApp', 'Instansi', 'Jurusan/Semester'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var data = (e && e.parameter && e.parameter.mode) ? e.parameter : JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (data.mode === 'chat') return chatReply(data);
    lock.waitLock(15000);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (data.mode === 'project_request') {
      if (!data.consent) throw new Error('Consent is required');
      var projectSheet = ss.getSheetByName('Project Requests') || ss.insertSheet('Project Requests');
      var projectHeaders = ['Timestamp','Nama','Email','Organisasi','Jenis Project','Anggaran','Target Waktu','Detail'];
      if (projectSheet.getLastRow() === 0) {
        projectSheet.appendRow(projectHeaders);
        projectSheet.getRange(1,1,1,projectHeaders.length).setFontWeight('bold');
        projectSheet.setFrozenRows(1);
      }
      projectSheet.appendRow([new Date(),clean(data.nama),clean(data.email),clean(data.organisasi),clean(data.jenis),clean(data.anggaran),clean(data.timeline),clean(data.detail,3000)]);
      return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
    }
    var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.getRange(1,1,1,HEADERS.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    sheet.appendRow([new Date(),clean(data.kursus),clean(data.nama),clean(data.email),"'"+clean(data.whatsapp),clean(data.instansi),clean(data.jurusan)]);
    return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false,error:String(err)})).setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (ignored) {}
  }
}

// Set GEMINI_API_KEY in Apps Script > Project Settings > Script Properties.
// HTML response relays the answer to the embedding page via postMessage (CORS-safe).
function chatReply(data) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  var answer = 'Aku bisa bantu menyusun brief website, aplikasi web, atau integrasi AI. Ceritakan tujuan project, target pengguna, fitur penting, dan waktu pengerjaannya. Untuk mengirim detail lengkap, gunakan formulir project di halaman Contact Us.';
  if (key && data.message) {
    try {
      var history = [];
      try { history = JSON.parse(String(data.history || '[]')).slice(-8); } catch (ignored) {}
      var contents = history.filter(function(m){return m && (m.role==='user'||m.role==='model') && m.text;}).map(function(m){return {role:m.role,parts:[{text:String(m.text).slice(0,700)}]};});
      if (!contents.length || contents[contents.length-1].role !== 'user') contents.push({role:'user',parts:[{text:String(data.message).slice(0,700)}]});
      var response = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/gemini-3.8-flash:generateContent', {
        method:'post', contentType:'application/json', headers:{'x-goog-api-key':key}, muteHttpExceptions:true,
        payload:JSON.stringify({systemInstruction:{parts:[{text:'Kamu adalah kelinci asisten yang ramah untuk website portofolio M. Fawwaz. Jawab dalam Bahasa Indonesia, ringkas, bantu calon klien memperjelas kebutuhan project, jangan menjanjikan harga atau jadwal yang belum disepakati, dan ingatkan agar tidak mengirim data rahasia.'}]},contents:contents,generationConfig:{temperature:0.6,maxOutputTokens:350}})
      });
      var result=JSON.parse(response.getContentText());
      if (result.candidates && result.candidates[0].content.parts[0].text) answer=result.candidates[0].content.parts[0].text;
    } catch (err) { answer='Aku sedang kesulitan tersambung ke asisten AI. Kamu tetap bisa mengirim brief melalui formulir Contact Us atau WhatsApp.'; }
  }
  var safe = JSON.stringify({type:'mf-chat-reply',reply:answer}).replace(/</g,'\\u003c');
  return HtmlService.createHtmlOutput('<!doctype html><meta charset="utf-8"><script>parent.postMessage('+safe+',"*")</script>');
}

// Cegah formula injection di spreadsheet (=, +, -, @ di awal teks)
function clean(v, maxLen) {
  v = String(v == null ? '' : v).trim().slice(0, maxLen || 200);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}