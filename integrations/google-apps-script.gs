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
 * 7. Sheet `Testimoni` menyimpan testimoni pengunjung. Kolom Status berisi 'Tampil';
 *    ubah menjadi 'Sembunyikan' untuk menyembunyikan testimoni dari website.
 * 8. Setiap kali kode ini diubah, deploy versi baru Web app
 *    (Deploy > Manage deployments > Edit > Version: New version).
 */
var SHEET_NAME = 'Pendaftar';
var TESTI_SHEET = 'Testimoni';
var TESTI_HEADERS = ['Timestamp', 'ID', 'Nama', 'Peran', 'Rating', 'Testimoni', 'Status'];
var HEADERS = ['Timestamp', 'Kursus', 'Nama', 'Email', 'WhatsApp', 'Instansi', 'Jurusan/Semester'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var data = (e && e.parameter && e.parameter.mode) ? e.parameter : JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (data.mode === 'chat') return chatReply(data);
    lock.waitLock(15000);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (data.mode === 'testimonial') {
      if (!data.consent) throw new Error('Consent is required');
      var nama = clean(data.nama, 60), pesan = clean(data.pesan, 500);
      if (!nama || pesan.length < 10) throw new Error('Invalid testimonial');
      var tSheet = ss.getSheetByName(TESTI_SHEET) || ss.insertSheet(TESTI_SHEET);
      if (tSheet.getLastRow() === 0) {
        tSheet.appendRow(TESTI_HEADERS);
        tSheet.getRange(1,1,1,TESTI_HEADERS.length).setFontWeight('bold');
        tSheet.setFrozenRows(1);
      }
      var rating = Math.max(1, Math.min(5, parseInt(data.rating, 10) || 5));
      tSheet.appendRow([new Date(), clean(data.id, 40), nama, clean(data.peran, 80), rating, pesan, 'Tampil']);
      return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
    }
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

// Mengirim daftar testimoni (JSONP) agar bisa dibaca website dari domain mana pun.
// Hanya nama, peran, rating, dan isi testimoni yang dikirim; tidak ada data pribadi lain.
function doGet(e) {
  var p = (e && e.parameter) || {};
  var items = [];
  if (p.mode === 'testimonials') {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TESTI_SHEET);
    if (sheet && sheet.getLastRow() > 1) {
      var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, TESTI_HEADERS.length).getValues();
      for (var i = rows.length - 1; i >= 0 && items.length < 60; i--) {
        var r = rows[i];
        if (String(r[6]).toLowerCase() === 'sembunyikan' || !r[2] || !r[5]) continue;
        items.push({id: String(r[1] || ('row' + (i + 2))), nama: String(r[2]), peran: String(r[3] || ''), rating: Number(r[4]) || 5, pesan: String(r[5])});
      }
      items.reverse(); // lama -> baru, testimoni terbaru tampil paling akhir
    }
  }
  var out = JSON.stringify({ok: true, items: items});
  var cb = String(p.callback || '');
  if (/^[A-Za-z_$][\w$]*$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + out + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

// Set GEMINI_API_KEY in Apps Script > Project Settings > Script Properties.
// HTML response relays the answer to the embedding page via postMessage (CORS-safe).
function chatReply(data) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  var answer = 'Aku bisa bantu menyusun brief website, aplikasi web, atau integrasi AI. Ceritakan tujuan project, target pengguna, fitur penting, dan waktu pengerjaannya. Untuk mengirim detail lengkap, gunakan formulir project di halaman Contact Us.';
  if (key && data.message) {
    try {
      var history = [];
      try { history = JSON.parse(String(data.history || '[]')).slice(-4); } catch (ignored) {}
      var contents = history.filter(function(m){return m && (m.role==='user'||m.role==='model') && m.text;}).map(function(m){return {role:m.role,parts:[{text:String(m.text).slice(0,350)}]};});
      if (!contents.length || contents[contents.length-1].role !== 'user') contents.push({role:'user',parts:[{text:String(data.message).slice(0,350)}]});
      var response = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent', {
        method:'post', contentType:'application/json', headers:{'x-goog-api-key':key}, muteHttpExceptions:true, timeout:12000,
        payload:JSON.stringify({systemInstruction:{parts:[{text:'Kamu adalah kelinci asisten yang ramah untuk website portofolio M. Fawwaz. Jawab dalam Bahasa Indonesia, ringkas, bantu calon klien memperjelas kebutuhan project, jangan menjanjikan harga atau jadwal yang belum disepakati, dan ingatkan agar tidak mengirim data rahasia.'}]},contents:contents,generationConfig:{temperature:0.6,maxOutputTokens:140,thinkingConfig:{thinkingLevel:"minimal"}}})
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