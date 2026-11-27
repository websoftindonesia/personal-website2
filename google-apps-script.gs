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

// ====================== CHATBOT ======================
// Set GEMINI_API_KEY di Apps Script > Project Settings > Script Properties.
// Jawaban dikirim ke halaman website lewat postMessage (aman dari CORS).

// Daftar model dicoba berurutan sampai ada yang berhasil.
var GEMINI_MODELS = ['gemini-3.8-flash', 'gemini-flash-latest', 'gemini-2.5-flash'];

// Pengetahuan yang dipakai chatbot. Ubah bagian ini kalau data kamu berubah.
var KNOWLEDGE = [
  'PROFIL: M. Fawwaz (Muhammad Fawwaz) adalah Software Engineer dan tech enthusiast berbasis di Tangerang Selatan, Indonesia (GMT+7). Fokus: pengembangan fullstack web, aplikasi yang fungsional, intuitif, dan menarik secara visual, serta integrasi AI. Pengalaman membangun aplikasi web 1+ tahun. Saat ini tersedia untuk project baru.',
  'PENDIDIKAN: S1 Teknik Informatika, Universitas Gunadarma (2025-2029). IPA di SMA Muhammadiyah 8 Ciputat (2023-2025). Belajar non-formal lewat bootcamp, kursus, dan proyek mandiri sejak 2023.',
  'SKILL: Frontend (React, Next.js, Tailwind CSS, JavaScript, TypeScript), Backend dan API (Node.js, Express, REST, autentikasi), Database (PostgreSQL, MySQL, Prisma, Supabase), AI dan Machine Learning (Python, LLM, TensorFlow), Cloud dan DevOps (AWS, Docker, CI/CD, Vercel, Netlify), UI engineering (design system, animasi, Figma), Git dan GitHub, code review.',
  'LAYANAN: (1) Web app development: aplikasi web fullstack yang cepat, responsif, mudah dirawat. (2) Backend dan REST API yang aman dan terdokumentasi. (3) Integrasi AI ke produk yang sudah ada. (4) Landing page dan website portofolio. (5) Cloud dan deployment: alur rilis otomatis dan stabil. (6) Code review dan mentoring. Form project juga menerima kebutuhan UI/UX dan prototipe.',
  'PENGALAMAN: Google Student Ambassador 2026; FullStack Engineer di Nexa Community Development; Coordinator Publikasi dan Creative Media di Gerakan Mengajar Desa (Kepulauan Seribu); Vice Project Leader program delegasi ke Thailand di International Youth Goals; Mentor Graphic Designer, Junior Graphic Designer, dan Graphic Design Intern di International Youth Goals; Junior Full-Stack Developer di Satu Langkah Project (React.js dan Node.js, memimpin tim front-end); Junior Software Developer di Bumindo Group.',
  'PORTOFOLIO: E-Commerce B2B Platform (React, Node.js, PostgreSQL); Fitness Tracker App (React Native, Firebase); Analytics Dashboard (React, TypeScript, Chart.js); Breathsafe, PWA pemantau kualitas udara; website Bumindo Group; Satu Langkah, platform relawan (React, Tailwind, Node.js, Supabase, Netlify); website Zyntax untuk layanan optimasi AI dan software development (Next.js, Tailwind, Vercel).',
  'SERTIFIKAT: HMD Mathematic Certificate (Universitas Indonesia), HIMA Fisika Certificate (UGM), Introduction to Programming HTML5 dan CSS (MySkill), JavaScript Algorithms and Data Structures (MySkill), Introduction to Software Engineer (RevoU), Web Programming Fundamentals dan Fundamentals of JavaScript (Dicoding), Artificial Intelligence Training (Yayasan Generasi Maju Berkarya).',
  'KOMUNITAS: GDG Jakarta, Google Student Ambassador, AWS, Dicoding, MySkill, Coursera, RevoU, Hacktiv8.',
  'CARA KERJA: berangkat dari masalah nyata pengguna, komunikasi terbuka, kode bersih dan terdokumentasi, progres selalu terlihat, fokus pada dampak.',
  'KONTAK: WhatsApp 0857-1956-2762, email novalrayan97@gmail.com. Balasan biasanya dalam 1-2 hari kerja (Senin-Jumat, 09.00-17.00 WIB). Brief project bisa dikirim lewat formulir di halaman Contact Us.',
  'LEARNING SESSION: sesi belajar bareng. Info materi, jadwal, dan pendaftaran ada di halaman Learning Session.'
].join('\n');

var SYSTEM_PROMPT = 'Kamu adalah asisten virtual yang ramah untuk website portofolio M. Fawwaz. ' +
  'Jawab dalam bahasa yang dipakai pengguna (utamanya Bahasa Indonesia), singkat, jelas, dan mudah dipahami (maksimal sekitar 5 kalimat, boleh pakai poin singkat). ' +
  'Gunakan DATA di bawah untuk pertanyaan tentang Fawwaz, layanan, pengalaman, portofolio, dan cara menghubunginya. Jangan mengarang fakta tentang Fawwaz yang tidak ada di DATA; kalau tidak tahu, katakan terus terang dan arahkan ke formulir Contact Us atau WhatsApp. ' +
  'Kamu juga boleh menjawab pertanyaan umum seputar pembuatan website, aplikasi, AI, dan teknologi untuk membantu calon klien. ' +
  'Bantu calon klien memperjelas kebutuhan: tujuan, target pengguna, fitur utama, dan target waktu. ' +
  'Jangan menjanjikan harga, jadwal, atau kesepakatan; katakan bahwa itu dibahas langsung dengan Fawwaz setelah brief diterima. ' +
  'Ingatkan agar tidak mengirim data rahasia (password, data pribadi sensitif) di chat. Tolak permintaan yang berbahaya atau tidak pantas dengan sopan.\n\nDATA:\n' + KNOWLEDGE;

function chatReply(data) {
  var message = String(data.message || '').slice(0, 700);
  var answer = '';
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (key && message) answer = askGemini(key, data, message);
  if (!answer) answer = localAnswer(message);
  var safe = JSON.stringify({type:'mf-chat-reply',reply:answer}).replace(/</g,'\\u003c');
  // Halaman ini berjalan di iframe bersarang milik Google, jadi kirim ke window.top (website), bukan parent.
  return HtmlService.createHtmlOutput('<!doctype html><meta charset="utf-8"><script>(window.top||window.parent).postMessage('+safe+',"*")</script>')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Mengembalikan teks jawaban Gemini, atau '' jika semua model gagal (error dicatat di Log eksekusi).
function askGemini(key, data, message) {
  var history = [];
  try { history = JSON.parse(String(data.history || '[]')).slice(-8); } catch (ignored) {}
  var contents = history.filter(function(m){return m && (m.role==='user'||m.role==='model') && m.text;})
    .map(function(m){return {role:m.role,parts:[{text:String(m.text).slice(0,700)}]};});
  if (!contents.length || contents[contents.length-1].role !== 'user') contents.push({role:'user',parts:[{text:message}]});
  // Gemini mensyaratkan giliran dimulai dari 'user'.
  while (contents.length && contents[0].role !== 'user') contents.shift();
  var body = JSON.stringify({
    systemInstruction: {parts:[{text:SYSTEM_PROMPT}]},
    contents: contents,
    generationConfig: {temperature:0.5, maxOutputTokens:800}
  });
  for (var i = 0; i < GEMINI_MODELS.length; i++) {
    try {
      var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + GEMINI_MODELS[i] + ':generateContent', {
        method:'post', contentType:'application/json', headers:{'x-goog-api-key':key}, muteHttpExceptions:true, payload:body
      });
      var result = JSON.parse(res.getContentText());
      var parts = result.candidates && result.candidates[0] && result.candidates[0].content && result.candidates[0].content.parts;
      var text = parts ? parts.map(function(x){return x.text || '';}).join('').trim() : '';
      if (text) return text;
      Logger.log('Gemini [' + GEMINI_MODELS[i] + '] ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 400));
    } catch (err) {
      Logger.log('Gemini [' + GEMINI_MODELS[i] + '] exception: ' + err);
    }
  }
  return '';
}

// Jawaban cadangan tanpa AI: dipakai jika API key belum diisi atau Gemini sedang gagal.
function localAnswer(msg) {
  var t = String(msg).toLowerCase();
  function has() { for (var i = 0; i < arguments.length; i++) if (t.indexOf(arguments[i]) > -1) return true; return false; }
  var contact = ' Untuk membahas lebih detail, kirim brief lewat formulir di halaman Contact Us atau hubungi WhatsApp 0857-1956-2762.';
  if (has('harga','biaya','tarif','budget','anggaran','berapa')) return 'Biaya tergantung ruang lingkup: jenis project, jumlah fitur, dan target waktu. Fawwaz tidak menetapkan harga di chat; estimasinya dibahas setelah kamu mengirim brief project.' + contact;
  if (has('lama','durasi','deadline','waktu pengerjaan','kapan selesai','timeline')) return 'Durasi pengerjaan bergantung pada kompleksitas project. Landing page biasanya lebih singkat dibanding aplikasi web fullstack. Jadwal pastinya disepakati setelah brief diterima.' + contact;
  if (has('layanan','jasa','bisa bantu','service','bikin','buat website','buat aplikasi','membuat')) return 'Layanan Fawwaz: pembuatan aplikasi web fullstack, backend dan REST API, integrasi AI, landing page dan website portofolio, deployment cloud, serta code review dan mentoring.' + contact;
  if (has('skill','tech stack','teknologi','bahasa pemrograman','react','node','python','keahlian')) return 'Tech stack Fawwaz: React, Next.js, Tailwind CSS, JavaScript/TypeScript di frontend; Node.js, Express, REST API di backend; PostgreSQL, MySQL, Prisma, Supabase untuk database; Python, LLM, dan TensorFlow untuk AI; serta Git, Docker, AWS, dan Vercel.';
  if (has('pengalaman','experience','kerja di','riwayat')) return 'Pengalaman Fawwaz antara lain FullStack Engineer di Nexa Community Development, Junior Full-Stack Developer di Satu Langkah Project, Junior Software Developer di Bumindo Group, serta peran kepemimpinan dan mentoring di International Youth Goals dan Gerakan Mengajar Desa. Ia juga Google Student Ambassador 2026.';
  if (has('portofolio','portfolio','proyek','project sebelumnya','karya','contoh')) return 'Beberapa karya Fawwaz: platform E-Commerce B2B, aplikasi Fitness Tracker, Analytics Dashboard, PWA Breathsafe, website Bumindo Group, platform relawan Satu Langkah, dan website Zyntax. Detailnya ada di halaman Portfolio.';
  if (has('sertifikat','certificate','sertifikasi')) return 'Fawwaz memiliki sertifikat dari Universitas Indonesia, UGM, MySkill, RevoU, dan Dicoding, mencakup pemrograman web, JavaScript, rekayasa perangkat lunak, dan AI. Lengkapnya ada di halaman Certification.';
  if (has('pendidikan','kuliah','kampus','sekolah','education','universitas')) return 'Fawwaz menempuh S1 Teknik Informatika di Universitas Gunadarma (2025-2029), dan sebelumnya IPA di SMA Muhammadiyah 8 Ciputat. Ia juga belajar lewat bootcamp dan proyek mandiri.';
  if (has('learning','sesi','kursus','kelas','daftar')) return 'Info materi, jadwal, dan pendaftaran Learning Session ada di halaman Learning Session. Setelah mengisi formulir, kamu diarahkan ke grup WhatsApp sesi.';
  if (has('kontak','hubungi','whatsapp','wa ','email','telepon','alamat','lokasi','domisili')) return 'Kamu bisa menghubungi Fawwaz lewat WhatsApp 0857-1956-2762 atau email novalrayan97@gmail.com. Ia berbasis di Tangerang Selatan, dan balasan biasanya dalam 1-2 hari kerja (Senin-Jumat, 09.00-17.00 WIB).';
  if (has('siapa','tentang','profil','kenalan')) return 'Fawwaz adalah Software Engineer dan tech enthusiast dari Tangerang Selatan yang fokus pada pengembangan fullstack web dan integrasi AI. Ia tersedia untuk project baru.' + contact;
  if (has('halo','hai','hallo','hello','hi ','pagi','siang','sore','malam') || t.length < 6) return 'Halo! Aku asisten virtual M. Fawwaz. Kamu bisa tanya soal layanan, pengalaman, portofolio, atau ceritakan ide project kamu.';
  return 'Aku bisa bantu menyusun brief website, aplikasi web, atau integrasi AI. Ceritakan tujuan project, target pengguna, fitur penting, dan waktu pengerjaannya.' + contact;
}

// Cegah formula injection di spreadsheet (=, +, -, @ di awal teks)
function clean(v, maxLen) {
  v = String(v == null ? '' : v).trim().slice(0, maxLen || 200);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

// Tes manual: pilih fungsi ini di editor lalu klik Jalankan, kemudian buka Log eksekusi.
// Jika Gemini gagal (key/model salah), pesan errornya tercatat di log.
function testGemini() {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) { Logger.log('GEMINI_API_KEY belum diisi di Script Properties.'); return; }
  var text = askGemini(key, {history: '[]'}, 'Apa saja layanan Fawwaz?');
  Logger.log(text ? 'BERHASIL: ' + text : 'GAGAL: lihat baris "Gemini [...]" di log untuk penyebabnya.');
}
