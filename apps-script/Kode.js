/**
 * MOM Morning Briefing – Tim Marketing
 * Database: Google Sheets (sheet Users, MOM, Actions)
 * Jalankan setup() sekali, lalu Deploy > New deployment > Web app.
 */
const ROLES = {
  mgr: 'Manager Marketing',
  ecom: 'E-commerce Specialist',
  cd: 'Creative Director',
  host: 'Leader Host Live',
  gudang: 'Leader Gudang Marketing'
};
const TZ = 'Asia/Jakarta';

function doGet(e) {
  if (e && e.parameter && e.parameter.src === 'web') {
    return ContentService.createTextOutput(HtmlService.createHtmlOutputFromFile('Web').getContent()).setMimeType(ContentService.MimeType.TEXT);
  }
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('MOM Morning Briefing')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** API JSON untuk halaman di GitHub Pages. */
function doPost(e) {
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  try {
    const req = JSON.parse(e.postData.contents);
    const API = secureApi_();
    const fn = API[req.fn];
    if (!fn) throw new Error('Fungsi tidak dikenal.');
    return out({ ok: true, data: fn.apply(null, req.args || []) });
  } catch (err) {
    return out({ ok: false, error: String((err && err.message) || err) });
  }
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/** Jalankan SEKALI dari editor untuk membuat sheet & akun awal. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const make = (name, headers) => {
    let sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:Z').setNumberFormat('@'); // simpan semua sebagai teks
    return sh;
  };
  const u = make('Users', ['Nama', 'Peran (kode)', 'PIN']);
  make('MOM', ['Tanggal', 'Peran', 'Nama', 'Catatan', 'Diperbarui']);
  make('Actions', ['ID', 'Tanggal', 'Tugas', 'PIC', 'Deadline', 'Selesai', 'Dibuat oleh']);
  if (u.getLastRow() < 2) {
    u.getRange(2, 1, 5, 3).setValues([
      ['Manager Marketing', 'mgr', '1111'],
      ['E-commerce Specialist', 'ecom', '2222'],
      ['Creative Director', 'cd', '3333'],
      ['Leader Host Live', 'host', '4444'],
      ['Leader Gudang Marketing', 'gudang', '5555']
    ]);
  }
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && ss.getSheets().length > 3) ss.deleteSheet(s1);
}

/* ---------- helper ---------- */
const sh_ = n => SpreadsheetApp.getActive().getSheetByName(n);
const now_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
function rows_(name) {
  const sh = sh_(name), n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, sh.getLastColumn()).getDisplayValues();
}
function auth_(a) {
  if (!a) throw new Error('Silakan login ulang.');
  const u = rows_('Users').find(r => String(r[0]).trim().toLowerCase() === String(a.nama).trim().toLowerCase() && String(r[2]) === String(a.pin));
  if (!u) throw new Error('Nama atau PIN salah.');
  return { nama: String(u[0]), peran: String(u[1]) };
}
function withLock_(fn) {
  const l = LockService.getScriptLock(); l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}

/* ---------- API untuk halaman ---------- */
function getConfig() {
  return { roles: ROLES, names: rows_('Users').map(r => String(r[0])) };
}

function login(nama, pin) {
  const u = auth_({ nama, pin });
  return { nama: u.nama, peran: u.peran, pin: String(pin) };
}

function getDay(a, tanggal) {
  auth_(a);
  const entries = {};
  rows_('MOM').filter(r => String(r[0]) === tanggal)
    .forEach(r => entries[r[1]] = { text: String(r[3]), nama: String(r[2]), at: String(r[4]) });
  const actions = rows_('Actions').filter(r => String(r[1]) === tanggal)
    .map(r => ({ id: String(r[0]), task: String(r[2]), pic: String(r[3]), due: String(r[4]), done: String(r[5]) === 'TRUE', by: String(r[6]) }));
  const days = [...new Set(rows_('MOM').map(r => String(r[0])))].sort().reverse().slice(0, 14);
  return { entries, actions, days };
}

function saveEntry(a, tanggal, text) {
  const u = auth_(a);
  return withLock_(() => {
    const sh = sh_('MOM'), data = rows_('MOM');
    const i = data.findIndex(r => String(r[0]) === tanggal && String(r[1]) === u.peran);
    const row = [tanggal, u.peran, u.nama, text, now_()];
    if (i >= 0) sh.getRange(i + 2, 1, 1, 5).setValues([row]);
    else sh.appendRow(row);
    return row[4];
  });
}

function addAction(a, tanggal, task, pic, due) {
  const u = auth_(a);
  if (!task) throw new Error('Tugas kosong.');
  return withLock_(() => {
    const id = 'A' + Date.now();
    sh_('Actions').appendRow([id, tanggal, task, pic, due || '', 'FALSE', u.nama]);
    return id;
  });
}

function setActionDone(a, id, done) {
  auth_(a);
  return withLock_(() => {
    const i = rows_('Actions').findIndex(r => String(r[0]) === id);
    if (i >= 0) sh_('Actions').getRange(i + 2, 6).setValue(done ? 'TRUE' : 'FALSE');
    return true;
  });
}

function deleteAction(a, id) {
  const u = auth_(a);
  return withLock_(() => {
    const data = rows_('Actions'), i = data.findIndex(r => String(r[0]) === id);
    if (i < 0) return true;
    if (u.peran !== 'mgr' && String(data[i][6]) !== u.nama) throw new Error('Hanya pembuat atau Manager yang bisa menghapus.');
    sh_('Actions').deleteRow(i + 2);
    return true;
  });
}

/* ---------- Transkripsi rekaman suara (Gemini API) ---------- */
function transcribe(a, b64, mime, name) {
  auth_(a);
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Fitur transkripsi belum diaktifkan. Manager perlu mengisi GEMINI_API_KEY di Script Properties.');
  mime = normMime_(mime, name);
  const prompt = 'Transkripsikan rekaman suara berikut menjadi teks Bahasa Indonesia sesuai yang diucapkan, rapikan tanda baca. ' +
    'Jika pembicara menyebut beberapa poin, tulis sebagai daftar dengan awalan "• ". Jangan menambah informasi yang tidak diucapkan. Keluarkan hanya teks transkrip.';
  const models = (props.getProperty('GEMINI_MODEL') || 'gemini-3.5-flash,gemini-flash-latest,gemini-2.5-flash').split(',');
  let last = '';
  for (const m of models) {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m.trim() + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-goog-api-key': key },
      payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }, { inline_data: { mime_type: mime, data: b64 } }] }] })
    });
    const code = res.getResponseCode(), body = res.getContentText();
    if (code === 200) {
      const j = JSON.parse(body);
      const parts = (((j.candidates || [])[0] || {}).content || {}).parts || [];
      const out = parts.map(p => p.text || '').join('').trim();
      if (out) return out;
      throw new Error('Tidak ada suara yang bisa dikenali di rekaman.');
    }
    last = code + ': ' + body.slice(0, 200);
    if ([400, 401, 403].indexOf(code) >= 0) break; // kunci/format salah: jangan coba model lain
  }
  throw new Error('Layanan transkripsi gagal (' + last + ')');
}

function normMime_(mime, name) {
  const ext = String(name || '').split('.').pop().toLowerCase();
  const map = { m4a: 'audio/mp4', mp4: 'audio/mp4', aac: 'audio/aac', mp3: 'audio/mpeg', wav: 'audio/wav', ogg: 'audio/ogg', oga: 'audio/ogg', opus: 'audio/ogg', webm: 'audio/webm', amr: 'audio/amr', '3gp': 'audio/3gpp', flac: 'audio/flac' };
  if (mime && mime.indexOf('audio/') === 0 && mime !== 'audio/x-m4a') return mime;
  return map[ext] || 'audio/mpeg';
}

/** Jalankan sekali dari editor untuk memberi izin akses ke layanan transkripsi. */
function authorize() { UrlFetchApp.fetch('https://www.google.com'); return 'OK'; }

/** Cek kunci Gemini (boleh dihapus). */
function cekGemini() {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) { Logger.log('KUNCI BELUM ADA'); return; }
  const models = (PropertiesService.getScriptProperties().getProperty('GEMINI_MODEL') || 'gemini-3.5-flash,gemini-flash-latest,gemini-2.5-flash').split(',');
  for (const m of models) {
    const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m.trim() + ':generateContent', {method:'post', contentType:'application/json', muteHttpExceptions:true, headers:{'x-goog-api-key': key}, payload: JSON.stringify({contents:[{parts:[{text:'Balas satu kata: siap'}]}]})});
    Logger.log(m + ' -> ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 160));
    if (r.getResponseCode() === 200) break;
  }
}
