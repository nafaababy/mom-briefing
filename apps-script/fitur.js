/**
 * Fitur tambahan MOM Morning Briefing:
 *  (1) Pengingat otomatis (email + WhatsApp opsional)
 *  (2) Ringkasan AI harian (Gemini) + usulan tugas
 *  (4) Tugas lintas hari
 *
 * Semua nama global di file ini berawalan "mom"/"fx" agar tidak bentrok dengan Kode.js, pin.js, secure.js.
 * Fungsi API didaftarkan di secureApi_() (secure.js) dan dibungkus withSession_.
 *
 * Script Properties (opsional, ada nilai bawaan):
 *   REMINDER_TIME  "08:00"         jam pengingat ke anggota yang belum lapor
 *   RECAP_TIME     "09:30"         jam rekap ke Manager
 *   REMINDER_DAYS  "1,2,3,4,5,6"   hari aktif (1=Senin … 7=Minggu)
 *   APP_URL        link aplikasi di pesan
 *   WA_TOKEN       token Fonnte (kosong = WhatsApp dilewati)
 *   GEMINI_API_KEY, GEMINI_MODEL   (sama seperti transcribe)
 *
 * Setelah deploy, jalankan installTriggers() SEKALI dari editor untuk memberi izin & memasang jadwal.
 */

const FX_DEFAULTS = {
  REMINDER_TIME: '08:00',
  RECAP_TIME: '09:30',
  REMINDER_DAYS: '1,2,3,4,5,6',
  APP_URL: 'https://nafaababy.github.io/mom-briefing/'
};
const FX_DAY_NAMES = ['', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu', 'Minggu'];

/* ===================== helper ===================== */
const fxProps_ = () => PropertiesService.getScriptProperties();
const fxToday_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');

function fxMgrOnly_(me) {
  if (!me || me.peran !== 'mgr') throw new Error('Hanya Manager yang bisa memakai fitur ini.');
}
function fxDate_(t) {
  t = String(t || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(t)) throw new Error('Tanggal tidak valid.');
  return t;
}
function fxCfg_() {
  const p = fxProps_().getProperties(), c = {};
  Object.keys(FX_DEFAULTS).forEach(k => c[k] = String(p[k] || FX_DEFAULTS[k]).trim());
  c.WA_TOKEN = String(p.WA_TOKEN || '').trim();
  c.days = c.REMINDER_DAYS.split(/[,\s]+/).map(Number).filter(n => n >= 1 && n <= 7);
  return c;
}
function fxHM_(s, def) {
  const m = /^(\d{1,2})[:.](\d{2})$/.exec(String(s).trim());
  const h = m ? Number(m[1]) : def[0], mi = m ? Number(m[2]) : def[1];
  return [Math.min(23, h), Math.min(59, mi)];
}
function fxIsActiveDay_(cfg, d) {
  const dow = Number(Utilities.formatDate(d || new Date(), TZ, 'u')); // 1=Senin
  return cfg.days.indexOf(dow) >= 0;
}

// Semua user + kolom opsional Email/WhatsApp (dicari berdasarkan judul kolom).
function fxUsers_() {
  const sh = sh_('Users'), n = sh.getLastRow(), w = sh.getLastColumn();
  if (n < 2) return [];
  const v = sh.getRange(1, 1, n, w).getDisplayValues();
  const hdr = v[0].map(h => String(h).trim().toLowerCase());
  const ie = hdr.indexOf('email'), iw = hdr.indexOf('whatsapp');
  return v.slice(1).filter(r => String(r[0]).trim()).map(r => ({
    nama: String(r[0]).trim(), peran: String(r[1]).trim(),
    email: ie >= 0 ? String(r[ie]).trim() : '', wa: iw >= 0 ? String(r[iw]).trim() : ''
  }));
}
function fxReported_(tanggal) {
  const s = {};
  rows_('MOM').forEach(r => { if (String(r[0]) === tanggal && String(r[3]).trim()) s[String(r[1])] = true; });
  return s;
}
function fxActionRow_(r) {
  return { id: String(r[0]), date: String(r[1]), task: String(r[2]), pic: String(r[3]),
           due: String(r[4]), done: String(r[5]).toUpperCase() === 'TRUE', by: String(r[6]) };
}

/* ===================== (4) Tugas lintas hari ===================== */
// Semua tugas belum selesai dari hari mana pun + tugas selesai pada tanggal terpilih.
// Non-manager hanya menerima tugas di mana ia PIC atau pembuat.
function getOpenActions(me, tanggal) {
  tanggal = fxDate_(tanggal);
  return rows_('Actions').map(fxActionRow_)
    .filter(a => !a.done || a.date === tanggal)
    .filter(a => me.peran === 'mgr' || a.pic === me.peran || a.by === me.nama);
}

/* ===================== (1) Pengingat ===================== */
function fxWaNumber_(s) {
  let d = String(s || '').replace(/\D/g, '');
  if (d.indexOf('0') === 0) d = '62' + d.slice(1);
  return d.length >= 9 ? d : '';
}
function fxSend_(u, subject, text, cfg) {
  const r = { nama: u.nama, email: '-', wa: '-' };
  if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(u.email)) {
    try { MailApp.sendEmail({ to: u.email, subject: subject, body: text, name: 'MOM Briefing Nafa Baby' }); r.email = 'terkirim'; }
    catch (e) { r.email = 'gagal: ' + e.message; }
  }
  const no = fxWaNumber_(u.wa);
  if (cfg.WA_TOKEN && no) {
    try {
      const res = UrlFetchApp.fetch('https://api.fonnte.com/send', {
        method: 'post', muteHttpExceptions: true, headers: { Authorization: cfg.WA_TOKEN },
        payload: { target: no, message: text, countryCode: '62' }
      });
      const ok = res.getResponseCode() === 200 && /"status"\s*:\s*true/.test(res.getContentText());
      r.wa = ok ? 'terkirim' : 'gagal: ' + res.getContentText().slice(0, 120);
    } catch (e) { r.wa = 'gagal: ' + e.message; }
  }
  return r;
}
function fxLog_(kind, entry) {
  const p = fxProps_();
  let log = {};
  try { log = JSON.parse(p.getProperty('REMINDER_LOG') || '{}'); } catch (e) {}
  log[kind] = entry;
  p.setProperty('REMINDER_LOG', JSON.stringify(log));
}

function fxRunReminder_(manual, by) {
  const cfg = fxCfg_(), d = fxToday_();
  if (!manual && !fxIsActiveDay_(cfg)) return { skipped: 'Bukan hari pengingat' };
  const done = fxReported_(d);
  const fmt = d.split('-').reverse().join('/');
  const results = fxUsers_().filter(u => !done[u.peran]).map(u => fxSend_(u,
    'Pengingat: isi laporan MOM ' + fmt,
    'Halo ' + u.nama + ',\n\nLaporan Morning Briefing Anda untuk ' + fmt + ' belum masuk. ' +
    'Silakan isi lewat aplikasi:\n' + cfg.APP_URL + '\n\nTerima kasih.', cfg));
  const entry = { date: d, at: now_(), manual: !!manual, by: by || 'Jadwal', results: results };
  fxLog_('reminder', entry);
  return entry;
}
function fxRunRecap_() {
  const cfg = fxCfg_(), d = fxToday_();
  if (!fxIsActiveDay_(cfg)) return { skipped: 'Bukan hari pengingat' };
  const done = fxReported_(d), users = fxUsers_();
  const sudah = users.filter(u => done[u.peran]).map(u => '✅ ' + u.nama);
  const belum = users.filter(u => !done[u.peran]).map(u => '⬜ ' + u.nama);
  const text = 'Rekap laporan MOM ' + d + ' (' + sudah.length + '/' + users.length + ' sudah lapor)\n\n' +
    (sudah.length ? 'Sudah:\n' + sudah.join('\n') + '\n\n' : '') +
    (belum.length ? 'Belum:\n' + belum.join('\n') + '\n\n' : 'Semua sudah lapor.\n\n') +
    'Buka aplikasi: ' + cfg.APP_URL;
  const results = users.filter(u => u.peran === 'mgr').map(u => fxSend_(u, 'Rekap MOM ' + d, text, cfg));
  const entry = { date: d, at: now_(), results: results };
  fxLog_('recap', entry);
  return entry;
}

/** Handler trigger harian. */
function momReminder() { return fxRunReminder_(false); }
/** Handler trigger harian. */
function momRecap() { return fxRunRecap_(); }

/**
 * Jalankan SEKALI dari editor (pilih fungsi installTriggers → Run) untuk memberi izin
 * email/trigger/WhatsApp dan memasang jadwal. Aman dijalankan ulang (trigger lama dihapus).
 */
function installTriggers() {
  const p = fxProps_();
  Object.keys(FX_DEFAULTS).forEach(k => { if (!p.getProperty(k)) p.setProperty(k, FX_DEFAULTS[k]); });
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['momReminder', 'momRecap'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  const cfg = fxCfg_();
  const r = fxHM_(cfg.REMINDER_TIME, [8, 0]), c = fxHM_(cfg.RECAP_TIME, [9, 30]);
  ScriptApp.newTrigger('momReminder').timeBased().atHour(r[0]).nearMinute(r[1]).everyDays(1).inTimezone(TZ).create();
  ScriptApp.newTrigger('momRecap').timeBased().atHour(c[0]).nearMinute(c[1]).everyDays(1).inTimezone(TZ).create();
  // Tambah kolom Email & WhatsApp di Users bila belum ada (kolom lama tidak diubah).
  const sh = sh_('Users'), w = sh.getLastColumn();
  const hdr = sh.getRange(1, 1, 1, w).getDisplayValues()[0].map(h => String(h).trim().toLowerCase());
  let col = w;
  ['Email', 'WhatsApp'].forEach(h => {
    if (hdr.indexOf(h.toLowerCase()) < 0) { col++; sh.getRange(1, col).setValue(h).setFontWeight('bold'); sh.getRange(2, col, 200, 1).setNumberFormat('@'); }
  });
  MailApp.getRemainingDailyQuota(); // memancing izin email
  const msg = 'Jadwal terpasang: pengingat ' + cfg.REMINDER_TIME + ', rekap ' + cfg.RECAP_TIME +
    ', hari ' + cfg.days.map(d => FX_DAY_NAMES[d]).join(', ');
  Logger.log(msg);
  return msg;
}

function reminderStatus(me) {
  fxMgrOnly_(me);
  const cfg = fxCfg_(), d = fxToday_(), done = fxReported_(d);
  let log = {};
  try { log = JSON.parse(fxProps_().getProperty('REMINDER_LOG') || '{}'); } catch (e) {}
  const handlers = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  return {
    today: d,
    activeToday: fxIsActiveDay_(cfg),
    time: cfg.REMINDER_TIME, recapTime: cfg.RECAP_TIME,
    days: cfg.days.map(x => FX_DAY_NAMES[x]),
    installed: handlers.indexOf('momReminder') >= 0 && handlers.indexOf('momRecap') >= 0,
    waReady: !!cfg.WA_TOKEN,
    emailQuota: MailApp.getRemainingDailyQuota(),
    reminder: log.reminder || null, recap: log.recap || null,
    members: fxUsers_().map(u => ({ nama: u.nama, peran: u.peran, lapor: !!done[u.peran],
      email: !!u.email, wa: !!fxWaNumber_(u.wa), waNo: fxWaNumber_(u.wa) })),
    appUrl: cfg.APP_URL
  };
}

function sendRemindersNow(me) {
  fxMgrOnly_(me);
  const c = CacheService.getScriptCache();
  if (c.get('fx_manual_reminder')) throw new Error('Pengingat baru saja dikirim. Coba lagi beberapa menit lagi.');
  c.put('fx_manual_reminder', '1', 300);
  return fxRunReminder_(true, me.nama);
}

/* ===================== (2) Ringkasan AI ===================== */
function fxSummarySheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Summary');
  if (!sh) {
    sh = ss.insertSheet('Summary');
    sh.getRange(1, 1, 1, 4).setValues([['Tanggal', 'JSON', 'Dibuat', 'Oleh']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:D').setNumberFormat('@');
  }
  return sh;
}
function fxReadSummary_(tanggal) {
  const sh = fxSummarySheet_(), n = sh.getLastRow();
  if (n < 2) return null;
  const v = sh.getRange(2, 1, n - 1, 4).getDisplayValues();
  for (let i = v.length - 1; i >= 0; i--) {
    if (String(v[i][0]) !== tanggal) continue;
    try { return { row: i + 2, tanggal: tanggal, data: JSON.parse(v[i][1]), dibuat: v[i][2], oleh: v[i][3] }; }
    catch (e) { return null; }
  }
  return null;
}
function fxWriteSummary_(tanggal, data, oleh) {
  return withLock_(() => {
    const sh = fxSummarySheet_(), cur = fxReadSummary_(tanggal);
    const row = [tanggal, JSON.stringify(data), now_(), oleh];
    if (cur) sh.getRange(cur.row, 1, 1, 4).setValues([row]); else sh.appendRow(row);
    return { tanggal: tanggal, data: data, dibuat: row[2], oleh: oleh };
  });
}
const fxPublic_ = s => s && { tanggal: s.tanggal, data: s.data, dibuat: s.dibuat, oleh: s.oleh };

// Panggil Gemini dan kembalikan objek JSON. Pola sama seperti transcribe (fallback model).
function fxGeminiJson_(prompt) {
  const props = fxProps_(), key = props.getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Ringkasan AI belum aktif: isi GEMINI_API_KEY di Script Properties.');
  const models = (props.getProperty('GEMINI_MODEL') || 'gemini-3.5-flash,gemini-flash-latest,gemini-2.5-flash').split(',');
  let last = '';
  for (const m of models) {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m.trim() + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-goog-api-key': key },
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { responseMimeType: 'application/json', temperature: 0.3 }
      })
    });
    const code = res.getResponseCode(), body = res.getContentText();
    if (code === 200) {
      const parts = ((((JSON.parse(body).candidates || [])[0] || {}).content || {}).parts) || [];
      const txt = parts.map(p => p.text || '').join('').trim().replace(/^```(?:json)?\s*|\s*```$/g, '');
      try { return JSON.parse(txt); } catch (e) { last = 'jawaban AI bukan JSON'; continue; }
    }
    last = code + ': ' + body.slice(0, 200);
    if ([400, 401, 403].indexOf(code) >= 0) break;
  }
  throw new Error('Layanan AI gagal (' + last + ')');
}

function fxClean_(x, max) { return String(x == null ? '' : x).replace(/\s+/g, ' ').trim().slice(0, max || 500); }
function fxList_(a, max) { return (Array.isArray(a) ? a : []).map(s => fxClean_(s, 400)).filter(Boolean).slice(0, max || 10); }

function fxGenerate_(tanggal, oleh) {
  const entries = rows_('MOM').filter(r => String(r[0]) === tanggal && String(r[3]).trim());
  if (!entries.length) throw new Error('Belum ada laporan pada tanggal ini.');
  const acts = rows_('Actions').map(fxActionRow_).filter(a => a.date === tanggal);
  const codes = Object.keys(ROLES);
  const prompt =
    'Anda asisten notulen rapat pagi (Morning Briefing) Tim Marketing Nafa Baby, brand perlengkapan bayi.\n' +
    'Tanggal: ' + tanggal + '\n\nLAPORAN ANGGOTA:\n' +
    entries.map(r => '### ' + (ROLES[r[1]] || r[1]) + ' (kode ' + r[1] + ', ' + r[2] + ')\n' + String(r[3]).slice(0, 4000)).join('\n\n') +
    '\n\nTUGAS YANG SUDAH TERCATAT HARI INI:\n' +
    (acts.length ? acts.map(a => '- ' + a.task + ' | PIC ' + a.pic + (a.due ? ' | deadline ' + a.due : '') + (a.done ? ' | selesai' : '')).join('\n') : '- (belum ada)') +
    '\n\nBuat ringkasan dalam Bahasa Indonesia. Balas HANYA JSON dengan bentuk:\n' +
    '{"ringkasan":"2-4 kalimat inti hari ini","keputusan":["..."],"risiko":["kendala/risiko yang perlu diperhatikan"],' +
    '"usulan":[{"tugas":"tindak lanjut konkret","pic":"kode peran","deadline":"yyyy-MM-dd atau kosong"}]}\n' +
    'Aturan: pic wajib salah satu dari ' + codes.join(', ') + ' (' + codes.map(c => c + '=' + ROLES[c]).join('; ') + '). ' +
    'Jangan mengusulkan tugas yang sudah tercatat. Maksimal 6 usulan. Jangan mengarang data yang tidak ada di laporan. ' +
    'Kosongkan array bila tidak ada.';
  const j = fxGeminiJson_(prompt) || {};
  const data = {
    ringkasan: fxClean_(j.ringkasan, 1200),
    keputusan: fxList_(j.keputusan, 10),
    risiko: fxList_(j.risiko, 10),
    usulan: (Array.isArray(j.usulan) ? j.usulan : []).slice(0, 6).map(u => ({
      tugas: fxClean_(u && u.tugas, 300),
      pic: codes.indexOf(String(u && u.pic).trim()) >= 0 ? String(u.pic).trim() : 'mgr',
      deadline: /^\d{4}-\d{2}-\d{2}$/.test(String(u && u.deadline)) ? String(u.deadline) : ''
    })).filter(u => u.tugas),
    laporan: entries.length
  };
  return fxWriteSummary_(tanggal, data, oleh);
}

/** Ringkasan tersimpan (tanpa memanggil AI). null bila belum ada. */
function getSummary(me, tanggal) {
  fxMgrOnly_(me);
  return fxPublic_(fxReadSummary_(fxDate_(tanggal)));
}
/** Buat ringkasan (pakai yang tersimpan kecuali force = true untuk "Buat ulang"). */
function summarizeDay(me, tanggal, force) {
  fxMgrOnly_(me);
  tanggal = fxDate_(tanggal);
  if (!force) { const c = fxReadSummary_(tanggal); if (c) return fxPublic_(c); }
  return fxGenerate_(tanggal, me.nama);
}
/** Setujui usulan ke-idx → ditambahkan ke Actions (sekali saja). */
function approveSuggestion(me, tanggal, idx) {
  fxMgrOnly_(me);
  tanggal = fxDate_(tanggal);
  const s = fxReadSummary_(tanggal), u = s && s.data.usulan && s.data.usulan[Number(idx)];
  if (!u) throw new Error('Usulan tidak ditemukan.');
  if (u.approved) return { id: u.approved, summary: fxPublic_(s) };
  const id = addAction(me, tanggal, u.tugas, u.pic, u.deadline);
  u.approved = id;
  withLock_(() => fxSummarySheet_().getRange(s.row, 2).setValue(JSON.stringify(s.data)));
  return { id: id, summary: fxPublic_(s) };
}

/* ---- Ringkasan otomatis saat laporan ke-5 masuk ---- */
function momSaveEntry_(me, tanggal, text) {
  const at = saveEntry(me, tanggal, text);
  try {
    const done = fxReported_(tanggal);
    const all = Object.keys(ROLES).every(k => done[k]);
    if (all && fxProps_().getProperty('GEMINI_API_KEY') && !fxReadSummary_(tanggal)) {
      const p = fxProps_(), pend = (p.getProperty('AUTO_SUMMARY_DATES') || '').split(',').filter(Boolean);
      if (pend.indexOf(tanggal) < 0) pend.push(tanggal);
      p.setProperty('AUTO_SUMMARY_DATES', pend.join(','));
      if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'momAutoSummary'))
        ScriptApp.newTrigger('momAutoSummary').timeBased().after(60 * 1000).create();
    }
  } catch (e) { console.warn('Auto ringkasan dilewati: ' + e.message); }
  return at;
}
/** Handler trigger sekali jalan: buat ringkasan untuk tanggal yang laporannya sudah lengkap. */
function momAutoSummary() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'momAutoSummary') ScriptApp.deleteTrigger(t); });
  const p = fxProps_(), pend = (p.getProperty('AUTO_SUMMARY_DATES') || '').split(',').filter(Boolean);
  p.deleteProperty('AUTO_SUMMARY_DATES');
  pend.forEach(d => { try { if (!fxReadSummary_(d)) fxGenerate_(d, 'Otomatis'); } catch (e) { console.warn(d + ': ' + e.message); } });
}
