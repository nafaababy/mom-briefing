/**
 * Lapisan keamanan untuk semua fungsi API (butuh pin.gs).
 *
 * PASANG: di Code.gs, fungsi doPost, ganti baris "const API = {...};" menjadi:
 *     const API = secureApi_();
 *
 * Yang dilakukan:
 * - Login memberi TOKEN sesi (berlaku 30 hari). PIN tidak lagi disimpan di browser.
 * - Setiap fungsi wajib token valid. Nama, peran & PIN diambil dari sheet Users,
 *   bukan dari data kiriman browser, jadi orang tidak bisa menyamar jadi manager.
 * - Token otomatis batal bila PIN berganti / di-reset manager.
 * - Batas 5x PIN salah per 15 menit per nama (dari pin.gs).
 */
const SESSION_DAYS = 30;

function secureApi_() {
  return {
    getConfig: getConfig,
    login: secureLogin_,
    session: session_,
    logout: logout_,
    getDay: withSession_(getDay),
    saveEntry: withSession_(momSaveEntry_), // = saveEntry + ringkasan otomatis (fitur.js)
    addAction: withSession_(addAction),
    setActionDone: withSession_(setActionDoneAman),
    deleteAction: withSession_(deleteAction),
    transcribe: withSession_(transcribe),
    changePin: withSession_(secureChangePin_),
    listPins: withSession_(listPins),
    resetPin: withSession_(resetPin),
    pinStatus: withSession_(pinStatus),
    // fitur.js
    getOpenActions: withSession_(getOpenActions),
    getSummary: withSession_(getSummary),
    summarizeDay: withSession_(summarizeDay),
    approveSuggestion: withSession_(approveSuggestion),
    reminderStatus: withSession_(reminderStatus),
    sendRemindersNow: withSession_(sendRemindersNow)
  };
}

const props_ = () => PropertiesService.getScriptProperties();
const pinTag_ = pin => Utilities.base64Encode(
  Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'mom|' + pin)).slice(0, 16);

function findUser_(nama) {
  const rows = usersSheet_().getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][COL_NAMA - 1]).trim() === String(nama).trim())
      return { nama: rows[i][COL_NAMA - 1], peran: rows[i][COL_PERAN - 1], pin: String(rows[i][COL_PIN - 1]).trim() };
  }
  return null;
}

function newToken_(u) {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  props_().setProperty('s_' + token, JSON.stringify({
    nama: u.nama, tag: pinTag_(u.pin), exp: Date.now() + SESSION_DAYS * 864e5 }));
  return token;
}

function cleanSessions_() {
  const p = props_(), all = p.getProperties(), now = Date.now();
  Object.keys(all).forEach(k => {
    if (k.indexOf('s_') !== 0) return;
    try { if (JSON.parse(all[k]).exp < now) p.deleteProperty(k); } catch (e) { p.deleteProperty(k); }
  });
}

// Token -> pengguna terverifikasi {nama, peran, pin, token}
function userFromToken_(token) {
  if (!token || !/^[0-9a-f]{64}$/.test(token)) throw new Error('Sesi berakhir, silakan login lagi');
  const raw = props_().getProperty('s_' + token);
  const s = raw && JSON.parse(raw);
  const u = s && s.exp > Date.now() && findUser_(s.nama);
  if (!u || pinTag_(u.pin) !== s.tag) {
    if (raw) props_().deleteProperty('s_' + token);
    throw new Error('Sesi berakhir, silakan login lagi');
  }
  u.token = token;
  return u;
}

function withSession_(fn) {
  return function (me) {
    const args = Array.prototype.slice.call(arguments);
    args[0] = userFromToken_(me && me.token);
    return fn.apply(null, args);
  };
}

function secureLogin_(nama, pin) {
  const u = guard_(nama, () => verifyUser_(nama, pin));
  CacheService.getScriptCache().remove('fail:' + String(u.nama).trim());
  try { cleanSessions_(); } catch (e) {}
  const full = findUser_(u.nama);
  return { nama: full.nama, peran: full.peran, token: newToken_(full) };
}

function session_(token) {
  const u = userFromToken_(token);
  return { nama: u.nama, peran: u.peran, token: token };
}

function logout_(me) {
  if (me && me.token) props_().deleteProperty('s_' + me.token);
  return true;
}

// Ganti PIN. Saat wajib ganti (PIN bawaan/reset), PIN lama boleh kosong karena
// user sudah login. Mengembalikan token baru (token lama batal karena PIN berubah).
function secureChangePin_(me, oldPin, newPin) {
  if (!oldPin && pinStatus(me).mustChange) oldPin = me.pin;
  changePin(me, oldPin, newPin);
  props_().deleteProperty('s_' + me.token);
  return { token: newToken_(findUser_(me.nama)) };
}
