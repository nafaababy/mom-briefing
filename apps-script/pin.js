/**
 * Tambahan untuk Google Apps Script MOM Briefing: ganti PIN & lihat PIN tim (manager).
 *
 * CARA PASANG
 * 1. Buka Apps Script proyek ini, tempel file ini sebagai file baru (pin.gs).
 * 2. (Sudah disesuaikan dengan sheet "MOM Morning Briefing - Tim Marketing".)
 * 3. Daftarkan fungsi di router doPost, mis.:
 *      const API = { ..., setActionDone: setActionDoneAman, changePin: changePin,
 *                    listPins: listPins, resetPin: resetPin, pinStatus: pinStatus };
 *    (atau tambahkan case 'changePin' / 'listPins' di switch yang ada)
 * 4. Deploy > Manage deployments > Edit > Version: New version > Deploy
 *    (URL /exec tetap sama).
 */
const USERS_SHEET = 'Users'; // sesuai sheet: Nama | Peran (kode) | PIN
const COL_NAMA = 1, COL_PERAN = 2, COL_PIN = 3;
const COL_WAJIB = 4; // kolom D "Wajib ganti PIN": TRUE = harus ganti PIN saat login

function usersSheet_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(USERS_SHEET);
  if (!sh) throw new Error('Sheet "' + USERS_SHEET + '" tidak ditemukan');
  return sh;
}

// Cari baris pengguna dan cek PIN. Mengembalikan {row, nama, peran}.
function verifyUser_(nama, pin) {
  const sh = usersSheet_();
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][COL_NAMA - 1]).trim() === String(nama).trim()) {
      if (String(rows[i][COL_PIN - 1]).trim() !== String(pin).trim()) throw new Error('PIN salah');
      return { row: i + 1, nama: rows[i][COL_NAMA - 1], peran: rows[i][COL_PERAN - 1] };
    }
  }
  throw new Error('Pengguna tidak ditemukan');
}

// Batasi percobaan PIN salah: maks 5 kali per 15 menit per nama.
// Kunci hitungan memakai nama resmi dari sheet (bukan teks kiriman), dan seluruh
// percobaan dijalankan di bawah lock supaya permintaan paralel tidak lolos batas.
function failKey_(nama) {
  const want = String(nama == null ? '' : nama).trim();
  const rows = usersSheet_().getDataRange().getValues();
  for (let i = 1; i < rows.length; i++)
    if (String(rows[i][COL_NAMA - 1]).trim() === want) return 'fail:' + want;
  throw new Error('Pengguna tidak ditemukan');
}

function guard_(nama, fn) {
  const k = failKey_(nama), c = CacheService.getScriptCache();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const n = Number(c.get(k) || 0);
    if (n >= 5) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
    try { return fn(); }
    catch (e) { if (/PIN salah/.test(e.message)) c.put(k, String(n + 1), 900); throw e; }
  } finally { lock.releaseLock(); }
}

function changePin(me, oldPin, newPin) {
  newPin = String(newPin || '').trim();
  if (!/^\d{6}$/.test(newPin)) throw new Error('PIN baru harus 6 angka');
  if (/^(\d)\1{5}$/.test(newPin) || '0123456789'.indexOf(newPin) >= 0 || '9876543210'.indexOf(newPin) >= 0)
    throw new Error('PIN terlalu mudah ditebak');
  return guard_(me.nama, () => {
    const u = verifyUser_(me.nama, oldPin);
    const sh = usersSheet_();
    sh.getRange(u.row, COL_PIN).setNumberFormat('@').setValue(newPin);
    sh.getRange(u.row, COL_WAJIB).setValue(false);
    return true;
  });
}

function listPins(me) {
  const u = guard_(me.nama, () => verifyUser_(me.nama, me.pin));
  if (u.peran !== 'mgr') throw new Error('Hanya manager yang boleh melihat PIN');
  return usersSheet_().getDataRange().getValues().slice(1)
    .filter(r => r[COL_NAMA - 1])
    .map(r => ({ nama: r[COL_NAMA - 1], peran: r[COL_PERAN - 1], pin: String(r[COL_PIN - 1]),
                 mustChange: isTrue_(r[COL_WAJIB - 1]) }));
}

const isTrue_ = v => v === true || String(v).toUpperCase() === 'TRUE';

// Apakah user wajib mengganti PIN (PIN bawaan / baru di-reset manager)?
function pinStatus(me) {
  const u = guard_(me.nama, () => verifyUser_(me.nama, me.pin));
  return { mustChange: isTrue_(usersSheet_().getRange(u.row, COL_WAJIB).getValue()) };
}

// Manager mengatur ulang PIN anggota: PIN acak 6 angka, wajib diganti saat login.
function resetPin(me, nama) {
  return guard_(me.nama, () => {
    const u = verifyUser_(me.nama, me.pin);
    if (u.peran !== 'mgr') throw new Error('Hanya manager yang boleh reset PIN');
    const sh = usersSheet_(), rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const n = String(rows[i][COL_NAMA - 1]).trim();
      if (n !== String(nama).trim()) continue;
      const pin = String(100000 + Math.floor(Math.random() * 900000));
      sh.getRange(i + 1, COL_PIN).setNumberFormat('@').setValue(pin);
      sh.getRange(i + 1, COL_WAJIB).setValue(true);
      CacheService.getScriptCache().remove('fail:' + n);
      return pin;
    }
    throw new Error('Pengguna tidak ditemukan');
  });
}

/**
 * Pengganti aman untuk setActionDone: hanya pembuat tugas atau PIC.
 * Di router doPost, arahkan 'setActionDone' ke fungsi ini:
 *      setActionDone: setActionDoneAman
 * Sheet "Actions": A=ID, D=PIC, F=Selesai, G=Dibuat oleh.
 */
function setActionDoneAman(me, id, done) {
  const u = guard_(me.nama, () => verifyUser_(me.nama, me.pin));
  const sh = SpreadsheetApp.getActive().getSheetByName('Actions');
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) !== String(id)) continue;
    const pic = String(rows[i][3]), by = String(rows[i][6]);
    if (by !== String(u.nama) && pic !== String(u.peran))
      throw new Error('Hanya pembuat tugas atau PIC yang bisa menyelesaikan');
    sh.getRange(i + 1, 6).setValue(!!done);
    return true;
  }
  throw new Error('Tugas tidak ditemukan');
}
