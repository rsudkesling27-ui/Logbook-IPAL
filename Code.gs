/* Logbook IPAL RSUD Beriman Balikpapan (MLE-MBBR) */
const SHEETS = {
  Opsi: ['jenis','id','label','grup','aktif','tipe','min','maks'],
  Parameter: ['id','label','aktif'],
  TandaTangan: ['bulan','peran','nama','ttd','akun','waktu'],
  LogEdit: ['waktu','akun','tabel','aksi','kunci','sebelum'],
  SPO: ['kode','revisi','tanggalTerbit','namaFile','fileId','ukuran','akun','waktu'],
  Users: ['username','role','salt','hash','wajibGanti'],
  Checklist: ['tanggal','shift','petugas','hasil','catatan','jamInput'],
  Harian: ['tanggal','debitIn','debitOut','phIn','phOut','suhu','doAnoksik','doAerob','resirkulasi','sisaKlor','listrik','klorin','lumpur','catatan','petugas','jamInput'],
  KualitasAir: ['bulan','titik','BOD','COD','TSS','minyak','amonia','fecal','pH','klor','salmonella','shigella','vibrio','streptococcus','petugas','jamInput'],
  Perawatan: ['tanggal','unit','jenis','uraian','kondisi','tindakLanjut','biaya','jadwalBerikut','petugas','jamInput']
};
const SEED_CEK={'Blower':'Bunyi dan getaran|Suhu motor|Arus (A)|Tekanan keluaran|Oli, belt, filter udara|Blower cadangan','Pompa':'Bunyi dan arus|Kebocoran seal dan pipa|Debit resirkulasi internal|Pelampung dan alternasi pompa','Screen & grease trap':'Sampah dan lemak','Ekualisasi':'Level air|Bau dan endapan','Anoksik':'Mixer|DO (mg/L)','Aerob MBBR':'DO (mg/L)|Sebaran gelembung udara|Pergerakan media MBBR|Diffuser|Busa dan warna air','Sedimentasi':'Lumpur dan scum|Kejernihan air','Klorinator':'Stok klorin|Pompa dosing dan selang|Sisa klor outlet (mg/L)','Panel listrik':'Indikator dan alarm|Mode operasi|Kabel, MCB, kontaktor','Outlet & lumpur':'Debit efluen (m³/hari)|pH outlet|Warna dan bau efluen|Bak penampung / drying bed lumpur'};
const SEED_UNIT=['Blower','Pompa ekualisasi','Pompa resirkulasi internal','Diffuser & media MBBR','Screen / grease trap','Bak sedimentasi','Klorinator','Panel listrik','Lainnya'];
const SEED_JENIS=['Pemeriksaan rutin','Pembersihan','Pelumasan','Servis','Penyedotan lumpur','Penggantian','Perbaikan'];
const SEED_AIR = [['BOD','BOD',0,30],['COD','COD',0,100],['TSS','TSS',0,30],['minyak','Minyak & lemak',0,5],['amonia','Amonia',0,10],['fecal','Fecal coliform',0,1000],['pH','pH',6,9],['klor','Sisa klorin',0,1],['salmonella','Salmonella'],['shigella','Shigella'],['vibrio','Vibrio cholerae'],['streptococcus','Streptococcus']];
const JENIS_OPSI = ['cek','air','unit','jenis'];
const SPO_DAFTAR = [
  {kode:'SPO-IPAL-01', judul:'Pengoperasian IPAL Harian', slug:'Pengoperasian-IPAL-Harian'},
  {kode:'SPO-IPAL-02', judul:'Pemeliharaan IPAL', slug:'Pemeliharaan-IPAL'},
  {kode:'SPO-IPAL-03', judul:'Pemantauan Kualitas Air Limbah', slug:'Pemantauan-Kualitas-Air-Limbah'},
  {kode:'SPO-IPAL-04', judul:'Penanganan Kondisi Abnormal', slug:'Penanganan-Kondisi-Abnormal'},
  {kode:'SPO-APP-01', judul:'Penggunaan Aplikasi Logbook IPAL', slug:'Penggunaan-Aplikasi-Logbook-IPAL'}];
const SPO_TIPE = {pdf:['application/pdf',[0x25,0x50,0x44,0x46]], docx:['application/vnd.openxmlformats-officedocument.wordprocessingml.document',[0x50,0x4b]],
  doc:['application/msword',[0xd0,0xcf]], png:['image/png',[0x89,0x50]], jpg:['image/jpeg',[0xff,0xd8]], jpeg:['image/jpeg',[0xff,0xd8]]};
const KEYS = {Checklist:2, Harian:1, KualitasAir:2, Perawatan:3}; // jumlah kolom kunci

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Logbook IPAL RSUD Beriman')
    .addMetaTag('viewport','width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); // izinkan ditampilkan di dalam halaman Blogger
}

/** Jalankan SEKALI dari editor. */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(n => {
    if (ss.getSheetByName(n)) return;
    const s = ss.insertSheet(n);
    s.getRange(1,1,s.getMaxRows(),SHEETS[n].length).setNumberFormat('@');
    s.getRange(1,1,1,SHEETS[n].length).setValues([SHEETS[n]]).setFontWeight('bold');
    s.setFrozenRows(1);
  });
  if (!rows_('Opsi').length) {
    const R = [];
    Object.keys(SEED_CEK).forEach(g => SEED_CEK[g].split('|').forEach(x => R.push(['cek','c'+R.length,x,g,'ya','','',''])));
    SEED_AIR.forEach(a => R.push(['air',a[0],a[1],'','ya',a.length > 2 ? 'angka' : 'pn',a.length > 2 ? a[2] : '',a.length > 2 ? a[3] : '']));
    SEED_UNIT.forEach(x => R.push(['unit','u'+R.length,x,'','ya','','','']));
    SEED_JENIS.forEach(x => R.push(['jenis','j'+R.length,x,'','ya','','','']));
    sheet_('Opsi').getRange(2,1,R.length,8).setNumberFormat('@').setValues(R);
  }
  if (!rows_('Parameter').length) {
    const label = ['Debit influen m³','Debit efluen m³','pH inlet','pH outlet','Suhu °C','DO anoksik','DO aerob','Resirkulasi m³/hari','Sisa klor','Listrik kWh','Klorin kg','Lumpur disedot m³'];
    SHEETS.Harian.slice(1,13).forEach((id,i) => write_('Parameter', i+2, [id,label[i],'ya']));
  }
  [['meterIn','Meteran influen (angka m³)'],['meterOut','Meteran efluen (angka m³)']].forEach(([id,label]) => {
    const s = sheet_('Harian');
    if (cols_('Harian').indexOf(id) < 0) {
      const col = s.getLastColumn() + 1;
      if (col > s.getMaxColumns()) s.insertColumnAfter(s.getMaxColumns());
      s.getRange(1,col,s.getMaxRows(),1).setNumberFormat('@');
      s.getRange(1,col).setValue(id);
    }
    if (!rows_('Parameter').some(p => p.id === id)) write_('Parameter', sheet_('Parameter').getLastRow()+1, [id,label,'ya']);
  });
  if (!rows_('Users').length) {
    // Password awal tidak ditulis di kode. Isi Script Property PASSWORD_AWAL (minimal 8 karakter) sebelum menjalankan setupSheets.
    const awal = PropertiesService.getScriptProperties().getProperty('PASSWORD_AWAL');
    if (!awal || awal.length < 8) throw new Error('Isi dulu Script Property PASSWORD_AWAL (minimal 8 karakter), lalu jalankan setupSheets lagi.');
    addUser_('admin', awal, 'admin');
    addUser_('petugas', awal, 'petugas');
  }
}

function sheet_(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
// Kolom Harian mengikuti judul di sheet, karena admin bisa menambah parameter.
function cols_(n) {
  return (n === 'Harian' || n === 'KualitasAir') ? sheet_(n).getRange(1,1,1,sheet_(n).getLastColumn()).getDisplayValues()[0] : SHEETS[n];
}
function rows_(n) {
  const cols = cols_(n);
  return sheet_(n).getDataRange().getDisplayValues().slice(1)
    .map((r,i) => cols.reduce((o,k,j) => (o[k]=r[j], o), {_row:i+2}));
}
function write_(n,row,vals) {
  const s = sheet_(n);
  if (row > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 100);
  const safe = vals.map(v => { v = String(v == null ? '' : v); return /^[=+]/.test(v) ? "'" + v : v; });
  s.getRange(row,1,1,safe.length).setNumberFormat('@').setValues([safe]);
}
function hash_(salt,pass) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt+pass, Utilities.Charset.UTF_8));
}
function addUser_(u,p,role) {
  const salt = Utilities.getUuid();
  write_('Users', sheet_('Users').getLastRow()+1, [u,role,salt,hash_(salt,p),'ya']);
}
function lock_(fn) {
  const l = LockService.getScriptLock(); l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}
/** Validasi sesi di setiap permintaan. */
function auth_(token, adminOnly) {
  const name = CacheService.getScriptCache().get('t_'+token);
  const u = name && rows_('Users').find(x => x.username === name);
  if (!u) throw new Error('Sesi berakhir, silakan login ulang.');
  if (adminOnly && u.role !== 'admin') throw new Error('Khusus admin.');
  return u;
}

function login(name, pass) {
  name = String(name).trim().toLowerCase();
  const c = CacheService.getScriptCache(), fail = Number(c.get('f_'+name) || 0);
  if (fail >= 5) throw new Error('Terlalu banyak percobaan. Coba lagi 10 menit.');
  const u = rows_('Users').find(x => x.username === name);
  if (!u || hash_(u.salt,pass) !== u.hash) {
    c.put('f_'+name, String(fail+1), 600);
    throw new Error('Username atau password salah.');
  }
  const token = Utilities.getUuid();
  c.put('t_'+token, name, 21600); // 6 jam
  return {token:token, username:name, role:u.role, wajibGanti:u.wajibGanti === 'ya'};
}
function logout(token) { CacheService.getScriptCache().remove('t_'+token); }

function gantiPassword(token, lama, baru) {
  const u = auth_(token);
  if (hash_(u.salt,lama) !== u.hash) throw new Error('Password lama salah.');
  if (String(baru).length < 8 || baru === lama) throw new Error('Password baru minimal 8 karakter dan berbeda.');
  write_('Users', u._row, [u.username,u.role,u.salt,hash_(u.salt,baru),'tidak']);
}
/** Admin: tambah pengguna atau reset password. */
function simpanUser(token, name, pass, role) {
  auth_(token,true);
  name = String(name).trim().toLowerCase();
  if (!/^[a-z0-9_.]{3,20}$/.test(name) || String(pass).length < 8) throw new Error('Username 3-20 huruf/angka, password minimal 8.');
  lock_(() => {
    const u = rows_('Users').find(x => x.username === name);
    if (!u) return addUser_(name, pass, role === 'admin' ? 'admin' : 'petugas');
    write_('Users', u._row, [name,u.role,u.salt,hash_(u.salt,pass),'ya']);
  });
}

function ambil(token) {
  auth_(token);
  const out = {Parameter: rows_('Parameter'), TandaTangan: rows_('TandaTangan'), Opsi: rows_('Opsi'), SPOdaftar: SPO_DAFTAR,
    SPO: sheet_('SPO') ? rows_('SPO').map(r => ({kode:r.kode, revisi:r.revisi, tanggalTerbit:r.tanggalTerbit, namaFile:r.namaFile, ukuran:r.ukuran, akun:r.akun, waktu:r.waktu})) : []};
  Object.keys(KEYS).forEach(n => out[n] = rows_(n));
  return out;
}
const METER = [['meterIn','debitIn'],['meterOut','debitOut']];
function geser_(tgl, hari) {
  return new Date(Date.parse(tgl + 'T00:00:00Z') + hari * 864e5).toISOString().slice(0,10);
}
function selisih_(kini, lalu) {
  if (!kini || !kini.toString().length || !lalu) return null;
  return Math.round((Number(kini) - Number(lalu)) * 100) / 100;
}
/** Debit = meteran hari ini - meteran kemarin. */
function hitungDebit_(d) {
  const lalu = rows_('Harian').find(r => r.tanggal === geser_(d.tanggal,-1)) || {};
  METER.forEach(([m,debit]) => {
    const x = selisih_(d[m], lalu[m]);
    if (x === null) return;
    if (x >= 0) d[debit] = x;
    else if (!d[debit]) throw new Error('Angka meteran lebih kecil dari kemarin. Periksa angkanya, atau isi debit manual jika meteran diganti.');
  });
}
/** Perbarui debit hari berikutnya bila meteran hari ini diisi/dikoreksi. */
function hitungBesok_(d) {
  const besok = rows_('Harian').find(r => r.tanggal === geser_(d.tanggal,1));
  if (!besok) return;
  METER.forEach(([m,debit]) => {
    const x = selisih_(besok[m], d[m]);
    if (x !== null && x >= 0) besok[debit] = x;
  });
  write_('Harian', besok._row, cols_('Harian').map(k => besok[k]));
}

/** ===== Admin: kelola butir checklist, parameter air, unit & jenis perawatan ===== */
function valOpsi_(t) {
  t = String(t || '').trim();
  if (!t || t.length > 60 || /[|\n]|^[=+]/.test(t) || t.indexOf(': ') >= 0) throw new Error('Nama 1-60 karakter, tanpa | atau ": ", dan tidak diawali = atau +.');
  return t;
}
function lim_(a, b) {
  return [a, b].map(v => {
    v = String(v == null ? '' : v).trim();
    if (v !== '' && !isFinite(Number(v))) throw new Error('Batas harus angka.');
    return v;
  });
}
function kolomBaru_(nama, id) {
  const s = sheet_(nama), col = s.getLastColumn() + 1;
  if (col > s.getMaxColumns()) s.insertColumnAfter(s.getMaxColumns());
  s.getRange(1,col,s.getMaxRows(),1).setNumberFormat('@');
  s.getRange(1,col).setValue(id);
}
function sama_(a, b) { return a.toLowerCase() === b.toLowerCase(); }
function tulisOpsi_(o) { write_('Opsi', o._row, ['jenis','id','label','grup','aktif','tipe','min','maks'].map(k => o[k])); }
/** Riwayat checklist ikut diganti agar data lama tetap cocok. */
function gantiKunciCek_(a, b) {
  if (a === b) return;
  rows_('Checklist').forEach(r => {
    const baru = r.hasil.split('\n').map(l => l.indexOf(a + ': ') === 0 ? b + l.slice(a.length) : l).join('\n');
    if (baru !== r.hasil) { r.hasil = baru; write_('Checklist', r._row, SHEETS.Checklist.map(k => r[k])); }
  });
}
function gantiNilai_(kolom, a, b) {
  if (a === b) return;
  rows_('Perawatan').filter(r => r[kolom] === a).forEach(r => { r[kolom] = b; write_('Perawatan', r._row, SHEETS.Perawatan.map(k => r[k])); });
}
function tambahOpsi(token, jenis, label, grup, tipe, min, maks) {
  auth_(token,true);
  if (!JENIS_OPSI.includes(jenis)) throw new Error('Jenis tidak dikenal.');
  label = valOpsi_(label);
  if (jenis === 'cek') grup = valOpsi_(grup); else grup = '';
  const L = lim_(min, maks);
  lock_(() => {
    const ada = rows_('Opsi').find(o => o.jenis === jenis && sama_(o.label,label) && (jenis !== 'cek' || sama_(o.grup,grup)));
    if (ada) { ada.aktif = 'ya'; if (jenis === 'air' && ada.tipe !== 'pn') { ada.min = L[0] || ada.min; ada.maks = L[1] || ada.maks; } return tulisOpsi_(ada); }
    const id = 'o' + Date.now(), pn = jenis === 'air' && tipe === 'pn';
    if (jenis === 'air') kolomBaru_('KualitasAir', id);
    write_('Opsi', sheet_('Opsi').getLastRow()+1, [jenis,id,label,grup,'ya',jenis === 'air' ? (pn ? 'pn' : 'angka') : '',jenis === 'air' && !pn ? L[0] : '',jenis === 'air' && !pn ? L[1] : '']);
  });
}
function ubahOpsi(token, id, label, grup, min, maks) {
  auth_(token,true);
  label = valOpsi_(label);
  lock_(() => {
    const all = rows_('Opsi'), o = all.find(x => x.id === id);
    if (!o) throw new Error('Data tidak ditemukan.');
    if (o.jenis === 'cek') grup = valOpsi_(grup || o.grup); else grup = '';
    if (all.some(x => x.id !== id && x.jenis === o.jenis && sama_(x.label,label) && (o.jenis !== 'cek' || sama_(x.grup,grup)))) throw new Error('Nama sudah dipakai (mungkin oleh data yang dihapus).');
    if (o.jenis === 'cek') gantiKunciCek_(o.grup + ' - ' + o.label, grup + ' - ' + label);
    if (o.jenis === 'unit' || o.jenis === 'jenis') gantiNilai_(o.jenis, o.label, label);
    if (o.jenis === 'air' && o.tipe !== 'pn') { const L = lim_(min, maks); o.min = L[0]; o.maks = L[1]; }
    o.label = label; o.grup = grup; tulisOpsi_(o);
  });
}
function ubahGrup(token, lama, baru) {
  auth_(token,true);
  baru = valOpsi_(baru);
  lock_(() => {
    const all = rows_('Opsi').filter(o => o.jenis === 'cek'), isi = all.filter(o => o.grup === lama);
    if (isi.some(o => all.some(x => x.grup !== lama && sama_(x.grup,baru) && sama_(x.label,o.label)))) throw new Error('Grup tujuan sudah punya butir bernama sama.');
    isi.forEach(o => { gantiKunciCek_(lama + ' - ' + o.label, baru + ' - ' + o.label); o.grup = baru; tulisOpsi_(o); });
  });
}
function hapusOpsi(token, id) {
  auth_(token,true);
  lock_(() => { const o = rows_('Opsi').find(x => x.id === id); if (o) { o.aktif = 'tidak'; tulisOpsi_(o); } });
}

/** Admin: tambah parameter harian (nama yang pernah dihapus diaktifkan lagi). */
function tambahParameter(token, label) {
  auth_(token,true);
  label = String(label || '').trim();
  if (!label || label.length > 40 || /^[=+]/.test(label)) throw new Error('Nama parameter 1-40 karakter.');
  lock_(() => {
    const list = rows_('Parameter');
    const p = list.find(x => x.label.toLowerCase() === label.toLowerCase());
    if (p) return write_('Parameter', p._row, [p.id,p.label,'ya']);
    const id = 'x' + Date.now(), s = sheet_('Harian'), col = s.getLastColumn() + 1;
    if (col > s.getMaxColumns()) s.insertColumnAfter(s.getMaxColumns());
    s.getRange(1,col,s.getMaxRows(),1).setNumberFormat('@');
    s.getRange(1,col).setValue(id);
    write_('Parameter', sheet_('Parameter').getLastRow()+1, [id,label,'ya']);
  });
}
/** Admin: ubah nama/satuan; data lama tetap di kolom yang sama. */
function ubahParameter(token, id, label) {
  auth_(token,true);
  label = String(label || '').trim();
  if (!label || label.length > 40 || /^[=+]/.test(label)) throw new Error('Nama parameter 1-40 karakter.');
  lock_(() => {
    const list = rows_('Parameter'), p = list.find(x => x.id === id);
    if (!p) throw new Error('Parameter tidak ditemukan.');
    if (list.some(x => x.id !== id && x.label.toLowerCase() === label.toLowerCase())) throw new Error('Nama sudah dipakai (mungkin oleh parameter yang dihapus).');
    write_('Parameter', p._row, [p.id,label,p.aktif]);
  });
}
/** Admin: hapus dari formulir; data lama tetap tersimpan. */
function hapusParameter(token, id) {
  auth_(token,true);
  if (/^meter/.test(id)) throw new Error('Parameter meteran dipakai untuk hitung debit, tidak bisa dihapus.');
  lock_(() => {
    const p = rows_('Parameter').find(x => x.id === id);
    if (p) write_('Parameter', p._row, [p.id,p.label,'tidak']);
  });
}

/** Tanda tangan logbook per bulan. Penanggung jawab hanya lewat akun admin. */
function simpanTtd(token, bulan, peran, nama, ttd) {
  const u = auth_(token, /pj$/.test(peran));
  nama = String(nama || '').trim();
  if (!/^\d{4}-\d{2}$/.test(bulan) || !['petugas','pj','cpetugas','cpj'].includes(peran)) throw new Error('Data tidak valid.');
  if (!nama || nama.length > 60 || /^[=+]/.test(nama)) throw new Error('Isi nama (maksimal 60 karakter).');
  if (!/^data:image\/png;base64,[A-Za-z0-9+\/=]+$/.test(ttd) || ttd.length > 45000) throw new Error('Tanda tangan tidak valid atau terlalu rumit, ulangi.');
  return lock_(() => {
    const old = rows_('TandaTangan').find(r => r.bulan === bulan && r.peran === peran);
    const waktu = Utilities.formatDate(new Date(), 'Asia/Makassar', 'dd-MM-yyyy HH:mm') + ' WITA';
    const v = [bulan,peran,nama,ttd,u.username,waktu];
    write_('TandaTangan', old ? old._row : sheet_('TandaTangan').getLastRow()+1, v);
    return {bulan:bulan, peran:peran, nama:nama, ttd:ttd, akun:u.username, waktu:waktu};
  });
}

/** Simpan; data dengan kunci sama diperbarui. */
function catat_(u, n, aksi, rec) {
  try {
    const r = {}; Object.keys(rec).forEach(k => { if (k !== '_row') r[k] = rec[k]; });
    let s = sheet_('LogEdit');
    if (!s) {
      s = SpreadsheetApp.getActiveSpreadsheet().insertSheet('LogEdit');
      s.getRange(1,1,s.getMaxRows(),6).setNumberFormat('@');
      s.getRange(1,1,1,6).setValues([SHEETS.LogEdit]).setFontWeight('bold');
    }
    write_('LogEdit', s.getLastRow()+1, [Utilities.formatDate(new Date(),'Asia/Makassar','dd-MM-yyyy HH:mm:ss'), u.username, n, aksi,
      SHEETS[n].slice(0,KEYS[n]).map(k => rec[k]).join(' | '), JSON.stringify(r).slice(0,2000)]);
  } catch (e) { /* catatan perubahan tidak boleh menggagalkan penyimpanan */ }
}
/** Simpan data baru. Dengan `lama` (kunci data asli) data itu diedit, termasuk bila tanggal/kuncinya diubah. */
/** Pastikan kolom jamInput ada di sheet lama (dijalankan otomatis sekali per beberapa jam). */
function pastikanJam_() {
  ['Harian','KualitasAir','Checklist','Perawatan'].forEach(n => {
    const s = sheet_(n); if (!s) return;
    if (s.getRange(1,1,1,s.getLastColumn()).getValues()[0].indexOf('jamInput') >= 0) return;
    if (n === 'Harian' || n === 'KualitasAir') return kolomBaru_(n, 'jamInput');
    const c = SHEETS[n].indexOf('jamInput') + 1;
    s.getRange(1,c,s.getMaxRows(),1).setNumberFormat('@');
    s.getRange(1,c).setValue('jamInput').setFontWeight('bold');
  });
}
function jamSiap_() {
  const c = CacheService.getScriptCache();
  if (c.get('jam_ok')) return;
  pastikanJam_();
  c.put('jam_ok','1',21600);
}
function simpan(token, n, d, lama) {
  const u = auth_(token);
  if (!KEYS[n]) throw new Error('Sheet tidak dikenal.');
  const keys = SHEETS[n].slice(0, KEYS[n]);
  if (keys.some(k => !d[k])) throw new Error('Lengkapi: ' + keys.join(', '));
  d.petugas = u.username;
  lock_(() => {
    jamSiap_();
    delete d.jamInput; // diisi server, tidak bisa dikirim dari klien
    if (n === 'Harian') hitungDebit_(d);
    const semua = rows_(n), cocok = (r, x) => keys.every(k => r[k] === String(x[k]));
    let old = semua.find(r => cocok(r, d));
    if (lama) {
      const awal = semua.find(r => cocok(r, lama));
      if (!awal) throw new Error('Data asli tidak ditemukan, mungkin sudah dihapus. Muat ulang halaman.');
      if (old && old._row !== awal._row) throw new Error('Data dengan tanggal/kunci yang sama sudah ada. Edit data tersebut saja.');
      old = awal;
    }
    // Jam input dicatat saat data pertama kali dibuat (WITA) dan tidak berubah saat diedit.
    if (!old) d.jamInput = Utilities.formatDate(new Date(), 'Asia/Makassar', 'dd-MM-yyyy HH:mm');
    // Kolom yang tidak ada di formulir (parameter dihapus) tetap dipertahankan.
    write_(n, old ? old._row : sheet_(n).getLastRow()+1, cols_(n).map(k => d[k] !== undefined ? d[k] : (old ? old[k] : '')));
    if (n === 'Harian') hitungBesok_(d);
    if (old) catat_(u, n, lama ? 'edit' : 'timpa', old);
  });
}
function hapus(token, n, d) {
  const u = auth_(token,true);
  if (!KEYS[n]) throw new Error('Sheet tidak dikenal.');
  lock_(() => {
    const r = rows_(n).find(x => SHEETS[n].slice(0,KEYS[n]).every(k => x[k] === d[k]));
    if (r) { catat_(u, n, 'hapus', r); sheet_(n).deleteRow(r._row); }
  });
}

/** ===== SPO IPAL: unggah, unduh, hapus. File disimpan privat di Google Drive pemilik skrip. ===== */
function folderSpo_() {
  const p = PropertiesService.getScriptProperties();
  try { return DriveApp.getFolderById(p.getProperty('SPO_FOLDER_ID')); } catch (e) {}
  const f = DriveApp.createFolder('SPO IPAL RSUD Beriman Balikpapan');
  p.setProperty('SPO_FOLDER_ID', f.getId());
  return f;
}
/** Format nama: KODE_Judul-Singkat_RevNN_YYYYMMDD.ext, contoh SPO-IPAL-01_Pengoperasian-IPAL-Harian_Rev00_20261222.pdf */
function unggahSpo(token, kode, revisi, tanggal, namaAsli, data) {
  const u = auth_(token, true);
  const d = SPO_DAFTAR.find(x => x.kode === kode);
  if (!d) throw new Error('SPO tidak dikenal.');
  if (!/^\d{2}$/.test(revisi) || !/^\d{4}-\d{2}-\d{2}$/.test(tanggal)) throw new Error('Isi revisi 2 angka (mis. 00) dan tanggal terbit.');
  const ext = String(namaAsli || '').split('.').pop().toLowerCase(), t = SPO_TIPE[ext];
  if (!t) throw new Error('Format file harus PDF, Word, PNG, atau JPG.');
  let bytes;
  try { bytes = Utilities.base64Decode(String(data || '')); } catch (e) { throw new Error('File tidak terbaca, coba lagi.'); }
  if (!bytes.length || bytes.length > 8 * 1024 * 1024) throw new Error('Ukuran file harus di bawah 8 MB.');
  if (t[1].some((b, i) => (bytes[i] & 255) !== b)) throw new Error('Isi file tidak sesuai format .' + ext + '.');
  const nama = [kode, d.slug, 'Rev' + revisi, tanggal.replace(/-/g,'')].join('_') + '.' + ext;
  return lock_(() => {
    if (!sheet_('SPO')) {
      const s = SpreadsheetApp.getActiveSpreadsheet().insertSheet('SPO');
      s.getRange(1,1,s.getMaxRows(),SHEETS.SPO.length).setNumberFormat('@');
      s.getRange(1,1,1,SHEETS.SPO.length).setValues([SHEETS.SPO]).setFontWeight('bold');
    }
    if (rows_('SPO').some(r => r.kode === kode && r.revisi === revisi)) throw new Error('Revisi ' + revisi + ' sudah ada. Pakai nomor revisi berikutnya, atau hapus revisi itu dulu.');
    const f = folderSpo_().createFile(Utilities.newBlob(bytes, t[0], nama));
    write_('SPO', sheet_('SPO').getLastRow()+1, [kode,revisi,tanggal,nama,f.getId(),bytes.length,u.username,
      Utilities.formatDate(new Date(),'Asia/Makassar','dd-MM-yyyy HH:mm') + ' WITA']);
    return nama;
  });
}
function unduhSpo(token, kode, revisi) {
  auth_(token);
  const r = sheet_('SPO') && rows_('SPO').find(x => x.kode === kode && x.revisi === revisi);
  if (!r) throw new Error('File tidak ditemukan.');
  const b = DriveApp.getFileById(r.fileId).getBlob();
  return {nama: r.namaFile, mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes())};
}
function hapusSpo(token, kode, revisi) {
  auth_(token, true);
  lock_(() => {
    const r = sheet_('SPO') && rows_('SPO').find(x => x.kode === kode && x.revisi === revisi);
    if (!r) return;
    try { DriveApp.getFileById(r.fileId).setTrashed(true); } catch (e) {}
    sheet_('SPO').deleteRow(r._row);
  });
}
/** Dipanggil dari setupSheets agar kolom jam input langsung tersedia. */
function setupJam() { pastikanJam_(); }
/** Jalankan sekali dari editor untuk memberi izin Google Drive. */
function izinDrive() { folderSpo_(); }
