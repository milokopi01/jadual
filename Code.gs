/* ============================================================
   JADUAL GANTI PRO — BACKEND (otak app)
   ------------------------------------------------------------
   Fail ini duduk dalam projek Apps Script bawah akaun pemilik
   rph.naim@gmail.com. Ia mengandungi parser fail jadual dan enjin
   relief (di bahagian bawah fail ini) supaya kod berharga itu
   tidak sampai ke pelayar pengguna.

   SETUP SEKALI SAHAJA (lihat BACA-SAYA.txt):
   1. Tampal fail ini sebagai Code.gs dalam projek Apps Script.
   2. Isi GOOGLE_CLIENT_ID di bawah dengan Client ID yang sama
      seperti baris ke-6 index.html.
   3. Jalankan fungsi setup() sekali dan beri kebenaran.
   4. Deploy sebagai Web App: Execute as "Me",
      Who has access "Anyone". Salin URL ke baris ke-5 index.html.
   5. Isi kata laluan pemilik (tab KEY sel A2) dan kata laluan
      admin default sekolah baharu (sel B2) dalam Sheet database.
   ============================================================ */

const NAMA_FOLDER = 'JADUAL GANTI PRO';
const NAMA_SHEET = 'Database Jadual Ganti Pro';
const GOOGLE_CLIENT_ID = '977378378749-9mju3mnfmfa7gtihb7l5hfj04hlduimn.apps.googleusercontent.com';
const ZON_MASA = 'Asia/Kuala_Lumpur';
const HARGA_SETAHUN = 30; // RM30 satu sekolah setahun
const HAD_PENGGUNA_AUTO_AKTIF = 10; // 10 akaun Gmail pertama setiap sekolah terus AKTIF
const TEMPOH_SESI_HARI = 30; // sesi peranti kekal 30 hari selepas log masuk Gmail sekali
/* Kata laluan TIDAK ditulis dalam kod. Nilai kata laluan pemilik dan
   kata laluan admin default sekolah baharu duduk dalam tab KEY
   database sahaja (baris kedua), diisi pemilik masa setup. */

/* ================== SETUP ================== */
function setup() {
  const folder = folderUtama_();
  let ss = null;
  const idSedia = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (idSedia) { try { ss = SpreadsheetApp.openById(idSedia); } catch (e) { ss = null; } }
  if (!ss) {
    const cari = folder.getFilesByName(NAMA_SHEET);
    if (cari.hasNext()) ss = SpreadsheetApp.open(cari.next());
  }
  if (!ss) {
    ss = SpreadsheetApp.create(NAMA_SHEET);
    const fail = DriveApp.getFileById(ss.getId());
    try { fail.moveTo(folder); } catch (e) { folder.addFile(fail); DriveApp.getRootFolder().removeFile(fail); }
  }
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  PropertiesService.getScriptProperties().setProperty('FOLDER_ID', folder.getId());

  pastikanTab_(ss, 'SEKOLAH', ['kod', 'nama', 'namaRujukan', 'tarikhMula', 'tarikhTamat', 'status', 'emelMaster', 'rozTerkiniId', 'rozTerkiniNama', 'rozTerkiniTarikh', 'kataLaluanAdmin', 'logoId']);
  pastikanTab_(ss, 'PENGGUNA', ['emel', 'kod', 'status', 'tarikhDaftar', 'nama']);
  pastikanTab_(ss, 'SESI', ['hashSesi', 'emel', 'kod', 'peranan', 'tarikhMula', 'tarikhTamat', 'status']);
  pastikanTab_(ss, 'LOG_ROZ', ['kod', 'emel', 'namaFail', 'tarikh', 'pautan', 'idFail']);
  const key = pastikanTab_(ss, 'KEY', ['kataLaluanPemilik', 'kataLaluanAdminDefault']);
  // Struktur tab KEY: baris pertama label, baris kedua nilai yang
  // diisi pemilik dalam Sheet. setup() tidak mengisi sebarang nilai.
  // Migrasi struktur lama (nilai dalam A1) ke A2 tanpa hilang data.
  const a1 = String(key.getRange(1, 1).getValue() || '').trim();
  if (a1 && a1 !== 'kataLaluanPemilik') {
    if (!String(key.getRange(2, 1).getValue() || '').trim())
      key.getRange(2, 1).setValue(a1);
    key.getRange(1, 1).setValue('kataLaluanPemilik');
  }
  const b1 = String(key.getRange(1, 2).getValue() || '').trim();
  if (b1 !== 'kataLaluanAdminDefault') key.getRange(1, 2).setValue('kataLaluanAdminDefault');
  if (!String(key.getRange(1, 1).getValue() || '').trim())
    key.getRange(1, 1).setValue('kataLaluanPemilik');
  key.getRange(3, 1).setValue('Isi kata laluan pemilik di sel A2 dan kata laluan admin default sekolah baharu di sel B2. Jangan kongsi.');
  // Trigger pembersihan fail jadual lama: semak setiap hari, padam yang berusia lebih setahun.
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'padamRozLama') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('padamRozLama').timeBased().everyDays(1).atHour(3).create();
  return 'Setup siap. Sheet: ' + ss.getUrl() + ' | Folder: ' + folder.getUrl() +
    ' | Seterusnya: isi kata laluan pemilik (tab KEY sel A2) dan kata laluan admin default (sel B2), kemudian Deploy Web App.';
}

function pastikanTab_(ss, nama, kepala) {
  let sh = ss.getSheetByName(nama);
  if (!sh) sh = ss.insertSheet(nama);
  if (sh.getLastRow() === 0) { sh.appendRow(kepala); return sh; }
  // Tab sedia ada (setup dijalankan semula / naik taraf versi):
  // tambah kepala kolum yang belum ada di hujung baris pertama,
  // data sedia ada tidak disentuh.
  const sedia = sh.getDataRange().getValues()[0].map(h => String(h).trim());
  kepala.forEach(k => {
    if (!sedia.includes(k)) { sedia.push(k); sh.getRange(1, sedia.length).setValue(k); }
  });
  return sh;
}

function folderUtama_() {
  const id = PropertiesService.getScriptProperties().getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* cari ikut nama */ } }
  const cari = DriveApp.getFoldersByName(NAMA_FOLDER);
  const folder = cari.hasNext() ? cari.next() : DriveApp.createFolder(NAMA_FOLDER);
  PropertiesService.getScriptProperties().setProperty('FOLDER_ID', folder.getId());
  return folder;
}

function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw 'Sistem belum disetup. Pemilik perlu jalankan setup() dahulu.';
  return SpreadsheetApp.openById(id);
}

/* ================== BACA / TULIS TAB ================== */
function bacaTab_(nama) {
  const sh = sheet_().getSheetByName(nama);
  if (!sh) return [];
  const nilai = sh.getDataRange().getValues();
  if (nilai.length < 2) return [];
  const kepala = nilai[0].map(h => String(h).trim());
  return nilai.slice(1).map((r, i) => {
    const o = { _baris: i + 2 };
    kepala.forEach((h, j) => { o[h] = r[j] instanceof Date ? tarikhIso_(r[j]) : String(r[j] == null ? '' : r[j]).trim(); });
    return o;
  }).filter((o, i) => nilai[i + 1].some(c => String(c).trim() !== ''));
}
function tambahBaris_(nama, baris) { sheet_().getSheetByName(nama).appendRow(baris); }
function kemasKiniBaris_(nama, noBaris, peta) {
  const sh = sheet_().getSheetByName(nama);
  const kepala = sh.getDataRange().getValues()[0].map(h => String(h).trim());
  Object.keys(peta).forEach(k => {
    const j = kepala.indexOf(k);
    if (j >= 0) sh.getRange(noBaris, j + 1).setValue(peta[k]);
  });
}

/* ================== TARIKH & LESEN ================== */
function tarikhIso_(d) { return Utilities.formatDate(d, ZON_MASA, 'yyyy-MM-dd'); }
function hariIni_() { return tarikhIso_(new Date()); }
function tambahBulan_(iso, bulan) {
  const [y, m, d] = iso.split('-').map(Number);
  const tarikh = new Date(Date.UTC(y, m - 1 + bulan, 1));
  const hariTerakhir = new Date(Date.UTC(tarikh.getUTCFullYear(), tarikh.getUTCMonth() + 1, 0)).getUTCDate();
  tarikh.setUTCDate(Math.min(d, hariTerakhir));
  return tarikh.toISOString().slice(0, 10);
}
function bezaHari_(dariIso, keIso) {
  return Math.round((Date.parse(keIso + 'T00:00:00Z') - Date.parse(dariIso + 'T00:00:00Z')) / 86400000);
}
function tambahHari_(iso, hari) {
  const d = new Date(Date.parse(iso + 'T00:00:00Z') + hari * 86400000);
  return d.toISOString().slice(0, 10);
}
function rekodSekolah_(kod) {
  kod = String(kod || '').trim().toUpperCase();
  return bacaTab_('SEKOLAH').find(r => String(r.kod).toUpperCase() === kod) || null;
}
function statusLesen_(rekod) {
  if (!rekod) return { keadaan: 'TIDAK_DAFTAR', hidup: false, mesej: 'Link sekolah ini tidak berdaftar. Sila hubungi pemilik app.' };
  const hariIni = hariIni_();
  const bakiHari = rekod.tarikhTamat ? bezaHari_(hariIni, rekod.tarikhTamat) : null;
  const asas = { kod: rekod.kod, nama: rekod.nama, namaRujukan: rekod.namaRujukan || rekod.nama, tarikhMula: rekod.tarikhMula, tarikhTamat: rekod.tarikhTamat, status: rekod.status, bakiHari, logoUrl: rekod.logoId ? 'https://drive.google.com/thumbnail?id=' + rekod.logoId + '&sz=w512' : '' };
  if (String(rekod.status).toUpperCase() === 'SEKAT')
    return { ...asas, keadaan: 'SEKAT', hidup: false, mesej: 'Akses sekolah ini telah disekat. Sila hubungi pemilik app.' };
  if (bakiHari !== null && bakiHari < 0)
    return { ...asas, keadaan: 'TAMAT', hidup: false, mesej: 'Tempoh lesen sekolah ini telah tamat pada ' + rekod.tarikhTamat + '. Sila hubungi pemilik app untuk sambung (RM' + HARGA_SETAHUN + ' setahun).' };
  return { ...asas, keadaan: String(rekod.status).toUpperCase() === 'TRIAL' ? 'TRIAL' : 'AKTIF', hidup: true,
    hampirTamat: bakiHari !== null && bakiHari <= 14 };
}
function pastikanLesenHidup_(kod) {
  const rekod = rekodSekolah_(kod);
  const lesen = statusLesen_(rekod);
  if (!lesen.hidup) throw lesen.mesej;
  return { rekod, lesen };
}

/* ================== NAMA SEKOLAH ================== */
function normalNamaSekolah_(s) {
  let t = ' ' + String(s || '').toUpperCase().replace(/&/g, ' DAN ').replace(/[^A-Z0-9]+/g, ' ').replace(/\s+/g, ' ').trim() + ' ';
  const frasa = [
    [' SJK C ', ' SEKOLAH JENIS KEBANGSAAN CINA '],
    [' SJK T ', ' SEKOLAH JENIS KEBANGSAAN TAMIL '],
    [' SMKA ', ' SEKOLAH MENENGAH KEBANGSAAN AGAMA '],
    [' SMK ', ' SEKOLAH MENENGAH KEBANGSAAN '],
    [' SK ', ' SEKOLAH KEBANGSAAN '],
    [' SEK MEN KEB ', ' SEKOLAH MENENGAH KEBANGSAAN '],
    [' SEK KEB ', ' SEKOLAH KEBANGSAAN '],
    [' SEK ', ' SEKOLAH '],
    [' MEN ', ' MENENGAH '],
    [' KEB ', ' KEBANGSAAN '],
  ];
  frasa.forEach(([a, b]) => { t = t.split(a).join(b); });
  return t.replace(/\s+/g, ' ').trim();
}
function namaSekolahSama_(a, b) {
  const na = normalNamaSekolah_(a), nb = normalNamaSekolah_(b);
  return !!na && na === nb;
}

/* ================== LOG MASUK GOOGLE ================== */
function sahkanToken_(idToken) {
  if (!idToken) throw 'Sila log masuk dahulu.';
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
    { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw 'Sesi log masuk telah tamat. Sila log masuk semula.';
  const info = JSON.parse(res.getContentText());
  if (GOOGLE_CLIENT_ID && GOOGLE_CLIENT_ID.indexOf('ISI_') !== 0 && info.aud !== GOOGLE_CLIENT_ID)
    throw 'Log masuk tidak sah untuk app ini.';
  if (!info.email || String(info.email_verified) !== 'true') throw 'Emel log masuk tidak dapat disahkan.';
  return { emel: String(info.email).toLowerCase(), nama: info.name || '' };
}
/* Log masuk pilih akaun (v3.6): frontend guna prompt
   select_account dan hantar access token Google. Sahkan token
   itu dikeluarkan untuk app ini, kemudian ambil emel/nama dari
   userinfo Google. Akaun yang dipilih pengguna pada senarai
   akaun ialah akaun semasa — bukan akaun lama sesi kekal. */
function sahkanAkaunGoogle_(data) {
  if (data && data.accessToken) {
    const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?access_token=' +
      encodeURIComponent(data.accessToken), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw 'Sesi log masuk telah tamat. Sila log masuk semula.';
    const info = JSON.parse(res.getContentText());
    const aud = info.aud || info.azp || '';
    if (GOOGLE_CLIENT_ID && GOOGLE_CLIENT_ID.indexOf('ISI_') !== 0 && aud !== GOOGLE_CLIENT_ID)
      throw 'Log masuk tidak sah untuk app ini.';
    const resU = UrlFetchApp.fetch('https://openidconnect.googleapis.com/v1/userinfo',
      { headers: { Authorization: 'Bearer ' + data.accessToken }, muteHttpExceptions: true });
    if (resU.getResponseCode() !== 200) throw 'Emel log masuk tidak dapat disahkan.';
    const u = JSON.parse(resU.getContentText());
    if (!u.email || String(u.email_verified) !== 'true') throw 'Emel log masuk tidak dapat disahkan.';
    return { emel: String(u.email).toLowerCase(), nama: u.name || '' };
  }
  return sahkanToken_(data && data.idToken);
}
/* ================== SESI PERANTI KEKAL (v3.3) ==================
   Log masuk Gmail sekali: pelayan keluarkan token sesi peranti
   30 hari. Database simpan HASH token sahaja, bukan token asal.
   Token Google asal tidak disimpan jangka panjang. Butang Keluar
   membatalkan sesi di pelayan. Pengguna SEKAT/MENUNGGU dan lesen
   tamat tidak boleh guna sesi lama (disemak setiap permintaan). */
function tabSesi_() {
  return pastikanTab_(sheet_(), 'SESI',
    ['hashSesi', 'emel', 'kod', 'peranan', 'tarikhMula', 'tarikhTamat', 'status']);
}
function hashSesi_(token) {
  const bait = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    String(token || ''), Utilities.Charset.UTF_8);
  return bait.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}
function bersihkanSesiTamat_() {
  tabSesi_();
  const hariIni = hariIni_();
  const sh = sheet_().getSheetByName('SESI');
  bacaTab_('SESI')
    .filter(r => String(r.status).toUpperCase() !== 'AKTIF' ||
      (r.tarikhTamat && bezaHari_(hariIni, r.tarikhTamat) < 0))
    .sort((a, b) => b._baris - a._baris)
    .forEach(r => sh.deleteRow(r._baris));
}
function batalSesiToken_(token) {
  const r = rekodSesi_(token);
  if (r && String(r.status).toUpperCase() === 'AKTIF')
    kemasKiniBaris_('SESI', r._baris, { status: 'BATAL' });
  return !!r;
}
/* Keluarkan token sesi baharu. Pemanggil mesti pegang kunci skrip.
   Satu akaun satu sesi aktif bagi setiap sekolah: sesi lama akaun
   sama dibatalkan supaya token lama tidak kekal sah di tab/peranti
   lain selepas log masuk semula atau tukar akaun. */
function ciptaSesi_(emel, kod, peranan) {
  tabSesi_();
  bersihkanSesiTamat_();
  bacaTab_('SESI')
    .filter(r => String(r.emel).toLowerCase() === String(emel).toLowerCase() &&
      String(r.kod).toUpperCase() === String(kod).toUpperCase() &&
      String(r.status).toUpperCase() === 'AKTIF')
    .forEach(r => kemasKiniBaris_('SESI', r._baris, { status: 'BATAL' }));
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  const mula = hariIni_();
  const tamat = tambahHari_(mula, TEMPOH_SESI_HARI);
  tambahBaris_('SESI', [hashSesi_(token), emel, kod, peranan, mula, tamat, 'AKTIF']);
  return { tokenSesi: token, sesiTamat: tamat };
}
function rekodSesi_(token) {
  if (!token) return null;
  tabSesi_();
  const hash = hashSesi_(token);
  return bacaTab_('SESI').find(r => r.hashSesi === hash) || null;
}
/* Sahkan token sesi untuk sekolah ini. Pulang { emel, peranan }
   atau null jika token tiada/tamat/dibatalkan/sekolah lain. */
function sahkanSesi_(data, kod) {
  const r = rekodSesi_(data && data.tokenSesi);
  if (!r) return null;
  if (String(r.kod).toUpperCase() !== String(kod || '').trim().toUpperCase()) return null;
  if (String(r.status).toUpperCase() !== 'AKTIF') return null;
  if (!r.tarikhTamat || bezaHari_(hariIni_(), r.tarikhTamat) < 0) return null;
  const emel = String(r.emel).toLowerCase();
  const peranan = perananPengguna_(emel);
  // Rekod sesi yang peranan tersimpannya tidak sepadan emelnya
  // (cth. sesi lama tersilap label PEMILIK untuk Gmail biasa)
  // tidak sah langsung — peranan ditentukan emel disahkan sahaja.
  if (r.peranan && String(r.peranan).toUpperCase() !== peranan) return null;
  return { emel, peranan };
}
function rekodPengguna_(emel) {
  emel = String(emel || '').toLowerCase();
  return bacaTab_('PENGGUNA').find(r => String(r.emel).toLowerCase() === emel) || null;
}
/* Pengguna Gmail sesebuah sekolah ikut turutan baris pendaftaran.
   Semua Gmail dikira sama, termasuk Gmail pemilik app — pada link
   sekolah pemilik app juga pengguna biasa (v3.9). */
function penggunaSekolah_(kod) {
  kod = String(kod || '').trim().toUpperCase();
  return bacaTab_('PENGGUNA').filter(p =>
    String(p.kod).toUpperCase() === kod);
}
/* Peraturan baharu v2.6: pengguna sedia ada yang MENUNGGU tetapi
   berada dalam 10 akaun pertama sekolahnya menjadi AKTIF. Hanya
   sekolah berkenaan disentuh; status SEKAT tidak diubah dan
   pengguna ke-11 dan seterusnya kekal MENUNGGU. Pemanggil yang
   mengubah data mesti pegang kunci skrip. */
function aktifkanMenungguDalamHad_(kod) {
  const senarai = penggunaSekolah_(kod);
  senarai.slice(0, HAD_PENGGUNA_AUTO_AKTIF).forEach(p => {
    if (String(p.status).toUpperCase() === 'MENUNGGU') {
      kemasKiniBaris_('PENGGUNA', p._baris, { status: 'AKTIF' });
      p.status = 'AKTIF';
    }
  });
  return senarai;
}
/* Peranan log masuk Gmail sentiasa PENGGUNA (v3.9): tiada Gmail
   yang automatik jadi pemilik atau Master Admin pada link sekolah,
   termasuk Gmail pemilik app. Pemilik app hanya melalui link
   pemilik + kata laluan pemilik; Master Admin sekolah hanya kata
   laluan admin sekolah dalam page semasa. Fungsi ini kekal supaya
   rekod sesi lama berlabel PEMILIK (sebelum v3.9) tidak sepadan
   dan ditolak sahkanSesi_ — sesi lama itu terbatal sendiri. */
function perananPengguna_(emel) {
  return 'PENGGUNA';
}
/* Sahkan pengguna Gmail boleh guna app sekolah ini. Pengguna mesti
   AKTIF (10 pengguna pertama sekolah terus AKTIF, seterusnya
   Master Admin sahkan). */
function pastikanPenggunaAktif_(emel, rekod) {
  const peranan = 'PENGGUNA';
  let p = rekodPengguna_(emel);
  if (!p) throw 'Akaun anda belum berdaftar untuk sekolah ini. Sila log masuk dahulu; jika anda bukan antara 10 pengguna pertama sekolah ini, Master Admin sekolah perlu sahkan akaun anda.';
  if (String(p.kod).toUpperCase() !== String(rekod.kod).toUpperCase())
    throw 'Emel anda berdaftar untuk sekolah lain. Sila hubungi pemilik app.';
  if (String(p.status).toUpperCase() === 'MENUNGGU') {
    // Semakan status turut kuatkuasakan peraturan 10 pertama untuk
    // rekod lama, terhad kepada sekolah pengguna ini sahaja.
    const kunci = LockService.getScriptLock();
    kunci.waitLock(20000);
    try {
      aktifkanMenungguDalamHad_(rekod.kod);
      p = rekodPengguna_(emel);
    } finally { kunci.releaseLock(); }
  }
  if (String(p.status).toUpperCase() === 'MENUNGGU')
    throw 'Akaun anda masih menunggu pengesahan Master Admin sekolah anda. Sila cuba lagi selepas disahkan.';
  if (String(p.status).toUpperCase() !== 'AKTIF')
    throw 'Akaun anda telah disekat. Sila hubungi Master Admin sekolah anda.';
  return peranan;
}
function kataLaluanAdminSekolah_(rekod) {
  return String((rekod && rekod.kataLaluanAdmin) || '').trim();
}
/* Tindakan Master Admin sekolah pada link sekolah: kata laluan
   admin sekolah sahaja, tanpa log masuk Gmail dan tanpa kata
   laluan pemilik (v3.9). Pulang 'MASTER'. Tindakan pemilik hanya
   melalui panel pemilik dengan kata laluan pemilik. */
function pastikanMasterAtauPemilik_(data, rekod) {
  if (!kataLaluanAdminSekolah_(rekod) ||
      String(data.kataLaluanAdmin || '') !== kataLaluanAdminSekolah_(rekod))
    throw 'Kata laluan admin sekolah salah. Sila cuba semula.';
  return 'MASTER';
}
function rekodWajib_(kod) {
  const rekod = rekodSekolah_(kod);
  if (!rekod) throw 'Link sekolah ini tidak berdaftar. Sila hubungi pemilik app.';
  return rekod;
}
/* Rekod + kebenaran tindakan master sekolah: kata laluan admin
   sekolah sahaja, tertakluk lesen hidup. Pulang
   { rekod, lesen, peranan: 'MASTER' }. */
function pastikanRekodMasterAtauPemilik_(data, kod) {
  const rekod = rekodWajib_(kod);
  const { lesen } = pastikanLesenHidup_(kod);
  const peranan = pastikanMasterAtauPemilik_(data, rekod);
  return { rekod, lesen, peranan };
}
/* Akses data sekolah (ambil jadual terkini / kira relief): sesi
   master dengan kata laluan admin tanpa Gmail, atau pengguna
   AKTIF log masuk Gmail. Tertakluk lesen hidup; pengguna
   MENUNGGU/SEKAT ditolak. Pulang peranan. */
function pastikanAksesSekolah_(data, rekod) {
  const lesen = statusLesen_(rekod);
  if (!lesen.hidup) throw lesen.mesej;
  if (data.kataLaluanAdmin !== undefined && String(data.kataLaluanAdmin) !== '') {
    if (!kataLaluanAdminSekolah_(rekod) ||
        String(data.kataLaluanAdmin) !== kataLaluanAdminSekolah_(rekod))
      throw 'Kata laluan admin sekolah salah. Sila cuba semula.';
    return 'MASTER';
  }
  const sesi = sahkanSesi_(data, rekod.kod);
  if (sesi) return pastikanPenggunaAktif_(sesi.emel, rekod);
  if (data.tokenSesi) throw 'Sesi log masuk telah tamat. Sila log masuk semula.';
  const { emel } = sahkanAkaunGoogle_(data);
  return pastikanPenggunaAktif_(emel, rekod);
}
/* Nilai kata laluan dari tab KEY database sahaja:
   A2 = kata laluan pemilik, B2 = kata laluan admin default
   untuk sekolah baharu. Kod tidak menyimpan sebarang nilai. */
function bacaKunci_() {
  const key = sheet_().getSheetByName('KEY');
  if (!key) return { kataLaluanPemilik: '', kataLaluanAdminDefault: '' };
  let pemilik = String(key.getRange(2, 1).getValue() || '').trim();
  if (!pemilik) {
    // Struktur lama sebelum migrasi: nilai mungkin masih dalam A1.
    const a1 = String(key.getRange(1, 1).getValue() || '').trim();
    if (a1 && a1 !== 'kataLaluanPemilik') pemilik = a1;
  }
  return {
    kataLaluanPemilik: pemilik,
    kataLaluanAdminDefault: String(key.getRange(2, 2).getValue() || '').trim(),
  };
}
/* Panel pemilik: kata laluan pemilik sahaja dari tab KEY A2,
   tanpa log masuk Gmail. */
function pastikanPemilik_(data) {
  const kataLaluan = bacaKunci_().kataLaluanPemilik;
  if (!kataLaluan)
    throw 'Kata laluan pemilik belum diisi dalam database (tab KEY sel A2). Pemilik perlu isi dahulu.';
  if (String(data.kataLaluan || '') !== kataLaluan) throw 'Kata laluan pemilik salah.';
  return 'PEMILIK';
}

/* ================== PINTU MASUK API ================== */
function doGet() {
  return ContentService.createTextOutput('Jadual Ganti Pro — sistem berjalan.')
    .setMimeType(ContentService.MimeType.TEXT);
}
function doPost(e) {
  let hasil;
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    hasil = { ok: true, ...laksana_(data) };
  } catch (err) {
    // Ralat berstruktur (objek dengan mesej + medan tambahan, cth.
    // penolakan nama sekolah fail jadual) digabung dalam hasil supaya app
    // boleh papar butiran dan tindakan susulan. Ralat biasa kekal.
    if (err && typeof err === 'object' && err.mesej)
      hasil = { ok: false, ...err };
    else
      hasil = { ok: false, mesej: String(err && err.message ? err.message : err) };
  }
  return ContentService.createTextOutput(JSON.stringify(hasil))
    .setMimeType(ContentService.MimeType.JSON);
}
function laksana_(data) {
  switch (data.tindakan) {
    case 'semakLesen': return tindakanSemakLesen_(data);
    case 'logMasuk': return tindakanLogMasuk_(data);
    case 'logMasukSesi': return tindakanLogMasukSesi_(data);
    case 'keluarSesi': return tindakanKeluarSesi_(data);
    case 'prosesRoz': return tindakanProsesRoz_(data);
    case 'ambilDataSekolah': return tindakanAmbilDataSekolah_(data);
    case 'senaraiPenggunaSekolah': return tindakanSenaraiPenggunaSekolah_(data);
    case 'lulusPenggunaSekolah': return tindakanStatusPenggunaSekolah_(data, 'AKTIF');
    case 'lulusPenggunaPukalSekolah': return tindakanLulusPukalSekolah_(data);
    case 'sekatPenggunaSekolah': return tindakanStatusPenggunaSekolah_(data, 'SEKAT');
    case 'tukarKataLaluanAdmin': return tindakanTukarKataLaluanAdmin_(data);
    case 'tetapkanNamaRujukan': return tindakanTetapkanNamaRujukan_(data);
    case 'kiraRelief': return tindakanKiraRelief_(data);
    case 'uploadLogo': return tindakanUploadLogo_(data);
    case 'muatTurunRoz': return tindakanMuatTurunRoz_(data);
    case 'senaraiSekolah': pastikanPemilik_(data); return { sekolah: bacaTab_('SEKOLAH').map(r => { const o = buangBaris_(r); delete o.kataLaluanAdmin; delete o.emelMaster; return o; }) };
    case 'daftarSekolah': pastikanPemilik_(data); return tindakanDaftarSekolah_(data);
    case 'kemasKiniSekolah': pastikanPemilik_(data); return tindakanKemasKiniSekolah_(data);
    case 'lanjutExpired': pastikanPemilik_(data); return tindakanLanjutExpired_(data);
    case 'sekatSekolah': pastikanPemilik_(data); return tindakanSekatSekolah_(data);
    case 'senaraiPengguna': pastikanPemilik_(data); return { pengguna: bacaTab_('PENGGUNA').map(buangBaris_) };
    case 'lulusPengguna': pastikanPemilik_(data); return tindakanStatusPengguna_(data, 'AKTIF');
    case 'sekatPengguna': pastikanPemilik_(data); return tindakanStatusPengguna_(data, 'SEKAT');
    case 'senaraiRoz': pastikanPemilik_(data); return { roz: bacaTab_('LOG_ROZ').slice(-200).reverse().map(buangBaris_) };
    default: throw 'Tindakan tidak dikenali.';
  }
}
function buangBaris_(r) { const { _baris, ...lain } = r; return lain; }

/* ================== TINDAKAN PENGGUNA ================== */
function tindakanSemakLesen_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  if (!kod) throw 'Kod sekolah tiada pada link.';
  return { lesen: statusLesen_(rekodSekolah_(kod)) };
}

function tindakanLogMasuk_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  const { rekod, lesen } = pastikanLesenHidup_(kod);
  const { emel, nama } = sahkanAkaunGoogle_(data);
  const peranan = perananPengguna_(emel);
  const kunci = LockService.getScriptLock();
  kunci.waitLock(20000);
  try {
    // Tukar akaun: token sesi akaun lama pada peranti ini
    // dibatalkan dalam kunci sama sebelum sesi baharu dikeluarkan.
    if (data.tokenSesiLama) batalSesiToken_(data.tokenSesiLama);
    // Semua Gmail pengguna biasa pada link sekolah, termasuk Gmail
    // pemilik app: daftar dan dikira dalam 10 pengguna pertama
    // sama seperti guru lain (v3.9).
    let p = rekodPengguna_(emel);
    if (!p) {
      // 10 pengguna pertama sekolah ini terus AKTIF tanpa pengesahan;
      // pengguna ke-11 dan seterusnya MENUNGGU pengesahan Master
      // Admin. Kiraan dalam kunci supaya log masuk serentak tidak
      // terlepas had 10 orang.
      const bilangan = penggunaSekolah_(kod).length;
      tambahBaris_('PENGGUNA', [emel, kod,
        bilangan < HAD_PENGGUNA_AUTO_AKTIF ? 'AKTIF' : 'MENUNGGU',
        hariIni_(), nama]);
      p = rekodPengguna_(emel);
    } else if (String(p.kod).toUpperCase() !== kod) {
      throw 'Emel anda berdaftar untuk sekolah lain. Sila hubungi pemilik app.';
    } else {
      // Rekod lama sekolah ini: MENUNGGU dalam 10 pertama jadi AKTIF
      // serta-merta; SEKAT dan pengguna ke-11 ke atas tidak diubah.
      aktifkanMenungguDalamHad_(kod);
      p = rekodPengguna_(emel);
    }
    const status = String(p.status).toUpperCase();
    const hasil = { emel, nama: nama || p.nama, status, peranan, lesen };
    // Pengguna AKTIF dapat token sesi peranti 30 hari: buka link
    // semula terus masuk tanpa log masuk Gmail lagi.
    if (status === 'AKTIF') Object.assign(hasil, ciptaSesi_(emel, kod, peranan));
    return hasil;
  } finally { kunci.releaseLock(); }
}

/* Buka link semula dengan token sesi peranti: terus masuk selagi
   sesi sah, lesen hidup dan pengguna AKTIF. Sesi lama berlabel
   PEMILIK (sebelum v3.9) ditolak sahkanSesi_ dan terbatal.
   Pengguna SEKAT/MENUNGGU ditolak. */
function tindakanLogMasukSesi_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  const rekod = rekodWajib_(kod);
  const sesi = sahkanSesi_(data, kod);
  if (!sesi) throw 'Sesi log masuk telah tamat. Sila log masuk semula.';
  const lesen = statusLesen_(rekod);
  if (!lesen.hidup) throw lesen.mesej;
  const peranan = pastikanPenggunaAktif_(sesi.emel, rekod);
  const p = rekodPengguna_(sesi.emel);
  return { emel: sesi.emel, nama: (p && p.nama) || '', status: 'AKTIF', peranan, lesen };
}

/* Butang Keluar: batalkan token sesi di pelayan serta-merta. */
function tindakanKeluarSesi_(data) {
  batalSesiToken_(data.tokenSesi);
  return { keluar: true };
}

function tindakanProsesRoz_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  // Upload fail jadual: Master Admin sekolah (kata laluan admin,
  // tanpa Gmail) sahaja, tertakluk semakan nama sekolah + lesen
  // hidup. Tiada laluan pintas pemilik pada link sekolah (v3.9).
  const { rekod, lesen, peranan } = pastikanRekodMasterAtauPemilik_(data, kod);
  const namaFail = String(data.namaFail || 'jadual.roz');
  if (!/\.roz$/i.test(namaFail)) throw 'App ini terima fail jadual sahaja. Sila pilih fail jadual sekolah anda.';
  if (!data.failBase64) throw 'Fail tidak diterima. Sila cuba upload semula.';
  // Sekolah besar (100 kelas / 200 guru) failnya sekitar 2-3 MB;
  // had 15 MB cukup luas dan elak fail bukan jadual yang melampau.
  if (String(data.failBase64).length > 20000000)
    throw 'Fail jadual ini terlalu besar (lebih 15 MB). Sila semak fail itu dan cuba eksport semula.';
  const baitAsal = Utilities.base64Decode(data.failBase64);
  const bait = baitAsal.map(x => x & 0xff);
  if ((bait[0] === 0x50 && bait[1] === 0x4b) || (bait[0] === 0xd0 && bait[1] === 0xcf))
    throw 'App ini terima fail jadual sahaja. Sila pilih fail jadual sekolah anda.';
  // Parser fail jadual berjalan di pelayan sahaja.
  const hasil = ReliefEngine.normalizeTimetable(huraiRoz(new Uint8Array(bait)));
  const namaRujukan = rekod.namaRujukan || rekod.nama;
  const namaBerbeza = !namaSekolahSama_(hasil.sekolah, namaRujukan);
  if (namaBerbeza)
    // Maklumkan nama tepat dalam fail jadual supaya Master Admin/pemilik
    // boleh set nama rujukan ikut fail jadual itu dan upload semula.
    throw {
      kodRalat: 'NAMA_TAK_SAMA',
      namaRoz: hasil.sekolah || '',
      namaRujukanSemasa: namaRujukan,
      mesej: 'Fail jadual ini untuk "' + (hasil.sekolah || 'sekolah tidak dikenal pasti') +
        '", bukan untuk ' + rekod.nama + '. Upload ditolak. Jika fail ini memang ' +
        'sekolah anda, set nama rujukan link ini kepada nama tepat dalam fail jadual ' +
        'tersebut dan upload semula fail yang sama.',
    };
  // Simpan fail jadual yang diterima dalam folder sekolah + rekod log,
  // dan tandakan sebagai fail jadual terkini sekolah ini — semua pengguna
  // aktif sekolah ini akan guna fail ini.
  const kunci = LockService.getScriptLock();
  kunci.waitLock(20000);
  let rozTerkiniNama = namaFail, rozTerkiniTarikh = hariIni_();
  try {
    const folderSekolah = subfolder_(folderUtama_(), kod);
    const cap = Utilities.formatDate(new Date(), ZON_MASA, 'yyyyMMdd-HHmmss');
    const blob = Utilities.newBlob(baitAsal, 'application/octet-stream', cap + '_' + namaFail);
    const fail = folderSekolah.createFile(blob);
    tambahBaris_('LOG_ROZ', [kod, peranan, namaFail, rozTerkiniTarikh, fail.getUrl(), fail.getId()]);
    kemasKiniBaris_('SEKOLAH', rekod._baris, {
      rozTerkiniId: fail.getId(), rozTerkiniNama, rozTerkiniTarikh });
  } finally { kunci.releaseLock(); }
  const respons = { data: hasil, lesen, peranan, rozTerkiniNama, rozTerkiniTarikh };
  return respons;
}

function subfolder_(induk, nama) {
  const cari = induk.getFoldersByName(nama);
  return cari.hasNext() ? cari.next() : induk.createFolder(nama);
}

/* Data jadual sekolah dari fail jadual terkini yang Master Admin upload.
   Pengguna aktif terus dapat jadual tanpa upload sendiri; sesi
   master (kata laluan admin) juga boleh tengok tanpa Gmail. */
function tindakanAmbilDataSekolah_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  const rekod = rekodWajib_(kod);
  const peranan = pastikanAksesSekolah_(data, rekod);
  const lesen = statusLesen_(rekod);
  if (!rekod.rozTerkiniId)
    return { adaRoz: false, lesen, peranan,
      mesej: peranan === 'PENGGUNA'
        ? 'Master Admin sekolah anda belum upload fail jadual. Sila hubungi Master Admin sekolah anda.'
        : 'Belum ada fail jadual untuk sekolah ini. Sila upload fail jadual sekolah anda di Data & Tetapan.' };
  let bait;
  try {
    bait = DriveApp.getFileById(rekod.rozTerkiniId).getBlob().getBytes().map(x => x & 0xff);
  } catch (e) {
    throw 'Fail jadual terkini sekolah anda tidak dapat dibaca. Sila minta Master Admin sekolah upload semula fail jadual.';
  }
  const hasil = ReliefEngine.normalizeTimetable(huraiRoz(new Uint8Array(bait)));
  return { adaRoz: true, data: hasil, lesen, peranan,
    rozTerkiniNama: rekod.rozTerkiniNama || '', rozTerkiniTarikh: rekod.rozTerkiniTarikh || '' };
}

/* ================== TINDAKAN MASTER ADMIN SEKOLAH ==================
   Sesiapa yang ada kata laluan admin sekolah ialah Master Admin
   sekolah itu — tanpa log masuk Gmail. Dia hanya kawal pengguna
   sekolah pada link itu. Pemilik app tidak campur pada link
   sekolah; tindakan pemilik hanya panel pemilik + kata laluan
   pemilik (v3.9). */
function tindakanSenaraiPenggunaSekolah_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  const { lesen, peranan } = pastikanRekodMasterAtauPemilik_(data, kod);
  // Senarai master turut cerminkan peraturan 10 pertama untuk rekod
  // lama sekolah ini sahaja, walaupun pengguna belum log masuk semula.
  const kunci = LockService.getScriptLock();
  kunci.waitLock(20000);
  let pengguna;
  try {
    pengguna = aktifkanMenungguDalamHad_(kod).map(buangBaris_);
  } finally { kunci.releaseLock(); }
  return { pengguna, lesen, peranan };
}
function tindakanStatusPenggunaSekolah_(data, status) {
  const kod = String(data.kod || '').trim().toUpperCase();
  const { rekod } = pastikanRekodMasterAtauPemilik_(data, kod);
  const p = rekodPengguna_(data.emel);
  if (!p || String(p.kod).toUpperCase() !== kod)
    throw 'Pengguna itu bukan pengguna sekolah ' + rekod.nama + '.';
  kemasKiniBaris_('PENGGUNA', p._baris, { status });
  return { emel: p.emel, kod: p.kod, status };
}
/* Lulus pengguna pukal untuk sekolah besar: Master Admin tick ramai
   pengguna MENUNGGU atau lulus semua yang menunggu sekali gus.
   Kata laluan admin sekolah disemak seperti tindakan master lain;
   hanya pengguna MENUNGGU sekolah ini diluluskan, pengguna sekolah
   lain, AKTIF dan SEKAT tidak diubah. Peraturan 10 pertama tidak
   berubah. Status ditulis sekali gus satu lajur supaya 190 pengguna
   tidak jadi 190 bacaan/tulisan berasingan. */
function tindakanLulusPukalSekolah_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  const { rekod } = pastikanRekodMasterAtauPemilik_(data, kod);
  const kunci = LockService.getScriptLock();
  kunci.waitLock(20000);
  try {
    const semua = penggunaSekolah_(kod);
    const menunggu = semua.filter(x => String(x.status).toUpperCase() === 'MENUNGGU');
    let sasaran;
    if (data.semuaMenunggu) {
      sasaran = menunggu;
    } else {
      const dipilih = new Set((Array.isArray(data.emelSenarai) ? data.emelSenarai : [])
        .map(e => String(e).trim().toLowerCase()).filter(Boolean));
      sasaran = menunggu.filter(x => dipilih.has(String(x.emel).trim().toLowerCase()));
    }
    if (!sasaran.length)
      return { diluluskan: 0, emel: [], mesej: 'Tiada pengguna menunggu untuk diluluskan.' };
    const sh = sheet_().getSheetByName('PENGGUNA');
    const kepala = sh.getDataRange().getValues()[0].map(h => String(h).trim());
    const jStatus = kepala.indexOf('status');
    if (jStatus < 0) throw 'Struktur database pengguna tidak dikenali.';
    const julat = sh.getRange(2, jStatus + 1, Math.max(1, sh.getLastRow() - 1), 1);
    const nilai = julat.getValues();
    sasaran.forEach(x => { nilai[x._baris - 2][0] = 'AKTIF'; });
    julat.setValues(nilai);
    return { diluluskan: sasaran.length, emel: sasaran.map(x => x.emel), kod: rekod.kod };
  } finally { kunci.releaseLock(); }
}
function tindakanTukarKataLaluanAdmin_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  const rekod = rekodWajib_(kod);
  if (!statusLesen_(rekod).hidup) throw statusLesen_(rekod).mesej;
  else if (!kataLaluanAdminSekolah_(rekod) ||
      String(data.kataLaluanSemasa || '') !== kataLaluanAdminSekolah_(rekod))
    throw 'Kata laluan admin semasa salah. Sila cuba semula.';
  const baharu = String(data.kataLaluanBaharu || '').trim();
  if (baharu.length < 4) throw 'Kata laluan admin baharu mesti sekurang-kurangnya 4 aksara.';
  kemasKiniBaris_('SEKOLAH', rekod._baris, { kataLaluanAdmin: baharu });
  return { kod, ditukar: true };
}
/* Set nama rujukan link ikut nama tepat dalam fail jadual sekolah itu.
   Pemilik app sahaja (kata laluan pemilik); Master Admin sekolah
   dan pengguna biasa ditolak. */
function tindakanTetapkanNamaRujukan_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  /* Nama rujukan HANYA pemilik app boleh tetapkan/tukar. Master Admin
     sekolah tidak boleh — jika boleh, dia boleh tukar nama rujukan
     linknya kepada nama sekolah lain dan upload fail jadual sekolah lain
     menggunakan lesen sekolahnya. */
  const kataPemilik = bacaKunci_().kataLaluanPemilik;
  if (!kataPemilik || String(data.kataLaluan || '') !== kataPemilik)
    throw 'Nama rujukan link ini hanya pemilik app boleh tetapkan. Sila hubungi pemilik app untuk betulkan nama rujukan sekolah anda.';
  const rekod = rekodSekolah_(kod);
  if (!rekod) throw 'Link sekolah ini tidak berdaftar. Sila hubungi pemilik app.';
  const namaRujukan = String(data.namaRujukan || '').trim();
  if (!namaRujukan) throw 'Nama rujukan baharu wajib diisi.';
  kemasKiniBaris_('SEKOLAH', rekod._baris, { namaRujukan });
  return { kod, namaRujukan, peranan: 'PEMILIK', lesen: statusLesen_(rekodSekolah_(kod)) };
}

/* Muat turun semula fail jadual terkini sekolah: Master Admin
   sekolah itu (kata laluan admin) atau pemilik dari panel pemilik
   (kataLaluan) sahaja. Pengguna biasa tidak boleh — fail jadual
   ialah fail sekolah itu. */
function tindakanMuatTurunRoz_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  const kataPemilik = bacaKunci_().kataLaluanPemilik;
  const dariPanelPemilik = kataPemilik && String(data.kataLaluan || '') === kataPemilik;
  let rekod;
  if (dariPanelPemilik) {
    rekod = rekodSekolah_(kod);
    if (!rekod) throw 'Link sekolah ini tidak berdaftar. Sila hubungi pemilik app.';
  } else {
    rekod = pastikanRekodMasterAtauPemilik_(data, kod).rekod;
  }
  if (!rekod.rozTerkiniId) throw 'Sekolah ini belum upload fail jadual.';
  const fail = DriveApp.getFileById(rekod.rozTerkiniId);
  return {
    kod,
    namaFail: rekod.rozTerkiniNama || fail.getName(),
    tarikh: rekod.rozTerkiniTarikh || '',
    failBase64: Utilities.base64Encode(fail.getBlob().getBytes()),
  };
}

/* Logo/icon sekolah: Master Admin sekolah (kata laluan admin pada
   link sekolah) atau pemilik dari panel pemilik (kataLaluan).
   Logo disimpan dalam folder sekolah, dikongsi paparan sesiapa ada
   link supaya gerbang, kepala surat, jadual dan cetakan sekolah
   itu guna logo sama pada semua peranti. */
function tindakanUploadLogo_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  const kataPemilik = bacaKunci_().kataLaluanPemilik;
  const dariPanelPemilik = kataPemilik && String(data.kataLaluan || '') === kataPemilik;
  let rekod, peranan;
  if (dariPanelPemilik) {
    rekod = rekodSekolah_(kod);
    if (!rekod) throw 'Link sekolah ini tidak berdaftar. Sila hubungi pemilik app.';
    peranan = 'PEMILIK';
  } else {
    ({ rekod, peranan } = pastikanRekodMasterAtauPemilik_(data, kod));
  }
  const padan = String(data.logoDataUrl || '').match(/^data:image\/(png|jpeg|webp);base64,([A-Za-z0-9+/=]+)$/);
  if (!padan) throw 'Fail logo tidak sah. Sila pilih gambar PNG, JPG atau WebP.';
  if (padan[2].length > 1400000) throw 'Gambar logo terlalu besar. Sila pilih gambar yang lebih kecil.';
  const kunci = LockService.getScriptLock();
  kunci.waitLock(20000);
  try {
    const folderSekolah = subfolder_(folderUtama_(), kod);
    const blob = Utilities.newBlob(Utilities.base64Decode(padan[2]), 'image/' + padan[1], 'logo-sekolah.' + (padan[1] === 'jpeg' ? 'jpg' : padan[1]));
    const fail = folderSekolah.createFile(blob);
    fail.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    if (rekod.logoId) { try { DriveApp.getFileById(rekod.logoId).setTrashed(true); } catch (e) { /* logo lama tiada */ } }
    kemasKiniBaris_('SEKOLAH', rekod._baris, { logoId: fail.getId() });
    return { logoUrl: 'https://drive.google.com/thumbnail?id=' + fail.getId() + '&sz=w512',
      lesen: statusLesen_(rekodSekolah_(kod)), peranan };
  } finally { kunci.releaseLock(); }
}

/* Relief automatik + calon manual dikira di pelayan supaya enjin
   relief tidak dihantar ke pelayar. Frontend hantar data jadual
   yang diterimanya dari prosesRoz bersama pilihan guru tidak
   hadir; pelayan pulang baris relief + senarai calon setiap baris. */
function tindakanKiraRelief_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  const rekod = rekodWajib_(kod);
  pastikanAksesSekolah_(data, rekod);
  const jadual = data.data;
  if (!jadual || !Array.isArray(jadual.kelas)) throw 'Data jadual tiada. Sila upload fail jadual dahulu.';
  const hari = data.day, takHadir = data.absent || [], status = data.status || {};
  const minggu = ReliefEngine.schoolWeek(jadual.hari || [], 'auto'); // Minggu sekolah sentiasa automatik ikut fail jadual; mod manual lama diabaikan.
  if (data.auto && !minggu) throw 'Minggu sekolah tidak dapat dipastikan dari fail jadual untuk imbangan relief yang tepat.';
  const ctx = {
    data: jadual, day: hari, absent: takHadir, frozen: data.frozen || [],
    emergency: !!data.emergency, status,
    clash: (g, row, rows, ignore) => clashMasaSebenar_(jadual, hari, g, row, rows, ignore),
    weekly: ReliefEngine.weeklyCounts(data.rekod || [], data.tarikh, minggu ? minggu.startDay : 1),
    history: ReliefEngine.historyCounts(data.rekod || [], data.tarikh),
  };
  let baris = jadual.kelas
    .filter(k => ReliefEngine.needsRelief(k, hari, takHadir, status))
    .sort((a, b) => a.waktu - b.waktu || String(a.kelas).localeCompare(String(b.kelas)))
    .map(k => ({ ...k, guruAsal: k.guru, pengganti: '' }));
  if (data.auto) baris = ReliefEngine.assign(ctx, baris);
  const calon = {}, rakan = {};
  baris.forEach((b, i) => {
    calon[i] = ReliefEngine.manualCandidates(ctx, b, baris, i);
    rakan[i] = ReliefEngine.coTeachers(ctx, b);
  });
  return { barisRelief: baris, calon, rakan };
}
function minitMasa_(t) { const m = String(t || '').match(/^(\d{1,2}):(\d{2})$/); return m ? +m[1] * 60 + +m[2] : null; }
function julatMasaKad_(jadual, w, kelas) {
  const namaKelas = String(kelas || '').split(' (')[0].split(', ')[0];
  const t = (jadual.masaKelas && jadual.masaKelas[namaKelas] && jadual.masaKelas[namaKelas][w]) || (jadual.masa && jadual.masa[w]);
  if (!t) return null;
  const mula = minitMasa_(t.mula), tamat = minitMasa_(t.tamat);
  return mula !== null && tamat !== null && tamat > mula ? { mula, tamat } : null;
}
/* Indeks clash masa sebenar: slot guru hari dipilih dipetakan sekali
   setiap jadual, bukan imbas semua slot untuk setiap calon relief.
   Sekolah 100 kelas ada ribuan slot; imbasan penuh setiap calon
   menjadikan kira relief lembap di pelayan. */
const INDEKS_CLASH_ = new WeakMap();
function indeksClash_(jadual, hari) {
  let ikutHari = INDEKS_CLASH_.get(jadual);
  if (!ikutHari) { ikutHari = new Map(); INDEKS_CLASH_.set(jadual, ikutHari); }
  let peta = ikutHari.get(hari);
  if (peta) return peta;
  peta = new Map();
  (jadual.kelas || []).forEach(k => {
    if (k.hari !== hari) return;
    const julat = julatMasaKad_(jadual, k.waktu, k.kelas);
    if (!julat) return;
    if (!peta.has(k.guru)) peta.set(k.guru, []);
    peta.get(k.guru).push({ ...julat, waktu: k.waktu, kelas: k.kelas });
  });
  ikutHari.set(hari, peta);
  return peta;
}
function clashMasaSebenar_(jadual, hari, g, row, rows, ignore) {
  const a = julatMasaKad_(jadual, row.waktu, row.kelas);
  if (!a) return false;
  const bertindih = b => b && a.mula < b.tamat && b.mula < a.tamat;
  const slotGuru = indeksClash_(jadual, hari).get(g) || [];
  if (slotGuru.some(k => !(k.waktu === row.waktu && k.kelas === row.kelas) && bertindih(k))) return true;
  return rows.some((r, i) => i !== ignore && r.pengganti === g && bertindih(julatMasaKad_(jadual, r.waktu, r.kelas)));
}

/* ================== TINDAKAN PEMILIK ================== */
function tindakanDaftarSekolah_(data) {
  const kod = String(data.kod || '').trim().toUpperCase();
  const nama = String(data.nama || '').trim();
  const namaRujukan = String(data.namaRujukan || nama).trim();
  if (!/^[A-Z0-9-]{3,20}$/.test(kod)) throw 'Kod sekolah tidak sah. Contoh kod: KBA1008.';
  if (!nama) throw 'Nama sekolah wajib diisi.';
  if (rekodSekolah_(kod)) throw 'Kod sekolah ' + kod + ' sudah berdaftar.';
  const kataAdminDefault = bacaKunci_().kataLaluanAdminDefault;
  if (!kataAdminDefault)
    throw 'Kata laluan admin default belum diisi dalam database (tab KEY sel B2). Pemilik perlu isi dahulu sebelum daftar sekolah.';
  const mula = hariIni_();
  const tamat = tambahBulan_(mula, 1); // percuma sebulan pertama
    // Kolum emelMaster kekal untuk keserasian tab lama, sentiasa kosong:
  // tiada Master Admin berdaftar, kata laluan admin ialah kuncinya.
  tambahBaris_('SEKOLAH', [kod, nama, namaRujukan, mula, tamat, 'TRIAL', '', '', '', '', kataAdminDefault, '']);
  subfolder_(folderUtama_(), kod);
  return { lesen: statusLesen_(rekodSekolah_(kod)) };
}
function tindakanKemasKiniSekolah_(data) {
  const rekod = rekodSekolah_(data.kod);
  if (!rekod) throw 'Sekolah tidak dijumpai.';
  const peta = {};
  ['nama', 'namaRujukan', 'tarikhMula', 'tarikhTamat', 'status'].forEach(k => {
    if (data[k] !== undefined && String(data[k]).trim() !== '') peta[k] = String(data[k]).trim();
  });
  if (peta.status) peta.status = peta.status.toUpperCase();
  kemasKiniBaris_('SEKOLAH', rekod._baris, peta);
  return { lesen: statusLesen_(rekodSekolah_(data.kod)) };
}
function tindakanLanjutExpired_(data) {
  const rekod = rekodSekolah_(data.kod);
  if (!rekod) throw 'Sekolah tidak dijumpai.';
  const bulan = Math.max(1, Math.min(60, Number(data.bulan) || 12));
  const asas = rekod.tarikhTamat && rekod.tarikhTamat > hariIni_() ? rekod.tarikhTamat : hariIni_();
  const tamat = tambahBulan_(asas, bulan);
  kemasKiniBaris_('SEKOLAH', rekod._baris, { tarikhTamat: tamat, status: 'AKTIF' });
  return { lesen: statusLesen_(rekodSekolah_(data.kod)) };
}
function tindakanSekatSekolah_(data) {
  const rekod = rekodSekolah_(data.kod);
  if (!rekod) throw 'Sekolah tidak dijumpai.';
  kemasKiniBaris_('SEKOLAH', rekod._baris, { status: data.sekat ? 'SEKAT' : 'AKTIF' });
  return { lesen: statusLesen_(rekodSekolah_(data.kod)) };
}
function tindakanStatusPengguna_(data, status) {
  const p = rekodPengguna_(data.emel);
  if (!p) throw 'Pengguna tidak dijumpai.';
  kemasKiniBaris_('PENGGUNA', p._baris, { status });
  return { emel: p.emel, kod: p.kod, status };
}

/* ================== PEMBERSIHAN FAIL JADUAL LAMA ================== */
/* Dijalankan automatik setiap hari oleh trigger dari setup().
   Fail jadual berusia lebih setahun dipindah ke tong sampah
   (dipadam kekal oleh sistem selepas tempoh tong sampah). */
function padamRozLama() {
  const had = new Date();
  had.setFullYear(had.getFullYear() - 1);
  const induk = folderUtama_();
  const sub = induk.getFolders();
  let dipadam = 0;
  while (sub.hasNext()) {
    const folder = sub.next();
    const fail = folder.getFiles();
    while (fail.hasNext()) {
      const f = fail.next();
      if (/\.roz$/i.test(f.getName()) && f.getDateCreated() < had) { f.setTrashed(true); dipadam++; }
    }
  }
  return dipadam;
}

/* ============================================================
   OTAK APP DI BAWAH INI — parser fail jadual dan enjin relief.
   Kod ini TIDAK dihantar ke pelayar pengguna.
   ============================================================ */


/* ----- Parser fail jadual (logik tidak diubah) ----- */
/* Parser fail jadual untuk Sistem Relief Guru.
   Membaca terus dari fail jadual: nama sekolah, tahun, hari, guru, subjek,
   kelas, kumpulan, bilik, pelajaran, kad jadual (hari + waktu) dan
   masa mula/tamat setiap waktu.
   Hasilnya model DATA untuk sistem relief:
   {guru:[{nama,singkat}], hari:[], waktu:{}, free:{}, kelas:[], masa:{}}
   Diuji pada fail SK Tandop Besar 2027, SK Selama 2026, SK Seri Utama 2027
   dan SMK Jitra 2026/2027. */
(function(root){
'use strict';

const HARI_LALAI=['ISNIN','SELASA','RABU','KHAMIS','JUMAAT','SABTU','AHAD'];

function huraiRoz(input){
 const b=input instanceof Uint8Array?input:new Uint8Array(input);
 if(b.length<1000) throw 'Fail terlalu kecil, bukan fail jadual yang sah.';
 const dv=new DataView(b.buffer,b.byteOffset,b.byteLength);
 const i16=o=>dv.getInt16(o,true), i32=o=>dv.getInt32(o,true);
 const teks=(o,n)=>{let s='';for(let i=0;i<n;i++)s+=String.fromCharCode(b[o+i]);return s;};
 const bolehCetak=(o,n)=>{for(let i=0;i<n;i++){const c=b[o+i];if(c<32||c>126)return false;}return true;};
 // Rentetan penuh fail dibina sekali dan dikongsi semua imbasan penanda;
 // fail sekolah besar beberapa MB tidak dibina berulang kali.
 const teksPenuh=teks(0,b.length);
 // Had indeks rekod ikut saiz fail: rekod berindeks berjarak sekurang-
 // kurangnya 40 bait, jadi bilangan rekod maksimum berkadar saiz fail.
 // Sekolah 100 kelas boleh ada ribuan pelajaran/kumpulan melebihi 3000.
 const hadIndeks=Math.max(3000,Math.min(60000,Math.floor(b.length/40)));

 /* ---- rantaian rekod berindeks (kumpulan=6, pelajaran=7, hari=8) ---- */
 function rantaian(jenis,maksJarak,sah){maksJarak=maksJarak||350;
  const peta=new Map();
  for(let i=4;i+8<=b.length;i++){
   if(b[i]!==0||b[i+1]!==1||b[i+2]!==0||b[i+3]!==0||b[i+4]!==0||b[i+5]!==jenis||b[i+6]!==0||b[i+7]!==0)continue;
   const r=i-4, idx=i16(r);
   if(i16(r+2)!==0||idx<0||idx>hadIndeks)continue;
   if(!peta.has(idx))peta.set(idx,[]);
   peta.get(idx).push(r);
  }
  let terbaik=[];
  for(const mula of peta.get(0)||[]){
   if(sah&&!sah(mula))continue;
   const seq=[mula];let pos=mula;
   for(let idx=1;idx<hadIndeks;idx++){
    const calon=(peta.get(idx)||[]).filter(r=>r-pos>=40&&r-pos<=maksJarak&&(!sah||sah(r)));
    if(!calon.length)break;
    pos=Math.min(...calon);seq.push(pos);
   }
   if(seq.length>terbaik.length)terbaik=seq;
  }
  return terbaik;
 }

 /* ---- pasangan nama + singkatan dalam rekod ---- */
 function pasanganDi(j){
  const ln=b[j];
  if(!ln||ln>80||j+1+ln>=b.length||!bolehCetak(j+1,ln))return null;
  const nama=teks(j+1,ln);
  if(!/[A-Za-z]/.test(nama))return null;
  const ls=b[j+1+ln];
  if(ls>80||j+2+ln+ls>b.length)return null;
  let singkat='';
  if(ls===1&&b[j+2+ln]===0)singkat='';
  else if(ls){if(!bolehCetak(j+2+ln,ls))return null;singkat=teks(j+2+ln,ls);}
  return {nama:nama.trim(),singkat:singkat.trim(),akhir:j+2+ln+ls};
 }
 function pasanganRekod(r){
  for(const off of [48,56,40]){const p=pasanganDi(r+off);if(p)return p;}
  for(let j=r+40;j<r+72;j++){const p=pasanganDi(j);if(p)return p;}
  return null;
 }

 /* ---- entiti berpenanda: subjek #3375, guru 1|...;, kelas 0|...;, bilik 3|...; ---- */
 function entitiPenanda(regex,tapis){
  const hasil=[];
  const s=teksPenuh;
  let m;
  while((m=regex.exec(s))!==null){
   if(tapis&&!tapis(m[1]))continue;
   // Nama berada selepas penanda; sesetengah rekod ada nama ikon (cth.
   // alarm.png) atau penanda tambahan (#3487 / CIKGU) sebelum nama sebenar.
   let p=null;
   for(let j=m.index+m[0].length;j<m.index+m[0].length+110&&!p;j++){
    if(b[j-1]!==0&&b[j-1]!==2)continue;
    const calon=pasanganDi(j);
    if(calon&&!/^#/.test(calon.nama)&&!/\.(png|jpe?g|gif|bmp)$/i.test(calon.nama)&&calon.nama!=='EduPage ID')p=calon;
   }
   if(p)hasil.push(p);
  }
  return hasil;
 }

 const subjekMentah=entitiPenanda(/#3375/g);
 const guruMentah=entitiPenanda(/1\|([^;]{0,60});/g,n=>n&&!/internal/i.test(n));
 const kelasMentah=entitiPenanda(/0\|([^;]{0,60});/g,n=>n&&!/internal/i.test(n));
 // Rekod kelas menyenaraikan indeks kumpulan kelas itu sendiri selepas
 // nama kelas. Ini sumber pemetaan kumpulan->kelas yang tepat; turutan
 // blok kumpulan tidak semestinya ikut turutan kelas (cth. kumpulan
 // Muslim/JAWI/BA/BT disisip antara blok kelas lain).
 kelasMentah.forEach(k=>{
  let o=k.akhir;
  if(o<b.length&&b[o]>0&&b[o]<=30&&bolehCetak(o+1,b[o]))o+=1+b[o];
  if(o<b.length&&b[o]===0)o++;
  if(o+8>b.length)return;
  const bil=i32(o+4);
  // Kelas sekolah besar boleh ada jauh lebih 40 kumpulan (pecahan
  // subjek/agama/bahasa). Had ikut saiz fail; indeks mesti dalam julat
  // dan tidak berulang, pemetaan 100% tetap disemak selepas ini.
  if(bil<1||bil>2000||o+8+4*bil>b.length)return;
  const senarai=[],lihat=new Set();
  for(let i=0;i<bil;i++){
   const gi=i32(o+8+4*i);
   if(gi<0||gi>hadIndeks||lihat.has(gi))return;
   lihat.add(gi);senarai.push(gi);
  }
  k.kumpulanIdx=senarai;
 });
 const bilikMentah=entitiPenanda(/3\|([^;]{0,60});/g,n=>n&&!/internal/i.test(n));

 if(!guruMentah.length)throw 'Senarai guru tidak dijumpai dalam fail jadual ini. Fail mungkin kosong atau belum ada guru didaftarkan.';
 if(!subjekMentah.length)throw 'Senarai subjek tidak dijumpai dalam fail jadual ini.';
 if(!kelasMentah.length)throw 'Senarai kelas tidak dijumpai dalam fail jadual ini.';

 // Nama pendek guru mesti unik (ia kunci dalam sistem relief).
 const gunaSingkat=new Set(), guru=guruMentah.map(g=>{
  let singkat=(g.singkat||g.nama).trim()||g.nama;
  if(gunaSingkat.has(singkat.toUpperCase())){
   let n=2;while(gunaSingkat.has((singkat+' '+n).toUpperCase()))n++;
   singkat=singkat+' '+n;
  }
  gunaSingkat.add(singkat.toUpperCase());
  return {nama:g.nama,singkat};
 });
 const subjek=subjekMentah.map(s=>(s.singkat||s.nama).trim());
 const kelasNama=kelasMentah.map(k=>(k.nama==='CLASSTT'?(k.singkat||k.nama):k.nama).trim());
 const bilikNama=bilikMentah.map(x=>(x.singkat||x.nama).trim());
 // Tagging guru kelas disimpan dalam rekod guru: penanda 65536 pada
 // akhir+60 dan indeks kelas pada akhir+64 (nilai indeks x 65536).
 const guruKelas={};
 guruMentah.forEach((g,gi)=>{
  if(g.akhir+68>b.length)return;
  if(i32(g.akhir+60)!==65536)return;
  const ci=i32(g.akhir+64)/65536;
  if(Number.isInteger(ci)&&ci>=0&&ci<kelasNama.length)guruKelas[kelasNama[ci]]=guru[gi].nama;
 });

 /* ---- kumpulan kelas ---- */
 // Rekod kumpulan sekolah besar boleh berjarak lebih 350 bait; calon
 // jarak besar mesti ada pasangan nama yang sah. Jika rantaian
 // berpengesah lebih pendek dari cara lama, cara lama dikekalkan.
 const sahRekodNama=r=>!!pasanganRekod(r);
 const kumpulanJarakBesar=rantaian(6,4000,sahRekodNama);
 const kumpulanCaraLama=rantaian(6);
 const rekodKumpulan=kumpulanJarakBesar.length>=kumpulanCaraLama.length?kumpulanJarakBesar:kumpulanCaraLama;
 if(!rekodKumpulan.length)throw 'Kumpulan kelas tidak dijumpai dalam fail jadual ini.';
 const kumpulan=[];let kelasSemasa=-1;
 rekodKumpulan.forEach(r=>{
  const p=pasanganRekod(r);
  const nama=p?p.nama:'';
  if(/entire|keseluruhan|seluruh/i.test(nama)||kelasSemasa<0)kelasSemasa++;
  kumpulan.push({nama,kelas:kelasSemasa,seluruh:/entire|keseluruhan|seluruh/i.test(nama)});
 });
 if(kelasSemasa+1!==kelasNama.length){
  // Bilangan kumpulan "seluruh kelas" tidak sepadan dengan senarai kelas:
  // agihkan kumpulan mengikut turutan kelas yang ada sebaik mungkin.
  kumpulan.forEach((k,i)=>{k.kelas=Math.min(kelasNama.length-1,Math.floor(i*kelasNama.length/kumpulan.length));});
 }
 // Pemetaan tepat dari senarai kumpulan dalam rekod kelas mengatasi
 // andaian turutan blok di atas.
 const petaKumpulanKelas=new Map();let kumpulanBerulang=0;
 kelasMentah.forEach((k,ki)=>{(k.kumpulanIdx||[]).forEach(gi=>{
  if(petaKumpulanKelas.has(gi))kumpulanBerulang++;
  petaKumpulanKelas.set(gi,ki);
 });});
 // Keselamatan: jangan sesekali hasilkan relief dengan pemetaan kelas
 // yang diandaikan. Jika senarai kumpulan rekod kelas tidak meliputi
 // semua kumpulan tepat sekali, tolak fail dengan mesej jelas.
 if(petaKumpulanKelas.size!==kumpulan.length||kumpulanBerulang||
    [...petaKumpulanKelas.keys()].some(gi=>gi<0||gi>=kumpulan.length))
  throw 'Pemetaan kumpulan ke kelas dalam fail jadual ini tidak dapat disahkan dengan tepat ('+petaKumpulanKelas.size+' daripada '+kumpulan.length+' kumpulan). App tidak akan meneka kelas kerana relief boleh salah. Sila semak fail itu dan cuba eksport semula.';
 kumpulan.forEach((k,i)=>{k.kelas=petaKumpulanKelas.get(i);});

 /* ---- hari persekolahan ---- */
 const hariJarakBesar=rantaian(8,4000,sahRekodNama);
 const hariCaraLama=rantaian(8);
 const rekodHari=hariJarakBesar.length>=hariCaraLama.length?hariJarakBesar:hariCaraLama;
 const amaran=[];
 let hari=[];
 if(rekodHari.length>2){
  hari=rekodHari.slice(2).map(r=>{const p=pasanganRekod(r);return p?p.nama.toUpperCase():'';});
 }
 let hariAndaian=false;
 if(!hari.length||hari.some(h=>!h)){
  hari=HARI_LALAI.slice(0,Math.max(5,hari.length||5));
  hariAndaian=true;
  amaran.push('Nama hari tiada dalam fail, jadi hari diandaikan '+hari[0]+' hingga '+hari[hari.length-1]+' dan minggu sekolah automatik ikut jadual.');
 }

 /* ---- pelajaran ---- */
 // Rekod pelajaran boleh jadi besar (cth. perhimpunan: banyak kumpulan
 // dan semua guru dalam satu rekod), jadi jarak ke rekod seterusnya
 // boleh melebihi 350 bait. Had jarak pelajaran dilonggarkan; calon
 // terdekat tetap dipilih dan semua rujukan tetap disemak dalam julat.
 // Calon rekod pelajaran mesti lulus semakan rujukan dalam julat
 // supaya rantaian jarak besar tidak tersambung ke jadual lain dalam
 // fail yang kebetulan guna indeks seterusnya.
 const sahPelajaran=r=>{
  const bk=i16(r+86);
  if(bk<0||bk>kumpulan.length||r+90+4*bk>b.length)return false;
  for(let i=0;i<bk;i++){const gi=i32(r+90+4*i);if(gi<0||gi>=kumpulan.length)return false;}
  const tp=90+4*bk,bg=i16(r+tp);
  if(bg<0||bg>5000||r+tp+4+4*bg>b.length)return false;
  for(let i=0;i<bg;i++){const gi=i32(r+tp+4+4*i);if(gi<0||gi>hadIndeks)return false;}
  const sj=i16(r+82);
  return sj>=0&&sj<subjek.length;
 };
 const rekodPelajaran=rantaian(7,4000,sahPelajaran);
 if(!rekodPelajaran.length)throw 'Pelajaran tidak dijumpai dalam fail jadual ini. Jadual mungkin belum dibina.';
 const pelajaran=rekodPelajaran.map(r=>{
  const bilKumpulan=i16(r+86);
  if(bilKumpulan<0||bilKumpulan>kumpulan.length||r+90+4*bilKumpulan>b.length)throw 'Struktur pelajaran dalam fail jadual ini tidak dikenali.';
  const kumpulanIdx=[];
  for(let i=0;i<bilKumpulan;i++)kumpulanIdx.push(i32(r+90+4*i));
  const tp=90+4*bilKumpulan, bilGuru=i16(r+tp);
  // Bilangan guru satu pelajaran boleh melebihi 30 (cth. perhimpunan
  // semua guru); had ikut saiz fail dan rujukan disemak dalam julat
  // senarai guru selepas ini.
  if(bilGuru<0||bilGuru>5000||r+tp+4+4*bilGuru>b.length)throw 'Struktur pelajaran dalam fail jadual ini tidak dikenali.';
  const guruIdx=[];
  for(let i=0;i<bilGuru;i++)guruIdx.push(i32(r+tp+4+4*i));
  // Senarai bilik selepas senarai guru (10001 = bilik kelas sendiri).
  let bilikIdx=[];
  const bp=r+tp+4+4*bilGuru;
  if(bp+4<=b.length){
   const bilBilik=i32(bp);
   if(bilBilik>=0&&bilBilik<=2000&&bp+4+4*bilBilik<=b.length)for(let i=0;i<bilBilik;i++)bilikIdx.push(i32(bp+4+4*i));
  }
  return {tempohKad:b[r+61]+1,subjek:i16(r+82),kumpulan:kumpulanIdx,guru:guruIdx,bilik:bilikIdx};
 });
 // Sahkan semua rujukan pelajaran dalam julat senarai masing-masing;
 // rujukan luar julat bermakna struktur fail tidak difahami dengan tepat.
 pelajaran.forEach(p=>{
  if(p.subjek<0||p.subjek>=subjek.length||
     p.kumpulan.some(gi=>gi<0||gi>=kumpulan.length)||
     p.guru.some(gi=>gi<0||gi>hadIndeks))
   throw 'Rujukan subjek, kumpulan atau guru dalam fail jadual ini tidak sepadan dengan senarai dalam fail. App tidak akan meneka kerana relief boleh salah.';
 });
 // Sesetengah fail ada guru tambahan di hujung senarai tanpa penanda biasa.
 const guruMaks=Math.max(-1,...pelajaran.flatMap(p=>p.guru));
 if(guruMaks>=guru.length){
  const s=teksPenuh;
  const penanda=[...s.matchAll(/1\|[^;]{0,60};/g)];
  const dari=penanda.length?penanda[penanda.length-1].index:0;
  const hingga=rekodKumpulan[0]||b.length;
  const namaSedia=new Set(guru.map(g=>g.nama.toUpperCase()));
  for(let j=dari;j<hingga&&guru.length<=guruMaks;j++){
   if(b[j-1]!==0&&b[j-1]!==2)continue;
   const calon=pasanganDi(j);
   if(!calon||calon.nama.length<8||!/^[A-Z][A-Z .'@()/-]+$/.test(calon.nama))continue;
   if(!calon.singkat||calon.singkat.length>15||namaSedia.has(calon.nama.toUpperCase()))continue;
   if(calon.nama==='EduPage ID')continue;
   namaSedia.add(calon.nama.toUpperCase());
   let singkat=calon.singkat;
   if(gunaSingkat.has(singkat.toUpperCase())){let n=2;while(gunaSingkat.has((singkat+' '+n).toUpperCase()))n++;singkat=singkat+' '+n;}
   gunaSingkat.add(singkat.toUpperCase());
   guru.push({nama:calon.nama,singkat});
  }
 }
 pelajaran.forEach(p=>{
  if(p.subjek<0||p.subjek>=subjek.length)throw 'Rujukan subjek dalam fail jadual ini tidak sepadan dengan senarai subjek.';
  p.guru.forEach(g=>{if(g<0||g>=guru.length)throw 'Rujukan guru dalam fail jadual ini tidak sepadan dengan senarai guru.';});
  p.kumpulan.forEach(k=>{if(k<0||k>=kumpulan.length)throw 'Rujukan kelas dalam fail jadual ini tidak sepadan dengan senarai kelas.';});
 });

 /* ---- kad jadual (hari + waktu setiap pelajaran) ---- */
 const pelajaranTerakhir=rekodPelajaran[rekodPelajaran.length-1];
 function cubaKad(kepala,bilKad){
  let pos=kepala+8;const kad=[];let belumLetak=0;
  for(let c=0;c<bilKad;c++){
   if(pos+47>b.length)return null;
   if(b[pos+28]===0){belumLetak++;pos+=47;continue;} // kad belum diletakkan
   const extra=b[pos]?4:0;
   if(pos+75+extra>b.length)return null;
   const seg=pos;
   kad.push({
    pelajaran:i16(seg+38),
    // Bendera byte pertama = kad ada bilik khas; tanpa bendera nilai ini
    // hanya penanda bilik kelas sendiri.
    bilik:b[pos]?i16(seg+42):-1,
    waktu:i16(seg+50+extra),
    hariBit:i16(seg+62+extra)
   });
   pos+=75+extra;
  }
  const sah=kad.filter(k=>k.pelajaran>=0&&k.pelajaran<pelajaran.length&&k.waktu>=1&&k.waktu<=20&&
   k.hariBit>0&&(k.hariBit&(k.hariBit-1))===0&&Math.log2(k.hariBit)<hari.length).length;
  return {kad,belumLetak,sah,akhir:pos};
 }
 let kadTerbaik=null;
 for(let off=pelajaranTerakhir+100;off<pelajaranTerakhir+2500&&off+8<=b.length;off++){
  const bilKad=i32(off);
  if(bilKad<10||bilKad>20000||i32(off+4)!==-1)continue;
  const hasil=cubaKad(off,bilKad);
  if(hasil&&hasil.kad.length&&(!kadTerbaik||hasil.sah>kadTerbaik.sah))kadTerbaik=hasil;
 }
 if(!kadTerbaik||kadTerbaik.sah<kadTerbaik.kad.length*0.95)
  throw 'Kad jadual (hari dan waktu) tidak dapat dibaca dengan pasti dari fail jadual ini. Sila semak fail jadual itu dan cuba eksport semula.';
 const kad=kadTerbaik.kad.filter(k=>k.pelajaran>=0&&k.pelajaran<pelajaran.length&&k.waktu>=1&&k.waktu<=20&&
  k.hariBit>0&&(k.hariBit&(k.hariBit-1))===0&&Math.log2(k.hariBit)<hari.length);
 if(kadTerbaik.belumLetak)amaran.push(kadTerbaik.belumLetak+' kad pelajaran belum diletakkan dalam jadual dan tidak dimasukkan.');

 /* ---- bina model DATA ---- */
 const waktu={}, kelasSlot=[], aktivitiSlot=[], mengajar=new Set(), guruAdaKelas=new Set();
 hari.forEach(h=>{waktu[h]=[];});
 const labelKelas=p=>{
  if(p._labelKelas)return p._labelKelas;
  const label=[...new Set(p.kumpulan.map(ki=>{
   const k=kumpulan[ki];
   const nama=kelasNama[k.kelas]||('Kelas '+(k.kelas+1));
   return k.seluruh||!k.nama?nama:nama+' ('+k.nama+')';
  }))];
  p._labelKelas=label.join(', ');
  return p._labelKelas;
 };
 kad.forEach(k=>{
  const p=pelajaran[k.pelajaran];
  const namaHari=hari[Math.log2(k.hariBit)];
  const tempoh=Math.min(5,Math.max(1,p.tempohKad||1));
  for(let w=k.waktu;w<k.waktu+tempoh;w++){
   if(!waktu[namaHari].includes(w))waktu[namaHari].push(w);
   if(!p.guru.length)aktivitiSlot.push({hari:namaHari,waktu:w,kelas:labelKelas(p),subjek:subjek[p.subjek],guru:''});
   p.guru.forEach(gi=>{
    guruAdaKelas.add(gi);
    mengajar.add(gi+'|'+namaHari+'|'+w);
    const bilik=(k.bilik>=0&&k.bilik<bilikNama.length)?bilikNama[k.bilik]:'';
    kelasSlot.push({hari:namaHari,waktu:w,kelas:labelKelas(p),subjek:subjek[p.subjek],guru:guru[gi].singkat,...(bilik?{bilik}:{})});
   });
  }
 });
 Object.values(waktu).forEach(a=>a.sort((x,y)=>x-y));
 // Buang pendua slot (cth. kelas bergabung direkod dua kali).
 const unik=new Set();
 const kelasTunggal=kelasSlot.filter(k=>{
  const kunci=[k.hari,k.waktu,k.kelas,k.subjek,k.guru].join('|');
  if(unik.has(kunci))return false;unik.add(kunci);return true;
 });
 // Kelas bergabung: guru yang sama, waktu yang sama, subjek dan bilik yang
 // sama untuk beberapa kelas/kumpulan menjadi satu slot relief sahaja.
 const gabung=new Map();
 kelasTunggal.forEach(k=>{
  const kunci=[k.hari,k.waktu,k.subjek,k.guru,k.bilik||''].join('|');
  if(gabung.has(kunci)){
   const sedia=gabung.get(kunci);
   if(!sedia.kelas.split(', ').includes(k.kelas))sedia.kelas+=', '+k.kelas;
  }else gabung.set(kunci,{...k});
 });
 const kelas=[...gabung.values()];
 const unikJ=new Set();
 const slotJadual=[...kelasTunggal,...aktivitiSlot].filter(k=>{
  const kunci=[k.hari,k.waktu,k.kelas,k.subjek,k.guru].join('|');
  if(unikJ.has(kunci))return false;unikJ.add(kunci);return true;
 });
 if(!kelas.length)throw 'Tiada slot mengajar berguru dijumpai dalam fail jadual ini. Jadual mungkin belum siap diletakkan.';

 // Guru free: tidak mengajar waktu itu. Guru yang langsung tiada kelas
 // sepanjang minggu (cth. pentadbir) tidak dimasukkan supaya tidak
 // dipilih automatik; mereka masih boleh dipilih secara manual.
 const free={};
 hari.forEach(h=>{
  waktu[h].forEach(w=>{
   free[h+'|'+w]=guru.filter((g,gi)=>guruAdaKelas.has(gi)&&!mengajar.has(gi+'|'+h+'|'+w)).map(g=>g.singkat);
  });
 });
 // Audit ketepatan: clash guru dan tempoh kad luar julat mesti
 // dilaporkan, bukan senyap menghasilkan relief yang salah.
 // Peta kunci guru|hari|waktu menjadikan audit O(n) untuk ribuan slot
 // sekolah besar, bukan tapis semula semua slot bagi setiap slot.
 const petaClash=new Map();
 kelasSlot.forEach(k=>{
  const kunci=k.guru+'|'+k.hari+'|'+k.waktu;
  let e=petaClash.get(kunci);
  if(!e){e={subjek:new Set(),subjekKelas:new Set()};petaClash.set(kunci,e);}
  e.subjek.add(k.subjek);
  e.subjekKelas.add(k.subjek+'|'+k.kelas.split(' (')[0]);
 });
 const clashGuru=[];
 kelasSlot.forEach(k=>{
  const e=petaClash.get(k.guru+'|'+k.hari+'|'+k.waktu);
  const label=k.guru+' '+k.hari+' Waktu '+k.waktu;
  if(e.subjekKelas.size>1&&e.subjek.size>1&&!clashGuru.includes(label))clashGuru.push(label);
 });
 if(clashGuru.length)amaran.push('Audit jumpa '+clashGuru.length+' clash guru (guru sama, masa sama, subjek berbeza): '+clashGuru.slice(0,5).join('; ')+'. Semak jadual asal sebelum guna relief.');
 pelajaran.forEach(p=>{
  if(p.tempohKad<1||p.tempohKad>5)amaran.push('Ada kad pelajaran dengan tempoh luar julat dalam fail; semak jadual asal.');
 });
 const guruTanpaKelas=guru.filter((g,gi)=>!guruAdaKelas.has(gi)).map(g=>g.singkat);
 if(guruTanpaKelas.length)amaran.push(guruTanpaKelas.length+' guru tiada kelas dalam jadual ('+guruTanpaKelas.join(', ')+') tidak akan dipilih automatik.');

 /* ---- masa mula/tamat setiap waktu ----
    Masa disimpan sebagai empat int32 (jam mula, minit mula, jam tamat,
    minit tamat) dalam blok waktu yang berulang kira-kira setiap 16,860
    bait di awal fail. Set masa utama ialah rantaian pertama yang
    bersambung (mula waktu seterusnya = tamat waktu sebelumnya); set
    masa lain dalam fail (cth. sesi kedua) tidak digunakan. Waktu yang
    masa tidak dinyatakan berasingan disambung ikut tempoh waktu
    sebelumnya, sama seperti paparan jadual asal. */
 function masaDi(o){
  if(o<0||o+16>b.length)return null;
  const jm=i32(o),mm=i32(o+4),jt=i32(o+8),mt=i32(o+12);
  if(jm<4||jm>16||jt<jm||jt>20||mm<0||mm>59||mt<0||mt>59)return null;
  const mula=jm*60+mm,tamat=jt*60+mt;
  if(tamat-mula<5||tamat-mula>120)return null;
  return {offset:o,mula,tamat};
 }
 const fmtMasa=m=>String(Math.floor(m/60)).padStart(2,'0')+':'+String(m%60).padStart(2,'0');
 /* ---- label jadual bermasa (cth. KARAKTER 9:45-10:00) ----
    Label bukan kad pelajaran: ia tidak masuk relief. Ia diimbas untuk
    paparan print jadual sahaja. Coraknya: nama label berawalan panjang
    sejurus sebelum empat int32 masa mula/tamat. Label penuh (jika ada)
    ialah rentetan berawalan panjang sebelum nama pendek label. */
 const labelJadual=[];
 for(let o=16;o+16<=b.length;o++){
  const m=masaDi(o);
  if(!m||m.tamat-m.mula>90)continue;
  const jm=i32(o),mm=i32(o+4),jt=i32(o+8),mt=i32(o+12);
  if(mm%5||mt%5)continue;
  let nama='';
  for(let ln=3;ln<=60&&!nama;ln++){
   const mulaNama=o-ln;
   if(mulaNama>0&&b[mulaNama-1]===ln&&bolehCetak(mulaNama,ln)&&/[A-Za-z]/.test(teks(mulaNama,ln)))
    nama=teks(mulaNama,ln).trim();
  }
  if(!nama)continue;
  // Label penuh: rentetan berawalan panjang sebelum nama pendek.
  let penuh=nama, hujung=o-nama.length-1;
  for(let k=0;k<3;k++){
   let jumpa='';
   for(let ln=3;ln<=80&&!jumpa;ln++){
    const mulaTeks=hujung-ln;
    if(mulaTeks>0&&b[mulaTeks-1]===ln&&bolehCetak(mulaTeks,ln)&&/[A-Za-z]/.test(teks(mulaTeks,ln))){
     jumpa=teks(mulaTeks,ln).trim();hujung=mulaTeks-1;
    }
   }
   if(!jumpa)break;
   if(jumpa.length>penuh.length)penuh=jumpa;
  }
  labelJadual.push({nama,penuh,mula:fmtMasa(m.mula),tamat:fmtMasa(m.tamat),offset:o});
 }
 const offsetLabel=new Set(labelJadual.map(x=>x.offset));
 const rantaianMasa=[];
 for(let o=400;o<20000&&!rantaianMasa.length;o+=2){
  const m=masaDi(o);
  if(m&&m.tamat-m.mula>=10)rantaianMasa.push(m);
 }
 while(rantaianMasa.length&&rantaianMasa.length<20){
  const sebelum=rantaianMasa[rantaianMasa.length-1];
  let jumpa=null;
  for(let o=sebelum.offset+15000;o<sebelum.offset+19000&&o+16<=b.length;o++){
   const m=masaDi(o);
   if(m&&m.mula===sebelum.tamat){jumpa=m;break;}
  }
  if(!jumpa)break;
  // Blok masa label (cth. KARAKTER) bukan waktu pelajaran: rantaian
  // diteruskan dari tamat label, tetapi label tidak dikira waktu.
  if(offsetLabel.has(jumpa.offset)){
   let seterusnya=null;
   for(let o=jumpa.offset+15000;o<jumpa.offset+19000&&o+16<=b.length;o++){
    const m=masaDi(o);
    if(m&&m.mula===jumpa.tamat){seterusnya=m;break;}
   }
   if(!seterusnya)break;
   jumpa=seterusnya;
  }
  rantaianMasa.push(jumpa);
 }
 const masa={};
 rantaianMasa.forEach((m,i)=>{masa[i+1]={mula:fmtMasa(m.mula),tamat:fmtMasa(m.tamat)};});
 const waktuMaks=Math.max(0,...Object.values(waktu).flat());
 if(rantaianMasa.length&&rantaianMasa.length<waktuMaks){
  const akhir=rantaianMasa[rantaianMasa.length-1];
  const tempoh=akhir.tamat-akhir.mula;
  let mula=akhir.tamat;
  for(let w=rantaianMasa.length+1;w<=waktuMaks;w++){
   masa[w]={mula:fmtMasa(mula),tamat:fmtMasa(mula+tempoh)};
   mula+=tempoh;
  }
  amaran.push('Masa waktu '+(rantaianMasa.length+1)+' hingga '+waktuMaks+' tidak dinyatakan berasingan dalam fail, jadi disambung ikut tempoh waktu sebelumnya.');
 }
 if(!rantaianMasa.length)amaran.push('Masa setiap waktu tidak dijumpai dalam fail ini, jadi masa tidak dipaparkan.');

 /* ---- set masa loceng ikut kumpulan kelas ----
    Blok waktu di awal fail menyimpan beberapa set masa loceng
    (set utama, set Tahun 1, set PRA dan lain-lain). Setiap set ialah
    rantaian masa bersambung merentas blok waktu berturutan. Kelas PRA
    guna rantaian yang bermula paling lewat pada waktu pertama; kelas
    Tahun 1 guna rantaian yang melalui masa label REHAT TAHUN 1
    varian (rehat yang bermula sebelum masa label utama). Kelas lain
    guna set utama. */
 const semuaMasaBlok=[];
 for(let o=400;o<Math.min(b.length,1200000)&&o+16<=b.length;o++){
  const m=masaDi(o);
  if(m&&m.tamat-m.mula>=10&&(i32(o+4)%5===0)&&(i32(o+12)%5===0))semuaMasaBlok.push(m);
 }
 function rantaianDari(mulaMasa){
  const rantai=[mulaMasa];
  while(rantai.length<24){
   const sebelum=rantai[rantai.length-1];
   const calon=semuaMasaBlok.filter(m=>m.offset>sebelum.offset+10000&&
    m.offset<sebelum.offset+60000&&m.mula===sebelum.tamat);
   if(!calon.length)break;
   rantai.push(calon[0]);
  }
  return rantai;
 }
 // Set loceng ikut label REHAT TAHUN: setiap label rehat tahun
 // mempunyai rantaian masa selepas rehat dalam blok waktu berikutnya.
 // Varian rehat yang bermula lebih awal dalam blok label sama
 // (cth. Tahun 1) digunakan jika ada.
 const minitTeks=t=>parseInt(t.slice(0,2))*60+parseInt(t.slice(3));
 const setRehatTahun={};
 labelJadual.filter(l=>/REHAT/i.test(l.nama)&&/TAHUN/i.test(l.penuh)).forEach(l=>{
  const tahunSenarai=(l.penuh.match(/TAHUN\s*([0-9,&\s]+)/i)||[])[1]||'';
  const tahun=tahunSenarai.replace(/[^0-9]/g,'').split('');
  if(!tahun.length)return;
  const tempoh=minitTeks(l.tamat)-minitTeks(l.mula);
  const varian=semuaMasaBlok.filter(m=>Math.abs(m.offset-l.offset)<2000&&
   fmtMasa(m.mula)!==l.mula&&m.tamat-m.mula===tempoh&&m.mula<minitTeks(l.mula));
  const rehat=varian.length?varian.sort((a,b)=>a.mula-b.mula)[0]
   :{offset:l.offset,mula:minitTeks(l.mula),tamat:minitTeks(l.tamat)};
  const selepas=rantaianDari(rehat).slice(1);
  if(selepas.length)tahun.forEach(t=>{setRehatTahun[t]={label:l, rehat,selepas};});
 });
 let rantaiPra=null;
 if(rantaianMasa.length){
  const mulaUtama=rantaianMasa[0];
  const calonPra=semuaMasaBlok.filter(m=>Math.abs(m.offset-mulaUtama.offset)<3000&&m.mula>mulaUtama.mula);
  if(calonPra.length){
   const r=rantaianDari(calonPra.sort((a,b)=>b.mula-a.mula)[0]);
   if(r.length>=4)rantaiPra=r;
  }
 }
 const masaKelas={},labelMasaKelas={};let amaranLocengTambahan=false;
 // Amaran jika ada rantaian loceng tambahan yang tidak terpetak kepada
 // mana-mana kelas, supaya masa tidak senyap-senyap salah.
 if(rantaianMasa.length){
  const mulaUtama=rantaianMasa[0];
  const calonLain=semuaMasaBlok.filter(m=>Math.abs(m.offset-mulaUtama.offset)<3000&&
   m.mula!==mulaUtama.mula&&!(rantaiPra&&m.offset===rantaiPra[0].offset));
  const rantaiLain=calonLain.map(m=>rantaianDari(m)).filter(r=>r.length>=4);
  if(rantaiLain.length){amaranLocengTambahan=true;amaran.push('Ada '+rantaiLain.length+' set masa loceng tambahan dalam fail yang belum dapat dipetakan kepada kelas tertentu. Semak masa jadual kelas yang guna loceng khas lawan jadual asal sekolah.');}
 }
 kelasNama.forEach(namaKelas=>{
  const mk={};let labelMk=null;
  if(/^PRA\b/i.test(namaKelas)&&rantaiPra){
   rantaiPra.forEach((m,i)=>{mk[i+1]={mula:fmtMasa(m.mula),tamat:fmtMasa(m.tamat)};});
   labelMk=labelJadual.map(l=>({nama:l.nama,penuh:l.penuh,mula:l.mula,tamat:l.tamat}));
  }else if(setRehatTahun[(namaKelas.match(/^(\d)/)||[])[1]]){
   const setT=setRehatTahun[(namaKelas.match(/^(\d)/)||[])[1]];
   for(let w=1;w<=waktuMaks;w++)if(masa[w])mk[w]={...masa[w]};
   const mulaRehat=setT.rehat.mula;
   for(let w=1;w<=waktuMaks;w++){
    if(!mk[w])continue;
    const mulaW=minitTeks(mk[w].mula),tamatW=minitTeks(mk[w].tamat);
    if(mulaW<mulaRehat&&tamatW>mulaRehat)mk[w].tamat=fmtMasa(mulaRehat);
   }
   let wSelepas=1;
   while(wSelepas<=waktuMaks&&mk[wSelepas]&&minitTeks(mk[wSelepas].tamat)<=setT.rehat.tamat)wSelepas++;
   setT.selepas.forEach((m,i)=>{
    if(wSelepas+i<=waktuMaks)mk[wSelepas+i]={mula:fmtMasa(m.mula),tamat:fmtMasa(m.tamat)};
   });
   labelMk=labelJadual.map(l=>l===setT.label
    ?{nama:l.nama,penuh:l.penuh,mula:fmtMasa(setT.rehat.mula),tamat:fmtMasa(setT.rehat.tamat)}
    :{nama:l.nama,penuh:l.penuh,mula:l.mula,tamat:l.tamat});
  }
  if(Object.keys(mk).length){masaKelas[namaKelas]=mk;labelMasaKelas[namaKelas]=labelMk;}
 });
 // Set loceng yang menyimpang di tengah hari (cth. rehat lebih awal
 // untuk sesetengah tahun) tanpa label REHAT TAHUN tidak boleh
 // dipetakan kepada kelas tanpa tag sahih dalam fail. Beri amaran
 // jelas dan jangan meneka kelasnya.
 if(rantaianMasa.length&&!amaranLocengTambahan&&!Object.keys(masaKelas).length){
  const menyimpang=semuaMasaBlok.filter(m=>rantaianMasa.some(u=>
   Math.abs(m.offset-u.offset)<3000&&(m.mula!==u.mula||m.tamat!==u.tamat)));
  const rantaiMenyimpang=menyimpang.length?rantaianDari(menyimpang[0]):[];
  if(rantaiMenyimpang.length>=3)
   amaran.push('Ada set masa loceng tambahan dalam fail yang menyimpang dari set utama (mula '+fmtMasa(rantaiMenyimpang[0].mula)+') tetapi belum dapat dipetakan kepada kelas tertentu kerana tiada label tahun dalam fail. Masa kelas yang guna loceng khas itu mungkin berbeza; semak lawan jadual asal sekolah.');
 }
 /* ---- nama sekolah, tahun, alamat ---- */
 function medanSekolah(penanda){
  const s=teksPenuh, i=s.indexOf(penanda);
  if(i<0)return '';
  const ln=b[i+penanda.length];
  if(!ln||ln>120||i+penanda.length+1+ln>b.length||!bolehCetak(i+penanda.length+1,ln))return '';
  return teks(i+penanda.length+1,ln).trim();
 }
 const sekolah=medanSekolah('#1166'), tahun=medanSekolah('#1167');
 const alamat=[medanSekolah('#3149'),medanSekolah('#3150')].filter(Boolean).join(', ');

 return {
  guru,hari,waktu,free,kelas,masa,masaKelas,labelMasaKelas,slotJadual,labelJadual:labelJadual.map(({nama,penuh,mula,tamat})=>({nama,penuh,mula,tamat})),
  subjekSenarai:subjekMentah.map((x,i)=>({nama:x.nama,singkat:subjek[i]})),
  kelasSenarai:kelasNama,guruKelas,bilikSenarai:bilikNama,
  sumber:'roz',sekolah,tahun,alamat,amaran,hariAndaian,
  ringkasan:{guru:guru.length,kelas:kelasNama.length,subjek:subjek.length,bilik:bilikNama.length,
   kad:kad.length,kadBelumLetak:kadTerbaik.belumLetak,slot:kelas.length,masa:Object.keys(masa).length,label:labelJadual.length},
  dimuat:new Date().toLocaleString('ms-MY')
 };
}

const api={huraiRoz};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
else root.RozParser=api;
})(typeof globalThis!=='undefined'?globalThis:this);

/* ----- Enjin relief (dipindah dari relief-engine.js, logik tidak diubah) ----- */
(function(root){
'use strict';
const DAY_NAMES=[['AHAD','SUNDAY','SUN','SU','MINGGU'],['ISNIN','MONDAY','MON','MO','SENIN'],['SELASA','TUESDAY','TUES','TUE','TU'],['RABU','WEDNESDAY','WED','WE'],['KHAMIS','THURSDAY','THURS','THUR','THU','TH','KAMIS'],['JUMAAT','JUMAT','FRIDAY','FRI','FR'],['SABTU','SATURDAY','SAT','SA']];
function dayIndex(value){
 const name=String(value??'').replace(/\s+/g,' ').trim().replace(/\.$/,'').toUpperCase();
 const index=DAY_NAMES.findIndex(names=>names.includes(name));
 return index<0?null:index;
}
function timetableDay(days,index,fallback){
 return days.find(day=>dayIndex(day)===index)??fallback;
}
function normalizeTimetable(data){
 // Preserve Excel labels; aliases in other sheets share the same lookup key.
 const days=[], labels=new Map();
 const label=value=>{
  const raw=String(value??'').replace(/\s+/g,' ').trim(), index=dayIndex(raw);
  const key=index===null?raw.toUpperCase():index;
  if(!labels.has(key)){labels.set(key,raw);days.push(raw);}
  return labels.get(key);
 };
 (data.hari||[]).forEach(label);
 const waktu={},free={};
 Object.entries(data.waktu||{}).forEach(([day,periods])=>{
  const key=label(day);waktu[key]=[...new Set([...(waktu[key]||[]),...periods])].sort((a,b)=>a-b);
 });
 Object.entries(data.free||{}).forEach(([key,teachers])=>{
  const split=key.lastIndexOf('|'), day=label(key.slice(0,split)), period=key.slice(split+1);
  const target=day+'|'+period;free[target]=[...new Set([...(free[target]||[]),...teachers])];
 });
 const kelas=(data.kelas||[]).map(row=>({...row,hari:label(row.hari)}));
 const slotJadual=(data.slotJadual||[]).map(row=>({...row,hari:label(row.hari)}));
 return {...data,hari:days,waktu,free,kelas,slotJadual};
}
function schoolWeek(days=[],mode='auto'){
 if(mode==='sunday') return {startDay:0,label:'Ahad–Khamis'};
 if(mode==='monday') return {startDay:1,label:'Isnin–Jumaat'};
 const names=days.map(dayIndex);
 const sunday=names.includes(0), friday=names.includes(5);
 if(sunday&&!friday) return {startDay:0,label:'Ahad–Khamis'};
 if(friday&&!sunday) return {startDay:1,label:'Isnin–Jumaat'};
 return null;
}
function weekStart(date,startDay=1){
 const d=new Date(date+'T00:00:00Z');
 d.setUTCDate(d.getUTCDate()-((d.getUTCDay()-startDay+7)%7));
 return d.toISOString().slice(0,10);
}
// Lifetime relief history (all saved days before today), kept until the user resets it.
function historyCounts(records,date){
 const counts={};
 (records||[]).filter(r=>r.tarikh<date&&String(r.tarikh).slice(0,4)===String(date).slice(0,4)&&r.pengganti).forEach(r=>counts[r.pengganti]=(counts[r.pengganti]||0)+1);
 return counts;
}
function weeklyCounts(records,date,startDay=1){
 const start=weekStart(date,startDay), counts={};
 // Today's saved rows are replaced by the current allocation, never counted twice.
 records.filter(r=>r.tarikh>=start&&r.tarikh<date&&r.pengganti).forEach(r=>counts[r.pengganti]=(counts[r.pengganti]||0)+1);
 return counts;
}
// Precomputed lookups per context: avoids rescanning every lesson on each call (was freezing the browser).
const PREP=new WeakMap();
function prep(ctx){
 let p=PREP.get(ctx); if(p) return p;
 const {data,day}=ctx, teach=new Set(), per={}, rakan=new Map();
 data.kelas.forEach(k=>{if(k.hari===day){
  teach.add(k.guru+'|'+k.waktu);
  (per[k.guru]||(per[k.guru]=new Set())).add(k.waktu);
  const kunci=k.kelas+'|'+k.waktu;
  if(!rakan.has(kunci))rakan.set(kunci,[]);
  if(!rakan.get(kunci).includes(k.guru))rakan.get(kunci).push(k.guru);
 }});
 const loads=Object.fromEntries(data.guru.map(g=>[g.singkat,per[g.singkat]?.size||0]));
 const free={}; (data.waktu[day]||[]).forEach(w=>free[w]=new Set(data.free[day+'|'+w]||[]));
 p={teach,loads,max:Math.max(0,...Object.values(loads)),free,periods:new Set(data.waktu[day]||[]),rakan,
    senaraiGuru:data.guru.map(g=>g.singkat)};
 PREP.set(ctx,p); return p;
}
// Co-teachers: other teachers timetabled in the SAME class at the SAME period.
// When one is absent, a present co-teacher is already in that classroom, so they
// are the natural first relief pick even though they are not "free".
function coTeachers(ctx,row){
 const {absent=[],status={}}=ctx;
 const P=prep(ctx);
 return (P.rakan.get(row.kelas+'|'+row.waktu)||[])
  .filter(g=>g!==row.guruAsal)
  .filter(g=>!absent.includes(g)&&(!status[g]?.reason||status[g].reason==='Hadir'))
  .sort((a,b)=>a.localeCompare(b));
}
function candidates(ctx,row,rows,ignore=-1){
 const {data,day,absent,frozen,emergency,status={},weekly={},history={}}=ctx;
 // Priority: a present co-teacher of the same class/period takes the slot first.
 const P=prep(ctx), periods=[...P.periods];
 // Peta relief mengikut waktu dibina sekali; calon tidak imbas semua
 // baris relief untuk setiap guru (sekolah besar: ratusan baris).
 const reliefWaktu=new Map(), counts={};
 rows.forEach((r,i)=>{if(i!==ignore&&r.pengganti){
  if(!reliefWaktu.has(r.waktu))reliefWaktu.set(r.waktu,new Set());
  reliefWaktu.get(r.waktu).add(r.pengganti);
  counts[r.pengganti]=(counts[r.pengganti]||0)+1;
 }});
 const co=coTeachers(ctx,row).filter(g=>!reliefWaktu.get(row.waktu)?.has(g));
 if(co.length) return co;
 const loads=P.loads, max=P.max;
 const available=(g,w)=>P.periods.has(w)&&!!P.free[w]?.has(g)&&
  !P.teach.has(g+'|'+w)&&
  !(status[g]?.blocked||[]).includes(w)&&!absent.includes(g)&&(!status[g]?.reason||status[g].reason==='Hadir')&&
  !reliefWaktu.get(w)?.has(g);
 const base=P.senaraiGuru.filter(g=>!absent.includes(g)&&(!status[g]?.reason||status[g].reason==='Hadir')&&loads[g]<max);
 // Never stack a relief onto an already packed stretch: the run of consecutive busy
 // periods (own lessons + reliefs) including this slot must stay within the limit.
 // Limit 2: after 2 back-to-back periods the teacher must rest before any relief.
 const maxRun=ctx.maxConsecutive||2;
 const busy=(g,w)=>P.teach.has(g+'|'+w)||!!reliefWaktu.get(w)?.has(g);
 const runOk=g=>{let n=1;for(let w=row.waktu-1;busy(g,w);w--)n++;for(let w=row.waktu+1;busy(g,w);w++)n++;return n<=maxRun;};
 // AUTO only: a teacher with no own class today takes at most 2 reliefs (manual has no cap).
 const capOk=g=>!(loads[g]===0&&(counts[g]||0)>=(ctx.maxIdleRelief||2));
 const qualified=base.filter(g=>capOk(g)&&available(g,row.waktu)&&runOk(g)&&!(ctx.clash&&ctx.clash(g,row,rows,ignore))&&(loads[g]===0||available(g,row.waktu-1)||available(g,row.waktu+1)));
 const rank=g=>available(g,row.waktu-1)&&available(g,row.waktu+1)?0:available(g,row.waktu+1)?1:2;
 // Fair share by total burden today: own lessons + reliefs already given. A light-timetable
 // teacher may take several reliefs before a packed teacher takes even one.
 // Balance across the whole year: reliefs already taken this year + today's reliefs,
 // plus half a point per own lesson today, so a teacher with no classes today takes
 // several reliefs before a busy teacher takes one, but nobody gets far ahead for the year.
 // Today first: own lessons + reliefs already given today. Year history only breaks ties.
 const today=g=>(counts[g]||0)+loads[g];
 const burden=g=>today(g)*1000+(history[g]||0);
 // Guarantee: a teacher with no own class today who has no relief yet today goes first (at least 1 relief card).
 const idle=g=>loads[g]===0&&!(counts[g]>0)?0:1;
 // Soft rule: a relief must not touch another busy period (own lesson or relief); used only when no rested teacher fits.
 // Rest = the period right before AND right after this slot is free (no own lesson, no relief).
 const twin=g=>busy(g,row.waktu-1)||busy(g,row.waktu+1)?1:0;
 // Soft rule: avoid a 3rd relief in one day; only when nobody else fits.
 const over=g=>(counts[g]||0)>=(ctx.softDailyRelief||2)?1:0;
 const sort=list=>list.sort((a,b)=>over(a)-over(b)||twin(a)-twin(b)||idle(a)-idle(b)||burden(a)-burden(b)||loads[a]-loads[b]||rank(a)-rank(b)||(weekly[a]||0)-(weekly[b]||0)||a.localeCompare(b));
 // A frozen teacher is never a normal candidate. Emergency still obeys every hard filter.
 const normal=qualified.filter(g=>!frozen.includes(g));
 if(normal.length) return sort(normal);
 return emergency?sort(qualified.filter(g=>frozen.includes(g))):[];
}
function manualCandidates(ctx,row,rows,ignore=-1){
 const {data,day,absent=[],status={}}=ctx;
 const P=prep(ctx);
 const reliefSamaWaktu=new Set();
 rows.forEach((r,i)=>{if(i!==ignore&&r.waktu===row.waktu&&r.pengganti)reliefSamaWaktu.add(r.pengganti);});
 // Co-teachers teach this very period, so they fail the "not teaching" filter
 // below; list them first so the teacher can hand the slot back if declined.
 const co=coTeachers(ctx,row).filter(g=>!reliefSamaWaktu.has(g));
 const coSet=new Set(co), absentSet=new Set(absent);
 const waktuSah=P.periods.has(row.waktu);
 // Manual mode: admin bebas memilih mana-mana guru, tiada had relief.
 // Semakan mengajar guna set indeks guru|waktu, bukan imbas semua slot
 // untuk setiap guru.
 const rest=P.senaraiGuru.filter(g=>
  !coSet.has(g)&&
  waktuSah&&
  // Manual only: teachers off the free list (tidak bertugas) may be placed by hand, never by the auto engine.
  !P.teach.has(g+'|'+row.waktu)&&
  !absentSet.has(g)&&(!status[g]?.reason||status[g].reason==='Hadir')&&
  !(status[g]?.blocked||[]).includes(row.waktu)&&
  !reliefSamaWaktu.has(g)&&
  !(ctx.clash&&ctx.clash(g,row,rows,ignore))
 ).sort((a,b)=>a.localeCompare(b));
 return co.concat(rest);
}
function sessionForClass(sessions,kelas){
 const k=String(kelas||'').split(',')[0].trim().toUpperCase();
 let best, length=0;
 for(const session of sessions){
  for(const prefix of String(session.kelas||'').split(',').map(s=>s.trim().toUpperCase()).filter(Boolean)){
   if(k.startsWith(prefix)&&prefix.length>length){best=session;length=prefix.length;}
  }
 }
 return best||sessions.find(s=>!String(s.kelas||'').trim())||sessions[0];
}
function needsRelief(lesson,day,absent,status={}){
 return lesson.hari===day&&absent.includes(lesson.guru)&&!(status[lesson.guru]?.ajarSendiri||[]).includes(lesson.waktu);
}
function assign(ctx,rows){
 ctx={...ctx};
 const result=rows.map(r=>({...r,pengganti:''}));
 // Repeat to reconsider an earlier unfilled slot after all teachers reach their first relief.
 for(let pass=0;pass<result.length;pass++){
  let changed=false;
  const pending=result.map((r,i)=>({r,i,n:r.pengganti?0:candidates(ctx,r,result).length})).filter(x=>!x.r.pengganti)
   .sort((a,b)=>a.n-b.n||a.r.waktu-b.r.waktu);
  for(const {r} of pending){const list=candidates(ctx,r,result);if(list.length){r.pengganti=list[0];changed=true;}}
  if(!changed) break;
 }
 // Repair: a relief placed early may sit next to a later one. Move it to a rested teacher when one fits.
 const touches=(r,i)=>{const P=prep(ctx),g=r.pengganti;const b=w=>P.teach.has(g+'|'+w)||result.some((x,j)=>j!==i&&x.pengganti===g&&x.waktu===w);return b(r.waktu-1)||b(r.waktu+1);};
 for(let round=0;round<3;round++){
  let moved=false;
  result.forEach((r,i)=>{
   if(!r.pengganti||coTeachers(ctx,r).includes(r.pengganti)||!touches(r,i)) return;
   const old=r.pengganti, list=candidates(ctx,r,result,i);
   const pick=list.find(g=>{r.pengganti=g;const ok=!touches(r,i);r.pengganti=old;return ok;});
   if(pick&&pick!==old){r.pengganti=pick;moved=true;}
  });
  if(!moved) break;
 }
 // Repair: move a 3rd+ relief to a teacher with fewer than 2 when one fits.
 const lim=ctx.softDailyRelief||2;
 for(let round=0;round<3;round++){
  let moved=false;
  const kira={}; result.forEach(x=>{if(x.pengganti)kira[x.pengganti]=(kira[x.pengganti]||0)+1;});
  const cnt=g=>kira[g]||0;
  result.forEach((r,i)=>{
   if(!r.pengganti||coTeachers(ctx,r).includes(r.pengganti)||cnt(r.pengganti)<=lim) return;
   const pick=candidates(ctx,r,result,i).find(g=>g!==r.pengganti&&cnt(g)<lim);
   if(pick){kira[r.pengganti]--;kira[pick]=(kira[pick]||0)+1;r.pengganti=pick;moved=true;}
  });
  if(!moved) break;
 }
 return result;
}
const api={historyCounts,dayIndex,timetableDay,normalizeTimetable,schoolWeek,weekStart,weeklyCounts,coTeachers,candidates,manualCandidates,sessionForClass,needsRelief,assign};
if(typeof module!=='undefined'&&module.exports) module.exports=api;
else root.ReliefEngine=api;
})(typeof globalThis!=='undefined'?globalThis:this);

/* Alias untuk backend di atas. */
const huraiRoz = globalThis.RozParser.huraiRoz;
const ReliefEngine = globalThis.ReliefEngine;
