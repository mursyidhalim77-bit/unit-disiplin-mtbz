/* Unit disiplin, akhlaq dan adab: aplikasi guru dan tablet pagar.
   Data dihantar ke fail "Unit disiplin - Rekod guru". PIN, masa lewat dan nama sekolah ada di tab Tetapan fail itu. */
const FAIL = '1qVkbV-mZmFBepo8m-L1Ha-eCh1a7YNzy0pZK3ldhvAM';
const ZON = 'Asia/Kuala_Lumpur';
const KESALAHAN = ['Bergaduh', 'Merokok', 'Berkata kesat', 'Berakhlak buruk', 'Ponteng', 'Tidur dalam kelas', 'Tidak siap kerja rumah', 'Pakaian tidak kemas', 'Rambut tidak kemas', 'Lain-lain'];
const KEBAIKAN = ['Membantu guru', 'Membantu rakan', 'Awal solat berjemaah', 'Menjadi imam atau bilal', 'Membaca al-Quran masa lapang', 'Menyemak hafazan rakan', 'Menjaga kebersihan', 'Mengemas kelas atau surau', 'Menyusun kasut atau selipar', 'Memberi salam dan hormat tetamu', 'Menegur rakan dengan baik', 'Memulangkan barang dijumpai', 'Menderma atau berkongsi', 'Lain-lain', 'Jujur', 'Amanah', 'Bersopan santun', 'Hormat guru', 'Rajin berusaha', 'Berdisiplin'];
const HAF_JENIS = ['Hafazan baru', 'Ulangan semalam', 'Ulangan lama'], HAF_NILAI = ['Lancar', 'Kurang lancar', 'Perlu ulang'];
const SUBJEK = { Deeniyah: ['Tajwid', 'Bahasa Arab', 'Sirah', 'Akidah', 'Fiqah'], Akademik: ['Bahasa Melayu', 'Bahasa Inggeris', 'Matematik', 'Sains'] };
const SURAH = 'al-Fatihah 7,al-Baqarah 286,Ali Imran 200,an-Nisa 176,al-Maidah 120,al-Anam 165,al-Araf 206,al-Anfal 75,at-Taubah 129,Yunus 109,Hud 123,Yusuf 111,ar-Rad 43,Ibrahim 52,al-Hijr 99,an-Nahl 128,al-Isra 111,al-Kahfi 110,Maryam 98,Taha 135,al-Anbiya 112,al-Hajj 78,al-Mukminun 118,an-Nur 64,al-Furqan 77,asy-Syuara 227,an-Naml 93,al-Qasas 88,al-Ankabut 69,ar-Rum 60,Luqman 34,as-Sajdah 30,al-Ahzab 73,Saba 54,Fatir 45,Yasin 83,as-Saffat 182,Sad 88,az-Zumar 75,Ghafir 85,Fussilat 54,asy-Syura 53,az-Zukhruf 89,ad-Dukhan 59,al-Jathiyah 37,al-Ahqaf 35,Muhammad 38,al-Fath 29,al-Hujurat 18,Qaf 45,az-Zariyat 60,at-Tur 49,an-Najm 62,al-Qamar 55,ar-Rahman 78,al-Waqiah 96,al-Hadid 29,al-Mujadilah 22,al-Hasyr 24,al-Mumtahanah 13,as-Saff 14,al-Jumuah 11,al-Munafiqun 11,at-Taghabun 18,at-Talaq 12,at-Tahrim 12,al-Mulk 30,al-Qalam 52,al-Haqqah 52,al-Maarij 44,Nuh 28,al-Jinn 28,al-Muzzammil 20,al-Muddaththir 56,al-Qiyamah 40,al-Insan 31,al-Mursalat 50,an-Naba 40,an-Naziat 46,Abasa 42,at-Takwir 29,al-Infitar 19,al-Mutaffifin 36,al-Inshiqaq 25,al-Buruj 22,at-Tariq 17,al-Ala 19,al-Ghasyiyah 26,al-Fajr 30,al-Balad 20,asy-Syams 15,al-Lail 21,ad-Duha 11,asy-Syarh 8,at-Tin 8,al-Alaq 19,al-Qadr 5,al-Bayyinah 8,az-Zalzalah 8,al-Adiyat 11,al-Qariah 11,at-Takathur 8,al-Asr 3,al-Humazah 9,al-Fil 5,Quraisy 4,al-Maun 7,al-Kauthar 3,al-Kafirun 6,an-Nasr 3,al-Masad 5,al-Ikhlas 4,al-Falaq 5,an-Nas 6'.split(',').map(function (x) { const i = x.lastIndexOf(' '); return [x.slice(0, i), Number(x.slice(i + 1))]; });
const SEBAB = ['Cuti sakit (MC)', 'Cuti tahunan', 'Cuti kecemasan', 'Urusan rasmi atau kursus', 'Lain-lain'];

/* Paparan aplikasi berada di GitHub Pages. Skrip ini hanya menerima permintaan data. */
function doGet() { return ContentService.createTextOutput('Unit disiplin MTBZ: skrip versi 3 berfungsi.'); }
function doPost(e) {
  let r;
  try {
    const q = JSON.parse(e.postData.contents), f = { masuk: masuk, segar: segar, hantar: hantar }[q.f];
    if (!f) throw new Error('TIDAK_SAH');
    r = { d: f.apply(null, q.a || []) };
  } catch (x) {
    const k = /PIN_SEMULA|PIN_LALAI|PIN_SALAH|TUNGGU|TIDAK_SAH/.exec(String(x && x.message));
    if (!k) console.error(x);
    r = { ralat: k ? k[0] : 'RALAT' };
  }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

function buka_() { return SpreadsheetApp.openById(FAIL); }
function tetapan_(ss) {
  const v = ss.getSheetByName('Tetapan').getRange('B1:B3').getDisplayValues();
  const m = /^(\d{1,2}):(\d\d)/.exec(String(v[1][0]).trim());
  return { pin: String(v[0][0]).replace(/\D/g, ''), lewat: m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '08:10', sekolah: String(v[2][0]).trim() || 'Maahad Tahfiz Bayt Az-Zakiah' };
}
function rahsia_() {
  const p = PropertiesService.getScriptProperties();
  let r = p.getProperty('rahsia');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('rahsia', r); }
  return r;
}
/* Token terikat kepada PIN semasa: tukar PIN, semua peranti perlu masuk semula. */
function token_(jenis, pin) {
  const b = Utilities.computeHmacSha256Signature(jenis + '|' + pin, rahsia_());
  return jenis + '.' + b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join('');
}
function semak_(token, pin) {
  const jenis = String(token || '').split('.')[0];
  if ((jenis !== 'guru' && jenis !== 'pagar') || token !== token_(jenis, pin)) throw new Error('PIN_SEMULA');
  return jenis;
}
function pelajar_(ss) {
  const s = ss.getSheetByName('Pelajar'), n = s.getLastRow();
  return n < 2 ? [] : s.getRange(2, 1, n - 1, 3).getDisplayValues().filter(function (r) { return r[0] && r[1]; });
}
/* Baris terakhir sesuatu tab */
function ekor_(ss, tab, lajur, bil) {
  const s = ss.getSheetByName(tab), n = s ? s.getLastRow() : 0, a = Math.max(2, n - bil + 1);
  return n < 2 ? [] : s.getRange(a, 1, n - a + 1, lajur).getDisplayValues();
}
function akhir_(ss, bil) { return ekor_(ss, 'Hantaran', 11, bil); }
function guru_(ss) { return ekor_(ss, 'Guru', 2, 500).filter(function (r) { return r[0] && r[1]; }); }
function tulis_(ss, tab, baris) {
  if (!baris.length) return;
  const s = ss.getSheetByName(tab), mula = s.getLastRow() + 1, perlu = mula + baris.length - 1 - s.getMaxRows();
  if (perlu > 0) s.insertRowsAfter(s.getMaxRows(), perlu + 200);
  s.getRange(mula, 1, baris.length, baris[0].length).setNumberFormat('@').setValues(baris);
}
function data_(ss, t, jenis) {
  const hari = Utilities.formatDate(new Date(), ZON, 'yyyy-MM-dd'), hadir = {};
  akhir_(ss, 600).forEach(function (r) { if (r[7] === 'Kehadiran' && r[1] === hari && !hadir[r[4]]) hadir[r[4]] = [r[8] === 'Lewat' ? 'L' : 'H', r[2]]; });
  const d = { kini: Date.now(), hari: hari, lewat: t.lewat, sekolah: t.sekolah, pelajar: pelajar_(ss), hadir: hadir, guru: guru_(ss), hadirGuru: {}, versi: 3 };
  /* tempat terakhir hafazan baru setiap pelajar: [nombor surah bermula 0, ayat] */
  if (jenis === 'guru') {
    const no = {};
    d.hafazan = {};
    SURAH.forEach(function (x, i) { no[x[0]] = i; });
    ekor_(ss, 'Hafazan', 14, 3000).forEach(function (r) { if (r[7] === 'Hafazan baru' && r[11] !== 'Perlu ulang' && no[r[8]] !== undefined) d.hafazan[r[4]] = [no[r[8]], Number(r[10])]; });
  }
  /* masa masuk dan balik guru hanya dihantar kepada tablet */
  if (jenis === 'pagar') ekor_(ss, 'Kehadiran guru', 7, 400).forEach(function (r) {
    if (r[1] !== hari) return;
    const x = d.hadirGuru[r[2]];
    if (r[4] === 'Masuk') { if (!x) d.hadirGuru[r[2]] = [r[5], '']; }
    else d.hadirGuru[r[2]] = [x ? x[0] : r[5], r[5]];
  });
  return d;
}

function masuk(pin, jenis) {
  const c = CacheService.getScriptCache(), salah = Number(c.get('salah') || 0);
  if (salah >= 10) throw new Error('TUNGGU');
  const ss = buka_(), t = tetapan_(ss);
  if (t.pin.length < 6 || t.pin === '123456') throw new Error('PIN_LALAI');
  if (String(pin) !== t.pin) { c.put('salah', String(salah + 1), 600); throw new Error('PIN_SALAH'); }
  c.remove('salah');
  const j = jenis === 'pagar' ? 'pagar' : 'guru', d = data_(ss, t, j);
  d.token = token_(j, t.pin);
  return d;
}
function segar(token) {
  const ss = buka_(), t = tetapan_(ss);
  return data_(ss, t, semak_(token, t.pin));
}
/* Terima beberapa rekod sekali gus. ID yang sama tidak ditulis dua kali, jadi hantaran semula adalah selamat. */
function hantar(token, senarai) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = buka_(), t = tetapan_(ss), jenisToken = semak_(token, t.pin);
    const murid = {}, ada = {}, siap = [], tolak = [], baris = [], masukG = [], cuti = [], ck = {}, haf = [], kr = [], mk = [], kelas = {};
    pelajar_(ss).forEach(function (r) { murid[r[0]] = r; kelas[r[2]] = 1; });
    guru_(ss).forEach(function (r) { ck[r[0]] = r; });
    let no = Date.now();
    const lama = akhir_(ss, 1500), lamaK = ekor_(ss, 'Kehadiran guru', 7, 1000), lamaC = ekor_(ss, 'Cuti guru', 10, 500);
    [['Hafazan', 14], ['Kerja rumah', 10], ['Markah', 12]].forEach(function (x) { ekor_(ss, x[0], x[1], 1000).forEach(function (r) { ada[r[0]] = 1; no = Math.max(no, Number(r[x[1] - 1]) || 0); }); });
    lamaK.concat(lamaC).forEach(function (r) { ada[r[0]] = 1; });
    lamaK.forEach(function (r) { no = Math.max(no, Number(r[6]) || 0); });
    lamaC.forEach(function (r) { no = Math.max(no, Number(r[9]) || 0); });
    lama.forEach(function (r) { ada[r[0]] = 1; no = Math.max(no, Number(r[10]) || 0); });
    const hari = Utilities.formatDate(new Date(), ZON, 'yyyy-MM-dd'), had = Utilities.formatDate(new Date(Date.now() - 7 * 864e5), ZON, 'yyyy-MM-dd');
    const awal = Utilities.formatDate(new Date(Date.now() - 30 * 864e5), ZON, 'yyyy-MM-dd'), jauh = Utilities.formatDate(new Date(Date.now() + 400 * 864e5), ZON, 'yyyy-MM-dd'), TK = /^\d{4}-\d\d-\d\d$/;
    (senarai || []).slice(0, 100).forEach(function (o) {
      const id = String(o && o.id || ''), m = murid[o && o.sid];
      if (ada[id]) { siap.push(id); return; }
      /* guru: imbasan hanya dari tablet, borang cuti hanya dari aplikasi guru */
      if (o && /guru$|^Guru/.test(String(o.jenis))) {
        const g = ck[o.gid], asas = /^[A-Za-z0-9]{8,40}$/.test(id) && g && TK.test(o.tarikh) && o.tarikh <= hari && o.tarikh >= had && /^([01]\d|2[0-3]):[0-5]\d$/.test(o.masa);
        if (asas && jenisToken === 'pagar' && (o.jenis === 'Guru masuk' || o.jenis === 'Guru balik')) masukG.push([id, o.tarikh, g[0], g[1], o.jenis === 'Guru masuk' ? 'Masuk' : 'Balik', o.masa, String(++no)]);
        else if (asas && jenisToken === 'guru' && o.jenis === 'Cuti guru' && SEBAB.indexOf(o.butiran) >= 0 && TK.test(o.dari) && TK.test(o.hingga) && o.dari >= awal && o.dari <= o.hingga && o.hingga <= jauh)
          cuti.push([id, o.tarikh + ' ' + o.masa, g[0], g[1], o.butiran, o.dari, o.hingga, teks_(o.komen, 300), teks_(o.guru, 60), String(++no)]);
        else { tolak.push(id); return; }
        ada[id] = 1; siap.push(id); return;
      }
      /* hafazan, kerja rumah dan markah: aplikasi guru sahaja */
      if (o && ['Hafazan', 'Kerja rumah', 'Markah'].indexOf(o.jenis) >= 0) {
        let ok = jenisToken === 'guru' && /^[A-Za-z0-9]{8,40}$/.test(id) && TK.test(o.tarikh) && o.tarikh <= hari && o.tarikh >= had && /^([01]\d|2[0-3]):[0-5]\d$/.test(o.masa);
        const g = teks_(o.guru, 60), sub = SUBJEK[o.bhg] && SUBJEK[o.bhg].indexOf(o.subjek) >= 0;
        if (ok && o.jenis === 'Hafazan') {
          const su = SURAH[o.surah], a = Number(o.dari), z = Number(o.hingga);
          ok = m && su && HAF_JENIS.indexOf(o.hj) >= 0 && HAF_NILAI.indexOf(o.nilai) >= 0 && a % 1 === 0 && z % 1 === 0 && a >= 1 && z >= a && z <= su[1];
          if (ok) haf.push([id, o.tarikh, o.masa, g, m[0], m[1], m[2], o.hj, su[0], String(a), String(z), o.nilai, teks_(o.komen, 300), String(++no)]);
        } else if (ok && o.jenis === 'Kerja rumah') {
          const t = teks_(o.tugasan, 400);
          ok = sub && kelas[o.kelas] && t && TK.test(o.hantar) && o.hantar >= o.tarikh && o.hantar <= jauh;
          if (ok) kr.push([id, o.tarikh, o.masa, g, o.kelas, o.bhg, o.subjek, t, o.hantar, String(++no)]);
        } else if (ok) {
          const v = Number(o.markah), u = teks_(o.ujian, 60);
          ok = m && sub && u && typeof o.markah === 'number' && v % 1 === 0 && v >= 0 && v <= 100;
          if (ok) mk.push([id, o.tarikh, o.masa, g, m[0], m[1], m[2], u, o.bhg, o.subjek, String(v), String(++no)]);
        }
        if (!ok) { tolak.push(id); return; }
        ada[id] = 1; siap.push(id); return;
      }
      let but = '';
      if (o.jenis === 'Kehadiran') but = String(o.masa) >= t.lewat ? 'Lewat' : 'Hadir';
      else if (jenisToken === 'guru' && o.jenis === 'Kesalahan') but = KESALAHAN.indexOf(o.butiran) >= 0 ? o.butiran : '';
      else if (jenisToken === 'guru' && o.jenis === 'Kebaikan') but = String(o.butiran || '').split('; ').filter(function (x) { return KEBAIKAN.indexOf(x) >= 0; }).join('; ');
      if (!/^[A-Za-z0-9]{8,40}$/.test(id) || !m || !but || !/^\d{4}-\d\d-\d\d$/.test(o.tarikh) || o.tarikh > hari || o.tarikh < had || !/^([01]\d|2[0-3]):[0-5]\d$/.test(o.masa)) { tolak.push(id); return; }
      ada[id] = 1;
      baris.push([id, o.tarikh, o.masa, jenisToken === 'pagar' ? 'Tablet pagar' : teks_(o.guru, 60), m[0], m[1], m[2], o.jenis, but, teks_(o.komen, 300), String(++no)]);
      siap.push(id);
    });
    tulis_(ss, 'Hantaran', baris);
    tulis_(ss, 'Kehadiran guru', masukG);
    tulis_(ss, 'Cuti guru', cuti);
    tulis_(ss, 'Hafazan', haf);
    tulis_(ss, 'Kerja rumah', kr);
    tulis_(ss, 'Markah', mk);
    if (baris.length || masukG.length || cuti.length || haf.length || kr.length || mk.length) SpreadsheetApp.flush();
    return { siap: siap, tolak: tolak };
  } finally { lock.releaseLock(); }
}
function teks_(v, had) {
  const s = String(v || '').replace(/\s+/g, ' ').trim().slice(0, had);
  return /^[=+\-@']/.test(s) ? ' ' + s : s;
}
