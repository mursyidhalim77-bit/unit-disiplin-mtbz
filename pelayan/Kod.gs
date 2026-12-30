/* Unit disiplin, akhlaq dan adab: aplikasi guru dan tablet pagar.
   Data dihantar ke fail "Unit disiplin - Rekod guru". PIN, masa lewat dan nama sekolah ada di tab Tetapan fail itu. */
const FAIL = '1qVkbV-mZmFBepo8m-L1Ha-eCh1a7YNzy0pZK3ldhvAM';
const ZON = 'Asia/Kuala_Lumpur';
const KESALAHAN = ['Bergaduh', 'Merokok', 'Berkata kesat', 'Berakhlak buruk', 'Ponteng', 'Tidur dalam kelas', 'Tidak siap kerja rumah', 'Pakaian tidak kemas', 'Rambut tidak kemas', 'Lain-lain'];
const KEBAIKAN = ['Membantu guru', 'Membantu rakan', 'Awal solat berjemaah', 'Menjadi imam atau bilal', 'Membaca al-Quran masa lapang', 'Menyemak hafazan rakan', 'Menjaga kebersihan', 'Mengemas kelas atau surau', 'Menyusun kasut atau selipar', 'Memberi salam dan hormat tetamu', 'Menegur rakan dengan baik', 'Memulangkan barang dijumpai', 'Menderma atau berkongsi', 'Lain-lain', 'Jujur', 'Amanah', 'Bersopan santun', 'Hormat guru', 'Rajin berusaha', 'Berdisiplin'];

/* Paparan aplikasi berada di GitHub Pages. Skrip ini hanya menerima permintaan data. */
function doGet() { return ContentService.createTextOutput('Unit disiplin MTBZ: skrip berfungsi.'); }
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
function akhir_(ss, bil) {
  const s = ss.getSheetByName('Hantaran'), n = s.getLastRow(), a = Math.max(2, n - bil + 1);
  return n < 2 ? [] : s.getRange(a, 1, n - a + 1, 11).getDisplayValues();
}
function data_(ss, t) {
  const hari = Utilities.formatDate(new Date(), ZON, 'yyyy-MM-dd'), hadir = {};
  akhir_(ss, 600).forEach(function (r) { if (r[7] === 'Kehadiran' && r[1] === hari && !hadir[r[4]]) hadir[r[4]] = [r[8] === 'Lewat' ? 'L' : 'H', r[2]]; });
  return { kini: Date.now(), hari: hari, lewat: t.lewat, sekolah: t.sekolah, pelajar: pelajar_(ss), hadir: hadir };
}

function masuk(pin, jenis) {
  const c = CacheService.getScriptCache(), salah = Number(c.get('salah') || 0);
  if (salah >= 10) throw new Error('TUNGGU');
  const ss = buka_(), t = tetapan_(ss);
  if (t.pin.length < 6 || t.pin === '123456') throw new Error('PIN_LALAI');
  if (String(pin) !== t.pin) { c.put('salah', String(salah + 1), 600); throw new Error('PIN_SALAH'); }
  c.remove('salah');
  const j = jenis === 'pagar' ? 'pagar' : 'guru', d = data_(ss, t);
  d.token = token_(j, t.pin);
  return d;
}
function segar(token) {
  const ss = buka_(), t = tetapan_(ss);
  semak_(token, t.pin);
  return data_(ss, t);
}
/* Terima beberapa rekod sekali gus. ID yang sama tidak ditulis dua kali, jadi hantaran semula adalah selamat. */
function hantar(token, senarai) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = buka_(), t = tetapan_(ss), jenisToken = semak_(token, t.pin);
    const murid = {}, ada = {}, siap = [], tolak = [], baris = [];
    pelajar_(ss).forEach(function (r) { murid[r[0]] = r; });
    const lama = akhir_(ss, 1500);
    let no = Date.now();
    lama.forEach(function (r) { ada[r[0]] = 1; no = Math.max(no, Number(r[10]) || 0); });
    const hari = Utilities.formatDate(new Date(), ZON, 'yyyy-MM-dd'), had = Utilities.formatDate(new Date(Date.now() - 7 * 864e5), ZON, 'yyyy-MM-dd');
    (senarai || []).slice(0, 100).forEach(function (o) {
      const id = String(o && o.id || ''), m = murid[o && o.sid];
      if (ada[id]) { siap.push(id); return; }
      let but = '';
      if (o.jenis === 'Kehadiran') but = String(o.masa) >= t.lewat ? 'Lewat' : 'Hadir';
      else if (jenisToken === 'guru' && o.jenis === 'Kesalahan') but = KESALAHAN.indexOf(o.butiran) >= 0 ? o.butiran : '';
      else if (jenisToken === 'guru' && o.jenis === 'Kebaikan') but = String(o.butiran || '').split('; ').filter(function (x) { return KEBAIKAN.indexOf(x) >= 0; }).join('; ');
      if (!/^[A-Za-z0-9]{8,40}$/.test(id) || !m || !but || !/^\d{4}-\d\d-\d\d$/.test(o.tarikh) || o.tarikh > hari || o.tarikh < had || !/^([01]\d|2[0-3]):[0-5]\d$/.test(o.masa)) { tolak.push(id); return; }
      ada[id] = 1;
      baris.push([id, o.tarikh, o.masa, jenisToken === 'pagar' ? 'Tablet pagar' : teks_(o.guru, 60), m[0], m[1], m[2], o.jenis, but, teks_(o.komen, 300), String(++no)]);
      siap.push(id);
    });
    if (baris.length) {
      const s = ss.getSheetByName('Hantaran'), mula = s.getLastRow() + 1, perlu = mula + baris.length - 1 - s.getMaxRows();
      if (perlu > 0) s.insertRowsAfter(s.getMaxRows(), perlu + 200);
      s.getRange(mula, 1, baris.length, 11).setNumberFormat('@').setValues(baris);
      SpreadsheetApp.flush();
    }
    return { siap: siap, tolak: tolak };
  } finally { lock.releaseLock(); }
}
function teks_(v, had) {
  const s = String(v || '').replace(/\s+/g, ' ').trim().slice(0, had);
  return /^[=+\-@']/.test(s) ? ' ' + s : s;
}
