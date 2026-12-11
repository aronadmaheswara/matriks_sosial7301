// ID Spreadsheet "Web Mitra Sosial 7301" (dari URL: /spreadsheets/d/<ID>/edit). Hanya dibaca.
const SRC_ID = 'GANTI_DENGAN_ID_SPREADSHEET_WEB_MITRA_SOSIAL_7301';
// ID Spreadsheet "Matrik Kegiatan Sosial Tahun 2026" (tab SLS untuk database SLS, tab Beranda untuk daftar pegawai). Hanya dibaca.
const MATRIK_ID = 'GANTI_DENGAN_ID_SPREADSHEET_MATRIK_KEGIATAN_SOSIAL_2026';
const MH = ['survei', 'pjk', 'inda', 'supervisi', 'mulai', 'selesai', 'tarif', 'satuan', 'vol', 'mulai_pm', 'selesai_pm', 'pm_on', 'honor'];
const parseJ_ = s => { try { return s ? JSON.parse(s) : {}; } catch (e) { return {}; } };
const H = ['id', 'survei', 'pml', 'pcl', 'sobat', 'kec', 'desa', 'nks', 'sls', 'idsls', 'extra'];

function doGet(e) {
  if (e && e.parameter && e.parameter.fn === 'bootstrap') return json_(true, bootstrap());
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Matriks Mitra Sosial')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// API untuk halaman yang di-host di GitHub: POST teks JSON {fn, args}.
function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    if (!FN_[q.fn]) throw new Error('Fungsi tidak dikenal');
    return json_(true, FN_[q.fn].apply(null, q.args || []));
  } catch (err) {
    return json_(false, String(err.message || err));
  }
}
function json_(ok, d) {
  return ContentService.createTextOutput(JSON.stringify(ok ? { ok: true, data: d } : { ok: false, error: d }))
    .setMimeType(ContentService.MimeType.JSON);
}

// Spreadsheet data matriks dibuat otomatis pada pemakaian pertama.
function db_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('DB_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('Matriks Mitra Sosial - Data');
  p.setProperty('DB_ID', ss.getId());
  ss.getSheets()[0].setName('Alokasi').appendRow(H);
  return ss;
}
function sh_(d, n, h) {
  let s = d.getSheetByName(n);
  if (!s) { s = d.insertSheet(n); s.appendRow(h); }
  return s;
}
const sp_ = x => String(x || '').split('|').filter(Boolean);

function rows_(sh) {
  const v = sh.getDataRange().getValues();
  const h = v.shift();
  return v.filter(r => r[0] !== '').map(r => Object.fromEntries(h.map((k, i) => [k, r[i]])));
}

const idOf_ = x => String(x).trim().split('.')[0];

// Daftar survei + warna, dan mitra yang diizinkan per survei (cocok lewat ID Sobat).
function source_() {
  const ss = SpreadsheetApp.openById(SRC_ID);
  const sv = ss.getSheetByName('Daftar Survei').getDataRange().getValues().slice(1)
    .filter(r => r[0]).map(r => ({ nama: String(r[0]).trim(), warna: r[1] || '#64748b' }));
  const mt = ss.getSheetByName('Mitra').getDataRange().getValues();
  const h = mt.shift().map(x => String(x).toLowerCase().trim());
  let ci = h.findIndex(x => /^(id )?sobat( id)?$/.test(x));
  if (ci < 0) ci = h.findIndex(x => x.indexOf('sobat') > -1);
  const cn = h.findIndex(x => x.indexOf('nama lengkap') > -1);
  const nama = {};
  mt.forEach(r => { if (r[ci]) nama[idOf_(r[ci])] = r[cn]; });
  const allowed = {};
  sv.forEach(s => allowed[s.nama] = []);
  ss.getSheetByName('Penugasan Survei').getDataRange().getValues().slice(1).forEach(r => {
    const id = idOf_(r[0]);
    if (!nama[id]) return;
    String(r[2]).split(',').forEach(s => {
      s = s.trim();
      if (allowed[s]) allowed[s].push({ id: id, nama: nama[id] });
    });
  });
  return { sv: sv, allowed: allowed, all: Object.keys(nama).map(id => ({ id: id, nama: nama[id] })) };
}

function bootstrap() {
  const s = source_(), d = db_();
  const own = rows_(sh_(d, 'Survei', ['nama', 'warna']));
  own.forEach(r => s.allowed[r.nama] = s.all.slice());
  const peg = rows_(sh_(d, 'Pegawai', ['nama', 'warna'])), pw = {};
  peg.forEach(r => { if (r.warna) pw[r.nama] = r.warna; });
  return {
    sv: s.sv.concat(own.map(r => ({ nama: r.nama, warna: r.warna || '#64748b', own: true }))),
    allowed: s.allowed,
    sls: sls_(),
    alokasi: rows_(d.getSheetByName('Alokasi')).map(r => Object.assign(r, { extra: r.extra ? JSON.parse(r.extra) : {} })),
    pegawai: peg.map(r => r.nama),
    pwarna: pw,
    vol: rows_(sh_(d, 'Volume', ['survei', 'nama', 'vol'])).reduce((o, r) => (o[r.survei + '|' + r.nama] = Number(r.vol), o), {}),
    meta: rows_(sh_(d, 'Meta', MH)).reduce((o, r) => (o[r.survei] = { pjk: sp_(r.pjk), inda: sp_(r.inda), supervisi: sp_(r.supervisi), mulai: r.mulai || '', selesai: r.selesai || '', tarif: r.tarif || '', satuan: r.satuan || '', vol: r.vol || '', mulai_pm: r.mulai_pm || '', selesai_pm: r.selesai_pm || '', pm_on: r.pm_on === '1', honor: parseJ_(r.honor) }, o), {}),
    kolom: rows_(sh_(d, 'Kolom', ['survei', 'kolom'])).reduce((o, r) => (o[r.survei] = sp_(r.kolom), o), {})
  };
}

// Database SLS: [kecamatan, desa, nama SLS, ID SLS]
function sls_() {
  try {
    const v = SpreadsheetApp.openById(MATRIK_ID).getSheetByName('SLS').getDataRange().getValues();
    const h = v.shift().map(x => String(x).toLowerCase().trim());
    const c = ['nmkec', 'nmdesa', 'nmsls', 'kodesls'].map(k => h.indexOf(k));
    return v.filter(r => r[c[2]]).map(r => c.map(i => String(r[i]).trim().toUpperCase()));
  } catch (e) { return []; }
}

function pegawaiBeranda() {
  return SpreadsheetApp.openById(MATRIK_ID).getSheetByName('Beranda').getRange('B4:B80').getValues()
    .map(r => String(r[0]).trim()).filter(Boolean);
}

// Menyimpan baris, kolom tambahan, dan data atas (PJK, Inda, Supervisi, jadwal) satu survei.
function saveSurvei(survei, rows, kolom, meta) {
  const d = db_(), sh = d.getSheetByName('Alokasi');
  const keep = rows_(sh).filter(r => r.survei !== survei).map(r => H.map(k => r[k] === undefined ? '' : r[k]));
  rows.forEach(r => keep.push([Utilities.getUuid(), survei, r.pml || '', r.pcl || '', r.sobat || '', r.kec || '', r.desa || '', r.nks || '', r.sls || '', r.idsls || '', JSON.stringify(r.extra || {})]));
  sh.clearContents();
  sh.getRange(1, 1, keep.length + 1, H.length).setNumberFormat('@').setValues([H].concat(keep));
  upsert_(sh_(d, 'Kolom', ['survei', 'kolom']), survei, [survei, (kolom || []).join('|')], 2);
  meta = meta || {};
  upsert_(sh_(d, 'Meta', MH), survei,
    [survei, (meta.pjk || []).join('|'), (meta.inda || []).join('|'), (meta.supervisi || []).join('|'), meta.mulai || '', meta.selesai || '', '', '', meta.vol || '', meta.mulai_pm || '', meta.selesai_pm || '', meta.pm_on ? '1' : '', JSON.stringify(meta.honor || {})], 13, MH);
  return bootstrap();
}
function upsert_(sh, key, row, n, hdr) {
  const v = sh.getDataRange().getValues().filter((r, i) => i === 0 || r[0] !== key);
  v.push(row);
  if (hdr) v[0] = hdr;
  v.forEach(r => { while (r.length < n) r.push(''); });
  sh.clearContents();
  sh.getRange(1, 1, v.length, n).setNumberFormat('@').setValues(v);
}

// items: [{nama, warna}]
function savePegawai(items) {
  const sh = sh_(db_(), 'Pegawai', ['nama', 'warna']);
  const v = [['nama', 'warna']].concat(items.filter(x => x.nama).map(x => [x.nama, x.warna || '']));
  sh.clearContents();
  sh.getRange(1, 1, v.length, 2).setValues(v);
  return bootstrap();
}

// Survei buatan aplikasi ini (daftar sendiri, terpisah dari dashboard mitra).
function tambahSurvei(nama, warna) {
  nama = String(nama || '').trim();
  if (!nama) throw new Error('Nama survei kosong');
  if (bootstrap().sv.some(x => x.nama.toLowerCase() === nama.toLowerCase())) throw new Error('Survei sudah ada');
  sh_(db_(), 'Survei', ['nama', 'warna']).appendRow([nama, warna || '#64748b']);
  return bootstrap();
}
function hapusSurvei(nama) {
  const d = db_();
  if (!rows_(sh_(d, 'Survei', ['nama', 'warna'])).some(r => r.nama === nama)) throw new Error('Hanya survei buatan aplikasi ini yang bisa dihapus');
  [['Survei', 0], ['Kolom', 0], ['Meta', 0], ['Volume', 0], ['Alokasi', 1]].forEach(([n, c]) => {
    const sh = d.getSheetByName(n);
    if (!sh) return;
    const v = sh.getDataRange().getValues().filter((r, i) => i === 0 || r[c] !== nama);
    sh.clearContents();
    sh.getRange(1, 1, v.length, v[0].length).setNumberFormat('@').setValues(v);
  });
  return bootstrap();
}

// Volume yang diubah manual di rekap petugas: [{s: survei, n: nama (huruf kecil), v: angka}]
function saveVolume(items) {
  const sh = sh_(db_(), 'Volume', ['survei', 'nama', 'vol']);
  const v = [['survei', 'nama', 'vol']].concat(items.map(x => [x.s, x.n, x.v]));
  sh.clearContents();
  sh.getRange(1, 1, v.length, 3).setNumberFormat('@').setValues(v);
  return true;
}

const FN_ = { saveVolume, bootstrap, saveSurvei, savePegawai, pegawaiBeranda, tambahSurvei, hapusSurvei };
