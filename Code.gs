/**
 * Backend Website Seleksi Depim BAK PKN STAN 2027
 *
 * CARA PASANG
 *  1. Buka Spreadsheet "KEPERLUAN SELEKSI DEPIM" (akun bak@pknstan.ac.id) > Extensions > Apps Script, tempel seluruh kode ini.
 *  2. Pilih fungsi setup() lalu Run satu kali (setujui izin). Seluruh tab, header, dan KONFIGURASI dibuat otomatis.
 *  3. Deploy > New deployment > Web app (Execute as: Me, Access: Anyone). Salin URL ke C.API di index.html.
 *
 * TAB (dibuat/dirapikan oleh setup())
 *  KONFIGURASI      : jendela waktu tiap bagian, mode simulasi, tautan handbook dan grup WhatsApp (diubah panitia kapan saja, tanpa deploy ulang)
 *  Pendaftar        : terisi otomatis dari website (1 baris per pendaftar, berkas di Drive)
 *  Peserta_CBT      : panitia isi A-C (NIM, Kode, Nama). D-H terisi otomatis.
 *  Bank_Soal        : ID | Bagian | Soal | A-E | Kunci (A-E)
 *  Pengumuman       : Tanggal | Judul | Link PDF/Drive | Tayang (TRUE/FALSE)
 *  JADWAL_WAWANCARA : baris 1 = tanggal (kolom B dst), kolom A = jam, sel = nama peserta. Latar HITAM = tidak tersedia.
 *                     Di bawah tabel: baris 'Narahubung', header 'Nama | No. Whatsapp', lalu daftar narahubung.
 *  Log_CBT          : otomatis (catatan pelanggaran)
 */
const TZ = 'Asia/Jakarta', DUR = 45 * 60 * 1000, MAXV = 2;
const WSHEET = 'JADWAL_WAWANCARA';
const VALIDASI_NAMA = false;   // true = nama harus sama dengan kolom Nama di tab Pendaftar
const FOLDER_NAME = 'Berkas Pendaftar';   // dibuat otomatis di folder yang sama dengan Spreadsheet
const SS = SpreadsheetApp.getActiveSpreadsheet();

const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const PEND_HDR = ['No', 'Waktu', 'NIM', 'Nama', 'Program Studi', 'Kelas', 'Semester', 'Status', 'JK', 'TTL', 'Alamat', 'Email', 'WhatsApp', 'Medsos', 'CV', 'SoP', 'Surat Pernyataan', 'Status Verifikasi', 'Catatan'];

/* ---------- Konfigurasi (tab KONFIGURASI) ---------- */
function cfg() {
  const s = SS.getSheetByName('KONFIGURASI'), o = {};
  if (s && s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 2).getDisplayValues().forEach(r => { if (r[0]) o[String(r[0]).trim()] = String(r[1]).trim(); });
  return o;
}
function wib(t, end) {           // 'yyyy-mm-dd' atau 'yyyy-mm-dd hh:mm' (WIB) -> ms
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{1,2}):(\d{2}))?/.exec(t || ''); if (!m) return NaN;
  const h = m[4] === undefined ? (end ? 23 : 0) : +m[4], i = m[4] === undefined ? (end ? 59 : 0) : +m[5];
  return Date.UTC(+m[1], +m[2] - 1, +m[3], h - 7, i, end ? 59 : 0);
}
function isOpen(k) {             // k = pendaftaran | cbt | wawancara
  const c = cfg(); if (/^true$/i.test(c.simulasi)) return true;
  const n = Date.now(); return n >= wib(c[k + '_buka']) && n <= wib(c[k + '_tutup'], true);
}
function rootFolder() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME); if (it.hasNext()) return it.next();
  const ps = DriveApp.getFileById(SS.getId()).getParents();
  return (ps.hasNext() ? ps.next() : DriveApp.getRootFolder()).createFolder(FOLDER_NAME);
}
const sh = n => SS.getSheetByName(n) || SS.insertSheet(n);

function doGet(e) {
  if (e && e.parameter && e.parameter.w) return out(jadwal());
  const s = SS.getSheetByName('Pengumuman');
  const ann = s && s.getLastRow() > 1 ? s.getDataRange().getDisplayValues().slice(1).filter(x => x[1] && !/^false$/i.test(x[3])).map(x => ({ tgl: x[0], judul: x[1], link: x[2] })).reverse() : [];
  return out({ cfg: cfg(), ann, now: Date.now() });
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const d = JSON.parse(e.postData.contents);
    const fn = { register, start, save, violation, finish, wpick }[d.a];
    return out(fn ? fn(d) : { ok: false, msg: 'Aksi tidak dikenal.' });
  } catch (x) { return out({ ok: false, msg: String(x.message || x) }); }
  finally { lock.releaseLock(); }
}

/* ---------- Pendaftaran ---------- */
function register(d) {
  if (!isOpen('pendaftaran')) return { ok: false, msg: 'Pendaftaran sedang ditutup.' };
  const f = d.d, s = sh('Pendaftar');
  if (!f.nim || !f.nama || !/^[0-9]{6,12}$/.test(f.nim)) return { ok: false, msg: 'Data tidak valid.' };
  if (s.getLastRow() === 0) s.appendRow(PEND_HDR);
  const rows = s.getDataRange().getValues();
  if (rows.some(r => String(r[2]) === String(f.nim))) return { ok: false, msg: 'NIM ini sudah terdaftar.' };
  const root = rootFolder();
  const dir = root.createFolder(f.nim + '_' + f.nama.replace(/[^\w ]/g, '').trim());
  const url = {};
  ['cv', 'sop', 'surat'].forEach(k => {
    const b = Utilities.newBlob(Utilities.base64Decode(d.files[k]), 'application/pdf', f.nim + '_' + k.toUpperCase() + '.pdf');
    if (b.getBytes().length > 10 * 1024 * 1024) throw new Error('Ukuran berkas melebihi 10 MB.');
    url[k] = dir.createFile(b).getUrl();
  });
  const no = 'DEPIM27-' + Utilities.formatString('%03d', rows.length);
  s.appendRow([no, new Date(), f.nim, f.nama, f.prodi, f.kelas, f.semester, f.status, f.jk, f.ttl, f.alamat, f.email, f.wa, f.medsos, url.cv, url.sop, url.surat, 'Menunggu', '']);
  return { ok: true, no };
}

/* ---------- CBT ---------- */
function peserta(d, tab) {
  const s = sh(tab || 'Peserta_CBT'), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(d.nim) && String(v[i][1]) === String(d.kode)) return { s, i: i + 1, r: v[i] };
  return null;
}
function soal() { return sh('Bank_Soal').getDataRange().getValues().slice(1).filter(r => r[0] !== ''); }
function nilai(ans) {
  const b = soal(); if (!b.length) return 0;
  return Math.round(b.filter(r => ans[r[0]] === r[8]).length / b.length * 10000) / 100;
}
function seeded(arr, seed) {      // urutan soal acak tetap per peserta
  let h = 0; for (const c of String(seed)) h = (h * 31 + c.charCodeAt(0)) >>> 0;
  const a = arr.slice(); for (let i = a.length - 1; i > 0; i--) { h = (h * 1664525 + 1013904223) >>> 0; const j = h % (i + 1); [a[i], a[j]] = [a[j], a[i]]; }
  return a;
}
function start(d) {
  if (!isOpen('cbt')) return { ok: false, msg: 'Tes belum dibuka atau sudah ditutup.' };
  const p = peserta(d); if (!p) return { ok: false, msg: 'NIM atau kode akses tidak sesuai.' };
  const st = p.r[6];
  if (st === 'Selesai' || st === 'Dikeluarkan') return { ok: true, done: true, removed: st === 'Dikeluarkan', score: p.r[7] };
  let mulai = Number(p.r[3]);
  if (!mulai) { mulai = Date.now(); p.s.getRange(p.i, 4, 1, 4).setValues([[mulai, '{}', 0, 'Berlangsung']]); }
  if (Date.now() > mulai + DUR + 5000) return finish(d);
  const q = seeded(soal(), d.nim).map(r => ({ id: r[0], t: r[2], o: [r[3], r[4], r[5], r[6], r[7]].filter(x => x !== '') }));
  return { ok: true, q, end: mulai + DUR, now: Date.now(), ans: JSON.parse(p.r[4] || '{}'), v: Number(p.r[5]) || 0, nama: p.r[2] };
}
function save(d) {
  const p = peserta(d); if (!p || p.r[6] !== 'Berlangsung') return { ok: false };
  if (Date.now() > Number(p.r[3]) + DUR + 5000) return { ok: false };
  p.s.getRange(p.i, 5).setValue(JSON.stringify(d.ans || {})); return { ok: true };
}
function violation(d) {
  const p = peserta(d); if (!p || p.r[6] !== 'Berlangsung') return { ok: false };
  const v = (Number(p.r[5]) || 0) + 1;
  sh('Log_CBT').appendRow([new Date(), d.nim, d.t, d.q, v]);
  p.s.getRange(p.i, 6).setValue(v);
  if (v >= MAXV) {
    const sc = nilai(JSON.parse(p.r[4] || '{}'));
    p.s.getRange(p.i, 7, 1, 2).setValues([['Dikeluarkan', sc]]);
    return { ok: true, removed: true, score: sc };
  }
  return { ok: true, v };
}
function finish(d) {
  const p = peserta(d); if (!p) return { ok: false };
  if (p.r[6] === 'Selesai' || p.r[6] === 'Dikeluarkan') return { ok: true, removed: p.r[6] === 'Dikeluarkan', score: p.r[7] };
  const sc = nilai(JSON.parse(p.r[4] || '{}'));
  p.s.getRange(p.i, 7, 1, 2).setValues([['Selesai', sc]]);
  return { ok: true, score: sc };
}

/* ---------- Jadwal Wawancara (satu sheet) ---------- */
const norm = x => String(x).toLowerCase().replace(/\s+/g, ' ').trim();
function jadwal() {
  const s = SS.getSheetByName(WSHEET); if (!s || s.getLastRow() < 2) return { d: [], j: [], g: [], pic: [] };
  const R = s.getRange(1, 1, s.getLastRow(), Math.max(2, s.getLastColumn())), V = R.getDisplayValues(), B = R.getBackgrounds();
  const dark = h => { const m = /^#?([0-9a-f]{6})$/i.exec(h || ''); if (!m) return false; const n = parseInt(m[1], 16); return ((n >> 16) * 0.299 + ((n >> 8 & 255) * 0.587) + ((n & 255) * 0.114)) < 70; };
  const d = []; for (let c = 1; c < V[0].length && String(V[0][c]).trim() !== ''; c++) d.push(String(V[0][c]).trim());
  const j = []; let i = 1;
  for (; i < V.length; i++) { const a = String(V[i][0]).trim(); if (!a || /^narahubung$/i.test(a)) break; j.push(a); }
  const g = j.map((_, r) => d.map((_, c) => { const u = dark(B[r + 1][c + 1]); return { n: u ? '' : String(V[r + 1][c + 1]).trim(), u }; }));
  const pic = []; let p = i;
  while (p < V.length && !/^narahubung$/i.test(String(V[p][0]).trim())) p++;
  for (p += 2; p < V.length && String(V[p][0]).trim() !== ''; p++) {
    let wa = String(V[p][1]).replace(/\D/g, ''); if (wa.indexOf('0') === 0) wa = '62' + wa.slice(1);
    pic.push({ nama: String(V[p][0]).trim(), wa });
  }
  return { d, j, g, pic };
}
function wpick(d) {
  if (!isOpen('wawancara')) return { ok: false, msg: 'Pemilihan jadwal wawancara belum dibuka atau sudah ditutup.' };
  const nama = String(d.nama || '').trim().replace(/\s+/g, ' ');
  if (nama.length < 3 || nama.length > 80 || /^[=+\-@]/.test(nama)) return { ok: false, msg: 'Nama tidak valid.' };
  if (VALIDASI_NAMA && !sh('Pendaftar').getDataRange().getValues().slice(1).some(r => norm(r[3]) === norm(nama)))
    return { ok: false, msg: 'Nama tidak ditemukan pada data pendaftar. Gunakan nama lengkap sesuai pendaftaran.' };
  const J = jadwal(), c = J.d.indexOf(d.tgl), r = J.j.indexOf(d.jam);
  if (c < 0 || r < 0) return { ok: false, msg: 'Tanggal atau jam tidak ditemukan.', data: J };
  if (J.g.some(row => row.some(k => k.n && norm(k.n) === norm(nama)))) return { ok: false, msg: 'Nama ini sudah memiliki jadwal. Untuk mengubah jadwal, hubungi narahubung.', data: J };
  const k = J.g[r][c];
  if (k.u) return { ok: false, msg: 'Jadwal ini tidak tersedia.', data: J };
  if (k.n) return { ok: false, msg: 'Jadwal ini sudah dipilih peserta lain. Silakan pilih jadwal lain.', data: J };
  SS.getSheetByName(WSHEET).getRange(r + 2, c + 2).setValue(nama);
  return { ok: true, data: jadwal() };
}

/* ---------- Setup sekali jalan: membuat seluruh tab dan header ---------- */
function setup() {
  SS.setSpreadsheetTimeZone(TZ);
  const mk = (n, hdr) => {
    const s = SS.getSheetByName(n) || SS.insertSheet(n);
    s.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold').setBackground('#EAE6FA');
    s.setFrozenRows(1); return s;
  };
  const salah = SS.getSheetByName('Pendaftar, Log_CBT');            // tab keliru dari template lama
  if (salah && salah.getLastRow() <= 1 && salah.getLastColumn() <= 1) SS.deleteSheet(salah);

  mk('Pendaftar', PEND_HDR).getRange('C:C').setNumberFormat('@');
  mk('Peserta_CBT', ['NIM', 'Kode', 'Nama', 'Mulai (ms)', 'Jawaban (JSON)', 'Pelanggaran', 'Status', 'Nilai']).getRange('A:B').setNumberFormat('@');
  mk('Bank_Soal', ['ID', 'Bagian', 'Soal', 'A', 'B', 'C', 'D', 'E', 'Kunci']);
  mk('Pengumuman', ['Tanggal', 'Judul', 'Link', 'Tayang']);
  mk('Log_CBT', ['Waktu', 'NIM', 'Jenis', 'Soal ke', 'Pelanggaran ke']);

  const k = mk('KONFIGURASI', ['Kunci', 'Nilai', 'Keterangan']);
  k.getRange('B:B').setNumberFormat('@'); k.setColumnWidth(1, 170); k.setColumnWidth(2, 190); k.setColumnWidth(3, 560);
  const ada = k.getLastRow() > 1 ? k.getRange(2, 1, k.getLastRow() - 1, 1).getValues().map(r => r[0]) : [];
  [['simulasi', 'TRUE', 'TRUE = semua bagian dibuka untuk uji coba. WAJIB diubah ke FALSE sebelum website dibuka ke peserta.'],
   ['pendaftaran_buka', '2026-12-04 00:00', 'Seleksi administrasi dibuka (WIB, format yyyy-mm-dd hh:mm)'],
   ['pendaftaran_tutup', '2026-12-12 23:59', 'Seleksi administrasi ditutup (WIB). Tanpa jam = sampai akhir hari.'],
   ['cbt_buka', '2026-12-14 00:00', 'Tes CBT dibuka (WIB)'],
   ['cbt_tutup', '2026-12-14 23:59', 'Tes CBT ditutup (WIB)'],
   ['wawancara_buka', '2026-12-14 00:00', 'Pemilihan jadwal wawancara dibuka (WIB)'],
   ['wawancara_tutup', '2026-12-16 23:59', 'Pemilihan jadwal wawancara ditutup (WIB)'],
   ['handbook', '', 'Tautan Drive handbook (PDF), akses Anyone with the link: Viewer'],
   ['wa_grup', '', 'Tautan grup WhatsApp peserta (https://chat.whatsapp.com/...)']
  ].forEach(r => { if (ada.indexOf(r[0]) < 0) k.appendRow(r); });

  const j = SS.getSheetByName(WSHEET) || SS.insertSheet(WSHEET);
  if (j.getLastRow() === 0) {                                          // template jadwal hanya bila masih kosong
    const jam = []; for (let h = 11; h <= 22; h++) jam.push([h + '.00']);
    j.getRange('A1:C14').setNumberFormat('@');
    j.getRange(1, 1, 1, 3).setValues([['Jam', 'Selasa, 15 Desember 2026', 'Rabu, 16 Desember 2026']]).setFontWeight('bold').setBackground('#EAE6FA');
    j.getRange(2, 1, jam.length, 1).setValues(jam).setFontWeight('bold').setBackground('#EAE6FA');
    j.getRange(2 + jam.length + 1, 1).setValue('Narahubung').setFontWeight('bold');
    j.getRange(2 + jam.length + 2, 1, 1, 2).setValues([['Nama', 'No. Whatsapp']]).setFontWeight('bold').setBackground('#EAE6FA');
    j.getRange(2 + jam.length + 3, 1, 2, 2).setBackground('#FFFF99');
    j.setColumnWidth(1, 110); j.setColumnWidth(2, 190); j.setColumnWidth(3, 190); j.setFrozenRows(1);
  }
  SS.setActiveSheet(k);
}
