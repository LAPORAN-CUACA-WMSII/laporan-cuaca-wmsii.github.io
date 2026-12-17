/**
 * LAPORAN CUACA PROYEK - Google Apps Script
 * Staff mengisi lewat link (tanpa login), data masuk ke Google Sheet ini.
 * Program Create By Ramdan · Business/Collab : 0821-2096-4478
 */
const SH_DATA = 'Data', SH_SET = 'Pengaturan', SH_HARIAN = 'Cuaca Harian', SH_DETAIL = 'Detail Periode';
const KOND = ['Cerah', 'Berawan', 'Gerimis', 'Hujan Ringan', 'Hujan'];
const RAIN = ['Gerimis', 'Hujan Ringan', 'Hujan'];
const HEAD = ['Waktu kirim', 'Tanggal', 'Kondisi', 'Mulai', 'Selesai', 'Segmen', 'Lokasi', 'Nama', 'Teks suara', 'Catatan', 'Metode', 'Foto', 'ID'];
const HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
const WM = 'Program Create By Ramdan · Business/Collab : 0821-2096-4478';

/* ===================== HALAMAN STAFF ===================== */
function doGet(e) {
  // Dipanggil oleh halaman GitHub Pages
  const a = e && e.parameter && e.parameter.action;
  if (a === 'config') return json_(getConfig());
  if (a === 'hariIni') return json_(kirimanHariIni(e.parameter.nama, e.parameter.tanggal));
  // Tanpa action: tampilkan halaman staff versi Google (cadangan)
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Laporan Cuaca Proyek')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    const hasil = kirim(JSON.parse(e.postData.contents));
    return json_({ ok: true, n: hasil.n });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function getConfig() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH_SET);
  if (!sh) return { proyek: '', wajibFoto: true, segmen: [] };
  const v = sh.getRange('B1:B2').getDisplayValues();
  const last = sh.getLastRow();
  const segmen = last >= 5 ? sh.getRange(5, 1, last - 4, 1).getDisplayValues().map(r => r[0].trim()).filter(String) : [];
  return { proyek: v[0][0], wajibFoto: String(v[1][0]).trim().toLowerCase() !== 'tidak', segmen };
}

function kirim(p) {
  const cfg = getConfig();
  const potong = (s, n) => String(s == null ? '' : s).slice(0, n);
  if (!p || !String(p.nama || '').trim()) throw new Error('Nama pelapor belum diisi.');
  if (!String(p.segmen || '').trim()) throw new Error('Segmen belum diisi.');
  const rows = (Array.isArray(p.rows) ? p.rows : []).filter(r => KOND.indexOf(r.kondisi) >= 0 && /^\d{4}-\d{2}-\d{2}$/.test(r.tanggal));
  if (!rows.length) throw new Error('Belum ada kondisi cuaca.');
  if (cfg.wajibFoto && !p.foto) throw new Error('Foto wajah wajib diambil.');

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = sheetData_();
    const kid = potong(p.kirimId, 40);
    // cegah dobel kalau HP mengirim ulang dari antrian
    const last = sh.getLastRow();
    if (kid && last > 1) {
      const n = Math.min(800, last - 1);
      const ids = sh.getRange(last - n + 1, 13, n, 1).getValues().map(r => String(r[0]));
      if (ids.indexOf(kid + '-0') >= 0) return { ok: true, n: rows.length, dobel: true };
    }
    let fotoUrl = '';
    if (p.foto) {
      const m = String(p.foto).match(/^data:image\/jpeg;base64,(.+)$/);
      if (m) {
        const tz = Session.getScriptTimeZone();
        const nama = Utilities.formatDate(new Date(), tz, 'yyyyMMdd-HHmmss') + ' ' + potong(p.nama, 40).replace(/[\\/:*?"<>|]/g, '') + '.jpg';
        fotoUrl = folderFoto_().createFile(Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', nama)).getUrl();
      }
    }
    const waktu = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const teks = potong(p.teks, 2000).trim();
    const out = rows.map((r, i) => [
      waktu, r.tanggal, r.kondisi, potong(r.mulai, 5), potong(r.selesai, 5),
      potong(p.segmen, 80).trim(), potong(p.lokasi, 80).trim(), potong(p.nama, 80).trim(),
      teks, potong(p.catatan, 500).trim(), teks ? 'suara' : 'ketik', fotoUrl, (kid || Utilities.getUuid()) + '-' + i
    ]);
    const rg = sh.getRange(sh.getLastRow() + 1, 1, out.length, HEAD.length);
    rg.setNumberFormat('@');
    rg.setValues(out);
    return { ok: true, n: out.length };
  } finally {
    lock.releaseLock();
  }
}

function kirimanHariIni(nama, tanggal) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH_DATA);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(600, sh.getLastRow() - 1);
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, HEAD.length).getDisplayValues()
    .filter(r => r[1] === tanggal && r[7].trim().toLowerCase() === String(nama || '').trim().toLowerCase())
    .map(r => ({ kondisi: r[2], mulai: r[3], selesai: r[4], segmen: r[5], lokasi: r[6] }));
}

/* ===================== MENU ADMIN DI GOOGLE SHEET ===================== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Laporan Cuaca')
    .addItem('1. Siapkan sheet (sekali saja)', 'setup')
    .addItem('2. Buat Cuaca Harian & download Excel…', 'buatCuacaHarian')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  sheetData_();
  let st = ss.getSheetByName(SH_SET);
  if (!st) {
    st = ss.insertSheet(SH_SET);
    st.getRange('A1:B2').setValues([['Nama proyek', ''], ['Wajib foto wajah (Ya/Tidak)', 'Ya']]);
    st.getRange('A4').setValue('Daftar segmen (isi ke bawah mulai A5)');
    st.getRange('A5:A6').setValues([['Segmen 1'], ['Segmen 2']]);
    st.getRange('A1:A4').setFontWeight('bold');
    st.setColumnWidth(1, 260); st.setColumnWidth(2, 320);
  }
  folderFoto_();
  SpreadsheetApp.getUi().alert('Siap. Isi Nama proyek & daftar segmen di sheet "Pengaturan", lalu lakukan Deploy (lihat panduan).');
}

function buatCuacaHarian() {
  const ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive(), tz = Session.getScriptTimeZone();
  const now = new Date();
  const awalDef = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth(), 1), tz, 'dd/MM/yyyy');
  const akhirDef = Utilities.formatDate(now, tz, 'dd/MM/yyyy');
  const tanya = (judul, def) => {
    const r = ui.prompt(judul, 'Contoh: ' + def + (def ? '' : ' (kosongkan untuk semua segmen)'), ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) throw new Error('BATAL');
    return r.getResponseText().trim() || def;
  };
  let dari, sampai, seg;
  try {
    dari = keIso_(tanya('Periode DARI tanggal (dd/mm/yyyy)', awalDef));
    sampai = keIso_(tanya('Periode SAMPAI tanggal (dd/mm/yyyy)', akhirDef));
    seg = tanya('Segmen (kosongkan untuk semua segmen)', '');
  } catch (e) { if (e.message === 'BATAL') return; throw e; }
  if (!dari || !sampai || dari > sampai) { ui.alert('Tanggal tidak valid. Pakai format dd/mm/yyyy.'); return; }

  const cfg = getConfig();
  const list = bacaData_().filter(r => r.tanggal >= dari && r.tanggal <= sampai && (!seg || r.segmen.toLowerCase() === seg.toLowerCase()));
  const ends = selesaiEfektif_(list);
  const periode = 'Periode: ' + dmy_(dari) + ' s/d ' + dmy_(sampai) + (seg ? ' · ' + seg : '');

  // ---- Sheet Cuaca Harian (dibaca program Python) ----
  const HH = ['Tanggal', 'Hari', 'Cuaca', 'Jam hujan', 'Kondisi tercatat', 'Jml laporan'];
  const per = {};
  list.forEach(r => (per[r.tanggal] = per[r.tanggal] || []).push(r));
  const isi = [];
  for (let d = isoKeDate_(dari); d <= isoKeDate_(sampai); d.setDate(d.getDate() + 1)) {
    const t = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
    const arr = per[t] || [];
    if (!arr.length) { isi.push([dmy_(t), HARI[d.getDay()], '', 0, 'Tidak ada laporan', 0]); continue; }
    const menit = KOND.map(k => union_(arr.filter(r => r.kondisi === k).map(r => iv_(r, ends[r.id]))));
    const hujan = union_(arr.filter(r => RAIN.indexOf(r.kondisi) >= 0).map(r => iv_(r, ends[r.id])));
    const dasar = Math.max.apply(null, menit) > 0 ? menit : KOND.map(k => arr.filter(r => r.kondisi === k).length);
    let dom = 0; dasar.forEach((v, i) => { if (v >= dasar[dom]) dom = i; });
    const ada = KOND.filter(k => arr.some(r => r.kondisi === k)).join(', ');
    isi.push([dmy_(t), HARI[d.getDay()], KOND[dom], Math.round(hujan / 6) / 10, ada, arr.length]);
  }
  tulisSheet_(ss, SH_HARIAN, cfg.proyek, periode, HH, isi,
    ['Kolom CUACA = kondisi paling lama dalam hari itu. Hari tanpa laporan dibiarkan kosong.', WM], [1]);

  // ---- Sheet Detail Periode ----
  const HD = ['No', 'Hari', 'Tanggal', 'Segmen', 'Lokasi', 'Kondisi', 'Mulai', 'Selesai', 'Durasi (jam)', 'Pelapor', 'Keterangan / teks suara', 'Foto'];
  const det = list.map((r, i) => {
    const e = ends[r.id], it = iv_(r, e);
    return [i + 1, HARI[isoKeDate_(r.tanggal).getDay()], dmy_(r.tanggal), r.segmen, r.lokasi, r.kondisi, r.mulai,
      e.jam ? e.jam + (e.est ? '*' : '') : '', it ? Math.round((it[1] - it[0]) / 6) / 10 : '', r.nama,
      [r.teks, r.catatan ? 'Catatan: ' + r.catatan : ''].filter(String).join(' | '), r.foto];
  });
  tulisSheet_(ss, SH_DETAIL, cfg.proyek, periode, HD, det,
    ['* jam selesai diambil dari laporan berikutnya di lokasi yang sama', WM], [3, 7, 8]);

  SpreadsheetApp.flush();
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
  const html = HtmlService.createHtmlOutput(
    '<div style="font:15px sans-serif">' + list.length + ' laporan diolah (' + isi.filter(r => r[2]).length + ' dari ' + isi.length + ' hari ada laporan).<br><br>' +
    '<a href="' + url + '" target="_blank" style="display:inline-block;background:#0d3b66;color:#fff;padding:10px 16px;border-radius:8px;text-decoration:none">Download Excel (.xlsx)</a>' +
    '<p style="color:#666;font-size:13px">File ini dipilih di program Laporan Harian lewat tombol "Ambil dari Aplikasi Cuaca...".</p></div>'
  ).setWidth(420).setHeight(190);
  ui.showModalDialog(html, 'Cuaca Harian siap');
  ss.setActiveSheet(ss.getSheetByName(SH_HARIAN));
}

/* ===================== FUNGSI BANTU ===================== */
function sheetData_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SH_DATA);
  if (!sh) {
    sh = ss.insertSheet(SH_DATA, 0);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#0d3b66').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function folderFoto_() {
  const pr = PropertiesService.getScriptProperties();
  const id = pr.getProperty('FOLDER_FOTO');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('Foto Laporan Cuaca');
  pr.setProperty('FOLDER_FOTO', f.getId());
  return f;
}

function bacaData_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH_DATA);
  if (!sh || sh.getLastRow() < 2) return [];
  const tz = Session.getScriptTimeZone();
  const tgl = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : (keIso_(String(v)) || String(v).trim());
  const jam = v => v instanceof Date ? Utilities.formatDate(v, tz, 'HH:mm') : (String(v).trim().match(/^(\d{1,2})[:.](\d{2})/) ? String(v).trim().replace('.', ':').replace(/^(\d):/, '0$1:').slice(0, 5) : '');
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getValues()
    .filter(r => KOND.indexOf(String(r[2]).trim()) >= 0)
    .map((r, i) => ({ id: String(r[12] || i), tanggal: tgl(r[1]), kondisi: String(r[2]).trim(), mulai: jam(r[3]), selesai: jam(r[4]),
      segmen: String(r[5]).trim(), lokasi: String(r[6]).trim(), nama: String(r[7]).trim(), teks: String(r[8]).trim(), catatan: String(r[9]).trim(), foto: String(r[11]) }))
    .sort((a, b) => a.tanggal.localeCompare(b.tanggal) || a.segmen.localeCompare(b.segmen) || a.mulai.localeCompare(b.mulai));
}

function selesaiEfektif_(list) {
  const g = {}, out = {};
  list.forEach(r => { const k = r.tanggal + '|' + r.segmen + '|' + r.lokasi; (g[k] = g[k] || []).push(r); });
  Object.keys(g).forEach(k => {
    const arr = g[k].sort((a, b) => a.mulai.localeCompare(b.mulai));
    arr.forEach((r, i) => {
      if (r.selesai) { out[r.id] = { jam: r.selesai, est: false }; return; }
      const n = arr.slice(i + 1).filter(x => x.mulai && x.mulai > r.mulai)[0];
      out[r.id] = n && r.mulai ? { jam: n.mulai, est: true } : { jam: '', est: false };
    });
  });
  return out;
}

function menit_(t) { if (!t) return null; const p = t.split(':'); return +p[0] * 60 + (+p[1] || 0); }
function iv_(r, e) { const a = menit_(r.mulai), b = menit_(e && e.jam); if (a == null || b == null) return null; return [a, b < a ? 1440 : b]; }
function union_(arr) {
  arr = arr.filter(Boolean).sort((x, y) => x[0] - y[0]);
  let t = 0, cs = -1, ce = -1;
  arr.forEach(([a, b]) => { if (a > ce) { if (ce > cs) t += ce - cs; cs = a; ce = b; } else ce = Math.max(ce, b); });
  if (ce > cs) t += ce - cs;
  return t;
}
function keIso_(s) {
  s = String(s || '').trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return '';
}
function isoKeDate_(s) { const p = s.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
function dmy_(s) { return s.slice(8, 10) + '/' + s.slice(5, 7) + '/' + s.slice(0, 4); }

function tulisSheet_(ss, nama, proyek, periode, head, rows, kaki, kolomTeks) {
  let sh = ss.getSheetByName(nama);
  if (sh) sh.clear(); else sh = ss.insertSheet(nama);
  const w = head.length, pad = r => r.concat(Array(Math.max(0, w - r.length)).fill('')).slice(0, w);
  const semua = [pad(['LAPORAN CUACA PROYEK']), pad([proyek]), pad([periode]), pad([]), head]
    .concat(rows.map(pad), [pad([])], kaki.map(k => pad([k])));
  kolomTeks.forEach(c => sh.getRange(1, c, semua.length, 1).setNumberFormat('@'));
  sh.getRange(1, 1, semua.length, w).setValues(semua);
  sh.getRange(1, 1).setFontSize(14).setFontWeight('bold');
  sh.getRange(5, 1, 1, w).setFontWeight('bold').setBackground('#0d3b66').setFontColor('#ffffff');
  sh.setFrozenRows(5);
  sh.getRange(semua.length, 1).setFontStyle('italic').setFontColor('#888888');
}
