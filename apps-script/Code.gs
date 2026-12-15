/**
 * Dashboard Mitra. Pasang di spreadsheet yang berisi sheet "Data" dan "Status P3K"
 * (Extensions > Apps Script, bukan project terpisah).
 */

// Sheet yang punya kolom "Nama Lengkap" otomatis muncul di pilihan sumber data.
const EXCLUDE_SHEETS = [];
const DEFAULT_SHEET = 'Data';
const P3K_SHEET = 'Status P3K';
const P3K_COL = 'Status P3K';
const NO_P3K = 'Belum ada data';

// Sheet pendukung, dibuat otomatis.
const ASSIGN_SHEET = 'Penugasan Survei';
const SURVEY_SHEET = 'Daftar Survei';
const LABEL_ASSIGN_SHEET = 'Label Mitra';
const LABEL_SHEET = 'Daftar Label';
const NOTE_SHEET = 'Catatan Mitra';
const KEY_HEAD = 'Key (SOBAT ID / Nama)';
const ASSIGN_HEAD = [KEY_HEAD, 'Nama Lengkap', 'Survei', 'Diperbarui', 'Oleh'];
const LABEL_ASSIGN_HEAD = [KEY_HEAD, 'Nama Lengkap', 'Label', 'Diperbarui', 'Oleh'];
const NOTE_HEAD = [KEY_HEAD, 'Nama Lengkap', 'Catatan', 'Diperbarui', 'Oleh'];

const DEFAULT_SURVEYS = ['Susenas', 'Sakernas', 'SBH', 'SE', 'ST', 'SP', 'Lainnya'];
const HEADER_KEY = 'nama lengkap';
const WA_RE = /whats\s?app|^wa$|^no\.?\s*wa/i;
const PALETTE = [
  '#e4572e', '#2e86ab', '#59a14f', '#f2a900', '#9b5de5', '#17bebb', '#d81e5b', '#7a6c5d', '#3d5a80', '#8ac926',
  '#ef476f', '#118ab2', '#ff9f1c', '#6a994e', '#b5179e', '#00a896', '#bc6c25', '#4361ee', '#c1121f', '#6d597a'
];
const HEX_ = /^#[0-9a-fA-F]{6}$/;

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action) return json_(() => api_(p));
  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Dashboard Mitra')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) { // tanpa file Index, project ini hanya berfungsi sebagai API
    return json_(() => api_({ action: 'ping' }));
  }
}

// Fungsi yang boleh dipanggil dashboard lewat POST saat dashboard ada di GitHub Pages.
const RPC = { getBootstrap, saveAssign, saveLabels, saveNote, saveSurveys, saveLabelDefs };

function doPost(e) {
  return json_(() => {
    const req = JSON.parse(e.postData.contents);
    const fn = RPC[req.fn];
    if (!fn) throw new Error('Fungsi tidak dikenal: ' + req.fn);
    return fn.apply(null, req.args || []);
  });
}

function json_(fn) {
  let out;
  try { out = { ok: true, data: fn() }; } catch (err) { out = { ok: false, error: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function findSheet_(name) {
  const want = String(name).trim().toLowerCase();
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()
    .find(s => s.getName().trim().toLowerCase() === want) || null;
}

/** URL WhatsApp: hyperlink sel, lalu rumus HYPERLINK, lalu URL di teks, terakhir nomor telepon. */
function waLink_(rt, formula, disp) {
  let u = '';
  if (rt) {
    u = rt.getLinkUrl() || '';
    if (!u) { const runs = rt.getRuns(); for (let i = 0; i < runs.length && !u; i++) u = runs[i].getLinkUrl() || ''; }
  }
  if (!u && formula) { const m = /HYPERLINK\(\s*"([^"]+)"/i.exec(formula); if (m) u = m[1]; }
  const text = String(disp || '').trim();
  if (!u && /^https?:\/\//i.test(text)) u = text;
  if (!u) {
    let d = text.replace(/[^\d]/g, '');
    if (d.indexOf('620') === 0) d = '62' + d.slice(3); // "+62 08xx" ditulis dengan 0 berlebih
    else if (d.charAt(0) === '0') d = '62' + d.slice(1);
    if (d.length >= 9) u = 'https://wa.me/' + d;
  }
  return u;
}

function headerRow_(values) {
  for (let i = 0; i < Math.min(values.length, 15); i++) {
    if (values[i].some(v => String(v).trim().toLowerCase() === HEADER_KEY)) return i;
  }
  return -1;
}

/** Sheet sumber: sheet tampak yang memuat kolom "Nama Lengkap" di 15 baris pertama. */
function listSources_() {
  const skip = [ASSIGN_SHEET, SURVEY_SHEET, LABEL_ASSIGN_SHEET, LABEL_SHEET, NOTE_SHEET, P3K_SHEET]
    .concat(EXCLUDE_SHEETS).map(n => String(n).trim().toLowerCase());
  return SpreadsheetApp.getActiveSpreadsheet().getSheets().filter(sh => {
    if (sh.isSheetHidden() || skip.includes(sh.getName().trim().toLowerCase())) return false;
    const lr = Math.min(sh.getLastRow(), 15), lc = sh.getLastColumn();
    if (lr < 1 || lc < 1) return false;
    return headerRow_(sh.getRange(1, 1, lr, lc).getDisplayValues()) >= 0;
  }).map(sh => sh.getName());
}

// Gelar setelah koma ("Andi Marta, ST") dibuang karena sheet Data tidak memakainya.
function nameKey_(s) {
  return String(s).split(',')[0].replace(/\./g, '').replace(/\s+/g, ' ').trim().toUpperCase();
}

/** Kode desa 5 digit (kecamatan * 1000 + desa) dari "(041) BENTENG" dan "(002) BENTENG". */
function villageCode_(kec, desa) {
  const a = /\((\d+)\)/.exec(kec || ''), b = /\((\d+)\)/.exec(desa || '');
  return a && b ? String(Number(a[1]) * 1000 + Number(b[1])) : '';
}

/** Status PPPK per mitra. Nama saja tidak cukup (ada nama kembar), jadi kuncinya nama + kode desa. */
function readP3k_() {
  const out = {}, sh = findSheet_(P3K_SHEET);
  if (!sh) return out;
  const values = sh.getDataRange().getDisplayValues(), h = headerRow_(values);
  if (h < 0) return out;
  const head = values[h].map(v => String(v).trim().toLowerCase());
  const nameI = head.lastIndexOf(HEADER_KEY); // kolom A berisi rumus penyeragam, nama asli ada di kolom berikutnya
  const codeI = head.indexOf('kd');
  const statI = head.findIndex(t => /^status\s*(p3k|pppk)$/.test(t));
  const waI = head.findIndex(t => WA_RE.test(t));
  if (nameI < 0 || codeI < 0 || statI < 0) return out;
  values.slice(h + 1).forEach(r => {
    const nm = nameKey_(r[nameI]);
    if (!nm) return;
    const k = nm + '|' + String(r[codeI]).replace(/\D/g, '');
    if (!(k in out)) out[k] = { status: String(r[statI]).trim(), wa: waI >= 0 ? String(r[waI]).trim() : '' };
  });
  return out;
}

/** Baca sheet sumber: kolom, baris mitra (dengan Status P3K), dan link WhatsApp. */
function readMitra_(sheetName) {
  const available = listSources_();
  if (!available.length) throw new Error('Tidak ada sheet yang memiliki kolom "Nama Lengkap".');
  const name = available.includes(sheetName) ? sheetName
    : (available.includes(DEFAULT_SHEET) ? DEFAULT_SHEET : available[0]);
  const sh = findSheet_(name);
  if (!sh) throw new Error('Sheet "' + name + '" tidak ditemukan.');

  const values = sh.getDataRange().getDisplayValues();
  const h = headerRow_(values);
  if (h < 0) throw new Error('Baris judul dengan kolom "Nama Lengkap" tidak ditemukan di sheet "' + name + '".');

  const seen = {}, idx = [], cols = [];
  values[h].forEach((v, i) => {
    let t = String(v).trim(); if (!t) return;
    if (seen[t]) { seen[t]++; t = t + ' (' + seen[t] + ')'; } else seen[t] = 1;
    idx.push(i); cols.push(t);
  });
  const nameIdx = cols.indexOf('Nama Lengkap');
  const col = re => cols.findIndex(c => re.test(c));
  const kecI = col(/kecamatan/i), desaI = col(/desa/i), telpI = col(/telp/i);
  const sobatI = cols.indexOf('SOBAT ID'), seleksiI = cols.indexOf('Status Seleksi');
  const waPos = cols.findIndex(c => WA_RE.test(c));
  const nData = values.length - h - 1;
  let waRT = [], waF = [];
  if (waPos >= 0 && nData > 0) {
    const rg = sh.getRange(h + 2, idx[waPos] + 1, nData, 1);
    waRT = rg.getRichTextValues(); waF = rg.getFormulas();
  }

  const p3k = readP3k_();
  const addP3k = !cols.includes(P3K_COL); // bila sheet sudah punya kolom ini, nilainya dipakai apa adanya
  if (addP3k) cols.push(P3K_COL);

  const rows = [], links = [];
  values.slice(h + 1).forEach((r, k) => {
    const row = idx.map(i => String(r[i]).trim());
    if (!row[nameIdx]) return;
    if (sobatI >= 0 && seleksiI >= 0 && !row[sobatI] && !row[seleksiI]) return; // baris keterangan di bawah tabel
    const hit = p3k[nameKey_(row[nameIdx]) + '|' + villageCode_(row[kecI], row[desaI])];
    let u = waPos >= 0 ? waLink_(waRT[k] && waRT[k][0], waF[k] && waF[k][0], row[waPos]) : '';
    if (!u && hit && hit.wa) u = waLink_(null, null, hit.wa);
    if (!u && telpI >= 0) u = waLink_(null, null, row[telpI]);
    if (addP3k) row.push(hit && hit.status ? hit.status : NO_P3K);
    rows.push(row);
    links.push(u);
  });

  return { available: available, name: name, cols: cols, rows: rows, links: links, waCol: waPos >= 0 ? cols[waPos] : '' };
}

/** Data lengkap untuk dashboard. */
function getBootstrap(sheetName) {
  const m = readMitra_(sheetName);
  return {
    sheets: m.available, sheet: m.name, cols: m.cols, rows: m.rows, waCol: m.waCol, links: m.links,
    assign: readAssign_(), surveys: readSurveys_(),
    labelAssign: readLabelAssign_(), labels: readLabels_(), notes: readNotes_(),
    user: Session.getActiveUser().getEmail() || '', apiUrl: apiUrl_()
  };
}

function apiUrl_() {
  try { return ScriptApp.getService().getUrl() || ''; } catch (err) { return ''; }
}

const API_ACTIONS = {
  ping: 'Cek koneksi dan daftar aksi',
  mitra: 'Semua mitra beserta status P3K, survei, label, dan catatan. Parameter opsional: status, key, sheet',
  survei: 'Daftar survei (nama, warna) dan penugasan per mitra',
  label: 'Daftar label (nama, warna) dan penempelan per mitra',
  catatan: 'Catatan per mitra'
};

/** API baca untuk aplikasi lain: ?action=... */
function api_(p) {
  switch (p.action) {
    case 'ping': return { nama: 'Dashboard Mitra API', aksi: API_ACTIONS };
    case 'mitra': return mitraApi_(p);
    case 'survei': { const d = readSurveys_(); return { survei: d, penugasan: known_(readAssign_(), d) }; }
    case 'label': { const d = readLabels_(); return { label: d, penempelan: known_(readLabelAssign_(), d) }; }
    case 'catatan': return readNotes_();
    default: throw new Error('Aksi tidak dikenal: ' + p.action);
  }
}

/** Buang nama yang sudah tidak ada di daftar (survei atau label yang dihapus). */
function known_(map, defs) {
  const ok = new Set(defs.map(o => o.name)), out = {};
  Object.keys(map).forEach(k => { const l = map[k].filter(n => ok.has(n)); if (l.length) out[k] = l; });
  return out;
}

function mitraApi_(p) {
  const m = readMitra_(p.sheet || '');
  const assign = readAssign_(), labelAssign = readLabelAssign_(), notes = readNotes_();
  const svNames = new Set(readSurveys_().map(o => o.name)), lbNames = new Set(readLabels_().map(o => o.name));
  const si = m.cols.indexOf('SOBAT ID'), pi = m.cols.indexOf(P3K_COL), ni = m.cols.indexOf('Nama Lengkap');
  const wantStatus = String(p.status || '').trim().toLowerCase(), wantKey = String(p.key || '').trim().toLowerCase();
  const mitra = [];
  m.rows.forEach((r, i) => {
    const key = (si >= 0 && r[si]) || r[ni].toLowerCase();
    const status = pi >= 0 ? r[pi] : '';
    if (wantStatus && status.toLowerCase() !== wantStatus) return;
    if (wantKey && key.toLowerCase() !== wantKey) return;
    const data = {};
    m.cols.forEach((c, j) => { data[c] = r[j]; });
    mitra.push({
      key: key, nama: r[ni], status_p3k: status, whatsapp: m.links[i],
      survei: (assign[key] || []).filter(n => svNames.has(n)),
      label: (labelAssign[key] || []).filter(n => lbNames.has(n)),
      catatan: notes[key] || '',
      data: data
    });
  });
  return { sheet: m.name, jumlah: mitra.length, mitra: mitra };
}

function auxSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.getRange('A:C').setNumberFormat('@'); // teks, agar isi yang diawali "=" atau "+" tidak diubah Sheets
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Peta key -> isi kolom C dari sheet pendukung. */
function readByKey_(name, headers) {
  const sh = auxSheet_(name, headers), n = sh.getLastRow(), out = {};
  if (n < 2) return out;
  sh.getRange(2, 1, n - 1, 3).getDisplayValues().forEach(r => { if (r[0] && r[2]) out[String(r[0])] = String(r[2]); });
  return out;
}

/** Simpan satu baris per key; value kosong menghapus baris. */
function upsertByKey_(name, headers, key, nama, value) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = auxSheet_(name, headers), n = sh.getLastRow();
    const keys = n > 1 ? sh.getRange(2, 1, n - 1, 1).getDisplayValues().map(r => String(r[0])) : [];
    const pos = keys.indexOf(key);
    if (!value) {
      if (pos >= 0) sh.deleteRow(pos + 2);
      return true;
    }
    const row = [key, nama, value, new Date(), Session.getActiveUser().getEmail() || ''];
    sh.getRange(pos >= 0 ? pos + 2 : n + 1, 1, 1, 5).setValues([row]);
    return true;
  } finally {
    lock.releaseLock();
  }
}

const splitList_ = s => String(s).split(',').map(x => x.trim()).filter(Boolean);
const cleanName_ = s => String(s).replace(/,/g, ' ').replace(/\s+/g, ' ').trim();

function listMap_(name, headers) {
  const raw = readByKey_(name, headers), out = {};
  Object.keys(raw).forEach(k => { const l = splitList_(raw[k]); if (l.length) out[k] = l; });
  return out;
}

function readAssign_() { return listMap_(ASSIGN_SHEET, ASSIGN_HEAD); }
function readLabelAssign_() { return listMap_(LABEL_ASSIGN_SHEET, LABEL_ASSIGN_HEAD); }
function readNotes_() { return readByKey_(NOTE_SHEET, NOTE_HEAD); }

/** Simpan pilihan survei satu mitra. list kosong = hapus baris. */
function saveAssign(key, nama, list) {
  return upsertByKey_(ASSIGN_SHEET, ASSIGN_HEAD, String(key), nama, (list || []).map(String).join(', '));
}

function saveLabels(key, nama, list) {
  return upsertByKey_(LABEL_ASSIGN_SHEET, LABEL_ASSIGN_HEAD, String(key), nama, (list || []).map(String).join(', '));
}

function saveNote(key, nama, text) {
  return upsertByKey_(NOTE_SHEET, NOTE_HEAD, String(key), nama, String(text || '').trim());
}

/** Warna palet pertama yang belum dipakai; bila habis, palet diulang dari awal. */
function nextColor_(used) {
  const c = PALETTE.find(p => !used.has(p)) || PALETTE[used.size % PALETTE.length];
  used.add(c);
  return c;
}

/** Daftar nama + warna (survei atau label). seed hanya dipakai saat sheet baru dibuat. */
function readDefs_(sheetName, header, seed) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(sheetName);
  if (!sh) {
    sh = ss.insertSheet(sheetName);
    sh.getRange(1, 1, 1, 2).setValues([[header, 'Warna']]).setFontWeight('bold');
    if (seed.length) sh.getRange(2, 1, seed.length, 2).setValues(seed.map((s, i) => [s, PALETTE[i % PALETTE.length]]));
  }
  if (!String(sh.getRange(1, 2).getValue()).trim()) sh.getRange(1, 2).setValue('Warna').setFontWeight('bold');
  const n = sh.getLastRow();
  if (n < 2) return [];
  const data = sh.getRange(2, 1, n - 1, 2).getDisplayValues().filter(r => String(r[0]).trim());
  const used = new Set(data.map(r => String(r[1]).trim().toLowerCase()).filter(c => HEX_.test(c)));
  let fill = false;
  const out = data.map(r => {
    const c = String(r[1]).trim();
    if (HEX_.test(c)) return { name: String(r[0]).trim(), color: c.toLowerCase() };
    fill = true;
    return { name: String(r[0]).trim(), color: nextColor_(used) };
  });
  if (fill) { // simpan warna default ke sheet agar tetap stabil
    sh.getRange(2, 1, n - 1, 2).clearContent();
    sh.getRange(2, 1, out.length, 2).setValues(out.map(o => [o.name, o.color]));
  }
  return out;
}

/** list: [{name, color}], renames: {namaLama: namaBaru} ikut mengubah sheet penugasan. */
function saveDefs_(sheetName, header, seed, list, renames, assignName, assignHead) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    readDefs_(sheetName, header, seed);
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    const n = sh.getLastRow();
    if (n > 1) sh.getRange(2, 1, n - 1, 2).clearContent();
    const used = new Set();
    const rows = (list || [])
      .map(o => [cleanName_(o.name), HEX_.test(o.color) ? o.color : '']).filter(r => r[0])
      .map(r => { if (r[1]) used.add(r[1]); return r; })
      .map(r => [r[0], r[1] || nextColor_(used)]);
    if (rows.length) sh.getRange(2, 1, rows.length, 2).setValues(rows);

    if (renames && Object.keys(renames).length) {
      const a = auxSheet_(assignName, assignHead), m = a.getLastRow();
      if (m > 1) {
        const rng = a.getRange(2, 3, m - 1, 1);
        rng.setValues(rng.getDisplayValues().map(r => [
          splitList_(r[0]).map(s => renames[s] || s).join(', ')
        ]));
      }
    }
    return true;
  } finally {
    lock.releaseLock();
  }
}

function readSurveys_() { return readDefs_(SURVEY_SHEET, 'Survei', DEFAULT_SURVEYS); }
function readLabels_() { return readDefs_(LABEL_SHEET, 'Label', []); }

function saveSurveys(list, renames) {
  return saveDefs_(SURVEY_SHEET, 'Survei', DEFAULT_SURVEYS, list, renames, ASSIGN_SHEET, ASSIGN_HEAD);
}

function saveLabelDefs(list, renames) {
  return saveDefs_(LABEL_SHEET, 'Label', [], list, renames, LABEL_ASSIGN_SHEET, LABEL_ASSIGN_HEAD);
}
