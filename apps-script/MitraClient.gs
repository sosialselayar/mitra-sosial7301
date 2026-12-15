/**
 * Klien untuk membaca data Dashboard Mitra dari aplikasi Apps Script lain.
 * Tempel file ini ke project tujuan dan isi MITRA_API_URL dengan URL web app (…/exec).
 */
const MITRA_API_URL = 'https://script.google.com/macros/s/ISI_ID_DEPLOYMENT/exec';

const MitraDB = {
  ping: () => mitraFetch_('ping'),
  /** filter opsional: { status: 'Lulus PPPK', key: '730125050001', sheet: 'Data' } */
  mitra: filter => mitraFetch_('mitra', filter).mitra,
  byKey: key => mitraFetch_('mitra', { key: key }).mitra[0] || null,
  survei: () => mitraFetch_('survei'),
  label: () => mitraFetch_('label'),
  catatan: () => mitraFetch_('catatan')
};

function mitraFetch_(action, params) {
  const qs = Object.keys(params || {})
    .map(k => encodeURIComponent(k) + '=' + encodeURIComponent(params[k])).join('&');
  const res = UrlFetchApp.fetch(MITRA_API_URL + '?action=' + action + (qs ? '&' + qs : ''), { muteHttpExceptions: true });
  let out;
  try { out = JSON.parse(res.getContentText()); } catch (err) { throw new Error('Respons API bukan JSON. Cek MITRA_API_URL dan akses web app (Anyone).'); }
  if (!out.ok) throw new Error(out.error);
  return out.data;
}

/** Contoh pemakaian; jalankan dari editor lalu lihat Execution log. */
function contohMitraDB() {
  const belum = MitraDB.mitra({ status: 'Belum ada data' });
  Logger.log('Mitra tanpa data P3K: %s', belum.length);
  Logger.log(belum.slice(0, 3).map(m => m.nama + ' | ' + m.whatsapp).join('\n'));
}
