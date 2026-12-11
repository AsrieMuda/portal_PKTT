/**
 * PORTAL PENGUATKUASAAN — PK TITIWANGSA  (backend API, Google Apps Script)
 * Frontend: PWA (Netlify). Backend ini dipasang pada Google Sheet PK (Extensions → Apps Script).
 *
 * PASANG (sekali):
 * 1. File → Make a copy (sandaran) — kemudian buka Sheet sebenar → Extensions → Apps Script → tampal kod ini.
 * 2. (Pilihan, memadam data lama) set SAHKAN_KOSONGKAN = true → Run kosongkanData → set semula false.
 * 3. Run setup — cipta tab portal (PENGGUNA, SASARAN, OPS_PESERTA, KES_META, LOG) & lajur ID_PORTAL.
 * 4. Isi tab PENGGUNA (sekurang-kurangnya seorang PENTADBIR). Selebihnya boleh diurus dalam portal.
 * 5. Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone → salin URL /exec.
 *    Kemas kini kod: Deploy → Manage deployments → Edit → New version (URL kekal).
 *
 * STRUKTUR DATA: tab AKTA852/AKTA281/AKTA154/AKTA342 (A–BG) dan OPS (A–X) kekal ikut templat negeri/kebangsaan.
 * Lajur tambahan ID_PORTAL (AKTA: BH, OPS: Y) hanya untuk portal — abaikan semasa gabung data.
 */
const APP = { NAMA: 'Portal Penguatkuasaan PK Titiwangsa', NEGERI: 'WP KL&PUTRAJAYA', PK: 'PK TITIWANGSA', OTP_MINIT: 10, SESI_SAAT: 21600 };
const SAHKAN_KOSONGKAN = false; // tukar ke true HANYA semasa menjalankan kosongkanData()

const AKTA_SHEET = { AKPMDKA: 'AKTA852', PPKHT: 'AKTA852', AM: 'AKTA281', PPM: 'AKTA281', PPKM: 'AKTA281', APSPP: 'AKTA154', APPPB: 'AKTA342' };
const KES_SHEETS = ['AKTA852', 'AKTA281', 'AKTA154', 'AKTA342'];
const KES_COLS = 59, KES_ID_COL = 60;   // A..BG data, BH = ID_PORTAL
const OPS_COLS = 24, OPS_ID_COL = 25;   // A..X data, Y = ID_PORTAL
const DATE_COLS = ['D','G','J','P','Z','AC','AF','AG','AK','AL','AO','AQ','AT','AV','AW','AX','BF'];
const TIME_COLS = ['H','Q'];
const NUM_COLS = ['AE','AJ','BA','BB'];
// medan yang pegawai (pengeluar notis/kompaun) boleh isi
const F_NOTIS = ['E','F','G','H','J','K','L','M','N','O','P','Q','R','S','T','U','V','W','X','Y','AC','AD','AE','AF','AG','AH','AI','AJ'];
// medan yang IO boleh isi (semua kecuali A,B,I)
const F_KS = (() => { const a = []; for (let i = 3; i <= KES_COLS; i++) { const L = colL(i); if (L !== 'I') a.push(L); } return a; })();
const GRED_COL = { 'PKP': 'N', 'PPKP U7': 'O', 'PPKP U6': 'P', 'PPKP U5': 'Q', 'PKA': 'R' };
const PERANAN = ['PEGAWAI', 'PENYELIA', 'KETUA', 'PENTADBIR'];

const T = {
  PENGGUNA: ['EMEL', 'NAMA', 'NAMA_RASMI', 'GRED', 'UNIT', 'PERANAN', 'IO', 'STATUS'],
  SASARAN: ['EMEL', 'TAHUN', 'SASARAN_OPS', 'SASARAN_PREMIS'],
  OPS_PESERTA: ['OPS_ID', 'EMEL', 'JENIS'],
  KES_META: ['ID', 'SHEET', 'PEGAWAI_EMEL', 'IO_EMEL', 'TARIKH_REKOD', 'TARIKH_AMBIL_IO'],
  LOG: ['MASA', 'EMEL', 'TINDAKAN', 'SHEET', 'ID', 'KETERANGAN']
};

// ================= util =================
const ss = () => SpreadsheetApp.getActive();
const tz = () => ss().getSpreadsheetTimeZone();
function colIdx(L) { let n = 0; for (const ch of L) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
function colL(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function txt(v) { return String(v == null ? '' : v).trim(); }
function safe(v) { const s = txt(v).slice(0, 1000); return /^[=+\-@]/.test(s) && isNaN(Number(s)) ? "'" + s : s; }
function low(v) { return txt(v).toLowerCase(); }
function fmt(v, L) {
  if (v instanceof Date) return (TIME_COLS.indexOf(L) >= 0 || v.getFullYear() < 1901) ? Utilities.formatDate(v, tz(), 'HH:mm') : Utilities.formatDate(v, tz(), 'yyyy-MM-dd');
  return v == null ? '' : v;
}
function toCell(v, L) {
  const s = txt(v); if (!s) return '';
  if (DATE_COLS.indexOf(L) >= 0 && /^\d{4}-\d{2}-\d{2}$/.test(s)) { const p = s.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); }
  if (TIME_COLS.indexOf(L) >= 0 && /^\d{1,2}:\d{2}$/.test(s)) { const p = s.split(':').map(Number); return new Date(1899, 11, 30, p[0], p[1]); }
  if (NUM_COLS.indexOf(L) >= 0) { const n = Number(s.replace(/[^\d.\-]/g, '')); return isNaN(n) ? '' : n; }
  return safe(s);
}
function sh(n) { const s = ss().getSheetByName(n); if (!s) throw new Error('Tab "' + n + '" tidak dijumpai.'); return s; }
function tab(n) { // tab portal; cipta jika tiada
  let s = ss().getSheetByName(n);
  if (!s) { s = ss().insertSheet(n); s.appendRow(T[n]); s.setFrozenRows(1); }
  return s;
}
function rowsOf(n) {
  const s = tab(n), v = s.getDataRange().getValues(), h = v.shift();
  return v.map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j] instanceof Date ? fmt(r[j], 'D') : r[j]); return o; });
}
function lastRow(s, cols) {
  const n = s.getMaxRows(); if (n < 2) return 1;
  const c = cols.map(i => s.getRange(2, i, n - 1, 1).getValues());
  for (let i = n - 2; i >= 0; i--) if (c.some(x => txt(x[i][0]) !== '')) return i + 2;
  return 1;
}
function nextRow(s, cols) { const r = lastRow(s, cols) + 1; if (r > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 100); return r; }
function findId(s, idCol, id) {
  const last = lastRow(s, [idCol]); if (last < 2) return 0;
  const v = s.getRange(2, idCol, last - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (txt(v[i][0]) === id) return i + 2;
  return 0;
}
function newId(p) { return p + Utilities.formatDate(new Date(), tz(), 'yyMMdd') + '-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase(); }
function log(u, t, sheet, id, k) { try { tab('LOG').appendRow([new Date(), u ? u.emel : '', t, sheet || '', id || '', k || '']); } catch (e) {} }

// ================= pengguna & sesi =================
function semuaPengguna() {
  return rowsOf('PENGGUNA').map(r => ({
    _row: r._row, emel: low(r.EMEL), nama: txt(r.NAMA), namaRasmi: txt(r.NAMA_RASMI) || txt(r.NAMA), gred: txt(r.GRED).toUpperCase(),
    unit: txt(r.UNIT), peranan: PERANAN.indexOf(txt(r.PERANAN).toUpperCase()) >= 0 ? txt(r.PERANAN).toUpperCase() : 'PEGAWAI',
    io: txt(r.IO).toUpperCase() === 'YA', status: txt(r.STATUS).toUpperCase() || 'AKTIF'
  })).filter(u => u.emel);
}
function aktif(emel) { emel = low(emel); return semuaPengguna().find(u => u.emel === emel && u.status === 'AKTIF') || null; }
function pub(u) { return { emel: u.emel, nama: u.nama, namaRasmi: u.namaRasmi, gred: u.gred, unit: u.unit, peranan: u.peranan, io: u.io, status: u.status }; }
const isAll = u => u.peranan === 'KETUA' || u.peranan === 'PENTADBIR';
const isAdm = u => u.peranan === 'PENTADBIR';
function sesi(token) {
  const e = token && CacheService.getScriptCache().get('S_' + token);
  const u = e && aktif(e); if (!u) throw new Error('SESI'); return u;
}

// ================= API =================
function doGet() { return out({ ok: true, app: APP.NAMA, v: 2 }); }
function doPost(e) {
  let d; try { d = JSON.parse(e.postData.contents); } catch (x) { return out({ ok: false, error: 'Permintaan tidak sah' }); }
  const fn = API[d.action]; if (!fn) return out({ ok: false, error: 'Tindakan tidak dikenali' });
  const write = /^(simpan|ambil|tetap|padam)/.test(d.action);
  const lock = write ? LockService.getScriptLock() : null;
  try { if (lock) lock.waitLock(20000); return out({ ok: true, data: fn(d.data || {}, d.token) }); }
  catch (x) { return out({ ok: false, error: x.message }); }
  finally { if (lock) lock.releaseLock(); }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

const API = {
  mintaOtp(d) {
    const emel = low(d.emel);
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(emel)) throw new Error('Emel tidak sah.');
    const c = CacheService.getScriptCache();
    if (c.get('R_' + emel)) throw new Error('Tunggu 1 minit sebelum minta kod baharu.');
    c.put('R_' + emel, '1', 60);
    if (aktif(emel)) {
      const kod = String(Math.floor(100000 + Math.random() * 900000));
      c.put('O_' + emel, JSON.stringify({ kod, cuba: 0 }), APP.OTP_MINIT * 60);
      MailApp.sendEmail({ to: emel, subject: 'Kod log masuk ' + kod + ' — ' + APP.NAMA,
        body: 'Kod log masuk anda: ' + kod + '\n\nSah ' + APP.OTP_MINIT + ' minit. Jangan kongsi kod ini.\nJika anda tidak meminta kod ini, abaikan emel ini.\n\n' + APP.NAMA });
    }
    return { mesej: 'Jika emel ini berdaftar, kod 6 digit telah dihantar. Semak juga folder Spam.' };
  },
  sahOtp(d) {
    const emel = low(d.emel), c = CacheService.getScriptCache(), raw = c.get('O_' + emel);
    if (!raw) throw new Error('Kod tamat tempoh atau belum diminta.');
    const o = JSON.parse(raw);
    if (o.cuba >= 5) { c.remove('O_' + emel); throw new Error('Terlalu banyak cubaan. Minta kod baharu.'); }
    if (txt(d.kod) !== o.kod) { o.cuba++; c.put('O_' + emel, JSON.stringify(o), APP.OTP_MINIT * 60); throw new Error('Kod salah (' + o.cuba + '/5).'); }
    c.remove('O_' + emel);
    const u = aktif(emel); if (!u) throw new Error('Akaun tidak aktif.');
    const token = Utilities.getUuid() + Utilities.getUuid();
    c.put('S_' + token, emel, APP.SESI_SAAT); log(u, 'LOG MASUK');
    return { token, user: pub(u) };
  },
  logKeluar(d, token) { if (token) CacheService.getScriptCache().remove('S_' + token); return {}; },

  /** satu panggilan: semua data ringkasan yang pengguna dibenarkan lihat (tanpa data peribadi pesalah) */
  data(d, token) {
    const u = sesi(token), users = semuaPengguna();
    const unitOf = {}; users.forEach(x => unitOf[x.emel] = x.unit);
    const kes = bacaKes().filter(k => bolehLihat(u, k, unitOf)).map(k => { delete k._row; return k; });
    const sas = rowsOf('SASARAN').map(r => ({ emel: low(r.EMEL), tahun: Number(r.TAHUN) || 0, ops: Number(r.SASARAN_OPS) || 0, premis: Number(r.SASARAN_PREMIS) || 0 }))
      .filter(s => isAll(u) || s.emel === u.emel || (u.peranan === 'PENYELIA' && unitOf[s.emel] === u.unit));
    return { user: pub(u), app: APP, ruj: rujukan(), pengguna: users.filter(x => x.status === 'AKTIF' || isAdm(u)).map(pub), kes, ops: bacaOps(), sasaran: sas };
  },

  dapatKes(d, token) {
    const u = sesi(token), r = cariKes(d.id), unitOf = {}; semuaPengguna().forEach(x => unitOf[x.emel] = x.unit);
    if (!r || !bolehLihat(u, r.sum, unitOf)) throw new Error('Rekod tidak dijumpai atau tiada akses.');
    const o = {}; r.vals.forEach((v, i) => { if (i < KES_COLS) o[colL(i + 1)] = fmt(v, colL(i + 1)); });
    return { rekod: o, ringkas: r.sum, bolehNotis: bolehNotis(u, r.sum), bolehKS: bolehKS(u, r.sum) };
  },

  /** pegawai rekod / kemas kini notis atau kompaun sendiri */
  simpanNotis(d, token) {
    const u = sesi(token), x = d.rekod || {};
    const akta = txt(x.M), target = AKTA_SHEET[akta]; if (!target) throw new Error('Sila pilih akta/peraturan.');
    if (!txt(x.F) && !txt(x.AD)) throw new Error('Isi sekurang-kurangnya No. notis atau No. rujukan kompaun.');
    if (!txt(x.G) && !txt(x.AC)) throw new Error('Isi tarikh notis atau tarikh kompaun dikeluarkan.');
    let pegEmel = u.emel;
    if (isAll(u) && d.pegawaiEmel) pegEmel = low(d.pegawaiEmel);
    const peg = semuaPengguna().find(p => p.emel === pegEmel); if (!peg) throw new Error('Pegawai tidak dijumpai.');
    dupNotis(x, d.id);
    if (d.id) {
      const r = cariKes(d.id); if (!r) throw new Error('Rekod tidak dijumpai.');
      if (!bolehNotis(u, r.sum)) throw new Error('Rekod ini tidak boleh diubah oleh anda (sudah diambil IO atau bukan milik anda).');
      const vals = r.vals.slice(0, KES_COLS);
      F_NOTIS.forEach(L => vals[colIdx(L) - 1] = toCell(x[L], L));
      return tulisKes(u, r, target, vals, d.id, null, 'KEMAS KINI NOTIS');
    }
    const vals = new Array(KES_COLS).fill('');
    F_NOTIS.forEach(L => vals[colIdx(L) - 1] = toCell(x[L], L));
    vals[colIdx('I') - 1] = peg.namaRasmi;
    const id = newId('K');
    tulisKes(u, null, target, vals, id, null, 'NOTIS BAHARU');
    tab('KES_META').appendRow([id, target, peg.emel, '', new Date(), '']);
    return { id, sheet: target };
  },

  /** IO ambil kes dari giliran (atau penyelia/ketua tetapkan IO) */
  ambilKes(d, token) {
    const u = sesi(token), r = cariKes(d.id); if (!r) throw new Error('Rekod tidak dijumpai.');
    let io = u.emel;
    if (d.ioEmel && (isAll(u) || u.peranan === 'PENYELIA')) { io = low(d.ioEmel); const p = aktif(io); if (!p || !p.io) throw new Error('Pegawai dipilih bukan IO.'); }
    else { if (!u.io) throw new Error('Hanya IO boleh ambil kes.'); if (r.sum.io) throw new Error('Kes sudah diambil IO lain.'); }
    setMeta(d.id, r.sheet, { IO_EMEL: io, TARIKH_AMBIL_IO: new Date() });
    log(u, 'TETAP IO', r.sheet, d.id, io);
    return { id: d.id, io };
  },

  /** IO lengkapkan kertas siasatan */
  simpanKS(d, token) {
    const u = sesi(token), x = d.rekod || {}, r = cariKes(d.id); if (!r) throw new Error('Rekod tidak dijumpai.');
    if (!bolehKS(u, r.sum)) throw new Error('Hanya IO yang ditugaskan boleh kemas kini kertas siasatan ini.');
    const target = AKTA_SHEET[txt(x.M)]; if (!target) throw new Error('Sila pilih akta/peraturan.');
    if (txt(x.C)) {
      const dup = bacaKes().find(k => k.ks && k.ks.toUpperCase() === txt(x.C).toUpperCase() && k.id !== d.id);
      if (dup) throw new Error('No. rujukan KS sudah digunakan.');
    }
    dupNotis(x, d.id);
    const vals = r.vals.slice(0, KES_COLS);
    F_KS.forEach(L => vals[colIdx(L) - 1] = toCell(x[L], L));
    return tulisKes(u, r, target, vals, d.id, null, 'KEMAS KINI KS');
  },

  simpanOps(d, token) {
    const u = sesi(token), x = d.rekod || {};
    if (!txt(x.C)) throw new Error('Tarikh penguatkuasaan wajib diisi.');
    if (!txt(x.D)) throw new Error('Sila pilih akta/peraturan.');
    const users = semuaPengguna(), pes = (d.peserta || []).map(low).filter((e, i, a) => e && a.indexOf(e) === i);
    if (!pes.length) throw new Error('Pilih sekurang-kurangnya seorang peserta.');
    const pesU = pes.map(e => users.find(p => p.emel === e)).filter(Boolean);
    const s = sh('OPS');
    let row, id = d.id;
    if (id) {
      row = findId(s, OPS_ID_COL, id); if (!row) throw new Error('Rekod OPS tidak dijumpai.');
      const pr = rowsOf('OPS_PESERTA').find(p => p.OPS_ID === id && p.JENIS === 'PEREKOD');
      if (!isAll(u) && !(pr && low(pr.EMEL) === u.emel)) throw new Error('Hanya perekod atau ketua boleh ubah rekod OPS ini.');
    } else { id = newId('O'); row = nextRow(s, [3, OPS_ID_COL]); }
    const cnt = { N: 0, O: 0, P: 0, Q: 0, R: 0 }; let lain = 0;
    pesU.forEach(p => { const L = GRED_COL[p.gred]; if (L) cnt[L]++; else lain++; });
    const n = L => Number(txt(x[L]).replace(/[^\d.]/g, '')) || 0;
    const S = lain + n('S');
    const row24 = [APP.NEGERI, APP.PK, toCell(x.C, 'D'), safe(x.D), safe(x.E), safe(x.F), safe(x.G),
      n('H'), n('I'), n('J'), n('K'), n('L'), n('M'), cnt.N, cnt.O, cnt.P, cnt.Q, cnt.R, S, safe(x.T),
      cnt.N + cnt.O + cnt.P + cnt.Q + cnt.R + S, n('V'), n('W'), safe(x.X)];
    const uFormula = !!s.getRange('U2').getFormula();
    if (uFormula) { s.getRange(row, 1, 1, 20).setValues([row24.slice(0, 20)]); s.getRange(row, 22, 1, 3).setValues([row24.slice(21)]); }
    else s.getRange(row, 1, 1, OPS_COLS).setValues([row24]);
    s.getRange(row, OPS_ID_COL).setValue(id);
    // peserta
    const ps = tab('OPS_PESERTA'), lama = rowsOf('OPS_PESERTA').filter(p => p.OPS_ID === id);
    const perekod = (lama.find(p => p.JENIS === 'PEREKOD') || {}).EMEL || u.emel;
    for (let i = lama.length - 1; i >= 0; i--) ps.deleteRow(lama[i]._row);
    ps.appendRow([id, low(perekod), 'PEREKOD']);
    pes.forEach(e => ps.appendRow([id, e, 'PESERTA']));
    log(u, d.id ? 'KEMAS KINI OPS' : 'OPS BAHARU', 'OPS', id, txt(x.C));
    return { id, row };
  },

  simpanPengguna(d, token) {
    const u = sesi(token); if (!isAdm(u)) throw new Error('Hanya pentadbir.');
    const p = d.pengguna || {}, emel = low(p.emel);
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(emel)) throw new Error('Emel tidak sah.');
    if (emel === u.emel && (p.peranan !== 'PENTADBIR' || p.status !== 'AKTIF')) throw new Error('Tidak boleh turunkan atau nyahaktif akaun sendiri.');
    const row = [emel, safe(p.nama), safe(p.namaRasmi || p.nama), txt(p.gred).toUpperCase(), safe(p.unit),
      PERANAN.indexOf(p.peranan) >= 0 ? p.peranan : 'PEGAWAI', p.io ? 'YA' : '', p.status === 'TIDAK AKTIF' ? 'TIDAK AKTIF' : 'AKTIF'];
    const ada = semuaPengguna().find(x => x.emel === emel), s = tab('PENGGUNA');
    if (ada) s.getRange(ada._row, 1, 1, row.length).setValues([row]); else s.appendRow(row);
    log(u, ada ? 'UBAH PENGGUNA' : 'TAMBAH PENGGUNA', 'PENGGUNA', '', emel);
    return semuaPengguna().map(pub);
  },

  simpanSasaran(d, token) {
    const u = sesi(token), emel = low(d.emel), th = Number(d.tahun);
    const t = semuaPengguna().find(x => x.emel === emel); if (!t) throw new Error('Pegawai tidak dijumpai.');
    if (!(isAll(u) || (u.peranan === 'PENYELIA' && t.unit === u.unit))) throw new Error('Tiada kebenaran menetapkan sasaran pegawai ini.');
    if (!(th > 2000)) throw new Error('Tahun tidak sah.');
    const s = tab('SASARAN'), ada = rowsOf('SASARAN').find(r => low(r.EMEL) === emel && Number(r.TAHUN) === th);
    const row = [emel, th, Math.max(0, Number(d.ops) || 0), Math.max(0, Number(d.premis) || 0)];
    if (ada) s.getRange(ada._row, 1, 1, 4).setValues([row]); else s.appendRow(row);
    log(u, 'SASARAN', 'SASARAN', '', emel + ' ' + th);
    return { ok: 1 };
  }
};

// ================= kes =================
function metaMap() { const m = {}; rowsOf('KES_META').forEach(r => m[txt(r.ID)] = r); return m; }
function setMeta(id, sheet, obj) {
  const s = tab('KES_META'), r = rowsOf('KES_META').find(x => txt(x.ID) === id);
  if (!r) { s.appendRow([id, sheet, '', obj.IO_EMEL || '', new Date(), obj.TARIKH_AMBIL_IO || '']); return; }
  Object.keys(obj).forEach(k => s.getRange(r._row, T.KES_META.indexOf(k) + 1).setValue(obj[k]));
  if (sheet && r.SHEET !== sheet) s.getRange(r._row, 2).setValue(sheet);
}
function statusKes(g) {
  if (g('BF')) return 'KS ditutup';
  if (g('AQ')) return g('AX') ? 'Keputusan mahkamah' : 'Di mahkamah';
  if (g('AK')) return g('AN') === 'NFA' ? 'NFA (izin dakwa)' : g('AL') ? 'Izin dakwa: ' + g('AN') : 'Menunggu izin dakwa';
  if (g('AG')) return 'Kompaun dibayar';
  if (g('AC')) return 'Kompaun belum dibayar';
  if (g('AB') === 'NFA') return 'NFA (TPR)';
  if (g('Z') || g('AB')) return 'Izin kompaun diterima';
  if (g('C')) return 'KS dibuka';
  return 'Notis direkod';
}
function ringkas(sheet, row, r, meta) {
  const g = L => txt(fmt(r[colIdx(L) - 1], L));
  const id = txt(r[KES_ID_COL - 1]), m = meta[id] || {};
  let st = statusKes(g);
  if (st === 'Kompaun belum dibayar' && g('AF') && g('AF') < Utilities.formatDate(new Date(), tz(), 'yyyy-MM-dd')) st = 'Kompaun lewat bayar';
  return { id, sheet, _row: row, akta: g('M'), seksyen: g('N'), noNotis: g('F'), tNotis: g('G'), ks: g('C'), tKS: g('D'), tKesalahan: g('P'),
    cara: g('R'), produk: g('S'), kategori: g('U'), pegawai: g('I'), pegawaiEmel: low(m.PEGAWAI_EMEL), io: low(m.IO_EMEL),
    noKompaun: g('AD'), tKompaun: g('AC'), tawar: Number(r[colIdx('AE') - 1]) || 0, tAkhir: g('AF'), tBayar: g('AG'), bayar: Number(r[colIdx('AJ') - 1]) || 0,
    tTutup: g('BF'), status: st };
}
function bacaKes() {
  const meta = metaMap(), out = [];
  KES_SHEETS.forEach(n => {
    const s = ss().getSheetByName(n); if (!s) return;
    const last = lastRow(s, [3, 6, KES_ID_COL]); if (last < 2) return;
    s.getRange(2, 1, last - 1, KES_ID_COL).getValues().forEach((r, i) => {
      if (!txt(r[KES_ID_COL - 1])) return; // hanya rekod portal (jalankan setup untuk beri ID kepada data sedia ada)
      out.push(ringkas(n, i + 2, r, meta));
    });
  });
  return out;
}
function cariKes(id) {
  id = txt(id); if (!id) return null;
  const meta = metaMap(), hint = meta[id] && meta[id].SHEET;
  const order = hint ? [hint].concat(KES_SHEETS.filter(s => s !== hint)) : KES_SHEETS;
  for (const n of order) {
    const s = ss().getSheetByName(n); if (!s) continue;
    const row = findId(s, KES_ID_COL, id);
    if (row) { const vals = s.getRange(row, 1, 1, KES_ID_COL).getValues()[0]; return { sheet: n, row, vals, sum: ringkas(n, row, vals, meta) }; }
  }
  return null;
}
function bolehLihat(u, k, unitOf) {
  if (isAll(u)) return true;
  if (k.pegawaiEmel === u.emel || k.io === u.emel) return true;
  if (u.io && !k.io) return true; // giliran IO
  if (u.peranan === 'PENYELIA' && u.unit && (unitOf[k.pegawaiEmel] === u.unit || unitOf[k.io] === u.unit)) return true;
  return false;
}
const bolehNotis = (u, k) => isAdm(u) || (k.pegawaiEmel === u.emel && !k.io) || (k.io && k.io === u.emel);
const bolehKS = (u, k) => isAdm(u) || (k.io && k.io === u.emel);
function dupNotis(x, id) {
  const f = txt(x.F).toUpperCase(), c = txt(x.AD).toUpperCase(); if (!f && !c) return;
  const d = bacaKes().find(k => k.id !== id && ((f && k.noNotis.toUpperCase() === f) || (c && k.noKompaun.toUpperCase() === c)));
  if (d) throw new Error('No. notis / No. kompaun ini sudah direkod.');
}
function tulisKes(u, r, target, vals, id, _, tindakan) {
  vals[0] = APP.NEGERI; vals[1] = APP.PK;
  let s = sh(target), row;
  if (r && r.sheet !== target) { // akta ditukar → pindah tab
    sh(r.sheet).getRange(r.row, 1, 1, KES_ID_COL).clearContent();
    row = nextRow(s, [3, 6, KES_ID_COL]); log(u, 'PINDAH', r.sheet + '→' + target, id);
    setMeta(id, target, {});
  } else row = r ? r.row : nextRow(s, [3, 6, KES_ID_COL]);
  s.getRange(row, 1, 1, KES_ID_COL).setValues([vals.concat([id])]);
  log(u, tindakan, target, id, txt(vals[5]) || txt(vals[29]));
  return { id, sheet: target };
}

// ================= OPS =================
function bacaOps() {
  const s = ss().getSheetByName('OPS'); if (!s) return [];
  const last = lastRow(s, [3, OPS_ID_COL]); if (last < 2) return [];
  const pes = {}; rowsOf('OPS_PESERTA').forEach(p => { const k = txt(p.OPS_ID); (pes[k] = pes[k] || { p: [], rek: '' }); if (p.JENIS === 'PEREKOD') pes[k].rek = low(p.EMEL); else pes[k].p.push(low(p.EMEL)); });
  return s.getRange(2, 1, last - 1, OPS_ID_COL).getValues().map((r, i) => {
    if (!r[2]) return null;
    const id = txt(r[OPS_ID_COL - 1]), n = j => Number(r[j]) || 0, m = pes[id] || { p: [], rek: '' };
    return { id, row: i + 2, tarikh: fmt(r[2], 'C'), akta: txt(r[3]), jenis: txt(r[4]), arahan: txt(r[5]), peringkat: txt(r[6]),
      premis: n(7), talian: n(8), tutup: n(9), notis: n(10), item: n(11), sita: n(12),
      N: n(13), O: n(14), P: n(15), Q: n(16), R: n(17), S: n(18), T: txt(r[19]), V: n(21), W: n(22), X: txt(r[23]),
      anggota: n(13) + n(14) + n(15) + n(16) + n(17) + n(18), peserta: m.p, perekod: m.rek };
  }).filter(Boolean);
}

// ================= rujukan (dropdown) =================
function rujukan() {
  const d = ss().getSheetByName('DROPDOWN'); if (!d) return { akta: Object.keys(AKTA_SHEET), seksyen: {}, produk: [] };
  const v = d.getRange(2, 1, Math.max(1, d.getLastRow() - 1), 9).getValues();
  const col = i => { const o = []; v.forEach(r => { const x = txt(r[i]); if (x && o.indexOf(x) < 0) o.push(x); }); return o; };
  return { akta: col(1), seksyen: { A852: col(2), PER852: col(3), A281: col(4), PER281: col(5), A154: col(6), A342: col(7) }, produk: col(8) };
}

// ================= pentadbiran (jalankan dari editor) =================
/** Cipta tab portal, lajur ID_PORTAL, dan beri ID kepada rekod sedia ada (jika data lama dikekalkan). */
function setup() {
  Object.keys(T).forEach(tab);
  KES_SHEETS.forEach(n => {
    const s = ss().getSheetByName(n); if (!s) return;
    s.getRange(1, KES_ID_COL).setValue('ID_PORTAL');
    const last = lastRow(s, [3, 6]); if (last < 2) return;
    const rg = s.getRange(2, KES_ID_COL, last - 1, 1), v = rg.getValues(), keys = s.getRange(2, 3, last - 1, 4).getValues();
    let n2 = 0; v.forEach((r, i) => { if (!txt(r[0]) && (txt(keys[i][0]) || txt(keys[i][3]))) { r[0] = newId('K'); n2++; tab('KES_META').appendRow([r[0], n, '', '', new Date(), '']); } });
    rg.setValues(v); if (n2) Logger.log(n + ': ' + n2 + ' rekod lama diberi ID (PEGAWAI_EMEL kosong — isi dalam KES_META jika perlu).');
  });
  const o = ss().getSheetByName('OPS');
  if (o) {
    o.getRange(1, OPS_ID_COL).setValue('ID_PORTAL');
    const last = lastRow(o, [3]);
    if (last >= 2) { const rg = o.getRange(2, OPS_ID_COL, last - 1, 1), v = rg.getValues(), c = o.getRange(2, 3, last - 1, 1).getValues();
      v.forEach((r, i) => { if (!txt(r[0]) && c[i][0]) r[0] = newId('O'); }); rg.setValues(v); }
  }
  if (!semuaPengguna().some(u => u.peranan === 'PENTADBIR')) Logger.log('PERHATIAN: tambah sekurang-kurangnya seorang PENTADBIR dalam tab PENGGUNA.');
  Logger.log('Setup siap.');
}

/** MEMADAM semua data & formula lama (header dikekalkan). Buat salinan Sheet dahulu. */
function kosongkanData() {
  if (!SAHKAN_KOSONGKAN) { Logger.log('Dibatalkan. Set SAHKAN_KOSONGKAN = true dahulu (dan buat salinan Sheet).'); return; }
  KES_SHEETS.concat(['OPS']).forEach(n => {
    const s = ss().getSheetByName(n); if (!s || s.getMaxRows() < 2) return;
    const rg = s.getRange(2, 1, s.getMaxRows() - 1, s.getMaxColumns());
    rg.clearContent(); rg.clearDataValidations();
  });
  ['UUKA', 'NOTIS AKTA 852'].forEach(n => { const s = ss().getSheetByName(n); if (s) ss().deleteSheet(s); });
  ['KES_META', 'OPS_PESERTA'].forEach(n => { const s = ss().getSheetByName(n); if (s && s.getMaxRows() > 1) s.getRange(2, 1, s.getMaxRows() - 1, s.getMaxColumns()).clearContent(); });
  Logger.log('Data lama dipadam. Set semula SAHKAN_KOSONGKAN = false, kemudian jalankan setup().');
}
