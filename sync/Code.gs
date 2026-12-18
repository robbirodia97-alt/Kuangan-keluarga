/**
 * Sinkron "Keuangan Keluarga" ke Google Sheets.
 * 1. Ganti KUNCI di bawah dengan kode rahasia keluarga (minimal 8 huruf/angka).
 * 2. Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 * 3. Salin URL web app ke aplikasi: Atur > Sinkron keluarga.
 */
var KUNCI = 'GANTI-INI';

function doGet(e) {
  if (!cek_(e.parameter.k)) return out_({ ok: false, error: 'kunci' });
  return out_({ ok: true, state: load_() || {} });
}

function doPost(e) {
  var req = JSON.parse(e.postData.contents || '{}');
  if (!cek_(req.k)) return out_({ ok: false, error: 'kunci' });
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var cur = load_() || {};
    var merged = req.state ? merge_(cur, req.state) : cur;
    var a = JSON.stringify(cur), b = JSON.stringify(merged);
    if (a !== b) { store_(merged); tabel_(merged); }
    return out_({ ok: true, state: merged });
  } finally { lock.releaseLock(); }
}

function cek_(k) { return KUNCI && KUNCI !== 'GANTI-INI' && KUNCI.length >= 8 && k === KUNCI; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// Semua pengaturan (kurs, anggota, foto anggota, anggaran, dll.) ikut, kecuali daftar di bawah.
var BUKAN_SETELAN = { tx: 1, accounts: 1, assets: 1, del: 1, v: 1, su: 1 };
function merge_(a, b) {
  var r = JSON.parse(JSON.stringify(a || {})), del = {}, k;
  [a && a.del, b && b.del].forEach(function (d) { for (k in (d || {})) del[k] = Math.max(del[k] || 0, d[k]); });
  ['tx', 'accounts', 'assets'].forEach(function (c) {
    var list = (r[c] || []).slice(), idx = {};
    list.forEach(function (x, i) { idx[x.id] = i; });
    ((b && b[c]) || []).forEach(function (x) {
      if (!(x.id in idx)) { idx[x.id] = list.length; list.push(x); }
      else if ((x.u || 0) > (list[idx[x.id]].u || 0)) list[idx[x.id]] = x;
    });
    r[c] = list.filter(function (x) { return !(del[x.id] && del[x.id] >= (x.u || 0)); });
  });
  r.del = del;
  if (b && (b.su || 0) > (r.su || 0)) { for (k in b) if (!BUKAN_SETELAN[k]) r[k] = b[k]; r.su = b.su; }
  r.v = 2;
  return r;
}

function sheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function load_() {
  var sh = sheet_('_sync'), n = sh.getLastRow();
  if (!n) return null;
  var s = sh.getRange(1, 1, n, 1).getValues().map(function (r) { return r[0]; }).join('');
  return s ? JSON.parse(s) : null;
}
function store_(o) {
  var sh = sheet_('_sync'), s = JSON.stringify(o), rows = [];
  for (var i = 0; i < s.length; i += 40000) rows.push([s.slice(i, i + 40000)]);
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 1).setNumberFormat('@').setValues(rows);
  sh.hideSheet();
}
function tabel_(o) {
  var acc = {};
  (o.accounts || []).forEach(function (a) { acc[a.id] = a.name; });
  var rows = [['Tanggal', 'Jenis', 'Kategori', 'Akun', 'Ke akun', 'Oleh', 'Jumlah', 'Mata uang', 'Diterima', 'Catatan']];
  (o.tx || []).slice().sort(function (p, q) { return p.d < q.d ? 1 : p.d > q.d ? -1 : 0; }).forEach(function (t) {
    rows.push([t.d, t.t === 'in' ? 'Pemasukan' : t.t === 'out' ? 'Pengeluaran' : 'Transfer', t.k || '', acc[t.acc] || '', acc[t.to] || '', t.w || '', t.a, t.c, t.t === 'tf' ? (t.a2 == null ? t.a : t.a2) : '', t.n || '']);
  });
  var sh = sheet_('Transaksi');
  sh.clearContents();
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sh.setFrozenRows(1);
}
