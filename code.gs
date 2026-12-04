// Container Tracker v3 - Apps Script JSON API (bound to a Google Sheet)
const SS = SpreadsheetApp.getActiveSpreadsheet();
const H_IN = ['ID','Tanggal','No Kontainer','Nama Barang','Jumlah','Asal/Truk','Petugas','Foto'];
const H_OUT = ['ID','Tanggal','No Kontainer','Nama Barang','Jumlah','Tujuan','Petugas','Foto'];

// ===== JSON API for the GitHub Pages frontend =====
const ALLOWED = ['login','logout','getDashboard','getStatus','saveEntry','updateEntry','deleteEntry','getHistory'];

function doGet() { return json_({ ok: true, data: 'Container Tracker API aktif' }); }

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    if (ALLOWED.indexOf(req.fn) < 0) throw new Error('Fungsi tidak dikenal');
    const fn = this[req.fn];
    return json_({ ok: true, data: fn.apply(null, req.args || []) });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// Run once from the editor (safe to run again)
function setup() {
  mk_('Users', ['Username','Password','Nama','Role'], [['admin','admin123','Administrator','admin'],['petugas1','12345','Petugas Gudang','petugas']]);
  mk_('Data_Masuk', H_IN);
  mk_('Data_Keluar', H_OUT);
  mk_('Summary', ['Metrik','Nilai'], [
    ['Total Masuk', '=COUNTA(Data_Masuk!A2:A)'],
    ['Total Keluar', '=COUNTA(Data_Keluar!A2:A)'],
    ['Kontainer di Gudang', '=MAX(0,COUNTUNIQUE(Data_Masuk!C2:C)-COUNTUNIQUE(Data_Keluar!C2:C))']]);
  refreshStatus_();
}
function mk_(name, headers, rows) {
  const s = SS.getSheetByName(name) || SS.insertSheet(name);
  if (s.getLastRow() === 0) {
    s.appendRow(headers); s.setFrozenRows(1);
    (rows || []).forEach(r => s.appendRow(r));
  }
  return s;
}

// Sheet "Status_Kontainer": container no, item, amount, origin, inside/outside status
function refreshStatus_() {
  const s = SS.getSheetByName('Status_Kontainer') || SS.insertSheet('Status_Kontainer');
  s.clear();
  const outMap = {};
  data_('Data_Keluar').forEach(r => outMap[String(r[2]).toUpperCase()] = r[1]);
  const rows = data_('Data_Masuk').map(r => {
    const k = String(r[2]).toUpperCase(), o = outMap[k];
    return [k, r[3], r[4], r[5], r[1], o ? 'Sudah Keluar' : 'Di Dalam', o || ''];
  });
  s.getRange(1, 1, 1, 7).setValues([['No Kontainer','Nama Barang','Jumlah','Asal/No. Truk','Tgl Masuk','Status','Tgl Keluar']])
    .setFontWeight('bold').setBackground('#1f6feb').setFontColor('#ffffff');
  if (rows.length) {
    s.getRange(2, 1, rows.length, 7).setValues(rows);
    s.getRange(2, 6, rows.length, 1).setBackgrounds(rows.map(r => [r[5] === 'Di Dalam' ? '#c8f0d9' : '#fde0cc']));
  }
  s.setFrozenRows(1); s.autoResizeColumns(1, 7);
}

function login(user, pass) {
  const rows = SS.getSheetByName('Users').getDataRange().getValues().slice(1);
  const u = rows.find(r => String(r[0]) === String(user).trim() && String(r[1]) === String(pass));
  if (!u) return { ok: false, msg: 'Username atau password salah' };
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put(token, JSON.stringify({ user: u[0], nama: u[2], role: u[3] }), 21600);
  return { ok: true, token, nama: u[2], role: u[3] };
}
function logout(token) { CacheService.getScriptCache().remove(token); return true; }
function auth_(token) {
  const v = token && CacheService.getScriptCache().get(token);
  if (!v) throw new Error('Sesi habis, silakan login ulang');
  return JSON.parse(v);
}

function getDashboard(token) {
  auth_(token);
  const inn = data_('Data_Masuk'), out = data_('Data_Keluar');
  const today = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  const outSet = new Set(out.map(r => String(r[2]).toUpperCase()));
  const inSet = new Set(inn.map(r => String(r[2]).toUpperCase()));
  const stock = [...inSet].filter(c => !outSet.has(c));
  const day = r => String(r[1]).slice(0, 10) === today;
  return {
    totalMasuk: inn.length, totalKeluar: out.length, di_gudang: stock.length,
    masukHariIni: inn.filter(day).length, keluarHariIni: out.filter(day).length
  };
}

function getStatus(token) {
  auth_(token);
  const outMap = {};
  data_('Data_Keluar').forEach(r => outMap[String(r[2]).toUpperCase()] = r[1]);
  return data_('Data_Masuk').map(r => {
    const k = String(r[2]).toUpperCase();
    return { kontainer: k, barang: r[3], jumlah: r[4], asal: r[5], tglMasuk: String(r[1]), status: outMap[k] ? 'Sudah Keluar' : 'Di Dalam', tglKeluar: outMap[k] || '' };
  }).reverse();
}

function clean_(d) {
  const o = { no: String(d.kontainer || '').trim().toUpperCase(), nm: String(d.barang || '').trim(), jml: Number(d.jumlah), ket: String(d.ket || '').trim() };
  if (o.no.length < 4 || !o.nm || !(o.jml > 0) || !Number.isInteger(o.jml) || !o.ket) throw new Error('Data tidak lengkap / format salah');
  return o;
}
function photo_(foto, type, no) {
  const m = foto && String(foto).match(/^data:(image\/\w+);base64,(.+)$/);
  if (!m) return '';
  const it = DriveApp.getFoldersByName('Container_Foto');
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder('Container_Foto');
  const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], type + '_' + no + '_' + Date.now() + '.jpg'));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return f.getUrl();
}
function sheet_(type) { return SS.getSheetByName(type === 'masuk' ? 'Data_Masuk' : 'Data_Keluar'); }

function saveEntry(token, type, d) {
  const u = auth_(token), c = clean_(d);
  const now = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
  sheet_(type).appendRow(['x' + Utilities.getUuid().slice(0, 7), now, c.no, c.nm, c.jml, c.ket, u.nama, photo_(d.foto, type, c.no)]);
  refreshStatus_();
  return true;
}

function findRow_(sheet, id) {
  const ids = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 1;
  throw new Error('Data tidak ditemukan (mungkin sudah dihapus)');
}
function updateEntry(token, type, id, d) {
  auth_(token);
  const c = clean_(d), s = sheet_(type), row = findRow_(s, id);
  s.getRange(row, 3, 1, 4).setValues([[c.no, c.nm, c.jml, c.ket]]);
  const url = photo_(d.foto, type, c.no);
  if (url) s.getRange(row, 8).setValue(url);
  refreshStatus_();
  return true;
}
function deleteEntry(token, type, id) {
  auth_(token);
  const s = sheet_(type);
  s.deleteRow(findRow_(s, id));
  refreshStatus_();
  return true;
}

function getHistory(token) {
  auth_(token);
  const f = (rows, t) => rows.map(r => ({ id: String(r[0]), tipe: t, tgl: String(r[1]), kontainer: r[2], barang: r[3], jumlah: r[4], ket: r[5], petugas: r[6], foto: r[7] }));
  return f(data_('Data_Masuk'), 'masuk').concat(f(data_('Data_Keluar'), 'keluar'))
    .sort((a, b) => b.tgl.localeCompare(a.tgl)).slice(0, 200);
}

// Reads a sheet; converts auto-parsed Date cells back to text
function data_(name) {
  return SS.getSheetByName(name).getDataRange().getValues().slice(1).map(r => {
    if (r[1] instanceof Date) r[1] = Utilities.formatDate(r[1], 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
    return r;
  });
}
