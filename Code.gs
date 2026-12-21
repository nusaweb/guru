/** HadirGuru - backend Google Apps Script. Jalankan setupDatabase() satu kali. */
const GOOGLE_CLIENT_ID = '';      // samakan dengan di index.html (opsional)
const TENGGANG_HARI = 3;          // masa tenggang setelah jatuh tempo
const BATAS_WAJAH = 0.5;          // makin kecil makin ketat

const SHEETS = {
  sekolah: ['Sekolah', 'id nama alamat lat lng radius jam_masuk jam_pulang toleransi zona status'],
  users: ['Users', 'id sekolah_id username password_hash salt role status nama gelar_depan gelar_belakang nik jk tempat_lahir tgl_lahir ibu agama kawin wn alamat rtrw kelurahan kecamatan kota provinsi kodepos hp email nip nuptk kepegawaian jenis_ptk golongan tmt sk_no sk_tgl lembaga mapel jenjang jtm sertifikasi nrg tugas pendidikan prodi kampus lulus npwp bank rekening'],
  paket: ['Paket', 'id nama harga durasi_hari maks_guru'],
  langganan: ['Langganan', 'id sekolah_id paket_id mulai jatuh_tempo status_bayar catatan'],
  izin: ['Izin', 'id sekolah_id user_id jenis tgl_mulai tgl_selesai alasan status'],
  absensi: ['Absensi', 'id sekolah_id user_id tanggal jam_masuk jam_pulang status lat lng jarak skor_wajah'],
  wajah: ['Wajah', 'id user_id descriptor tanggal_daftar']
};
const cols = e => SHEETS[e][1].split(' ');

/* ---------- setup ---------- */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SS_ID', ss.getId());
  if (!props.getProperty('SECRET')) props.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  Object.keys(SHEETS).forEach(e => {
    const sh = ss.getSheetByName(SHEETS[e][0]) || ss.insertSheet(SHEETS[e][0]);
    if (sh.getLastRow() === 0) { sh.appendRow(cols(e)); sh.setFrozenRows(1); }
    sh.getRange(1, 1, sh.getMaxRows(), cols(e).length).setNumberFormat('@');
  });
  if (!all('users').some(u => u.role === 'super')) {
    const salt = Utilities.getUuid();
    insert('users', { username: 'admin', salt: salt, password_hash: hash('admin2026', salt), role: 'super', status: 'Aktif', nama: 'Super Admin' });
  }
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'kirimPengingat').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('kirimPengingat').timeBased().everyDays(1).atHour(8).create();
}

/* ---------- akses sheet (semua disimpan sebagai teks) ---------- */
function sheet(e) {
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SS_ID')).getSheetByName(SHEETS[e][0]);
}
function all(e) {
  const v = sheet(e).getDataRange().getDisplayValues(), h = v.shift();
  return v.map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; });
}
function write(e, row, o) {
  const vals = cols(e).map(k => "'" + String(o[k] === undefined || o[k] === null ? '' : o[k]));
  const sh = sheet(e);
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500);
  sh.getRange(row, 1, 1, vals.length).setNumberFormat('@').setValues([vals]);
}
function insert(e, o) {
  o.id = e[0].toUpperCase() + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  write(e, sheet(e).getLastRow() + 1, o);
  return o;
}

/* ---------- keamanan ---------- */
function hex(bytes) { return bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function hash(pw, salt) {
  let h = salt + pw;
  for (let i = 0; i < 300; i++) h = hex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  return h;
}
function sign(text) {
  return hex(Utilities.computeHmacSha256Signature(text, PropertiesService.getScriptProperties().getProperty('SECRET'))).slice(0, 24);
}
function need(ok, msg) { if (!ok) throw new Error(msg || 'Akses ditolak'); }
function cache() { return CacheService.getScriptCache(); }
function hitung(key, max) {
  const n = Number(cache().get(key) || 0);
  need(n < max, 'Terlalu banyak percobaan. Coba lagi 15 menit lagi');
  cache().put(key, String(n + 1), 900);
}
function session(user, token) {
  token = token || Utilities.getUuid() + Utilities.getUuid();
  cache().put('s_' + token, JSON.stringify({ id: user.id, v: user.salt }), 21600);
  return { token: token };
}
function findLogin(name) {
  name = String(name || '').trim().toLowerCase();
  return all('users').find(u => name && (u.username.toLowerCase() === name || u.email.toLowerCase() === name));
}

/* ---------- langganan ---------- */
function today(zona) { return Utilities.formatDate(new Date(), zona || 'Asia/Jakarta', 'yyyy-MM-dd'); }
function lastPaid(sid) {
  return all('langganan').filter(x => x.sekolah_id === sid && x.status_bayar === 'Lunas')
    .sort((a, b) => b.jatuh_tempo.localeCompare(a.jatuh_tempo))[0];
}
function subState(sid) {
  const s = all('sekolah').find(x => x.id === sid);
  if (!s) return null;
  const l = lastPaid(sid);
  const sisa = l ? Math.round((new Date(l.jatuh_tempo) - new Date(today(s.zona))) / 864e5) : -999;
  const state = s.status === 'Suspend' ? 'suspend' : sisa < -TENGGANG_HARI ? 'kedaluwarsa' : sisa < 0 ? 'tenggang' : sisa <= 7 ? 'segera' : 'aktif';
  return { jatuh_tempo: l ? l.jatuh_tempo : '-', sisa: sisa, state: state };
}
function kirimPengingat() {
  const users = all('users');
  all('sekolah').forEach(s => {
    const sub = subState(s.id);
    if ([7, 3, 0, -TENGGANG_HARI].indexOf(sub.sisa) < 0) return;
    users.filter(u => u.sekolah_id === s.id && u.role === 'admin' && u.email && u.status === 'Aktif').forEach(u =>
      MailApp.sendEmail(u.email, 'Pengingat langganan HadirGuru', 'Langganan ' + s.nama + ' jatuh tempo pada ' + sub.jatuh_tempo + '. Mohon segera perpanjang.'));
  });
}

/* ---------- router ---------- */
function doGet() { return ContentService.createTextOutput('HadirGuru API aktif'); }
function doPost(ev) {
  let out;
  const lock = LockService.getScriptLock();
  try {
    const req = JSON.parse(ev.postData.contents);
    lock.waitLock(25000);
    out = { ok: true, data: handle(req.action, req.token, req.data || {}) };
  } catch (err) {
    out = { ok: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle(a, token, d) {
  if (a === 'login') {
    const key = 'f_' + String(d.username).trim().toLowerCase();
    need(Number(cache().get(key) || 0) < 5, 'Terlalu banyak percobaan. Coba lagi 15 menit lagi');
    const u = findLogin(d.username);
    if (!u || u.status !== 'Aktif' || hash(String(d.password), u.salt) !== u.password_hash) {
      hitung(key, 5);
      throw new Error('Username atau password salah');
    }
    cache().remove(key);
    return session(u);
  }
  if (a === 'googleLogin') {
    need(GOOGLE_CLIENT_ID, 'Login Google belum diaktifkan');
    const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(d.credential), { muteHttpExceptions: true });
    const info = JSON.parse(res.getContentText());
    need(res.getResponseCode() === 200 && info.aud === GOOGLE_CLIENT_ID && String(info.email_verified) === 'true', 'Token Google tidak valid');
    const u = all('users').find(x => x.email.toLowerCase() === info.email.toLowerCase() && x.status === 'Aktif');
    need(u, 'Email Google ini belum terdaftar');
    return session(u);
  }
  if (a === 'forgot') {
    const u = findLogin(d.username);
    if (u && u.email && u.status === 'Aktif') {
      hitung('m_' + u.id, 3);
      const otp = String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 1000000 + 1000000).slice(1);
      cache().put('o_' + u.id, otp, 600);
      cache().remove('t_' + u.id);
      MailApp.sendEmail(u.email, 'Kode OTP HadirGuru', 'Kode reset password Anda: ' + otp + ' (berlaku 10 menit).');
    }
    return { msg: 'Jika akun terdaftar, OTP dikirim ke email' };
  }
  if (a === 'reset') {
    const u = findLogin(d.username);
    need(u, 'OTP salah');
    hitung('t_' + u.id, 5);
    need(cache().get('o_' + u.id) && cache().get('o_' + u.id) === String(d.otp).trim(), 'OTP salah');
    need(String(d.password).length >= 8, 'Password minimal 8 karakter');
    setPassword(u, d.password);
    cache().remove('o_' + u.id);
    cache().remove('f_' + u.username.toLowerCase());
    return {};
  }

  const s = JSON.parse(cache().get('s_' + token) || 'null');
  const me = s && all('users').find(u => u.id === s.id);
  need(me && me.salt === s.v && me.status === 'Aktif', 'Sesi berakhir');
  const sup = me.role === 'super', adm = me.role === 'admin';
  const locked = () => need(sup || ['suspend', 'kedaluwarsa'].indexOf(subState(me.sekolah_id).state) < 0, 'Langganan tidak aktif. Hubungi penyedia aplikasi.');
  const school = () => all('sekolah').find(x => x.id === me.sekolah_id);
  const clean = o => { const c = Object.assign({}, o); delete c._row; delete c.password_hash; delete c.salt; return c; };
  const mine = (e, r) => sup || (
    e === 'sekolah' ? r.id === me.sekolah_id :
    e === 'paket' ? true :
    e === 'langganan' ? adm && r.sekolah_id === me.sekolah_id :
    e === 'users' ? (adm ? r.sekolah_id === me.sekolah_id && r.role !== 'super' : r.id === me.id) :
    adm ? r.sekolah_id === me.sekolah_id : r.user_id === me.id);
  const entity = () => { need(['sekolah', 'users', 'paket', 'langganan', 'izin', 'absensi'].indexOf(d.entity) >= 0, 'Data tidak dikenal'); return d.entity; };

  if (a === 'me') {
    return {
      user: clean(me), sekolah: me.sekolah_id ? clean(school()) : null, sub: me.sekolah_id ? subState(me.sekolah_id) : null,
      wajah: all('wajah').some(w => w.user_id === me.id)
    };
  }
  if (a === 'list') { const e = entity(); return all(e).filter(r => mine(e, r)).map(clean); }
  if (a === 'save') { locked(); save(entity(), d.row || {}, me, mine); return {}; }
  if (a === 'remove') {
    locked();
    const e = entity(), r = all(e).find(x => x.id === d.id);
    need(r && mine(e, r) && r.id !== me.id);
    need(sup || ['sekolah', 'paket', 'langganan'].indexOf(e) < 0);
    need(sup || adm || (e === 'izin' && r.status === 'Menunggu'));
    if (e === 'sekolah') need(!all('users').some(u => u.sekolah_id === r.id), 'Hapus dulu pengguna sekolah ini');
    if (e === 'users') all('wajah').filter(w => w.user_id === r.id).reverse().forEach(w => sheet('wajah').deleteRow(w._row));
    sheet(e).deleteRow(r._row);
    return {};
  }
  if (a === 'changePassword') {
    need(hash(String(d.old), me.salt) === me.password_hash, 'Password lama salah');
    need(String(d.password).length >= 8, 'Password minimal 8 karakter');
    setPassword(me, d.password);
    session(me, token);
    return {};
  }
  if (a === 'qr') {
    need(adm); locked();
    const w = Math.floor(Date.now() / 30000);
    return { code: me.sekolah_id + '.' + w + '.' + sign(me.sekolah_id + '|' + w) };
  }
  if (a === 'checkQr') {
    locked();
    const p = String(d.qr).split('.'), now = Math.floor(Date.now() / 30000);
    need(p.length === 3 && p[0] === me.sekolah_id && now - Number(p[1]) <= 1 && now - Number(p[1]) >= 0 && sign(p[0] + '|' + p[1]) === p[2], 'QR tidak valid atau kedaluwarsa');
    const ticket = Utilities.getUuid();
    cache().put('q_' + me.id, ticket, 180);
    return { ticket: ticket };
  }
  if (a === 'enrollFace') {
    need(adm || sup); locked();
    const u = all('users').find(x => x.id === d.userId);
    need(u && mine('users', u), 'Guru tidak ditemukan');
    need(Array.isArray(d.descriptor) && d.descriptor.length === 128 && d.descriptor.every(n => typeof n === 'number' && isFinite(n)), 'Data wajah tidak valid');
    const rec = { user_id: u.id, descriptor: JSON.stringify(d.descriptor), tanggal_daftar: today() };
    const old = all('wajah').find(w => w.user_id === u.id);
    if (old) write('wajah', old._row, Object.assign(rec, { id: old.id })); else insert('wajah', rec);
    return {};
  }
  if (a === 'absen') { locked(); return absen(me, school(), d); }
  throw new Error('Aksi tidak dikenal');
}

function setPassword(u, pw) {
  u.salt = Utilities.getUuid();
  u.password_hash = hash(String(pw), u.salt);
  write('users', u._row, u);
}

function save(e, input, me, mine) {
  const sup = me.role === 'super', adm = me.role === 'admin';
  const old = input.id ? all(e).find(x => x.id === input.id) : null;
  need(!input.id || old, 'Data tidak ditemukan');
  const row = {};
  cols(e).forEach(k => { if (k !== 'id' && k !== 'password_hash' && k !== 'salt' && input[k] !== undefined) row[k] = String(input[k]).trim(); });

  if (!sup) {
    need(['paket', 'langganan'].indexOf(e) < 0 && (adm || e === 'izin'));
    need(!old || mine(e, old));
    if (e === 'sekolah') { need(old); delete row.status; }
    else row.sekolah_id = me.sekolah_id;
    if (e === 'users') row.role = old ? old.role : 'guru';
    if (!adm) {
      need(!old || old.status === 'Menunggu', 'Izin sudah diproses');
      row.user_id = me.id;
      row.status = 'Menunggu';
    }
  }
  const next = Object.assign({}, old || {}, row);

  if (e === 'izin' || e === 'absensi') {
    const u = all('users').find(x => x.id === next.user_id);
    need(u && (sup || u.sekolah_id === me.sekolah_id), 'Guru tidak ditemukan');
    next.sekolah_id = u.sekolah_id;
  }
  if (e === 'sekolah') {
    need(next.nama && [next.lat, next.lng, next.radius].every(n => n !== '' && isFinite(Number(n))), 'Nama, koordinat, dan radius wajib valid');
  }
  if (e === 'langganan') {
    need(all('sekolah').some(x => x.id === next.sekolah_id), 'Sekolah tidak ditemukan');
    need(/^\d{4}-\d{2}-\d{2}$/.test(next.jatuh_tempo), 'Tanggal jatuh tempo tidak valid');
  }
  if (e === 'users') {
    const others = all('users').filter(x => x.id !== (old && old.id));
    need(next.username && !others.some(x => x.username.toLowerCase() === next.username.toLowerCase() || x.email.toLowerCase() === next.username.toLowerCase()), 'Username sudah dipakai');
    need(!next.email || !others.some(x => x.email.toLowerCase() === next.email.toLowerCase() || x.username.toLowerCase() === next.email.toLowerCase()), 'Email sudah dipakai');
    need(['super', 'admin', 'guru'].indexOf(next.role) >= 0, 'Peran tidak valid');
    need(next.role === 'super' || all('sekolah').some(x => x.id === next.sekolah_id), 'ID Sekolah tidak ditemukan');
    if (next.role === 'guru' && next.status === 'Aktif' && !(old && old.status === 'Aktif' && old.role === 'guru')) {
      const l = lastPaid(next.sekolah_id), p = l && all('paket').find(x => x.id === l.paket_id);
      need(!p || others.filter(x => x.sekolah_id === next.sekolah_id && x.role === 'guru' && x.status === 'Aktif').length < Number(p.maks_guru), 'Kuota guru pada paket sudah penuh');
    }
    if (input.password) {
      need(String(input.password).length >= 8, 'Password minimal 8 karakter');
      next.salt = Utilities.getUuid();
      next.password_hash = hash(String(input.password), next.salt);
    }
    need(next.password_hash, 'Password wajib untuk akun baru');
  }
  if (old) write(e, old._row, next); else insert(e, next);
}

function jarak(a, b, c, d) {
  const r = x => x * Math.PI / 180;
  const h = Math.pow(Math.sin(r(c - a) / 2), 2) + Math.cos(r(a)) * Math.cos(r(c)) * Math.pow(Math.sin(r(d - b) / 2), 2);
  return 12742000 * Math.asin(Math.sqrt(h));
}
function menit(t) { const p = String(t).split(':'); return Number(p[0]) * 60 + Number(p[1]); }

function absen(me, sch, d) {
  need(sch, 'Akun ini tidak terhubung ke sekolah');
  need(d.ticket && cache().get('q_' + me.id) === d.ticket, 'Scan QR ulang');
  need(typeof d.lat === 'number' && typeof d.lng === 'number', 'Lokasi tidak valid');
  need(Number(d.acc) <= Math.max(Number(sch.radius), 100), 'Sinyal GPS kurang akurat, coba di area terbuka');
  const m = Math.round(jarak(d.lat, d.lng, Number(sch.lat), Number(sch.lng)));
  need(m <= Number(sch.radius), 'Di luar radius (' + m + ' m)');
  const w = all('wajah').find(x => x.user_id === me.id);
  need(w, 'Wajah belum didaftarkan');
  need(Array.isArray(d.descriptor) && d.descriptor.length === 128, 'Data wajah tidak valid');
  const ref = JSON.parse(w.descriptor);
  const skor = Math.sqrt(ref.reduce((t, v, i) => t + Math.pow(v - Number(d.descriptor[i]), 2), 0));
  need(skor <= BATAS_WAJAH, 'Wajah tidak cocok');

  const tgl = today(sch.zona), jam = Utilities.formatDate(new Date(), sch.zona || 'Asia/Jakarta', 'HH:mm');
  const r = all('absensi').find(x => x.user_id === me.id && x.tanggal === tgl);
  if (!r) {
    insert('absensi', {
      sekolah_id: sch.id, user_id: me.id, tanggal: tgl, jam_masuk: jam, jam_pulang: '',
      status: menit(jam) > menit(sch.jam_masuk) + Number(sch.toleransi || 0) ? 'Terlambat' : 'Hadir',
      lat: d.lat, lng: d.lng, jarak: m, skor_wajah: skor.toFixed(3)
    });
    cache().remove('q_' + me.id);
    return { msg: 'Absen masuk ' + jam };
  }
  need(!r.jam_pulang, 'Anda sudah absen pulang');
  need(menit(jam) >= menit(sch.jam_pulang), 'Belum waktunya pulang (' + sch.jam_pulang + ')');
  r.jam_pulang = jam;
  write('absensi', r._row, r);
  cache().remove('q_' + me.id);
  return { msg: 'Absen pulang ' + jam };
}
