// =====================================================================
// Dhiascent Stok — API untuk app telefon (GitHub Pages)
// Projek Apps Script BERASINGAN. Ia baca & tulis sheet "Dhiascent Stok Operasi".
//
// PIN admin (untuk Dashboard): tab Tetapan, baris "PIN admin".
//
// LANGKAH PASANG (sekali sahaja):
//  1) Buka script.google.com > New project. Namakan "Dhiascent Stok API".
//  2) Padam kod contoh, tampal SEMUA kod fail ini. Save.
//  3) Pilih fungsi `test` di bar atas > Run > benarkan akses (Allow).
//  4) Deploy > New deployment > jenis: Web app
//        Execute as: Me        Who has access: Anyone
//  5) Salin URL /exec dan beri pada Claude (atau tampal dalam config.js).
// PIN app diambil dari tab Tetapan (sel B2). Tukar PIN di situ sahaja.
// =====================================================================

const SHEET_ID = '1wtbnS5w8Nzo4cg0OCaUGgsRoHureQqtlzQ64kuqAvRI';
const TZ = 'Asia/Kuala_Lumpur';

// Langkah yang dibenarkan, dan sheet mana item itu tinggal
const STEPS = {
  'Stock out':    'produk',   // ambil untuk packing / jual
  'Stock in':     'produk',   // refill siap masuk stor
  'Masuk balik':  'produk',   // RETURN pelanggan sahaja (bukan baki)
  'Guna bahan':   'bahan',    // rosak / packing / manual
  'Terima bahan': 'bahan',    // barang sampai dari supplier
  'Kira stok':    'semua',    // kiraan fizikal: reset baki
  'Gift kempen':  'produk'    // produk free untuk kempen (kuantiti sahaja; kos dikira Finance) — nota wajib "Kempen: <nama>"
};

function doGet(e)  { return handle_((e && e.parameter) || {}); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) {}
  return handle_(p);
}

function handle_(p) {
  try {
    checkPin_(p.pin);
    switch (p.action) {
      case 'ping':   return json_({ ok: true });
      case 'data':   return json_({ ok: true, data: getData_() });
      case 'record': return json_({ ok: true, result: record_(p) });
      case 'requests': return json_({ ok: true, requests: getRequests_() });
      case 'request':  return json_({ ok: true, result: createRequest_(p) });
      case 'reqstatus':return json_({ ok: true, result: setReqStatus_(p) });
      case 'admin':  checkAdmin_(p.adminPin); return json_({ ok: true });
      case 'undo': return json_({ ok: true, result: undo_(p) });
      case 'kempen': return json_({ ok: true, result: p.id ? updateKempen_(p) : createKempen_(p) });
      case 'status': return json_({ ok: true, result: setStatus_(p) });
      case 'history':return json_({ ok: true, history: getHistory_(p) });
      case 'dash':   checkAdmin_(p.adminPin); return json_({ ok: true, dash: getDash_(p) });
      default:       throw new Error('Action tidak dikenali');
    }
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function ss_() { return SpreadsheetApp.openById(SHEET_ID); }

function checkPin_(pin) {
  const set = ss_().getSheetByName('Tetapan').getRange('B2').getDisplayValue().trim();
  if (set && String(pin || '').trim() !== set) throw new Error('PIN salah');
}

// PIN admin: tab Tetapan, baris berlabel "PIN admin" (lajur B)
function checkAdmin_(pin) {
  const vals = ss_().getSheetByName('Tetapan').getRange('A1:B20').getDisplayValues();
  const row = vals.find(r => String(r[0]).trim().toLowerCase() === 'pin admin');
  const set = row ? String(row[1]).trim() : '';
  if (!set) throw new Error('PIN admin belum diset dalam tab Tetapan');
  if (String(pin || '').trim() !== set) throw new Error('PIN admin salah');
}

// ---------------------------------------------------------------- dashboard
// ------------------------------------------------------------- sejarah
// Pulangkan rekod terkini (lalai 1500 baris) + kemas kini terakhir setiap staf
function getHistory_(p) {
  const rk = ss_().getSheetByName('Rekod');
  const last = rk.getLastRow();
  if (last < 2) return { rows: [], lastBy: [] };
  const all = rk.getRange(2, 1, last - 1, 9).getValues();
  const T = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm') : String(v || '');
  const who = v => String(v || '').replace(/\s*\((app|sheet|pembetulan)\)\s*$/i, '').trim() || '—';
  const lastMap = {};
  all.forEach((r, i) => {
    const t = T(r[0]), b = who(r[7]);
    if (!t) return;
    if (!lastMap[b] || t >= lastMap[b].time) lastMap[b] = { by: b, time: t, step: String(r[2] || ''), date: fmtDate_(r[1]) };
  });
  const lim = Math.min(Math.max(Number(p.limit) || 1500, 50), 5000);
  const start = Math.max(0, all.length - lim);
  const rows = [];
  for (let i = all.length - 1; i >= start; i--) {
    const r = all[i];
    if (!r[0] && !r[3]) continue;
    rows.push([i + 2, T(r[0]), fmtDate_(r[1]), String(r[2] || ''), String(r[3] || ''), String(r[4] || ''), num_(r[5]), who(r[7]), String(r[8] || '')]);
  }
  const lastBy = Object.keys(lastMap).map(k => lastMap[k]).sort((a, b) => a.time < b.time ? 1 : -1);
  return { rows, lastBy, total: all.length };
}

function getDash_(p) {
  const ss = ss_();
  const key = d => Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
  const addDays = (k, n) => { const d = new Date(k + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };
  const isKey = k => /^\d{4}-\d{2}-\d{2}$/.test(String(k || ''));

  // Julat tarikh: from/to (yyyy-MM-dd) atau days (lalai 14 hari hingga hari ini)
  const today = key(new Date());
  let to = isKey(p.to) ? p.to : today;
  let from = isKey(p.from) ? p.from : addDays(to, -((Number(p.days) || 14) - 1));
  if (from > to) { const t = from; from = to; to = t; }
  if (addDays(from, 180) < to) from = addDays(to, -180);
  let days = 0; for (let k = from; k <= to; k = addDays(k, 1)) days++;

  const rk = ss.getSheetByName('Rekod');
  const last = rk.getLastRow();
  const all = last > 1 ? rk.getRange(2, 1, last - 1, 9).getValues() : [];

  const SET_PARTS = ['getaran-aura-ga', 'kasturi-kijang-kk'];
  const SET_AUTO_DARI = '2026-11-12';   // mulai tarikh ini Set Sinaran tolak GA & KK automatik

  const outBy = {}, inBy = {}, perDay = {}, returns = [], usedBy = {}, rows = [];
  for (let k = from; k <= to; k = addDays(k, 1)) perDay[k] = 0;

  all.forEach(r => {
    if (!(r[1] instanceof Date)) return;
    const k = key(r[1]);
    if (k < from || k > to) return;
    const step = r[2], id = r[3], q = Number(r[5]) || 0;
    if (step === 'Baki dilapor') return;
    rows.push([k, step, id, q, String(r[7] || '').replace(/\s*\((app|sheet|pembetulan)\)\s*$/i, ''), String(r[8] || '')]);
    if (step === 'Stock out') {
      if (id === 'set-sinaran') {
        outBy[id] = (outBy[id] || 0) + q;
        if (k >= SET_AUTO_DARI) SET_PARTS.forEach(x => outBy[x] = (outBy[x] || 0) + q);
      } else {
        outBy[id] = (outBy[id] || 0) + q;
        perDay[k] += q;
      }
    } else if (step === 'Stock in') {
      inBy[id] = (inBy[id] || 0) + q;
    } else if (step === 'Guna bahan') {
      usedBy[id] = (usedBy[id] || 0) + q;
    } else if (step === 'Masuk balik') {
      returns.push({ date: k, id: id, name: r[4], qty: q, by: r[7] });
    }
  });

  // Bahan ikut resepi = Stock in produk x kuantiti seunit
  const rs = ss.getSheetByName('Resepi');
  const rsRows = rs.getRange(2, 1, Math.max(rs.getLastRow() - 1, 1), 4).getValues();
  rsRows.forEach(r => {
    if (!r[0] || !r[2]) return;
    const made = inBy[r[0]] || 0;
    if (made) usedBy[r[2]] = (usedBy[r[2]] || 0) + made * (Number(r[3]) || 0);
  });
  rows.forEach(r => { if (r[1] === 'Stock out' && r[2] === 'set-sinaran' && r[0] >= SET_AUTO_DARI) usedBy['kotak-sinaran'] = (usedBy['kotak-sinaran'] || 0) + r[3]; });

  const avg = {}, avgUse = {};
  Object.keys(outBy).forEach(id => avg[id] = outBy[id] / days);
  Object.keys(usedBy).forEach(id => avgUse[id] = usedBy[id] / days);

  return {
    days: days, from: from, to: to, today: today,
    perDay: Object.keys(perDay).map(k => ({ date: k, out: perDay[k] })),
    outBy: outBy, inBy: inBy, avgOut: avg, avgUse: avgUse,
    returns: returns.slice(-20),
    rows: rows   // [tarikh, langkah, id, kuantiti, oleh, nota]
  };
}

function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return v === '' || v == null ? '' : String(v);
}
function num_(v) { const n = Number(v); return isFinite(n) ? n : null; }

// ---------------------------------------------------------------- baca
function getData_() {
  const ss = ss_();
  const pr = ss.getSheetByName('Produk');
  const prRows = pr.getRange(2, 1, Math.max(pr.getLastRow() - 1, 1), 10).getValues();
  const produk = prRows.filter(r => r[0]).map(r => ({
    id: r[0], name: r[1], group: r[2], price: num_(r[3]),
    count: num_(r[4]), countDate: fmtDate_(r[5]),
    in: num_(r[6]), out: num_(r[7]), ret: num_(r[8]), baki: num_(r[9])
  }));
  const kempen = getKempen_(ss);

  const bh = ss.getSheetByName('Bahan');
  const bhRows = bh.getRange(2, 1, Math.max(bh.getLastRow() - 1, 1), 12).getValues();
  const bahan = bhRows.filter(r => r[0] && r[2] !== 'Kos proses').map(r => ({
    id: r[0], name: r[1], group: r[2], unit: r[3], min: num_(r[4]),
    count: num_(r[5]), countDate: fmtDate_(r[6]),
    in: num_(r[7]), used: num_(r[8]), baki: r[9] === '' ? null : num_(r[9]), status: r[10]
  }));

  const st = ss.getSheetByName('Staff');
  // Lajur D "Dashboard" = Ya: staf ini nampak butang Dashboard (masih perlu PIN admin)
  // Lajur C "Langkah" = tugas SOP staf (boleh lebih dari satu, pisah dengan koma)
  const staff = st.getRange(2, 1, Math.max(st.getLastRow() - 1, 1), 4).getValues()
    .filter(r => r[0]).map(r => ({ name: r[0], role: r[1], dash: String(r[3]).trim().toLowerCase() === 'ya',
      duties: String(r[2] || '').split(',').map(x => x.trim()).filter(Boolean) }));

  const rk = ss.getSheetByName('Rekod');
  const last = rk.getLastRow();
  const n = Math.min(60, Math.max(last - 1, 0));
  const recent = n ? rk.getRange(last - n + 1, 1, n, 9).getValues().reverse().map(r => ({
    time: r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd HH:mm') : String(r[0]),
    date: fmtDate_(r[1]), step: r[2], id: r[3], name: r[4], qty: num_(r[5]), by: r[7], note: r[8]
  })) : [];

  return { produk, bahan, staff, recent, kempen, sop: getSop_(rk, last), now: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm') };
}

// ---------------------------------------------------------------- batal rekod (undo)
// Tidak memadam baris: langkah ditukar kepada "<langkah> (dibatalkan)" supaya formula abaikan, jejak audit kekal.
// Staf: rekod sendiri dalam 24 jam. Head operasi / Admin: semua rekod. "Kira stok" tidak boleh dibatalkan.
function undo_(p) {
  const by = String(p.by || '').trim();
  if (!by) throw new Error('Pilih nama staf dulu');
  const st = ss_().getSheetByName('Staff').getRange('A2:B40').getValues().find(r => r[0] === by);
  const boss = !!st && /head operasi|admin|pemilik/i.test(String(st[1]));
  const rowsIn = (p.rows || []).map(Number).filter(n => n >= 2).slice(0, 200);
  if (!rowsIn.length) throw new Error('Tiada rekod dipilih');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const rk = ss_().getSheetByName('Rekod');
    const now = new Date(), stamp = Utilities.formatDate(now, TZ, 'dd/MM HH:mm');
    const who = v => String(v || '').replace(/\s*\((app|sheet|pembetulan)\)\s*$/i, '').trim();
    const why = String(p.reason || '').slice(0, 120);
    const todo = [];
    rowsIn.forEach(n => {
      const r = rk.getRange(n, 1, 1, 9).getValues()[0];
      const step = String(r[2] || '');
      if (!STEPS[step]) throw new Error('Baris ' + n + ' tidak boleh dibatalkan (' + (step || 'kosong') + ')');
      if (step === 'Kira stok') throw new Error('Kira stok tidak boleh dibatalkan — buat kiraan semula');
      if (p.expect && p.expect[n] && String(p.expect[n]) !== String(r[3])) throw new Error('Rekod sudah berubah — muat semula');
      if (!boss) {
        if (who(r[7]) !== by) throw new Error('Hanya rekod sendiri boleh dibatalkan (minta Zulima)');
        if (!(r[0] instanceof Date) || now - r[0] > 24 * 3600e3) throw new Error('Lebih 24 jam — minta Zulima batalkan');
      }
      todo.push({ n, step, note: String(r[8] || '') });
    });
    todo.forEach(t => {
      rk.getRange(t.n, 3).setValue(t.step + ' (dibatalkan)');
      rk.getRange(t.n, 9).setValue([t.note, 'Dibatalkan oleh ' + by + ' ' + stamp + (why ? ': ' + why : '')].filter(Boolean).join(' · '));
    });
    SpreadsheetApp.flush();
    return { rows: todo.length };
  } finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------- kempen (gift)
// Tab Kempen: A ID, B Nama, C Mula, D Tamat, E Syarat, F Produk syarat (ID), G Gift (ID, koma), H Oleh, I Masa, J Nota
function getKempen_(ss) {
  const sh = ss.getSheetByName('Kempen');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().filter(r => r[0] && r[1]).map(r => ({
    id: String(r[0]), name: String(r[1]), from: fmtDate_(r[2]), to: fmtDate_(r[3]), syarat: String(r[4] || ''),
    trigger: String(r[5] || ''), gifts: String(r[6] || '').split(',').map(x => x.trim()).filter(Boolean),
    by: String(r[7] || ''), note: String(r[9] || '')
  }));
}
// Edit kempen (Admin sahaja). Nama tidak boleh ditukar — rekod gift merujuk nama kempen.
function updateKempen_(p) {
  const by = String(p.by || '').trim();
  const st = ss_().getSheetByName('Staff').getRange('A2:B40').getValues().find(r => r[0] === by);
  if (!st || !/admin|pemilik/i.test(String(st[1]))) throw new Error('Hanya Admin boleh edit kempen');
  const d = x => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(x || '')); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; };
  const from = d(p.from), to = d(p.to);
  if (!from || !to) throw new Error('Isi tarikh mula & tamat');
  if (to < from) throw new Error('Tarikh tamat sebelum tarikh mula');
  const gifts = (p.gifts || []).map(String).filter(Boolean);
  if (!gifts.length) throw new Error('Pilih produk gift');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName('Kempen');
    const ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
    const i = ids.findIndex(r => String(r[0]) === String(p.id));
    if (i < 0) throw new Error('Kempen tidak dijumpai');
    const row = i + 2;
    const stamp = Utilities.formatDate(new Date(), TZ, 'dd/MM HH:mm');
    sh.getRange(row, 3, 1, 5).setValues([[from, to, String(p.syarat || '').slice(0, 120), String(p.trigger || ''), gifts.join(', ')]]);
    sh.getRange(row, 3, 1, 2).setNumberFormat('yyyy-mm-dd');
    const note = [String(p.note || '').slice(0, 200), 'Diedit oleh ' + by + ' ' + stamp].filter(Boolean).join(' · ');
    sh.getRange(row, 10).setValue(note);
    return { id: p.id, updated: true };
  } finally { lock.releaseLock(); }
}

function createKempen_(p) {
  const by = String(p.by || '').trim();
  const st = ss_().getSheetByName('Staff').getRange('A2:B30').getValues().find(r => r[0] === by);
  if (!st || !/admin|pemilik/i.test(String(st[1]))) throw new Error('Hanya Admin boleh cipta kempen');
  const name = String(p.name || '').trim().slice(0, 80);
  const d = x => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(x || '')); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; };
  const from = d(p.from), to = d(p.to);
  if (!name || !from || !to) throw new Error('Isi nama kempen, tarikh mula & tamat');
  if (to < from) throw new Error('Tarikh tamat sebelum tarikh mula');
  const gifts = (p.gifts || []).map(String).filter(Boolean);
  if (!gifts.length) throw new Error('Pilih produk gift');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    let sh = ss_().getSheetByName('Kempen');
    if (!sh) { sh = ss_().insertSheet('Kempen'); sh.appendRow(['ID', 'Nama kempen', 'Mula', 'Tamat', 'Syarat (beli apa)', 'Produk syarat (ID)', 'Gift (ID produk, pisah koma)', 'Dicipta oleh', 'Masa', 'Nota']); }
    if (getKempen_(ss_()).some(k => k.name.toLowerCase() === name.toLowerCase())) throw new Error('Nama kempen sudah wujud');
    const id = 'KMP-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd-HHmmss');
    sh.appendRow([id, name, from, to, String(p.syarat || '').slice(0, 120), String(p.trigger || ''), gifts.join(', '), by, new Date(), String(p.note || '').slice(0, 200)]);
    const r = sh.getLastRow();
    sh.getRange(r, 3, 1, 2).setNumberFormat('yyyy-mm-dd'); sh.getRange(r, 9).setNumberFormat('yyyy-mm-dd hh:mm');
    return { id };
  } finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------- SOP harian
// done: { 'yyyy-MM-dd': { 'Stock out': ['Sha', ...] } } untuk 40 hari terakhir
// status: rekod "Status harian" (Tiada aktiviti / Cuti + serah tugas / Semakan lengkap)
function getSop_(rk, last) {
  const n = Math.min(4000, Math.max(last - 1, 0));
  if (!n) return { done: {}, status: [] };
  const vals = rk.getRange(last - n + 1, 1, n, 9).getValues();
  const min = Utilities.formatDate(new Date(Date.now() - 40 * 864e5), TZ, 'yyyy-MM-dd');
  const who = v => String(v || '').replace(/\s*\((app|sheet|pembetulan)\)\s*$/i, '').trim();
  const done = {}, status = [];
  vals.forEach(r => {
    const d = fmtDate_(r[1]); if (!d || d < min) return;
    const step = String(r[2] || '');
    if (step === 'Status harian') {
      const note = String(r[8] || ''), m = /Serah kepada:\s*([^·]+)/.exec(note);
      status.push({ date: d, duty: String(r[4] || ''), kind: note.split('·')[0].trim(), to: m ? m[1].trim() : '',
        by: who(r[7]), time: r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd HH:mm') : String(r[0]), note: note });
      return;
    }
    if (!STEPS[step]) return;
    done[d] = done[d] || {};
    done[d][step] = done[d][step] || [];
    const b = who(r[7]); if (done[d][step].indexOf(b) < 0) done[d][step].push(b);
  });
  return { done, status };
}

// Tulis status SOP: p.dates[], p.duties[], p.kind, p.to (serah kepada), p.note, p.by
function setStatus_(p) {
  const by = String(p.by || '').trim();
  if (!by) throw new Error('Pilih nama staf dulu');
  const kind = String(p.kind || '').trim();
  if (!kind) throw new Error('Pilih alasan');
  const to = String(p.to || '').trim();
  if (!/^(Tiada aktiviti|Semakan lengkap|Akui kempen)$/.test(kind) && !to) throw new Error('Wajib pilih staf untuk serah tugas');
  const dates = (p.dates || []).filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d)).slice(0, 31);
  const duties = (p.duties || []).map(String).filter(Boolean).slice(0, 10);
  if (!dates.length || !duties.length) throw new Error('Tiada tarikh / tugas dipilih');
  const cache = CacheService.getScriptCache();
  if (p.key && cache.get('k_' + p.key)) return { duplicate: true, rows: 0 };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const now = new Date();
    const note = [kind, to ? 'Serah kepada: ' + to : '', p.forWho ? 'Untuk: ' + p.forWho : '', String(p.note || '').slice(0, 200)].filter(Boolean).join(' · ');
    const rows = [];
    dates.forEach(d => { const m = d.split('-').map(Number);
      duties.forEach(t => rows.push([now, new Date(m[0], m[1] - 1, m[2]), 'Status harian', 'sop', t, 0, '', by + ' (app)', note])); });
    const rk = ss_().getSheetByName('Rekod');
    const start = rk.getLastRow() + 1;
    rk.getRange(start, 1, rows.length, 9).setValues(rows);
    rk.getRange(start, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    rk.getRange(start, 2, rows.length, 1).setNumberFormat('yyyy-mm-dd');
    SpreadsheetApp.flush();
    if (p.key) cache.put('k_' + p.key, '1', 21600);
    return { duplicate: false, rows: rows.length };
  } finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------- tulis
function record_(p) {
  const step = String(p.step || '');
  if (!STEPS[step]) throw new Error('Langkah tidak sah: ' + step);
  const by = String(p.by || '').trim();
  if (!by) throw new Error('Pilih nama staf dulu');
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(p.date || ''));
  if (!m) throw new Error('Tarikh tidak sah');
  const date = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  if (step === 'Gift kempen' && !/Kempen:\s*\S/.test(String(p.note || ''))) throw new Error('Pilih kempen dulu');
  // i.note (pilihan) = nota khusus item, cth "Dalam Set Sinaran" untuk pecahan bauan
  const items = (p.items || []).map(i => ({ id: String(i.id), qty: Number(i.qty), note: String(i.note || '').slice(0, 120) }))
    .filter(i => i.id && isFinite(i.qty) && (step === 'Kira stok' ? i.qty >= 0 : i.qty > 0));
  if (!items.length) throw new Error('Tiada kuantiti diisi');

  // elak hantar dua kali (contoh: tekan butang dua kali / internet lambat)
  const cache = CacheService.getScriptCache();
  if (p.key) {
    if (cache.get('k_' + p.key)) return { duplicate: true, rows: 0 };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = ss_();
    const pr = ss.getSheetByName('Produk'), bh = ss.getSheetByName('Bahan');
    const prIds = pr.getRange(2, 1, Math.max(pr.getLastRow() - 1, 1), 2).getValues();
    const bhIds = bh.getRange(2, 1, Math.max(bh.getLastRow() - 1, 1), 2).getValues();
    const find = (list, id) => { for (let k = 0; k < list.length; k++) if (list[k][0] === id) return { row: k + 2, name: list[k][1] }; return null; };

    const kind = STEPS[step];
    const now = new Date();
    const note = String(p.note || '').slice(0, 300);
    const rows = [];
    items.forEach(it => {
      let hit = null, sheet = null;
      if (kind !== 'bahan') { hit = find(prIds, it.id); if (hit) sheet = 'produk'; }
      if (!hit && kind !== 'produk') { hit = find(bhIds, it.id); if (hit) sheet = 'bahan'; }
      if (!hit) throw new Error('Item tidak dijumpai: ' + it.id);

      if (step === 'Kira stok') {
        // reset kiraan: Produk E:F, Bahan F:G
        if (sheet === 'produk') pr.getRange(hit.row, 5, 1, 2).setValues([[it.qty, date]]);
        else bh.getRange(hit.row, 6, 1, 2).setValues([[it.qty, date]]);
      }
      rows.push([now, date, step, it.id, hit.name, it.qty, '', by + ' (app)', [it.note, note].filter(Boolean).join(' · ')]);
    });

    const rk = ss.getSheetByName('Rekod');
    const start = rk.getLastRow() + 1;
    rk.getRange(start, 1, rows.length, 9).setValues(rows);
    rk.getRange(start, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    rk.getRange(start, 2, rows.length, 1).setNumberFormat('yyyy-mm-dd');
    SpreadsheetApp.flush();
    if (p.key) cache.put('k_' + p.key, '1', 21600);
    return { duplicate: false, rows: rows.length, start: start, count: rows.length };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- request (permintaan beli)
// Tab Request: A ID, B Masa, C Tarikh perlu, D ID bahan, E Nama, F Kuantiti, G Unit, H Anggaran RM,
//              I Supplier, J Keutamaan, K Status, L Diminta oleh, M Nota, N Status oleh, O Masa status
function getRequests_() {
  const sh = ss_().getSheetByName('Request');
  const last = sh.getLastRow();
  if (last < 2) return [];
  const v = sh.getRange(2, 1, last - 1, 15).getValues();
  const map = {}, order = [];
  v.forEach((r, i) => {
    if (!r[0]) return;
    const id = String(r[0]);
    if (!map[id]) {
      map[id] = { id: id, time: r[1] instanceof Date ? Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd HH:mm') : String(r[1]),
        need: fmtDate_(r[2]), supplier: String(r[8] || ''), priority: String(r[9] || ''), status: String(r[10] || ''),
        by: String(r[11] || ''), note: String(r[12] || ''), statusBy: String(r[13] || ''),
        statusTime: r[14] instanceof Date ? Utilities.formatDate(r[14], TZ, 'yyyy-MM-dd HH:mm') : String(r[14] || ''), items: [] };
      order.push(id);
    }
    map[id].items.push({ row: i + 2, id: String(r[3]), name: String(r[4]), qty: num_(r[5]), unit: String(r[6] || ''), price: num_(r[7]) });
  });
  return order.reverse().slice(0, 80).map(id => map[id]);
}

function createRequest_(p) {
  const by = String(p.by || '').trim(); if (!by) throw new Error('Pilih nama staf dulu');
  const supplier = String(p.supplier || '').trim(); if (!supplier) throw new Error('Isi nama supplier');
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(p.need || ''));
  const need = m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : '';
  const items = (p.items || []).map(i => ({ id: String(i.id), qty: Number(i.qty), price: Number(i.price) || 0 })).filter(i => i.id && i.qty > 0);
  if (!items.length) throw new Error('Tiada item diisi');
  const cache = CacheService.getScriptCache();
  if (p.key && cache.get('k_' + p.key)) return { duplicate: true };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = ss_(), bh = ss.getSheetByName('Bahan'), sh = ss.getSheetByName('Request');
    const list = bh.getRange(2, 1, Math.max(bh.getLastRow() - 1, 1), 4).getValues();
    const now = new Date();
    const id = 'REQ-' + Utilities.formatDate(now, TZ, 'yyMMdd-HHmmss');
    const rows = items.map(it => {
      const b = list.find(x => x[0] === it.id); if (!b) throw new Error('Bahan tidak dijumpai: ' + it.id);
      return [id, now, need, it.id, b[1], it.qty, b[3], it.price || '', supplier, p.priority === 'Segera' ? 'Segera' : 'Biasa', 'Baru', by, String(p.note || '').slice(0, 300), '', ''];
    });
    const start = sh.getLastRow() + 1;
    sh.getRange(start, 1, rows.length, 15).setValues(rows);
    sh.getRange(start, 2, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange(start, 3, rows.length, 1).setNumberFormat('yyyy-mm-dd');
    if (p.key) cache.put('k_' + p.key, '1', 21600);
    notifyRequest_(id, rows, by, supplier);
    return { id: id, rows: rows.length };
  } finally { lock.releaseLock(); }
}

function notifyRequest_(id, rows, by, supplier) {
  try {
    const t = ss_().getSheetByName('Tetapan').getRange('A1:B20').getDisplayValues();
    const r = t.find(x => /e-?mel/i.test(x[0]));
    const to = r ? String(r[1]).trim() : '';
    if (!to) return;
    const lines = rows.map(x => '- ' + x[4] + ': ' + x[5] + ' ' + x[6] + (x[7] ? ' (RM' + x[7] + ')' : '')).join('\n');
    MailApp.sendEmail(to, 'Request beli ' + id + ' · ' + supplier, 'Diminta oleh: ' + by + '\nSupplier: ' + supplier + '\n\n' + lines);
  } catch (e) { /* e-mel gagal tidak menghalang request */ }
}

// status: Dipesan | Batal | Sudah diterima (dengan items diterima -> Terima bahan di Rekod)
function setReqStatus_(p) {
  const reqId = String(p.reqId || ''), status = String(p.status || ''), by = String(p.by || '').trim();
  if (!reqId) throw new Error('ID request tiada');
  if (['Baru', 'Dipesan', 'Batal', 'Sudah diterima'].indexOf(status) < 0) throw new Error('Status tidak sah');
  if (!by) throw new Error('Pilih nama staf dulu');
  const cache = CacheService.getScriptCache();
  if (p.key && cache.get('k_' + p.key)) return { duplicate: true };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = ss_(), sh = ss.getSheetByName('Request');
    const v = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 15).getValues();
    const idx = []; v.forEach((r, i) => { if (String(r[0]) === reqId) idx.push(i); });
    if (!idx.length) throw new Error('Request tidak dijumpai');
    if (v[idx[0]][10] === 'Sudah diterima' && status === 'Sudah diterima') throw new Error('Request ini sudah ditanda diterima');
    const now = new Date();
    let added = 0;
    if (status === 'Sudah diterima') {
      const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(p.date || ''));
      if (!m) throw new Error('Tarikh terima tidak sah');
      const date = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
      const got = {}; (p.items || []).forEach(i => { got[String(i.id)] = Number(i.qty); });
      const rows = [];
      idx.forEach(i => {
        const r = v[i], q = got[r[3]];
        if (!(q > 0)) return;
        const ordered = Number(r[5]) || 0, price = Number(r[7]) || 0;
        const cost = ordered && price ? Math.round(price * q / ordered * 100) / 100 : '';
        rows.push([now, date, 'Terima bahan', r[3], r[4], q, cost, by + ' (app)', 'Dari ' + reqId + ' · ' + r[8] + (q !== ordered ? ' · minta ' + ordered : '')]);
      });
      if (rows.length) {
        const rk = ss.getSheetByName('Rekod'), start = rk.getLastRow() + 1;
        rk.getRange(start, 1, rows.length, 9).setValues(rows);
        rk.getRange(start, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm');
        rk.getRange(start, 2, rows.length, 1).setNumberFormat('yyyy-mm-dd');
        added = rows.length;
      }
    }
    idx.forEach(i => sh.getRange(i + 2, 11, 1, 1).setValue(status));
    idx.forEach(i => sh.getRange(i + 2, 14, 1, 2).setValues([[by, now]]));
    SpreadsheetApp.flush();
    if (p.key) cache.put('k_' + p.key, '1', 21600);
    return { status: status, received: added };
  } finally { lock.releaseLock(); }
}

// Jalankan sekali dari editor untuk beri kebenaran & semak sambungan
function test() {
  const d = getData_();
  Logger.log('Produk: %s, Bahan: %s, Staff: %s', d.produk.length, d.bahan.length, d.staff.length);
}
