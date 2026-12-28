// Apps Script terikat pada Google Sheet pemetaan (Extensions > Apps Script).
// Dua deployment Web app daripada kod yang sama:
//  1. Awam (Execute as: Me, Access: Anyone): doGet tanpa ?code => JSON pemetaan CLO, baca sahaja.
//  2. UTHM sahaja (Execute as: Me, Access: Anyone within UTHM Staff): doGet?isytihar=1 => borang isytihar AI bagi kursus
//     yang penyelarasnya ialah e-mel yang log masuk (lajur K). KP boleh isi semua kursus.
//     Jawapan disimpan ke sheet "Pengisytiharan AI Kursus DAT Sem 1 2026-2027" bersama e-mel penghantar (lajur L).
const TAB = 'CLO MQF2024-2026 GRITT NEW CAD';
const AI_ID = '1qmvxXBuQ5FcDCGUMv1yQ5MCOVGQo9RCajn4CtVDXhro';
const AI_TAB = 'Pengisytiharan AI';
const AI_FIRST = 5;   // baris kursus pertama. Lajur: A kod, B nama, C penyelaras, D Guna AI, E-H tab AUTHOR, I huraian, J tarikh, K e-mel penyelaras, L dikemas kini oleh,
//                    M status SAS (GRITT & SC), N status AUTHOR (SDG & AI), O status Lesson Plan item 13 (Sudah/Belum)
const KP = ['rosfuzah@uthm.edu.my'];
const DOMAIN = '@uthm.edu.my';
const PAGE = 'https://m-14300838-dhiyadamia.github.io/DAT-Pemetaan-GRITT-SC-SDG-AI-2026/';
const cl = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

function doGet(e) {
  if (e && e.parameter && (e.parameter.isytihar || e.parameter.code)) return aiPage_(String(e.parameter.code || ''), !!e.parameter.intro);
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB);
  const v = sh.getRange(5, 1, sh.getLastRow() - 4, 26).getDisplayValues();
  const out = [];
  let cur = null;
  v.forEach(r => {
    const code = cl(r[2]).replace(/\s/g, '');           // C: Course Code
    if (code) { cur = { code, name: cl(r[3]), sem: cl(r[1]), clos: [] }; out.push(cur); } // D: nama, B: semester
    const clo = cl(r[6]);                                // G: CLO
    if (!cur || !clo) return;
    cur.clos.push({
      n: clo.replace(/CLO\s*/i, ''),
      plo: cl(r[12]).replace(/PLO\s*/i, ''),             // M: PLO
      sc: cl(r[15]).replace(/\s/g, ''),                  // P: SC
      gr: cl(r[22]).replace(/\s*[-–]\s*/, ' '),          // W: Revised GRITT 2026
      asm: cl(r[24]),                                    // Y: Assessment Method
      sdg: cl(r[14]),                                    // O: SDG
      txt: cl(r[9] || r[8] || r[7]).replace(/\s*\([^()]*PLO[^()]*\)\.?\s*$/, '') // J: Revised CLO (2026)
    });
  });
  return ContentService
    .createTextOutput(JSON.stringify({ updated: new Date().toISOString(), courses: out }))
    .setMimeType(ContentService.MimeType.JSON);
}

// E-mel penghantar. Kosong jika tidak log masuk dengan akaun UTHM (contohnya melalui deployment awam).
function uthmEmail_() {
  const em = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  return em.endsWith(DOMAIN) ? em : '';
}

function rows_(sh) {
  const n = sh.getLastRow() - AI_FIRST + 1;
  if (n < 1) return [];
  return sh.getRange(AI_FIRST, 1, n, 15).getDisplayValues().map((r, i) => ({
    row: AI_FIRST + i, code: cl(r[0]).replace(/\s/g, '').toUpperCase(), name: cl(r[1]), pen: cl(r[2]), guna: cl(r[3]),
    lm: cl(r[4]), ind: cl(r[5]), grp: cl(r[6]), asm: cl(r[7]), hur: String(r[8] || '').trim(), tarikh: cl(r[9]),
    emails: cl(r[10]).toLowerCase().split(/[\s,;]+/).filter(Boolean), oleh: cl(r[11]),
    sas: cl(r[12]), author: cl(r[13]), lp: cl(r[14])
  })).filter(x => /^DAT\d{5}$/.test(x.code));
}

function canEdit_(x, em) { return KP.includes(em) || x.emails.includes(em); }

// Sudah isytihar: Guna AI dan ketiga-tiga status tugas telah dipilih.
const done_ = x => !!(x.guna && x.sas && x.author && x.lp);
const belum_ = x => [x.sas, x.author, x.lp].includes('Belum');
// Pautan kembali ke halaman pemetaan, dengan tanda sudah isytihar (done) dan masih ada Belum (belum).
function backUrl_(ownRows, em) {
  const codes = ownRows.map(x => x.code);
  return PAGE + '?mine=' + (codes.length ? codes.join(',') : '-') + (KP.includes(em) ? '&kp=1' : '') +
    '&done=' + (ownRows.length && ownRows.every(done_) ? 1 : 0) + '&belum=' + (ownRows.some(belum_) ? 1 : 0) + '#' + (codes[0] || 'pemetaan');
}

function findRow_(sh, code) {
  const n = sh.getLastRow() - AI_FIRST + 1;
  if (n < 1) return -1;
  const codes = sh.getRange(AI_FIRST, 1, n, 1).getDisplayValues().map(r => cl(r[0]).replace(/\s/g, '').toUpperCase());
  const i = codes.indexOf(code);
  return i < 0 ? -1 : AI_FIRST + i;
}

function shell_(title, body) {
  return HtmlService.createHtmlOutput('<!DOCTYPE html><html lang="ms"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>' + esc(title) + '</title><style>' + CSS_ + '</style></head><body><header><div class="w"><b>Pengisytiharan AI · Kursus DAT</b><span>Sem 1 2026/2027</span></div></header><main class="w">' + body + '</main></body></html>')
    .setTitle(title).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function aiPage_(raw, intro) {
  const want = cl(raw).replace(/\s/g, '').toUpperCase();
  const em = uthmEmail_();
  let back = '<p><a href="' + PAGE + '#isytihar" target="_top">Kembali ke halaman pemetaan</a></p>';
  if (!em) return shell_('Pengisytiharan AI', '<h1>Log masuk akaun UTHM</h1><p>Borang ini hanya untuk akaun Google UTHM. Log masuk dengan e-mel @uthm.edu.my dan buka pautan ini semula.</p>' + back);
  const sh = SpreadsheetApp.openById(AI_ID).getSheetByName(AI_TAB);
  const all = rows_(sh);
  const mine = all.filter(x => canEdit_(x, em));
  const ownRows = all.filter(x => x.emails.includes(em));
  const own = ownRows.map(x => x.code);
  back = '<p><a id="back" class="btn" style="display:inline-block;text-decoration:none" href="' + backUrl_(ownRows, em) + '" target="_top">' + (own.length ? 'Lihat pemetaan kursus saya' : 'Ke halaman pemetaan') + '</a></p>';
  // Dari pop-up halaman pemetaan: jika semua kursus sendiri sudah diisytihar, tidak perlu isi semula.
  if (intro && ownRows.length && ownRows.every(done_)) return shell_('Pengisytiharan AI', '<h1>Anda sudah membuat pengisytiharan</h1><p>Rekod pengisytiharan bagi ' + ownRows.map(x => '<b>' + x.code + '</b> ' + esc(x.name)).join(', ') + ' sudah ada. Anda tidak perlu mengisytihar semula.</p>' + (ownRows.some(belum_) ? '<p class="mute">Masih ada tugas berstatus Belum. Buka semula borang dari tab Isytihar AI selepas tugas itu siap.</p>' : '') + back);
  if (!mine.length) return shell_('Pengisytiharan AI', '<h1>Tiada kursus untuk e-mel ini</h1><p>Anda log masuk sebagai ' + esc(em) + ', tetapi e-mel ini tidak tersenarai sebagai penyelaras mana-mana kursus DAT untuk Sem 1 2026/2027. Jika anda penyelaras kursus, hubungi Ketua Program DAT.</p>' + back);
  let a = want ? mine.find(x => x.code === want) : (mine.length === 1 ? mine[0] : null);
  if (want && !a) return shell_('Pengisytiharan AI', '<h1>' + esc(want) + '</h1><p>Anda tidak tersenarai sebagai penyelaras kursus ini. Hubungi Ketua Program DAT jika ini tidak betul.</p>' + back);
  if (!a) {
    const list = mine.map(x => '<li><a href="' + ScriptApp.getService().getUrl() + '?isytihar=1&code=' + x.code + '" target="_top"><b>' + x.code + '</b> ' + esc(x.name) + '</a> <span class="mute">' + '(AI: ' + esc(x.guna || 'belum') + ' · SAS: ' + esc(x.sas || 'belum') + ' · AUTHOR: ' + esc(x.author || 'belum') + ' · Lesson Plan: ' + esc(x.lp || 'belum') + ')' + '</span></li>').join('');
    return shell_('Pengisytiharan AI', '<h1>Kursus anda</h1><p class="mute">Anda log masuk sebagai ' + esc(em) + '. Pilih kursus untuk isytihar penggunaan AI dan status tugas.</p><ul class="list">' + list + '</ul>' + back);
  }
  const code = a.code;
  const yn = ['Ya', 'Tidak'];
  const seg = (name, val, label, opts) => '<div class="seg" role="radiogroup" aria-label="' + esc(label) + '">' + (opts || yn).map((y, i) => '<input type="radio" id="' + name + i + '" name="' + name + '" value="' + y + '"' + (val === y ? ' checked' : '') + '><label for="' + name + i + '">' + y + '</label>').join('') + '</div>';
  const tabs = [['lm', 'Learning Materials', 'Nota, slaid atau bahan PdP'], ['ind', 'Individual Activities', 'Lab sheet, tugasan individu'], ['grp', 'Group Activities', 'Projek atau aktiviti berkumpulan'], ['asm', 'Assessment', 'Penilaian, rubrik']];
  const st = a.tarikh ? 'Kali terakhir dikemas kini: ' + esc(a.tarikh) + (a.oleh ? ' oleh ' + esc(a.oleh) : '') + '. Anda boleh ubah dan hantar semula.' : (a.guna ? 'Sudah diisi. Anda boleh ubah dan hantar semula.' : 'Belum diisytihar.');
  const body = '<p class="code">' + esc(code) + '</p><h1>' + esc(a.name) + '</h1>' +
    '<p>Isytihar penggunaan AI dalam PdP kursus ini (Advisory Note CAD), dan status tugas SAS, AUTHOR dan Lesson Plan. Pilih Ya pada tab AUTHOR yang ada bukti aktiviti AI, dan huraikan aktiviti itu secara ringkas.</p>' +
    '<p class="mute">' + st + '<br>Anda log masuk sebagai ' + esc(em) + '. E-mel ini direkod bersama pengisytiharan.</p>' +
    '<form id="f" novalidate><div class="row"><div><label class="f" for="pen">Nama penyelaras</label><input type="text" id="pen" maxlength="120" value="' + esc(a.pen) + '" placeholder="Nama penuh penyelaras kursus"></div>' +
    '<div><span class="f">Kursus ini guna AI dalam PdP?</span>' + seg('guna', a.guna, 'Guna AI') + '</div></div>' +
    '<div id="ya"' + (a.guna === 'Ya' ? '' : ' hidden') + '><p class="f">Tab AUTHOR yang ada bukti aktiviti AI</p><div class="row">' +
    tabs.map(t => '<div class="tq"><b>' + t[1] + '</b><span class="mute">' + t[2] + '</span>' + seg('t_' + t[0], a[t[0]], t[1]) + '</div>').join('') + '</div>' +
    '<label class="f" for="hur">Huraian aktiviti AI</label><textarea id="hur" maxlength="1500" placeholder="Contoh: Dalam Lab 9, pelajar menggunakan plugin AI Attention Insight dalam Figma untuk menilai reka bentuk skrin.">' + esc(a.hur) + '</textarea></div>' +
    '<h2 class="h2">Status tugas penyelaras</h2><p class="mute">Nyatakan sama ada anda sudah melaksanakan setiap tugas bagi kursus ini (arahan Timbalan Dekan Akademik). Pilih Belum jika belum siap, dan kemas kini semula selepas siap.</p><div class="row">' +
    [['s_sas', 'SAS', 'GRITT dan SC ditanda Yes pada penilaian yang dipetakan', a.sas], ['s_author', 'AUTHOR', 'Bukti SDG dan AI dimuat naik', a.author], ['s_lp', 'Lesson Plan item 13', 'GRITT, SDG dan AI dinyatakan', a.lp]]
      .map(t => '<div class="tq"><b>' + t[1] + '</b><span class="mute">' + t[2] + '</span>' + seg(t[0], t[3], t[1], ['Sudah', 'Belum']) + '</div>').join('') + '</div>' +
    '<p><button class="btn" type="submit">Hantar pengisytiharan</button></p><p id="m" class="msg" role="status" aria-live="polite"></p></form>' + back +
    (mine.length > 1 ? '<p><a href="' + ScriptApp.getService().getUrl() + '?isytihar=1" target="_top">Lihat semua kursus anda</a></p>' : '') + '<script>' + JS_.replace('__CODE__', code) + '</script>';
  return shell_('Isytihar AI ' + code, body);
}

// Teks yang bermula dengan = + - @ disimpan sebagai teks biasa, bukan formula.
function safe_(s, max) {
  s = String(s == null ? '' : s).replace(/\r\n?/g, '\n').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function saveAi(d) {
  const em = uthmEmail_();
  if (!em) return { ok: false, error: 'Sila log masuk dengan akaun Google UTHM.' };
  d = d || {};
  const code = cl(d.code).replace(/\s/g, '').toUpperCase();
  const yn = x => (x === 'Ya' || x === 'Tidak') ? x : '';
  const guna = yn(d.guna);
  if (!/^DAT\d{5}$/.test(code)) return { ok: false, error: 'Kod kursus tidak sah.' };
  const sb = x => (x === 'Sudah' || x === 'Belum') ? x : '';
  const st = [sb(d.sas), sb(d.author), sb(d.lp)];
  const pen = safe_(d.pen, 120);
  if (!pen) return { ok: false, error: 'Sila isi nama penyelaras.' };
  if (!guna) return { ok: false, error: 'Sila pilih Ya atau Tidak untuk Guna AI.' };
  const tabs = guna === 'Ya' ? [yn(d.lm), yn(d.ind), yn(d.grp), yn(d.asm)] : ['', '', '', ''];
  const hur = guna === 'Ya' ? safe_(d.hur, 1500) : '';
  if (guna === 'Ya' && !tabs.includes('Ya')) return { ok: false, error: 'Pilih Ya pada sekurang-kurangnya satu tab AUTHOR.' };
  if (guna === 'Ya' && hur.length < 10) return { ok: false, error: 'Sila huraikan aktiviti AI secara ringkas.' };
  if (st.includes('')) return { ok: false, error: 'Sila pilih Sudah atau Belum bagi SAS, AUTHOR dan Lesson Plan.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.openById(AI_ID).getSheetByName(AI_TAB);
    const x = rows_(sh).find(r => r.code === code);
    if (!x) return { ok: false, error: 'Kursus ini tiada dalam senarai pengisytiharan AI.' };
    if (!canEdit_(x, em)) return { ok: false, error: 'Anda tidak tersenarai sebagai penyelaras kursus ini. Hubungi Ketua Program DAT.' };
    const row = x.row;
    if (!cl(sh.getRange(AI_FIRST - 1, 12).getDisplayValue())) {
      sh.getRange(AI_FIRST - 1, 10).copyTo(sh.getRange(AI_FIRST - 1, 11, 1, 2), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      sh.getRange(AI_FIRST - 1, 12).setValue('Dikemas kini oleh');
    }
    if (!cl(sh.getRange(AI_FIRST - 1, 13).getDisplayValue())) {
      sh.getRange(AI_FIRST - 1, 10).copyTo(sh.getRange(AI_FIRST - 1, 13, 1, 3), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      sh.getRange(AI_FIRST - 1, 13, 1, 3).setValues([['SAS: GRITT & SC', 'AUTHOR: SDG & AI', 'Lesson Plan item 13']]);
    }
    const tarikh = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'd/M/yyyy HH:mm');
    sh.getRange(row, 3).setValue(pen);
    sh.getRange(row, 4, 1, 7).setValues([[guna, tabs[0], tabs[1], tabs[2], tabs[3], hur, tarikh]]);
    sh.getRange(row, 12, 1, 4).setValues([[em, st[0], st[1], st[2]]]);
    const ownRows = rows_(sh).filter(r => r.emails.includes(em));
    return { ok: true, code, tarikh, oleh: em, back: backUrl_(ownRows, em) };
  } finally {
    lock.releaseLock();
  }
}

const CSS_ = [
  ':root{--navy:#0f2d5c;--navy2:#1d4a8f;--gold:#f2b705;--ink:#14213a;--mute:#4d5a70;--line:#d3dbe8;--soft:#eef2f9;--red:#b3170f;--green:#1a7a50}',
  '*{box-sizing:border-box}body{margin:0;background:#f5f7fb;color:var(--ink);font:16px/1.55 system-ui,-apple-system,Segoe UI,Roboto,sans-serif}',
  '.w{max-width:900px;margin:0 auto;padding:0 18px}header{background:linear-gradient(135deg,var(--navy),var(--navy2));color:#fff;padding:16px 0}',
  'header .w{display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap}header span{color:#dbe5f5}main{padding:22px 18px 40px}',
  'h1{font-size:28px;line-height:1.15;margin:4px 0 10px;color:var(--navy2)}.code{font-weight:700;color:var(--red);margin:0}',
  '.mute{color:var(--mute);font-size:14px}form{background:#fff;border:1px solid var(--line);border-top:5px solid var(--gold);border-radius:14px;padding:18px;margin-top:14px}',
  '.row{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,200px),1fr));gap:12px;margin:12px 0}',
  '.f{display:block;font-weight:600;margin:0 0 6px}input[type=text],textarea{width:100%;font:inherit;padding:11px 12px;border:1.5px solid var(--line);border-radius:10px;min-height:46px}',
  'textarea{min-height:130px;resize:vertical}.seg{display:inline-flex;border:1.5px solid var(--line);border-radius:10px;overflow:hidden}',
  '.seg input{position:absolute;opacity:0;pointer-events:none}.seg label{padding:10px 18px;min-height:44px;display:flex;align-items:center;cursor:pointer;font-weight:600;background:#fff}',
  '.seg input:checked+label{background:var(--navy);color:#fff}.seg input:focus-visible+label,input:focus-visible,textarea:focus-visible,button:focus-visible{outline:3px solid var(--gold);outline-offset:2px}',
  '.tq{background:var(--soft);border-radius:10px;padding:12px}.tq b{display:block}.tq .mute{display:block;margin-bottom:8px}',
  '.btn{font:700 16px system-ui,sans-serif;background:var(--navy);color:#fff;border:0;border-radius:10px;padding:12px 22px;min-height:48px;cursor:pointer}.btn:disabled{opacity:.6}',
  '.h2{font-size:20px;color:var(--navy2);margin:18px 0 4px}.list{padding-left:20px}.list li{margin:8px 0}.msg{font-weight:600}.msg.ok{color:var(--green)}.msg.err{color:var(--red)}[hidden]{display:none!important}a{color:var(--navy2);font-weight:600}'
].join('');

const JS_ = [
  "var f=document.getElementById('f'),m=document.getElementById('m');",
  "f.addEventListener('change',function(e){if(e.target.name==='guna')document.getElementById('ya').hidden=e.target.value!=='Ya'});",
  "function v(n){var x=f.querySelector('input[name=\"'+n+'\"]:checked');return x?x.value:''}",
  "function err(t){m.className='msg err';m.textContent=t}",
  "f.addEventListener('submit',function(e){e.preventDefault();",
  "var d={code:'__CODE__',pen:f.querySelector('#pen').value.trim(),guna:v('guna'),lm:v('t_lm'),ind:v('t_ind'),grp:v('t_grp'),asm:v('t_asm'),hur:f.querySelector('#hur').value.trim(),sas:v('s_sas'),author:v('s_author'),lp:v('s_lp')};",
  "if(!d.pen)return err('Sila isi nama penyelaras.');if(!d.guna)return err('Sila pilih Ya atau Tidak untuk Guna AI.');",
  "if(d.guna==='Ya'){if([d.lm,d.ind,d.grp,d.asm].indexOf('Ya')<0)return err('Pilih Ya pada sekurang-kurangnya satu tab AUTHOR.');if(d.hur.length<10)return err('Sila huraikan aktiviti AI secara ringkas.')}if(!d.sas||!d.author||!d.lp)return err('Sila pilih Sudah atau Belum bagi SAS, AUTHOR dan Lesson Plan.');",
  "var b=f.querySelector('button');b.disabled=true;m.className='msg';m.textContent='Menghantar...';",
  "google.script.run.withSuccessHandler(function(r){b.disabled=false;if(!r||!r.ok)return err((r&&r.error)||'Tidak berjaya disimpan. Cuba lagi.');m.className='msg ok';m.textContent='Terima kasih. Pengisytiharan '+r.code+' telah disimpan pada '+r.tarikh+'.';var k=document.getElementById('back');if(k&&r.back)k.href=r.back})",
  ".withFailureHandler(function(){b.disabled=false;err('Tidak dapat dihantar. Semak sambungan internet dan cuba lagi.')}).saveAi(d)});"
].join('');
