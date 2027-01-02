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
//                    M status SAS (GRITT & SC), N status AUTHOR (SDG & AI), O status Lesson Plan item 13 (Sudah/Belum),
//                    P ayat GRITT item 13, Q ayat AI item 13 (P dan Q dijana skrip, jangan taip),
//                    R ayat AI yang disunting penyelaras (kosong = guna ayat standard). Jika R berisi, Q ikut R.
//                    S GRITT dalam SAS, T SC dalam SAS, U bukti SDG dalam AUTHOR, V bukti AI dalam AUTHOR (Sudah/Belum/Tiada), 
//                    W pautan fail Lesson Plan yang dimuat naik, X nama fail dan tarikh muat naik (diisi skrip).
//     Fail Lesson Plan disimpan dalam folder Drive KP. Perlu: Services > Drive API (v3) dan skop drive.file dalam appsscript.json.
//                    M ialah gabungan S dan T, N ialah gabungan U dan V (dikira skrip).
//     doGet?isytihar=1&ringkasan=1 => Ringkasan KP (KP sahaja).
const KP = ['rosfuzah@uthm.edu.my'];
const DOMAIN = '@uthm.edu.my';
const PAGE = 'https://m-14300838-dhiyadamia.github.io/DAT-Pemetaan-GRITT-SC-SDG-AI-2026/';
const cl = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

function doGet(e) {
  // KP sahaja: semak pautan pada kod/nama kursus dalam sheet pemetaan.
  if (e && e.parameter && e.parameter.pautan) { if (!KP.includes(uthmEmail_())) return ContentService.createTextOutput('KP sahaja'); const sh = SpreadsheetApp.getActive().getSheetByName(TAB); const want = String(e.parameter.pautan).toUpperCase(); const v = sh.getRange(5, 3, sh.getLastRow() - 4, 2).getRichTextValues(); const out = []; v.forEach((r, i) => { if (cl(r[0].getText()).replace(/\s/g, '').toUpperCase() === want) r.forEach(x => out.push(x.getText() + ' -> ' + (x.getLinkUrl() || (x.getRuns().map(u => u.getLinkUrl()).filter(Boolean).join(' '))))); }); return ContentService.createTextOutput(out.join('\n') || 'tiada'); }
  // KP sahaja: jana semula ayat GRITT dan AI item 13 untuk semua kursus (?isi=1).
  if (e && e.parameter && e.parameter.isi) { const em = uthmEmail_(); return ContentService.createTextOutput(KP.includes(em) ? isiAyatItem13() : 'KP sahaja'); }
  if (e && e.parameter && e.parameter.ringkasan) return ringkasanPage_();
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
  if (sh.getMaxColumns() < 24) sh.insertColumnsAfter(sh.getMaxColumns(), 24 - sh.getMaxColumns());
  return sh.getRange(AI_FIRST, 1, n, 24).getDisplayValues().map((r, i) => ({
    row: AI_FIRST + i, code: cl(r[0]).replace(/\s/g, '').toUpperCase(), name: cl(r[1]), pen: cl(r[2]), guna: cl(r[3]),
    lm: cl(r[4]), ind: cl(r[5]), grp: cl(r[6]), asm: cl(r[7]), hur: String(r[8] || '').trim(), tarikh: cl(r[9]),
    emails: cl(r[10]).toLowerCase().split(/[\s,;]+/).filter(Boolean), oleh: cl(r[11]),
    sas: cl(r[12]), author: cl(r[13]), lp: cl(r[14]), aye: String(r[17] || '').trim(),
    gritt: cl(r[18]), sc: cl(r[19]), sdg: cl(r[20]), bai: cl(r[21]), lpf: cl(r[22]), lpn: cl(r[23])
  })).filter(x => /^DAT\d{5}$/.test(x.code));
}

function canEdit_(x, em) { return KP.includes(em) || x.emails.includes(em); }

// Sudah isytihar: Guna AI dan ketiga-tiga status tugas telah dipilih.
const done_ = x => !!(x.guna && x.sas && x.author && x.lp);
const belum_ = x => [x.sas, x.author, x.lp].includes('Belum');
// Peringatan muat naik Lesson Plan (wajib) bagi penyelaras yang sudah mengisytihar tetapi belum memuat naik fail.
const lpBelum_ = ownRows => '<div class="tq" style="margin:0 0 14px;background:#fff6d6;border:2px solid #f2b705"><b>Wajib: muat naik Lesson Plan yang telah dikemas kini</b><span style="display:block;margin:4px 0 10px">Tekan butang di bawah, pilih fail Lesson Plan dalam borang, kemudian tekan Hantar pengisytiharan.</span>' +
  ownRows.filter(x => !x.lpf).map(x => '<p style="margin:0 0 8px"><a class="btn" style="display:inline-block;text-decoration:none" href="' + ScriptApp.getService().getUrl() + '?isytihar=1&code=' + x.code + '#lpx" target="_top">Muat naik Lesson Plan ' + x.code + '</a></p>').join('') + '</div>';
// Sudah hantar sekurang-kurangnya sekali (atau tiada kursus sendiri): boleh terus ke halaman pemetaan.
const hantar_ = ownRows => !ownRows.length || ownRows.some(done_);
// Pautan kembali ke halaman pemetaan, dengan tanda sudah isytihar (done) dan masih ada Belum (belum).
function backUrl_(ownRows, em) {
  const codes = ownRows.map(x => x.code);
  return PAGE + '?mine=' + (codes.length ? codes.join(',') : '-') + (KP.includes(em) ? '&kp=1' : '') +
    '&done=' + (ownRows.length && ownRows.every(done_) ? 1 : 0) + '&belum=' + (ownRows.some(belum_) ? 1 : 0) + '&h=' + (hantar_(ownRows) ? 1 : 0) + '#' + (codes[0] || 'pemetaan');
}

// Tugas yang terpakai bagi kursus ini: GRITT, SC dan SDG ikut pemetaan, bukti AI ikut Guna AI.
function perlu_(code, guna) {
  const m = mapping_()[code] || [];
  return { gritt: m.some(c => c.gr), sc: m.some(c => c.sc && !/^(NA|N\/A|-|0)$/i.test(c.sc)), sdg: m.some(c => c.sdg), bai: guna === 'Ya' };
}
const KUNCI_ = ['gritt', 'sc', 'sdg', 'bai'];
const gabung_ = a => a.includes('Belum') ? 'Belum' : a.includes('Sudah') ? 'Sudah' : 'Tiada';
// Status berasingan. Rekod lama hanya ada status gabungan (SAS, AUTHOR), jadi status itu digunakan bagi setiap bahagian.
function status_(x) {
  const p = perlu_(x.code, x.guna), lama = { gritt: x.sas, sc: x.sas, sdg: x.author, bai: x.author }, o = {};
  KUNCI_.forEach(k => { const v = x[k] && x[k] !== 'Tiada' ? x[k] : lama[k]; o[k] = k === 'bai' && !x.guna ? '' : !p[k] ? 'Tiada' : v === 'Tiada' ? '' : v; });
  return o;
}

function findRow_(sh, code) {
  const n = sh.getLastRow() - AI_FIRST + 1;
  if (n < 1) return -1;
  const codes = sh.getRange(AI_FIRST, 1, n, 1).getDisplayValues().map(r => cl(r[0]).replace(/\s/g, '').toUpperCase());
  const i = codes.indexOf(code);
  return i < 0 ? -1 : AI_FIRST + i;
}

// ---- Ayat item 13 standard (format Advisory Note CAD): satu ayat bagi GRITT, SDG dan AI. ----
const SDG_ = {1:'Tiada Kemiskinan',2:'Sifar Kelaparan',3:'Kesihatan Baik dan Kesejahteraan',4:'Pendidikan Berkualiti',5:'Kesaksamaan Gender',6:'Air Bersih dan Sanitasi',7:'Tenaga Mampu Milik dan Bersih',8:'Pekerjaan yang Wajar dan Pertumbuhan Ekonomi',9:'Industri, Inovasi dan Infrastruktur',10:'Mengurangkan Ketidaksamaan',11:'Bandar dan Komuniti Mampan',12:'Penggunaan dan Pengeluaran Bertanggungjawab',13:'Tindakan Iklim',14:'Kehidupan di Bawah Air',15:'Kehidupan di Darat',16:'Keamanan, Keadilan dan Institusi Kukuh',17:'Perkongsian untuk Matlamat'};
let MAP_ = null;
function mapping_() {
  if (MAP_) return MAP_;
  const sh = SpreadsheetApp.openById('1qBmKwnmS513sjjd0M4L9mQ-heDuJLXUL9BaZWEKTyKc').getSheetByName(TAB);
  const v = sh.getRange(5, 1, sh.getLastRow() - 4, 26).getDisplayValues();
  MAP_ = {}; let cur = null;
  v.forEach(r => {
    const code = cl(r[2]).replace(/\s/g, '').toUpperCase();
    if (code) { cur = []; MAP_[code] = cur; }
    const clo = cl(r[6]);
    if (!cur || !clo) return;
    cur.push({ n: clo.replace(/CLO\s*/i, 'CLO'), sdg: cl(r[14]), sc: cl(r[15]).replace(/\s/g, ''), gr: cl(r[22]), asm: cl(r[24]).replace(/\s*\/\s*/g, ', ').replace(/[,\s]+$/, '') });
  });
  return MAP_;
}
const senarai_ = a => a.length < 2 ? a.join('') : a.slice(0, -1).join(', ') + ' dan ' + a[a.length - 1];
const listEn_ = a => a.length < 2 ? a.join('') : a.slice(0, -1).join(', ') + ' and ' + a[a.length - 1];
const kecil_ = w => /^[A-Z0-9]{2,}$/.test(w) ? w : w.toLowerCase();  // kekalkan akronim seperti PBL
// Ayat GRITT: daripada pemetaan kursus (GRITT sudah dinyatakan dalam silibus), sama untuk semua penyelaras.
function ayatGritt_(code) {
  return (mapping_()[code] || []).filter(c => c.gr).map(c => {
    const m = c.gr.match(/^([A-Z]{1,2}\d+)\s*[-\u2013]?\s*(.*)$/);
    const kod = m ? m[1] : c.gr, nilai = m && m[2] ? m[2] : '';
    const akt = c.asm ? c.asm.split(/\s*,\s*/).filter(Boolean).map(z => z.split(/\s+/).map(kecil_).join(' ')) : [];
    return 'This course implements the GRITT core value ' + (nilai ? nilai + ' (' + kod + ')' : kod) + ' through ' + c.n + (akt.length ? ', in the ' + listEn_(akt) : '') + '.';
  }).join('\n');
}
// Ayat AI: hanya jika AI = Ya dan huraian diisi. Nama alat AI diambil daripada huraian bahagian aktiviti individu,
// aktiviti berkumpulan dan penilaian sahaja (alat yang pelajar guna sendiri). Bahan pembelajaran disebut secara umum.
const ALAT_ = ['ChatGPT', 'Gemini', 'Microsoft Copilot', 'GitHub Copilot', 'Copilot', 'Claude', 'Perplexity', 'DeepSeek', 'Grammarly', 'QuillBot',
  'Canva AI', 'Canva Magic', 'Midjourney', 'DALL-E', 'Stable Diffusion', 'Attention Insight', 'Figma AI', 'Uizard', 'Galileo AI', 'Visily',
  'Notably', 'Otter.ai', 'Whisper', 'Teachable Machine', 'Gamma', 'Napkin AI', 'Cursor', 'Codeium', 'Tabnine', 'Bard', 'NotebookLM', 'Poe',
  'Wolfram Alpha', 'Photomath', 'Mathway', 'Packet Tracer AI', 'Power BI Copilot', 'Tableau AI', 'Lovable', 'Bolt', 'Replit AI', 'v0'];
function alatAi_(teks) {
  const jumpa = [];
  ALAT_.forEach(n => {
    const re = new RegExp('(^|[^A-Za-z])' + n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?![A-Za-z])', 'i');
    if (re.test(teks) && !jumpa.some(j => j.toLowerCase().includes(n.toLowerCase()))) jumpa.push(n);
  });
  return jumpa;
}
function bahagianAktiviti_(x) {
  const h = String(x.hur || '');
  const lab = /(Learning Materials|Bahan Pembelajaran|Individual Activities|Aktiviti Individu|Group Activities|Aktiviti Berkumpulan|Assessment|Penilaian)\s*:/gi;
  const m = [...h.matchAll(lab)];
  if (!m.length) return h.split(/(?<=[.!?])\s+/).filter(z => !/bahan pembelajaran|learning material|nota|slaid|kuliah/i.test(z)).join(' ');
  const ambil = { individual: x.ind, 'aktiviti individu': x.ind, group: x.grp, 'aktiviti berkumpulan': x.grp, assessment: x.asm, penilaian: x.asm };
  return m.map((k, i) => {
    const nama = k[1].toLowerCase().replace(' activities', '');
    return ambil[nama] === 'Ya' ? h.slice(k.index + k[0].length, i + 1 < m.length ? m[i + 1].index : h.length) : '';
  }).join(' ');
}
function ayatAi_(x) {
  if (x.guna === 'Tidak') return 'This course does not incorporate AI tools in its learning materials, activities or assessment.';
  if (x.guna !== 'Ya' || !x.hur) return '';
  const t = [['ind', 'individual activities'], ['grp', 'group activities'], ['asm', 'assessment']].filter(y => x[y[0]] === 'Ya').map(y => y[1]);
  const lm = x.lm === 'Ya' ? 'exposed to various uses of AI tools in this field through the learning materials.' : '';
  const dek = ' Students must declare their use of AI in submitted work.';
  if (!t.length) return lm ? 'Students are ' + lm + dek : '';
  const a = alatAi_(bahagianAktiviti_(x));
  return 'This course will require students to use ' + (a.length ? 'AI tools such as ' + listEn_(a) : 'AI tools') + ' in ' + listEn_(t) + '.' + (lm ? ' Students are also ' + lm : '') + dek;
}

// Ayat AI yang digunakan: suntingan penyelaras jika ada, jika tidak ayat standard.
function ayatAiGuna_(x) { return x.guna === 'Ya' ? (x.aye || ayatAi_(x)) : ayatAi_(x); }

// Isi lajur P (ayat GRITT) untuk semua kursus dan Q (ayat AI) untuk kursus yang sudah isytihar. Jalankan dari editor bila perlu.
function isiAyatItem13() {
  const sh = SpreadsheetApp.openById(AI_ID).getSheetByName(AI_TAB);
  hdr_(sh);
  const L = rows_(sh);
  L.forEach(x => sh.getRange(x.row, 16, 1, 2).setValues([[ayatGritt_(x.code), ayatAiGuna_(x)]]));
  return L.filter(x => ayatGritt_(x.code)).length + ' / ' + L.length + ' kursus ada ayat GRITT';
}
function hdr_(sh) {
  if (cl(sh.getRange(AI_FIRST - 1, 16).getDisplayValue()) !== 'Ayat GRITT item 13') {
    sh.getRange(AI_FIRST - 1, 10).copyTo(sh.getRange(AI_FIRST - 1, 16, 1, 2), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(AI_FIRST - 1, 16, 1, 2).setValues([['Ayat GRITT item 13', 'Ayat AI item 13']]);
  }
  if (cl(sh.getRange(AI_FIRST - 1, 18).getDisplayValue()) !== 'Ayat AI disunting penyelaras') {
    sh.getRange(AI_FIRST - 1, 10).copyTo(sh.getRange(AI_FIRST - 1, 18), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(AI_FIRST - 1, 18).setValue('Ayat AI disunting penyelaras');
  }
  if (cl(sh.getRange(AI_FIRST - 1, 19).getDisplayValue()) !== 'GRITT dalam SAS') {
    sh.getRange(AI_FIRST - 1, 10).copyTo(sh.getRange(AI_FIRST - 1, 19, 1, 4), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(AI_FIRST - 1, 19, 1, 4).setValues([['GRITT dalam SAS', 'SC dalam SAS', 'Bukti SDG dalam AUTHOR', 'Bukti AI dalam AUTHOR']]);
  }
  if (cl(sh.getRange(AI_FIRST - 1, 23).getDisplayValue()) !== 'Fail Lesson Plan') {
    sh.getRange(AI_FIRST - 1, 10).copyTo(sh.getRange(AI_FIRST - 1, 23, 1, 2), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(AI_FIRST - 1, 23, 1, 2).setValues([['Fail Lesson Plan', 'Nama fail Lesson Plan']]);
  }
}

// Semester kursus ditawarkan (Cuja, 29 Dis): Ethics = Sem Khas; IUXD dan kursus tanpa penyelaras = Sem 2; yang lain Sem 1.
const SEM2_ = ['DAT10203', 'DAT11203', 'DAT11503', 'DAT10803', 'DAT21603', 'DAT22003', 'DAT21703', 'DAT22503', 'DAT22103', 'DAT22203', 'DAT22303', 'DAT22104'];
const semKursus_ = code => code === 'DAT10003' ? 'Sem Khas' : code === 'DAT30108' ? 'Semester Latihan Industri' : SEM2_.includes(code) ? 'Sem 2' : 'Sem 1';
function shell_(title, body, sem) {
  return HtmlService.createHtmlOutput('<!DOCTYPE html><html lang="ms"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>' + esc(title) + '</title><style>' + CSS_ + '</style></head><body><header><div class="w"><b>Pengisytiharan · Kursus DAT</b><span>' + esc(sem || 'Sem 1 2026/2027') + '</span></div></header><main class="w">' + body + '</main></body></html>')
    .setTitle(title).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function aiPage_(raw, intro) {
  const want = cl(raw).replace(/\s/g, '').toUpperCase();
  const em = uthmEmail_();
  let back = '<p><a href="' + PAGE + '#isytihar" target="_top">Kembali ke halaman pemetaan</a></p>';
  if (!em) return shell_('Pengisytiharan', '<h1>Log masuk akaun UTHM</h1><p>Borang ini hanya untuk akaun Google UTHM. Log masuk dengan e-mel @uthm.edu.my dan buka pautan ini semula.</p>' + back);
  const sh = SpreadsheetApp.openById(AI_ID).getSheetByName(AI_TAB);
  const all = rows_(sh);
  const mine = all.filter(x => canEdit_(x, em));
  const ownRows = all.filter(x => x.emails.includes(em));
  const own = ownRows.map(x => x.code);
  back = '<p id="backp"' + (hantar_(ownRows) ? '' : ' hidden') + '><a id="back" class="btn" style="display:inline-block;text-decoration:none" href="' + backUrl_(ownRows, em) + '" target="_top">' + (own.length ? 'Lihat pemetaan kursus saya' : 'Ke halaman pemetaan') + '</a></p>';
  // Dari pop-up halaman pemetaan: jika semua kursus sendiri sudah diisytihar, tidak perlu isi semula.
  if (intro && ownRows.length && ownRows.every(done_)) return shell_('Pengisytiharan', '<h1>Anda sudah membuat pengisytiharan</h1><p>Rekod pengisytiharan bagi ' + ownRows.map(x => '<b>' + x.code + '</b> ' + esc(x.name)).join(', ') + ' sudah ada. ' + (ownRows.every(x => x.lpf) ? 'Anda tidak perlu mengisytihar semula.</p>' : 'Jawapan anda tidak perlu diisi semula, tetapi Lesson Plan belum dimuat naik.</p>' + lpBelum_(ownRows)) + (ownRows.some(belum_) ? '<p class="mute">Masih ada tugas berstatus Belum. Buka semula borang dari tab Pengisytiharan selepas tugas itu siap.</p>' : '') + back);
  if (!mine.length) return shell_('Pengisytiharan', '<h1>Tiada kursus untuk e-mel ini</h1><p>Anda log masuk sebagai ' + esc(em) + ', tetapi e-mel ini tidak tersenarai sebagai penyelaras mana-mana kursus DAT untuk Sem 1 2026/2027. Jika anda penyelaras kursus, hubungi Ketua Program DAT.</p>' + back);
  let a = want ? mine.find(x => x.code === want) : (mine.length === 1 ? mine[0] : null);
  if (want && !a) return shell_('Pengisytiharan', '<h1>' + esc(want) + '</h1><p>Anda tidak tersenarai sebagai penyelaras kursus ini. Hubungi Ketua Program DAT jika ini tidak betul.</p>' + back);
  if (!a) {
    const list = mine.map(x => '<li><a href="' + ScriptApp.getService().getUrl() + '?isytihar=1&code=' + x.code + '" target="_top"><b>' + x.code + '</b> ' + esc(x.name) + '</a> <span class="mute">' + '(AI: ' + esc(x.guna || 'belum') + ' · SAS: ' + esc(x.sas || 'belum') + ' · AUTHOR: ' + esc(x.author || 'belum') + ' · Lesson Plan: ' + esc(x.lp || 'belum') + ')' + '</span></li>').join('');
    return shell_('Pengisytiharan', navWeb_(ownRows, em) + '<h1>Kursus anda</h1>' + (KP.includes(em) ? kpBtn_() : '') + '<p class="mute">Anda log masuk sebagai ' + esc(em) + '. Pilih kursus untuk isytihar penggunaan AI dan status tugas.</p><ul class="list">' + list + '</ul>' + back);
  }
  const code = a.code, pl = perlu_(code, a.guna), ss = status_(a);
  const yn = ['Ya', 'Tidak'];
  const seg = (name, val, label, opts) => '<div class="seg" role="radiogroup" aria-label="' + esc(label) + '">' + (opts || yn).map((y, i) => '<input type="radio" id="' + name + i + '" name="' + name + '" value="' + y + '"' + (val === y ? ' checked' : '') + '><label for="' + name + i + '">' + y + '</label>').join('') + '</div>';
  const tabs = [['lm', 'Learning Materials', 'Nota, slaid atau bahan PdP'], ['ind', 'Individual Activities', 'Lab sheet, tugasan individu'], ['grp', 'Group Activities', 'Projek atau aktiviti berkumpulan'], ['asm', 'Assessment', 'Penilaian, rubrik']];
  const st = a.tarikh ? 'Kali terakhir dikemas kini: ' + esc(a.tarikh) + (a.oleh ? ' oleh ' + esc(a.oleh) : '') + '. Anda boleh ubah dan hantar semula.' : (a.guna ? 'Sudah diisi. Anda boleh ubah dan hantar semula.' : 'Belum diisytihar.');
  const body = navWeb_(ownRows, em) + '<p class="code">' + esc(code) + '</p><h1>' + esc(a.name) + '</h1>' +
    '<p>Isytihar penggunaan AI dalam PdP kursus ini (Advisory Note CAD) dan status tugas SAS, AUTHOR dan Lesson Plan, serta muat naik Lesson Plan yang telah dikemas kini (wajib). Pilih Ya pada tab AUTHOR yang ada bukti aktiviti AI, dan huraikan aktiviti itu secara ringkas.</p>' +
    '<p class="mute">' + st + '<br>Anda log masuk sebagai ' + esc(em) + '. E-mel ini direkod bersama pengisytiharan.</p>' +
    '<form id="f" novalidate><div class="row"><div><label class="f" for="pen">Nama penyelaras</label><input type="text" id="pen" maxlength="120" value="' + esc(a.pen) + '" placeholder="Nama penuh penyelaras kursus"></div>' +
    '<div><span class="f">Kursus ini guna AI dalam PdP?</span>' + seg('guna', a.guna, 'Guna AI') + '</div></div>' +
    '<div id="ya"' + (a.guna === 'Ya' ? '' : ' hidden') + '><p class="f">Tab AUTHOR yang ada bukti aktiviti AI</p><div class="row">' +
    tabs.map(t => '<div class="tq"><b>' + t[1] + '</b><span class="mute">' + t[2] + '</span>' + seg('t_' + t[0], a[t[0]], t[1]) + '</div>').join('') + '</div>' +
    '<label class="f" for="hur">Huraian aktiviti AI</label><textarea id="hur" maxlength="1500" placeholder="Contoh: Dalam Lab 9, pelajar menggunakan plugin AI Attention Insight dalam Figma untuk menilai reka bentuk skrin.">' + esc(a.hur) + '</textarea><p class="mute" id="hs" style="margin:4px 0">Huraian disimpan secara automatik.</p></div>' +
    '<h2 class="h2">Ayat item 13 (standard)</h2><p class="mute">Dalam Bahasa Inggeris, format Advisory Note CAD. Salin dan tampal ke item 13 silibus dan Lesson Plan. Ayat SC dan SDG sedia ada dalam silibus tidak berubah.</p>' +
    '<label class="f" for="ayg">Ayat GRITT (daripada pemetaan kursus)</label><p class="mute" style="margin:0 0 6px">Tampal ayat GRITT ini di bawah kod GRITT dalam item 13 Lesson Plan.</p><textarea id="ayg" class="ayat" readonly rows="3">' + esc(ayatGritt_(code) || 'Tiada GRITT dipetakan untuk kursus ini.') + '</textarea><p><button class="btn2 salin" type="button" data-t="ayg">Salin ayat GRITT</button> <span class="mute sm"></span></p>' +
    '<label class="f" for="aya">Ayat AI (daripada pengisytiharan anda)</label><p class="mute" style="margin:0 0 6px">Jika kursus guna AI, ayat ini dijana daripada huraian anda. Anda boleh membaikinya dalam kotak ini, kemudian tekan Simpan ayat AI. Jika kursus tidak guna AI, ayat standard yang sama disediakan untuk semua kursus. Tampal ayat ini di bahagian paling bawah item 13 Lesson Plan.</p><textarea id="aya" class="ayat sunting" rows="5" maxlength="1500" data-e="' + (a.guna === 'Ya' && a.aye ? 1 : 0) + '">' + esc(ayatAiGuna_(a)) + '</textarea><p class="mute" id="as" role="status" aria-live="polite" style="margin:4px 0 8px"></p>' +
    '<p class="bt"><button class="btn2" type="button" id="simpanAyat">Simpan ayat AI</button> <button class="btn2 salin" type="button" data-t="aya">Salin ayat AI</button> <button class="btn2" type="button" id="asalAyat">Guna semula ayat standard</button> <span class="mute sm"></span></p>' +
    '<h2 class="h2">Status tugas penyelaras</h2><p class="mute">Nyatakan sama ada anda sudah melaksanakan setiap tugas bagi kursus ini (arahan Timbalan Dekan Akademik). Pilih Belum jika belum siap, dan kemas kini semula selepas siap.</p><div class="row">' +
    [['s_gritt', 'GRITT dalam SAS', 'GRITT ditanda Yes pada penilaian yang dipetakan', ss.gritt, pl.gritt], ['s_sc', 'SC dalam SAS', 'SC ditanda Yes pada penilaian yang dipetakan', ss.sc, pl.sc],
      ['s_sdg', 'Bukti SDG dalam AUTHOR', 'Bukti aktiviti SDG dimuat naik', ss.sdg, pl.sdg], ['s_bai', 'Bukti AI dalam AUTHOR', 'Bukti aktiviti AI dimuat naik', ss.bai, true], ['s_lp', 'Lesson Plan item 13', 'Ayat GRITT dan ayat AI (di atas) telah ditambah dalam item 13', a.lp, true]]
      .map(t => '<div class="tq"' + (t[0] === 's_bai' ? ' id="bx"' + (a.guna === 'Ya' ? '' : ' hidden') : '') + '><b>' + t[1] + '</b><span class="mute">' + t[2] + '</span>' + (t[4] ? seg(t[0], t[3], t[1], ['Sudah', 'Belum']) : '<b class="mute">Tiada dalam pemetaan kursus ini</b>') + '</div>').join('') + '</div>' +
    '<div id="lpx" class="tq" style="margin:0 0 14px;background:#fff6d6;border:2px solid var(--gold)"><b>Wajib: muat naik Lesson Plan yang telah dikemas kini</b><span style="display:block;margin:4px 0 6px">Pastikan ayat GRITT dan ayat AI (di atas) sudah ditampal dalam item 13. Sebaiknya muat naik Lesson Plan yang sudah ada tandatangan mantan ketua jabatan. Fail ini untuk simpanan Ketua Program.</span><span class="mute">PDF, Word atau Excel, maksimum 10 MB. Jika belum siap, pilih Belum dahulu, kemudian buka semula borang ini untuk memuat naiknya.</span>' +
    '<input type="file" id="lpf" aria-label="Fail Lesson Plan" accept=".pdf,.doc,.docx,.xls,.xlsx" data-ada="' + (a.lpf ? 1 : 0) + '"><p id="lps" class="mute" role="status" aria-live="polite" style="margin:8px 0 0">' + (a.lpf ? 'Sudah dimuat naik: ' + esc(a.lpn) + '. Pilih fail baharu jika mahu menggantikannya.' : 'Belum ada fail.') + '</p></div>' +
    '<p><button class="btn btnH" type="submit">Hantar pengisytiharan</button></p>' + (hantar_(ownRows) ? '' : '<p class="mute">Tekan Hantar pengisytiharan untuk menyimpan. Selepas itu anda boleh melihat pemetaan kursus.</p>') + '<p id="m" class="msg" role="status" aria-live="polite"></p></form>' + back +
    (mine.length > 1 ? '<p><a href="' + ScriptApp.getService().getUrl() + '?isytihar=1" target="_top">Lihat semua kursus anda</a></p>' : '') + (KP.includes(em) ? kpBtn_() : '') + '<script>' + genJs_() + JS_.replace(/__CODE__/g, code) + '</script>';
  return shell_('Pengisytiharan ' + code, body, semKursus_(code));
}

// Barisan butang seperti menu di halaman web. Disembunyikan sehingga penyelaras menghantar pengisytiharan pertama.
const TAB_WEB_ = [['pemetaan', 'Pemetaan kursus'], ['', 'Pengisytiharan'], ['sas', 'SAS'], ['lesson-plan', 'Lesson Plan item 13'], ['author', 'AUTHOR'], ['video', 'Video'], ['semak', 'Ringkasan tugas']];
function navWeb_(ownRows, em) {
  const u = backUrl_(ownRows, em), asas = u.split('#')[0];
  return '<nav id="backTop" class="mn" aria-label="Menu halaman"' + (hantar_(ownRows) ? '' : ' hidden') + '>' + TAB_WEB_.map(t => t[0] ? '<a data-h="' + t[0] + '" href="' + (t[0] === 'pemetaan' ? u : asas + '#' + t[0]) + '" target="_top">' + t[1] + '</a>' : '<a class="on" aria-current="page" href="' + ScriptApp.getService().getUrl() + '?isytihar=1" target="_top">' + t[1] + '</a>').join('') + '</nav>';
}

// ---- Ringkasan KP: status setiap kursus, hanya untuk e-mel dalam KP. ----
const kpBtn_ = () => '<p><a class="btn2" style="display:inline-block;text-decoration:none" href="' + ScriptApp.getService().getUrl() + '?isytihar=1&ringkasan=1" target="_top">Ringkasan KP</a></p>';
function ringkasanPage_() {
  const em = uthmEmail_();
  const back = '<p><a href="' + PAGE + '#isytihar" target="_top">Kembali ke halaman pemetaan</a></p>';
  if (!em || !KP.includes(em)) return shell_('Ringkasan KP', '<h1>Ringkasan KP</h1><p>' + (em ? 'Halaman ini hanya untuk Ketua Program DAT.' : 'Log masuk dengan akaun Google Ketua Program (@uthm.edu.my) dan buka pautan ini semula.') + '</p>' + back);
  const all = rows_(SpreadsheetApp.openById(AI_ID).getSheetByName(AI_TAB)), url = ScriptApp.getService().getUrl();
  const kod = (c, k) => [...new Set((mapping_()[c] || []).map(z => k === 'gr' ? (z.gr.match(/^[A-Z]{1,2}\d+/) || [z.gr])[0] : z[k]).filter(Boolean))].join(', ');
  const pil = (v, n, d) => '<td data-l="' + n + '" data-v="' + (v || 'Kosong') + '"><span class="p p' + (v || 'Kosong') + '">' + (v || 'Belum isi') + '</span>' + (d && v !== 'Tiada' ? '<small>' + esc(d) + '</small>' : '') + '</td>';
  const sem = [...new Set(all.map(x => semKursus_(x.code)))].sort();
  const tr = all.map(x => {
    const d = done_(x), s = d ? status_(x) : { gritt: '', sc: '', sdg: '', bai: '' }, p = perlu_(x.code, x.guna);
    if (!d) ['gritt', 'sc', 'sdg'].forEach(k => { if (!p[k]) s[k] = 'Tiada'; });
    const lagi = d && [s.gritt, s.sc, s.sdg, s.bai, x.lp].some(z => z !== 'Sudah' && z !== 'Tiada');
    return '<tr data-s="' + esc(semKursus_(x.code)) + '" data-k="' + (!d ? 'belum' : lagi ? 'separuh' : 'siap') + '"><th scope="row"><a href="' + url + '?isytihar=1&code=' + x.code + '" target="_top">' + x.code + '</a><span>' + esc(x.name) + '</span><small>' + esc(semKursus_(x.code)) + ' · ' + esc(x.pen || 'Tiada penyelaras') + '</small></th>' +
      '<td data-l="Isytihar" data-v="' + (d ? 'Sudah' : 'Kosong') + '"><span class="p p' + (d ? 'Sudah' : 'Belum') + '">' + (d ? 'Sudah' : 'Belum') + '</span>' + (d && x.tarikh ? '<small>' + esc(x.tarikh) + '</small>' : '') + '</td>' +
      pil(s.gritt, 'GRITT', kod(x.code, 'gr')) + pil(s.sc, 'SC', kod(x.code, 'sc')) + pil(s.sdg, 'SDG', kod(x.code, 'sdg')) + pil(s.bai, 'AI') + pil(d ? x.lp : '', 'Lesson Plan') +
      '<td data-l="Pautan bukti">' + (/^https:\/\//.test(x.lpf) ? '<a href="' + esc(x.lpf) + '" target="_blank" rel="noopener">Buka Lesson Plan</a><small>' + esc(x.lpn) + '</small>' : '<span class="mute">Belum ada fail</span>') + '</td></tr>';
  }).join('');
  let fol;
  try { fol = '<p><a href="https://drive.google.com/drive/folders/' + folderLp_() + '" target="_blank" rel="noopener">Buka folder semua Lesson Plan</a></p>'; }
  catch (err) {
    let izin = '';
    try { izin = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL).getAuthorizationUrl() || ''; } catch (e2) {}
    fol = '<p class="msg err">Folder Lesson Plan belum boleh digunakan. ' + (izin ? '<a href="' + esc(izin) + '" target="_top">Beri kebenaran simpan fail</a>' : esc(err && err.message || err)) + '</p>';
  }
  const body = '<style>.w{max-width:1180px}.kad{display:grid;grid-template-columns:repeat(auto-fit,minmax(130px,1fr));gap:10px;margin:14px 0}.kad div{background:#fff;border:1px solid var(--line);border-radius:12px;padding:12px 14px}.kad b{display:block;font-size:26px;color:var(--navy);line-height:1.2}.kad span{font-size:14px;color:var(--mute)}' +
    '.tap{display:flex;flex-wrap:wrap;gap:12px;margin:0 0 12px}.tap select{font:inherit;padding:10px 12px;min-height:44px;border:1.5px solid var(--line);border-radius:10px;background:#fff;max-width:100%}.tap label{font-weight:600;display:grid;gap:4px}' +
    'table{width:100%;border-collapse:collapse;background:#fff;border:1px solid var(--line)}th,td{padding:10px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top;font-size:15px}thead th{background:var(--navy);color:#fff;position:sticky;top:0}tbody th{font-weight:400;min-width:200px}tbody th a{font-weight:700}tbody th span,td small,th small{display:block}small{color:var(--mute);font-size:13px;margin-top:3px}' +
    '.p{display:inline-block;padding:2px 10px;border-radius:99px;font-weight:600;font-size:14px;white-space:nowrap}.pSudah{background:#dff3e8;color:#0f5a39}.pBelum{background:#fde4e1;color:#96130c}.pTiada{background:#e9edf4;color:#45526a}.pKosong{background:#fff;color:#45526a;box-shadow:inset 0 0 0 1px #b9c4d6}' +
    '@media(max-width:800px){thead{display:none}table,tbody,tr,th,td{display:block;border:0}table{background:none}tr{background:#fff;border:1px solid var(--line);border-radius:12px;margin-bottom:12px;padding:10px 12px}tbody th,td{padding:6px 0}td{display:grid;grid-template-columns:110px auto 1fr;gap:8px;align-items:center}td::before{content:attr(data-l);font-weight:600}td small{margin:0}}</style>' +
    navWeb_(all.filter(x => x.emails.includes(em)), em) + '<h1>Ringkasan KP</h1><p>Status setiap kursus ialah pengakuan penyelaras. Lesson Plan yang dimuat naik boleh dibuka dalam lajur Pautan bukti.</p>' +
    '<div class="tap"><label>Semester<select id="fs"><option value="">Semua semester</option>' + sem.map(s => '<option>' + esc(s) + '</option>').join('') + '</select></label><label>Tunjukkan<select id="fk"><option value="">Semua kursus</option><option value="belum">Belum isytihar</option><option value="separuh">Sudah isytihar, tugas belum siap</option><option value="siap">Semua siap</option></select></label></div>' +
    '<div class="kad" id="kad" aria-live="polite"></div><table><thead><tr>' + ['Kursus', 'Isytihar', 'GRITT dalam SAS', 'SC dalam SAS', 'Bukti SDG', 'Bukti AI', 'Lesson Plan', 'Pautan bukti'].map(h => '<th scope="col">' + h + '</th>').join('') + '</tr></thead><tbody>' + tr + '</tbody></table><p id="tk" hidden>Tiada kursus dalam pilihan ini.</p>' +
    '<p><b>Tiada</b>: tidak dipetakan, atau kursus tidak menggunakan AI. <b>Belum isi</b>: penyelaras belum menghantar pengisytiharan.</p><p><a href="https://docs.google.com/spreadsheets/d/' + AI_ID + '/edit" target="_blank" rel="noopener">Buka rekod penuh dalam Google Sheet</a></p>' + fol + back +
    '<script>(function(){var R=[].slice.call(document.querySelectorAll("tbody tr")),s=document.getElementById("fs"),k=document.getElementById("fk");function u(){var n=0,S=R.filter(function(r){return !s.value||r.getAttribute("data-s")===s.value});R.forEach(function(r){var o=S.indexOf(r)>=0&&(!k.value||r.getAttribute("data-k")===k.value);r.hidden=!o;if(o)n++});document.getElementById("tk").hidden=n>0;document.getElementById("kad").innerHTML=["Isytihar","GRITT","SC","SDG","AI","Lesson Plan"].map(function(l){var y=0,t=0;S.forEach(function(r){var v=r.querySelector("td[data-l=\'"+l+"\']").getAttribute("data-v");if(v!=="Tiada")t++;if(v==="Sudah")y++});return "<div><b>"+y+" / "+t+"</b><span>"+(l==="Isytihar"?"Sudah isytihar":l+" sudah")+"</span></div>"}).join("")}s.onchange=k.onchange=u;u()})()</script>';
  return shell_('Ringkasan KP', body);
}

// Teks yang bermula dengan = + - @ disimpan sebagai teks biasa, bukan formula.
function safe_(s, max) {
  s = String(s == null ? '' : s).replace(/\r\n?/g, '\n').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// Fungsi penjana ayat AI yang sama dihantar ke pelayar supaya ayat dikemas kini terus semasa menaip.
function genJs_() {
  return 'var ALAT_=' + JSON.stringify(ALAT_) + ';var listEn_=' + listEn_.toString() + ';' +
    alatAi_.toString() + bahagianAktiviti_.toString() + ayatAi_.toString();
}
// Simpan huraian sahaja (lajur I) secara automatik selepas penyelaras berhenti menaip, dan kemas kini ayat AI (lajur Q).
function simpanHuraian(d) {
  const em = uthmEmail_();
  if (!em) return { ok: false, error: 'Sila log masuk dengan akaun Google UTHM.' };
  d = d || {};
  const code = cl(d.code).replace(/\s/g, '').toUpperCase();
  if (!/^DAT\d{5}$/.test(code)) return { ok: false, error: 'Kod kursus tidak sah.' };
  const hur = safe_(d.hur, 1500);
  if (hur.length < 10) return { ok: false, error: 'Huraian terlalu pendek untuk disimpan.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.openById(AI_ID).getSheetByName(AI_TAB);
    const x = rows_(sh).find(r => r.code === code);
    if (!x) return { ok: false, error: 'Kursus ini tiada dalam senarai pengisytiharan AI.' };
    if (!canEdit_(x, em)) return { ok: false, error: 'Anda tidak tersenarai sebagai penyelaras kursus ini.' };
    const tarikh = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'd/M/yyyy HH:mm');
    sh.getRange(x.row, 9, 1, 2).setValues([[hur, tarikh]]);
    sh.getRange(x.row, 12).setValue(em);
    const y = rows_(sh).find(r => r.code === code);
    sh.getRange(x.row, 17).setValue(y.aye || ayatAi_(y));
    return { ok: true, tarikh };
  } finally {
    lock.releaseLock();
  }
}
// Simpan ayat AI yang disunting penyelaras (lajur R, dan Q ikut R). Ayat kosong = kembali kepada ayat standard.
function simpanAyatAi(d) {
  const em = uthmEmail_();
  if (!em) return { ok: false, error: 'Sila log masuk dengan akaun Google UTHM.' };
  d = d || {};
  const code = cl(d.code).replace(/\s/g, '').toUpperCase();
  if (!/^DAT\d{5}$/.test(code)) return { ok: false, error: 'Kod kursus tidak sah.' };
  const aye = safe_(d.aye, 1500);
  if (aye && aye.length < 20) return { ok: false, error: 'Ayat terlalu pendek untuk disimpan.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.openById(AI_ID).getSheetByName(AI_TAB);
    const x = rows_(sh).find(r => r.code === code);
    if (!x) return { ok: false, error: 'Kursus ini tiada dalam senarai pengisytiharan AI.' };
    if (!canEdit_(x, em)) return { ok: false, error: 'Anda tidak tersenarai sebagai penyelaras kursus ini.' };
    hdr_(sh);
    const tarikh = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'd/M/yyyy HH:mm');
    sh.getRange(x.row, 17, 1, 2).setValues([[aye || ayatAi_(x), aye]]);
    sh.getRange(x.row, 10).setValue(tarikh);
    sh.getRange(x.row, 12).setValue(em);
    return { ok: true, tarikh };
  } finally {
    lock.releaseLock();
  }
}
// Muat naik fail Lesson Plan ke folder Drive KP (peribadi), dan simpan pautannya dalam lajur W dan X.
const LP_JENIS_ = { pdf: 'application/pdf', doc: 'application/msword', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', xls: 'application/vnd.ms-excel', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
function folderLp_() {
  const ps = PropertiesService.getScriptProperties();
  let id = ps.getProperty('LP_FOLDER');
  if (!id) {
    id = Drive.Files.create({ name: 'Lesson Plan DAT - muat naik penyelaras', mimeType: 'application/vnd.google-apps.folder' }, null, { fields: 'id' }).id;
    ps.setProperty('LP_FOLDER', id);
  }
  return id;
}
function muatNaikLp(d) {
  const em = uthmEmail_();
  if (!em) return { ok: false, error: 'Sila log masuk dengan akaun Google UTHM.' };
  d = d || {};
  const code = cl(d.code).replace(/\s/g, '').toUpperCase();
  if (!/^DAT\d{5}$/.test(code)) return { ok: false, error: 'Kod kursus tidak sah.' };
  const nama = cl(d.nama).replace(/[\\/:*?"<>|]/g, '-').slice(-120), ext = (nama.match(/\.([a-z]+)$/i) || ['', ''])[1].toLowerCase();
  if (!LP_JENIS_[ext]) return { ok: false, error: 'Fail mesti PDF, Word atau Excel.' };
  const b64 = String(d.b64 || '');
  if (!b64) return { ok: false, error: 'Fail kosong.' };
  if (b64.length > 14000000) return { ok: false, error: 'Fail melebihi 10 MB.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.openById(AI_ID).getSheetByName(AI_TAB);
    const x = rows_(sh).find(r => r.code === code);
    if (!x) return { ok: false, error: 'Kursus ini tiada dalam senarai pengisytiharan AI.' };
    if (!canEdit_(x, em)) return { ok: false, error: 'Anda tidak tersenarai sebagai penyelaras kursus ini.' };
    hdr_(sh);
    const now = new Date(), tarikh = Utilities.formatDate(now, 'Asia/Kuala_Lumpur', 'd/M/yyyy HH:mm');
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), LP_JENIS_[ext], nama);
    const f = Drive.Files.create({ name: code + ' ' + Utilities.formatDate(now, 'Asia/Kuala_Lumpur', 'yyyy-MM-dd HHmm') + ' - ' + nama, parents: [folderLp_()] }, blob, { fields: 'id,webViewLink' });
    const label = safe_(nama + ' (' + tarikh + ')', 200);
    sh.getRange(x.row, 23, 1, 2).setValues([[f.webViewLink, label]]);
    return { ok: true, nama: label.replace(/^'/, '') };
  } finally {
    lock.releaseLock();
  }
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
  // Halaman lama hanya menghantar sas dan author; guna nilai itu bagi setiap bahagian.
  const pl = perlu_(code, guna), asal = { gritt: d.gritt == null ? d.sas : d.gritt, sc: d.sc == null ? d.sas : d.sc, sdg: d.sdg == null ? d.author : d.sdg, bai: d.bai == null ? d.author : d.bai };
  const s4 = KUNCI_.map(k => pl[k] ? sb(asal[k]) : 'Tiada');
  const st = [gabung_(s4.slice(0, 2)), gabung_(s4.slice(2)), sb(d.lp)];
  const perluFail = st[2] === 'Sudah';
  const pen = safe_(d.pen, 120);
  if (!pen) return { ok: false, error: 'Sila isi nama penyelaras.' };
  if (!guna) return { ok: false, error: 'Sila pilih Ya atau Tidak untuk Guna AI.' };
  const tabs = guna === 'Ya' ? [yn(d.lm), yn(d.ind), yn(d.grp), yn(d.asm)] : ['', '', '', ''];
  const hur = guna === 'Ya' ? safe_(d.hur, 1500) : '';
  if (guna === 'Ya' && !tabs.includes('Ya')) return { ok: false, error: 'Pilih Ya pada sekurang-kurangnya satu tab AUTHOR.' };
  if (guna === 'Ya' && hur.length < 10) return { ok: false, error: 'Sila huraikan aktiviti AI secara ringkas.' };
  if (s4.includes('') || !st[2]) return { ok: false, error: 'Sila pilih Sudah atau Belum bagi setiap status tugas.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.openById(AI_ID).getSheetByName(AI_TAB);
    const x = rows_(sh).find(r => r.code === code);
    if (!x) return { ok: false, error: 'Kursus ini tiada dalam senarai pengisytiharan AI.' };
    if (!canEdit_(x, em)) return { ok: false, error: 'Anda tidak tersenarai sebagai penyelaras kursus ini. Hubungi Ketua Program DAT.' };
    if (perluFail && !x.lpf) return { ok: false, error: 'Muat naik Lesson Plan dahulu sebelum memilih Sudah. Jika borang ini dibuka sejak tadi, muat semula halaman.' };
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
    hdr_(sh);
    const y = rows_(sh).find(r => r.code === code);
    // d.aye: ayat yang disunting ('' = ayat standard). Halaman lama yang tidak menghantar aye tidak memadam suntingan sedia ada.
    const aye = guna !== 'Ya' ? '' : (d.aye == null ? safe_(y.aye, 1500) : safe_(d.aye, 1500));
    const ayat = guna === 'Ya' ? (aye || ayatAi_(y)) : ayatAi_({ guna: guna });
    sh.getRange(row, 16, 1, 3).setValues([[ayatGritt_(code), ayat, aye]]);
    sh.getRange(row, 19, 1, 4).setValues([s4]);
    const ownRows = rows_(sh).filter(r => r.emails.includes(em));
    return { ok: true, code, tarikh, oleh: em, back: backUrl_(ownRows, em), ayat };
  } finally {
    lock.releaseLock();
  }
}

const CSS_ = [
  ':root{--navy:#0f2d5c;--navy2:#1d4a8f;--gold:#f2b705;--ink:#14213a;--mute:#4d5a70;--line:#d3dbe8;--soft:#eef2f9;--red:#b3170f;--green:#1a7a50}',
  '*{box-sizing:border-box}body{margin:0;background:#f5f7fb;color:var(--ink);font:16px/1.55 system-ui,-apple-system,Segoe UI,Roboto,sans-serif}',
  '.w{max-width:900px;margin:0 auto;padding:0 18px}header{background:linear-gradient(135deg,var(--navy),var(--navy2));color:#fff;padding:16px 0}',
  'header .w{display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap}header span{color:#dbe5f5}main.w{padding-top:18px;padding-bottom:40px}',
  'h1{font-size:28px;line-height:1.15;margin:4px 0 10px;color:var(--navy2)}.code{font-weight:700;color:var(--red);margin:0}',
  '.mn{display:flex;gap:6px;flex-wrap:wrap;margin:0 0 18px}.mn a{background:var(--navy2);color:#fff;text-decoration:none;border-radius:999px;padding:10px 16px;min-height:44px;display:flex;align-items:center;font-size:14px}.mn a:hover{background:var(--navy)}.mn a.on{background:var(--gold);color:var(--navy)}',
  '.mute{color:var(--mute);font-size:14px}form{background:#fff;border:1px solid var(--line);border-top:5px solid var(--gold);border-radius:14px;padding:18px;margin-top:14px}',
  '.row{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,200px),1fr));gap:12px;margin:12px 0}',
  '.f{display:block;font-weight:600;margin:0 0 6px}input[type=text],textarea{width:100%;font:inherit;padding:11px 12px;border:1.5px solid var(--line);border-radius:10px;min-height:46px}',
  'textarea{min-height:130px;resize:vertical}.seg{display:inline-flex;border:1.5px solid var(--line);border-radius:10px;overflow:hidden}',
  '.seg input{position:absolute;opacity:0;pointer-events:none}.seg label{padding:10px 18px;min-height:44px;display:flex;align-items:center;cursor:pointer;font-weight:600;background:#fff}',
  '.seg input:checked+label{background:var(--navy);color:#fff}.seg input:focus-visible+label,input:focus-visible,textarea:focus-visible,button:focus-visible{outline:3px solid var(--gold);outline-offset:2px}',
  '.tq{background:var(--soft);border-radius:10px;padding:12px}.tq b{display:block}.tq .mute{display:block;margin-bottom:8px}',
  '.btn{font:700 16px system-ui,sans-serif;background:var(--navy);color:#fff;border:0;border-radius:10px;padding:12px 22px;min-height:48px;cursor:pointer}.btn:disabled{opacity:.6}',
  '.btn2{font:700 15px system-ui,sans-serif;background:#fff;color:var(--navy);border:2px solid var(--navy);border-radius:10px;padding:10px 18px;min-height:44px;cursor:pointer}.ayat{background:var(--soft);min-height:90px}.ayat.sunting{background:#fff;min-height:130px}.bt{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:0 0 12px}.h2{font-size:20px;color:var(--navy2);margin:18px 0 4px}.list{padding-left:20px}.list li{margin:8px 0}.btnH{background:var(--gold);color:var(--navy);font-size:18px;padding:14px 30px;min-height:54px;box-shadow:0 4px 14px rgba(242,183,5,.45)}.btnH:hover{background:#ffc928}.msg{font-weight:600}.msg.ok{color:var(--green)}.msg.err{color:var(--red)}[hidden]{display:none!important}a{color:var(--navy2);font-weight:600}.mn a{color:#fff}.mn a.on{color:var(--navy)}'
].join('');

const JS_ = [
  "Array.prototype.forEach.call(document.querySelectorAll('.salin'),function(btn){btn.addEventListener('click',function(){var t=document.getElementById(btn.getAttribute('data-t')),s=btn.parentNode.querySelector('.sm');t.select();var ok=false;try{ok=document.execCommand('copy')}catch(e){}function d(x){s.textContent=x?'Disalin.':'Tekan Ctrl+C untuk salin.'}if(navigator.clipboard)navigator.clipboard.writeText(t.value).then(function(){d(true)},function(){d(ok)});else d(ok)})});",
  "var f=document.getElementById('f'),m=document.getElementById('m');",
  "f.addEventListener('change',function(e){if(e.target.name==='guna')document.getElementById('ya').hidden=document.getElementById('bx').hidden=e.target.value!=='Ya'});",
  "function v(n){var x=f.querySelector('input[name=\"'+n+'\"]:checked');return x?x.value:''}",
  "function err(t){m.className='msg err';m.textContent=t}",
  "var hu=document.getElementById('hur'),ay=document.getElementById('aya'),hs=document.getElementById('hs'),tm=null;",
  "function cur(){return {code:'__CODE__',guna:v('guna'),lm:v('t_lm'),ind:v('t_ind'),grp:v('t_grp'),asm:v('t_asm'),hur:hu.value.trim()}}",
  "var as=document.getElementById('as'),sb=document.getElementById('simpanAyat'),ab=document.getElementById('asalAyat'),ed=ay.getAttribute('data-e')==='1',kotor=false;",
  "function nota(t,c){as.className=c||'mute';as.textContent=t}",
  "function rupa(){var g=v('guna')==='Ya';ay.readOnly=!g;sb.disabled=!g;ab.hidden=!g||!ed;ay.placeholder=g?'Ayat akan keluar di sini selepas anda pilih tab AUTHOR dan isi huraian.':'Pilih Ya atau Tidak di atas. Ayat akan keluar di sini.'}",
  "function upd(){var g=v('guna')==='Ya';if(!g){ay.value=ayatAi_(cur());nota(ay.value?'Ayat standard bagi kursus tanpa AI. Salin dan tampal di bahagian paling bawah item 13.':'')}else{if(!ay.value)ed=false;if(!ed)ay.value=ayatAi_(cur())}rupa();if(g&&ed&&!kotor)nota('Ayat ini telah disunting. Perubahan pada huraian tidak akan mengubahnya.');else if(g&&ed)nota('Ayat belum disimpan. Tekan Simpan ayat AI.');else if(g&&!ed)nota('')}",
  "var sunt=ed?ay.value:'';ay.addEventListener('input',function(){ed=true;kotor=true;sunt=ay.value;rupa();nota('Ayat belum disimpan. Tekan Simpan ayat AI.')});",
  "f.addEventListener('change',function(e){if(e.target.name==='guna'&&e.target.value==='Ya'&&ed)ay.value=sunt});",
  "function hantarAyat(t,siap){sb.disabled=ab.disabled=true;nota('Menyimpan ayat...');google.script.run.withSuccessHandler(function(r){sb.disabled=ab.disabled=false;if(r&&r.ok){if(ay.value.trim()===t||!t){kotor=false;nota(siap+' '+r.tarikh+'.','msg ok')}else nota('Ayat belum disimpan. Tekan Simpan ayat AI.')}else nota((r&&r.error)||'Ayat belum disimpan. Cuba lagi.','msg err')}).withFailureHandler(function(){sb.disabled=ab.disabled=false;nota('Ayat belum disimpan. Semak sambungan internet.','msg err')}).simpanAyatAi({code:'__CODE__',aye:t})}",
  "sb.addEventListener('click',function(){var t=ay.value.trim();if(t.length<20)return nota('Ayat terlalu pendek untuk disimpan.','msg err');if(t===ayatAi_(cur())){ed=false;rupa();return hantarAyat('','Ayat standard disimpan pada')}ed=true;rupa();hantarAyat(t,'Ayat anda disimpan pada')});",
  "ab.addEventListener('click',function(){ed=false;kotor=false;sunt='';ay.value=ayatAi_(cur());rupa();hantarAyat('','Kembali kepada ayat standard pada')});",
  "upd();",
  "var lf=document.getElementById('lpf'),ls=document.getElementById('lps'),naik=false;function nl(t,c){ls.className=c||'mute';ls.textContent=t}",
  "lf.addEventListener('change',function(){var x=lf.files[0];if(!x)return;if(!/\\.(pdf|docx?|xlsx?)$/i.test(x.name)){lf.value='';return nl('Fail mesti PDF, Word atau Excel.','msg err')}if(x.size>10485760){lf.value='';return nl('Fail melebihi 10 MB.','msg err')}if(!x.size){lf.value='';return nl('Fail kosong.','msg err')}naik=true;lf.disabled=true;nl('Memuat naik '+x.name+'...');function gagal(t){naik=false;lf.disabled=false;lf.value='';nl(t,'msg err')}var rd=new FileReader();rd.onerror=function(){gagal('Fail tidak dapat dibaca.')};rd.onload=function(){google.script.run.withSuccessHandler(function(r){if(!r||!r.ok)return gagal((r&&r.error)||'Fail belum dimuat naik. Cuba lagi.');naik=false;lf.disabled=false;lf.setAttribute('data-ada','1');nl('Sudah dimuat naik: '+r.nama,'msg ok')}).withFailureHandler(function(){gagal('Fail belum dimuat naik. Semak sambungan internet.')}).muatNaikLp({code:'__CODE__',nama:x.name,b64:String(rd.result).split(',')[1]})};rd.readAsDataURL(x)});",
  "function simpan(){var d=cur();if(d.guna!=='Ya'||d.hur.length<10)return;hs.textContent='Menyimpan huraian...';google.script.run.withSuccessHandler(function(r){hs.textContent=r&&r.ok?'Huraian disimpan secara automatik.':((r&&r.error)||'Huraian belum disimpan.')}).withFailureHandler(function(){hs.textContent='Huraian belum disimpan. Semak sambungan internet.'}).simpanHuraian(d)}",
  "if(hu){hu.addEventListener('input',function(){upd();clearTimeout(tm);tm=setTimeout(simpan,2000)})}f.addEventListener('change',upd);",
  "f.addEventListener('submit',function(e){e.preventDefault();",
  "var d={code:'__CODE__',pen:f.querySelector('#pen').value.trim(),guna:v('guna'),lm:v('t_lm'),ind:v('t_ind'),grp:v('t_grp'),asm:v('t_asm'),hur:f.querySelector('#hur').value.trim(),gritt:v('s_gritt'),sc:v('s_sc'),sdg:v('s_sdg'),bai:v('s_bai'),lp:v('s_lp'),aye:(ed&&v('guna')==='Ya')?ay.value.trim():''};",
  "if(!d.pen)return err('Sila isi nama penyelaras.');if(!d.guna)return err('Sila pilih Ya atau Tidak untuk Guna AI.');",
  "if(d.guna==='Ya'){if([d.lm,d.ind,d.grp,d.asm].indexOf('Ya')<0)return err('Pilih Ya pada sekurang-kurangnya satu tab AUTHOR.');if(d.hur.length<10)return err('Sila huraikan aktiviti AI secara ringkas.')}if(['gritt','sc','sdg','bai','lp'].some(function(k){return !d[k]&&f.querySelector('input[name=\"s_'+k+'\"]')&&(k!=='bai'||d.guna==='Ya')}))return err('Sila pilih Sudah atau Belum bagi setiap status tugas.');if(naik)return err('Tunggu Lesson Plan selesai dimuat naik.');if(d.lp==='Sudah'&&lf.getAttribute('data-ada')!=='1')return err('Muat naik Lesson Plan dahulu, atau pilih Belum.');",
  "var b=f.querySelector('button[type=submit]');b.disabled=true;m.className='msg';m.textContent='Menghantar...';",
  "google.script.run.withSuccessHandler(function(r){b.disabled=false;if(!r||!r.ok)return err((r&&r.error)||'Tidak berjaya disimpan. Cuba lagi.');m.className='msg ok';m.textContent='Terima kasih. Pengisytiharan '+r.code+' telah disimpan pada '+r.tarikh+'.';var k=document.getElementById('back');if(k&&r.back)k.href=r.back;['backp','backTop'].forEach(function(i){var e=document.getElementById(i);if(e)e.hidden=false});if(r.back)Array.prototype.forEach.call(document.querySelectorAll('#backTop a[data-h]'),function(a){var h=a.getAttribute('data-h');a.href=h==='pemetaan'?r.back:r.back.split('#')[0]+'#'+h});if(r.ayat!=null){ay.value=r.ayat;kotor=false;if(d.guna!=='Ya'){ed=false;sunt=''}upd()}})",
  ".withFailureHandler(function(){b.disabled=false;err('Tidak dapat dihantar. Semak sambungan internet dan cuba lagi.')}).saveAi(d)});"
].join('');
