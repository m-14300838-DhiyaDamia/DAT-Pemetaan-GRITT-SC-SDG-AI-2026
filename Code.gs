// Apps Script terikat pada Google Sheet pemetaan (Extensions > Apps Script), deploy sebagai Web app (Execute as: Me, Access: Anyone).
// doGet: baca pemetaan CLO (tidak mengubah apa-apa) dan pengisytiharan AI semasa.
// doPost: simpan pengisytiharan AI satu kursus ke sheet "Pengisytiharan AI Kursus DAT Sem 1 2026-2027".
const TAB = 'CLO MQF2024-2026 GRITT NEW CAD';
const AI_ID = '1qmvxXBuQ5FcDCGUMv1yQ5MCOVGQo9RCajn4CtVDXhro';
const AI_TAB = 'Pengisytiharan AI';
const AI_FIRST = 5; // baris pertama kursus; lajur A kod, B nama, C penyelaras, D Guna AI, E-H tab AUTHOR, I huraian, J tarikh
const cl = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function aiSheet_() {
  return SpreadsheetApp.openById(AI_ID).getSheetByName(AI_TAB);
}

function readAi_() {
  const sh = aiSheet_();
  const n = sh.getLastRow() - AI_FIRST + 1;
  const out = {};
  if (n < 1) return out;
  sh.getRange(AI_FIRST, 1, n, 10).getDisplayValues().forEach(r => {
    const code = cl(r[0]).replace(/\s/g, '').toUpperCase();
    if (!/^DAT\d{5}$/.test(code)) return;
    out[code] = { pen: cl(r[2]), guna: cl(r[3]), lm: cl(r[4]), ind: cl(r[5]), grp: cl(r[6]), asm: cl(r[7]), hur: String(r[8] || '').trim(), tarikh: cl(r[9]) };
  });
  return out;
}

function doGet() {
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
  let ai = {};
  try { ai = readAi_(); } catch (err) { ai = {}; }
  return json_({ updated: new Date().toISOString(), courses: out, ai });
}

// Teks yang bermula dengan = + - @ disimpan sebagai teks biasa, bukan formula.
function safe_(s, max) {
  s = String(s == null ? '' : s).replace(/\r\n?/g, '\n').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Data tidak sah.' }); }
  const code = cl(d.code).replace(/\s/g, '').toUpperCase();
  const yn = x => (x === 'Ya' || x === 'Tidak') ? x : '';
  const guna = yn(d.guna);
  if (!/^DAT\d{5}$/.test(code)) return json_({ ok: false, error: 'Kod kursus tidak sah.' });
  if (!guna) return json_({ ok: false, error: 'Sila pilih Ya atau Tidak untuk Guna AI.' });
  const tabs = guna === 'Ya' ? [yn(d.lm), yn(d.ind), yn(d.grp), yn(d.asm)] : ['', '', '', ''];
  const hur = guna === 'Ya' ? safe_(d.hur, 1500) : '';
  if (guna === 'Ya' && !tabs.includes('Ya')) return json_({ ok: false, error: 'Pilih Ya pada sekurang-kurangnya satu tab AUTHOR.' });
  if (guna === 'Ya' && hur.length < 10) return json_({ ok: false, error: 'Sila huraikan aktiviti AI secara ringkas.' });
  const pen = safe_(d.pen, 120);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = aiSheet_();
    const n = sh.getLastRow() - AI_FIRST + 1;
    const codes = sh.getRange(AI_FIRST, 1, n, 1).getDisplayValues().map(r => cl(r[0]).replace(/\s/g, '').toUpperCase());
    const i = codes.indexOf(code);
    if (i < 0) return json_({ ok: false, error: 'Kursus ini tiada dalam senarai pengisytiharan AI.' });
    const row = AI_FIRST + i;
    const tarikh = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'd/M/yyyy HH:mm');
    if (pen) sh.getRange(row, 3).setValue(pen);
    sh.getRange(row, 4, 1, 7).setValues([[guna, tabs[0], tabs[1], tabs[2], tabs[3], hur, tarikh]]);
    return json_({ ok: true, code, tarikh });
  } finally {
    lock.releaseLock();
  }
}
