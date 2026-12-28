// Apps Script: tampal dalam Google Sheet pemetaan (Extensions > Apps Script), kemudian Deploy > New deployment > Web app.
// Baca sahaja. Ia tidak mengubah apa-apa dalam sheet.
const TAB = 'CLO MQF2024-2026 GRITT NEW CAD';

function doGet() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB);
  const v = sh.getRange(5, 1, sh.getLastRow() - 4, 26).getDisplayValues();
  const cl = s => String(s || '').replace(/\s+/g, ' ').trim();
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
