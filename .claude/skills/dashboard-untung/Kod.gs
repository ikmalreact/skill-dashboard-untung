/**
 * Dashboard Untung, dari kelas SeniDigital (seni.digital)
 *
 * Cara guna: buka Google Sheet baru, Extensions > Apps Script, tampal semua ni,
 * tekan Save, pilih "mula" dan tekan Run. Dashboard akan bina sendiri.
 *
 * Skrip ni hanya boleh baca dan tulis dalam Google Sheet yang ia ditampal.
 * Ia tak hantar data ke mana-mana.
 *
 * @OnlyCurrentDoc
 */

/* SETUP MULA (Claude isi bahagian ni) */
const SETUP = null;
/* SETUP TAMAT */

const HIJAU = '#0B4A38', PINK = '#D3216C', PINK_MUDA = '#F3A3C1', PINK_PUCAT = '#FFF0F5', TREK = '#F7F1F3', KELABU = '#55685F', PUTIH = '#FFFFFF', KUNING = '#FFF3C4';
const FON = 'Plus Jakarta Sans', RM = '"RM"#,##0;-"RM"#,##0', RM2 = '"RM"#,##0.00;-"RM"#,##0.00';
const TJ0 = 9, TJ1 = 16, PR0 = 20, PR1 = 219;          // baris tempat jual dan produk dalam Tetapan
const BULAN = ['Januari', 'Februari', 'Mac', 'April', 'Mei', 'Jun', 'Julai', 'Ogos', 'September', 'Oktober', 'November', 'Disember'];
const LAJUR = ['Tarikh', 'Tempat jual', 'Produk', 'Unit', 'Order', 'Jualan (RM)', 'Kos barang (RM)', 'Iklan (RM)', 'Kos barang dikira', 'Pos dan fi', 'Untung', 'Bulan', 'Semak'];

/** Tekan Run pada yang ni. Selamat dijalankan banyak kali: Data dan Tetapan yang dah ada tak disentuh. */
function mula() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetLocale('en_GB');                    // 5/1/2027 dibaca 5 Januari, bukan 1 Mei
  ss.setSpreadsheetTimeZone('Asia/Kuala_Lumpur');
  const s = SETUP || contoh_();
  // guna semula tab kosong (Sheet1) sebagai Dashboard, supaya tab yang tengah dibuka terus jadi Dashboard
  const kosong = ss.getSheets().filter(t => ['Data', 'Tetapan', 'Kira'].indexOf(t.getName()) < 0 && t.getLastRow() === 0)[0];
  if (!ss.getSheetByName('Dashboard') && kosong) kosong.setName('Dashboard');
  if (!ss.getSheetByName('Tetapan')) binaTetapan_(ss.insertSheet('Tetapan'), s);
  if (!ss.getSheetByName('Data')) binaData_(ss.insertSheet('Data'), s);
  binaPaparan_(ss);
  ['Tetapan', 'Data', 'Dashboard'].forEach(n => { ss.setActiveSheet(ss.getSheetByName(n)); ss.moveActiveSheet(1); });  // Dashboard terakhir, jadi ia yang terbuka
  SpreadsheetApp.flush();
  try { onOpen(); } catch (e) {}
  ss.toast('Buka tab Dashboard.', 'Siap', 8);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Untung')
    .addItem('Semak data', 'semakData')
    .addItem('Bina semula dashboard', 'binaSemula')
    .addSeparator().addItem('Padam data contoh', 'padamContoh').addToUi();
}

function binaSemula() { binaPaparan_(SpreadsheetApp.getActiveSpreadsheet()); }

/** Kemas semua baris (RM, koma, tarikh dalam teks) dan beritahu apa yang belum lengkap. */
function semakData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), d = ss.getSheetByName('Data'), n = Math.max(1, barisAkhir_(d) - 1);
  kemas_(d, 2, 1, n, 8); pastikanFormula_(d, 2, n); SpreadsheetApp.flush();
  const kira = {}; d.getRange(2, 13, n, 1).getValues().forEach((r, i) => { if (r[0] && r[0] !== 'OK') (kira[r[0]] = kira[r[0]] || []).push(i + 2); });
  const k = Object.keys(kira);
  SpreadsheetApp.getUi().alert(k.length ? 'Belum lengkap:\n\n' + k.map(x => x + ': ' + kira[x].length + ' baris (baris ' + kira[x].slice(0, 5).join(', ') + (kira[x].length > 5 ? ' dan lagi' : '') + ')').join('\n') : 'Data lengkap. Tak ada yang perlu dibetulkan.');
}

function padamContoh() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), t = ss.getSheetByName('Tetapan'), d = ss.getSheetByName('Data'), ui = SpreadsheetApp.getUi();
  if (t.getRange('B6').getValue() !== 'Ya') return ui.alert('Ni bukan data contoh, jadi tak ada apa yang dipadam.');
  if (ui.alert('Padam semua data contoh?', 'Tab Data dan Tetapan akan kosong, sedia untuk nombor sebenar.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  d.getRange(2, 1, d.getMaxRows() - 1, 8).clearContent();
  t.getRange(TJ0, 1, TJ1 - TJ0 + 1, 4).clearContent(); t.getRange(PR0, 1, PR1 - PR0 + 1, 2).clearContent();
  t.getRange('B4:B6').setValues([['Kedai saya'], [0], ['Tidak']]);
  ss.getSheetByName('Dashboard').getRange('C4').setValue('Semua bulan');
}

/** Jalan sendiri bila ada orang menaip atau menampal: "RM1,200" jadi 1200, tarikh teks jadi tarikh. */
function onEdit(e) {
  const r = e && e.range; if (!r) return;
  const s = r.getSheet(), nama = s.getName(), b = r.getRow(), n = r.getNumRows();
  if (nama === 'Data' && b + n > 2) {
    const m = Math.max(2, b), h = Math.min(b + n - 1, Math.max(barisAkhir_(s), m)) - m + 1, l = r.getColumn();
    if (l <= 8) kemas_(s, m, 1, h, 8);                // seluruh baris: kalau menaip laju, Google boleh terlepas satu kotak
    pastikanFormula_(s, m, h);
  }
  if (nama === 'Tetapan') kemasTetapan_(s);
}

// ---------------------------------------------------------------- kemas nombor dan tarikh
/** "RM1,234.50", "(20)", "-RM5", "8.5%" jadi nombor. Tak faham: pulang null. */
function nombor_(v) {
  if (typeof v === 'number') return v;
  let t = String(v).replace(/[\s\u00A0]/g, '').replace(/MYR|RM/gi, ''); if (!t) return null;
  const tolak = /^\(.*\)$/.test(t) || /^[-\u2212]/.test(t) || /[-\u2212]$/.test(t), persen = /%$/.test(t);
  t = t.replace(/[()%\u2212+-]/g, '');
  if (/^\d{1,3}(\.\d{3})*,\d{1,2}$/.test(t) || /^\d+,\d{1,2}$/.test(t)) t = t.replace(/\./g, '').replace(',', '.');
  else if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) t = t.replace(/,/g, '');
  if (!/^(\d+\.?\d*|\.\d+)$/.test(t)) return null;
  const x = Number(t) / (persen ? 100 : 1); return tolak ? -x : x;
}
/** Tarikh teks (hari dulu) jadi nombor tarikh Google Sheet. Tak faham: pulang null. */
function tarikh_(v) {
  const t = String(v).trim().toLowerCase(); let m, y, b, h;
  if ((m = t.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/))) { y = +m[1]; b = +m[2]; h = +m[3]; }
  else if ((m = t.match(/^(\d{1,2})[-\/. ](\d{1,2})[-\/. ](\d{4}|\d{2})(\D|$)/))) { h = +m[1]; b = +m[2]; y = +m[3]; }
  else if ((m = t.match(/^(\d{1,2})[-\/. ]?([a-z]{3})[a-z]*[-\/., ]*(\d{4}|\d{2})(\D|$)/))) {
    h = +m[1]; y = +m[3]; b = { jan: 1, feb: 2, mac: 3, mar: 3, apr: 4, mei: 5, may: 5, jun: 6, jul: 7, ogo: 8, aug: 8, sep: 9, okt: 10, oct: 10, nov: 11, dis: 12, dec: 12 }[m[2]];
  }
  if (!y || !b || !h) return null; if (y < 100) y += 2000;
  const d = new Date(Date.UTC(y, b - 1, h)); return d.getUTCMonth() === b - 1 && d.getUTCDate() === h ? Math.round(d.getTime() / 864e5) + 25569 : null;
}
function kemas_(s, baris, lajur, n, w) {
  s.getRange(baris, lajur, n, w).getValues().forEach((r, i) => r.forEach((v, j) => {
    const l = lajur + j, iklan = l === 8 && typeof v === 'number' && v < 0;      // iklan (20) atau -20 tetap belanja
    if ((typeof v !== 'string' || v === '') && !iklan) return;
    let b = l === 1 ? tarikh_(v) : l <= 3 ? v.trim() : nombor_(v); if (l === 8 && b !== null) b = Math.abs(b);
    if (b !== null && b !== v) { const c = s.getRange(baris + i, l); if (l === 1) c.setNumberFormat('d mmm yyyy'); c.setValue(b); }
  }));
}
function kemasTetapan_(s) {
  [[5, 2, 1, 1], [TJ0, 2, TJ1 - TJ0 + 1, 3], [PR0, 2, PR1 - PR0 + 1, 1]].forEach(k => {
    s.getRange(k[0], k[1], k[2], k[3]).getValues().forEach((r, i) => r.forEach((v, j) => {
      if (v === '') return; let b = typeof v === 'string' ? nombor_(v) : v;
      if (k[0] === TJ0 && j === 0 && b !== null && b > 1) b = b / 100;      // 8.5 maksudnya 8.5%
      if (b !== null && b !== v) s.getRange(k[0] + i, k[1] + j).setValue(b);
    }));
  });
}
function barisAkhir_(d) {                              // baris terakhir yang orang isi, bukan baris formula
  const v = d.getRange(1, 1, d.getMaxRows(), 8).getValues(); let i = v.length;
  while (i > 1 && v[i - 1].every(x => x === '')) i--; return i;
}

// ---------------------------------------------------------------- tab Tetapan
function binaTetapan_(t, s) {
  t.setHiddenGridlines(true); t.setTabColor(HIJAU); t.getRange(1, 1, PR1, 6).setFontFamily(FON).setFontColor(HIJAU).setFontSize(10).setVerticalAlignment('middle');
  [210, 130, 150, 170, 260].forEach((w, i) => t.setColumnWidth(i + 1, w));
  t.getRange('A1').setValue('Tetapan').setFontSize(20).setFontWeight('bold');
  t.getRange('A2').setValue('Isi kotak pink sahaja. Dashboard kira yang lain.').setFontColor(KELABU);
  t.getRange('A4:B6').setValues([['Nama kedai', s.kedai], ['Kos tetap sebulan (RM)', s.kosTetap || 0], ['Data contoh?', s.contoh ? 'Ya' : 'Tidak']]);
  t.getRange('A4:A6').setFontWeight('bold'); t.getRange('B4:B5').setBackground(PINK_PUCAT).setHorizontalAlignment('left'); t.getRange('B5').setNumberFormat(RM2);
  t.getRange('C5').setValue('Sewa, gaji, langganan app. Tulis 0 kalau tiada.').setFontColor(KELABU);
  t.getRange('A7').setValue('Tempat jual').setFontSize(13).setFontWeight('bold').setFontColor(PINK);
  t.getRange('C7').setValue('Ambil fi dari penyata seller sendiri. Tulis 0 kalau tiada.').setFontColor(KELABU);
  kepala_(t.getRange(TJ0 - 1, 1, 1, 4), ['Tempat jual', 'Fi (% jualan)', 'Pos seorder (RM)', 'Bungkusan seorder (RM)']);
  t.getRange(PR0 - 2, 1).setValue('Produk').setFontSize(13).setFontWeight('bold').setFontColor(PINK);
  t.getRange(PR0 - 2, 3).setValue('Kos seunit = harga beli atau buat satu barang.').setFontColor(KELABU);
  kepala_(t.getRange(PR0 - 1, 1, 1, 2), ['Produk', 'Kos seunit (RM)']);
  t.getRange(TJ0, 1, TJ1 - TJ0 + 1, 4).setBackground(PINK_PUCAT).setBorder(true, true, true, true, true, true, PUTIH, SpreadsheetApp.BorderStyle.SOLID);
  t.getRange(PR0, 1, PR1 - PR0 + 1, 2).setBackground(PINK_PUCAT).setBorder(true, true, true, true, true, true, PUTIH, SpreadsheetApp.BorderStyle.SOLID);
  t.getRange(TJ0, 1, TJ1 - TJ0 + 1, 1).setNumberFormat('@'); t.getRange(PR0, 1, PR1 - PR0 + 1, 1).setNumberFormat('@');
  t.getRange(TJ0, 2, TJ1 - TJ0 + 1, 1).setNumberFormat('0.0#%'); t.getRange(TJ0, 3, TJ1 - TJ0 + 1, 2).setNumberFormat(RM2); t.getRange(PR0, 2, PR1 - PR0 + 1, 1).setNumberFormat(RM2);
  if (s.tempat.length) t.getRange(TJ0, 1, s.tempat.length, 4).setValues(s.tempat.map(r => r.map(kosong_)));
  if (s.produk.length) t.getRange(PR0, 1, s.produk.length, 2).setValues(s.produk.map(r => r.map(kosong_)));
}
function kosong_(v) { return v === null || v === undefined ? '' : v; }
function kepala_(r, v) { r.setValues([v]).setBackground(HIJAU).setFontColor(PUTIH).setFontWeight('bold').setWrap(true).setVerticalAlignment('middle'); }

// ---------------------------------------------------------------- tab Data
function binaData_(d, s) {
  const n = Math.max(1000, s.baris.length + 500); if (d.getMaxRows() < n + 1) d.insertRowsAfter(d.getMaxRows(), n + 1 - d.getMaxRows());
  d.setTabColor(PINK_MUDA); d.getRange(1, 1, d.getMaxRows(), 13).setFontFamily(FON).setFontColor(HIJAU).setFontSize(10);
  kepala_(d.getRange(1, 1, 1, 13), LAJUR); d.getRange('I1:M1').setBackground(PINK); d.setRowHeight(1, 40); d.setFrozenRows(1);
  [100, 130, 170, 60, 60, 100, 120, 90, 120, 90, 90, 70, 220].forEach((w, i) => d.setColumnWidth(i + 1, w));
  d.getRange(2, 1, d.getMaxRows() - 1, 1).setNumberFormat('d mmm yyyy').setHorizontalAlignment('left'); d.getRange(2, 2, d.getMaxRows() - 1, 2).setNumberFormat('@');
  d.getRange(2, 4, d.getMaxRows() - 1, 2).setNumberFormat('#,##0'); d.getRange(2, 6, d.getMaxRows() - 1, 6).setNumberFormat('#,##0.00'); d.getRange(2, 12, d.getMaxRows() - 1, 1).setNumberFormat('0');
  d.getRange(2, 9, d.getMaxRows() - 1, 5).setBackground(PINK_PUCAT);
  d.getRange('G1').setNote('Biar kosong kalau kos seunit dah ada dalam Tetapan: ia dikira sendiri dari Unit.');
  d.getRange('E1').setNote('Berapa order (bungkusan) dihantar. Pos dan bungkusan dikira dari sini.');
  const senarai = (a, b) => SpreadsheetApp.newDataValidation().requireValueInRange(d.getParent().getSheetByName('Tetapan').getRange(a, 1, b - a + 1, 1), true).setAllowInvalid(true).build();
  d.getRange(2, 2, d.getMaxRows() - 1, 1).setDataValidation(senarai(TJ0, TJ1)); d.getRange(2, 3, d.getMaxRows() - 1, 1).setDataValidation(senarai(PR0, PR1));
  if (s.baris.length) d.getRange(2, 1, s.baris.length, 8).setValues(s.baris.map(r => r.map((v, i) => i === 0 ? (typeof v === 'number' ? v : tarikh_(v)) : kosong_(v))));
  formula_(d, 2, d.getMaxRows() - 1);
  const semak = d.getRange(2, 13, d.getMaxRows() - 1, 1);
  d.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('OK').setFontColor('#2E7D5B').setRanges([semak]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenCellNotEmpty().setBackground(KUNING).setFontColor('#8A5A00').setBold(true).setRanges([semak]).build()]);
  d.getRange(1, 9, d.getMaxRows(), 5).protect().setDescription('Dikira sendiri').setWarningOnly(true);
}
function formula_(d, baris, n) {
  const f = [], T = (l, a, b) => 'Tetapan!$' + l + '$' + a + ':$' + l + '$' + b;
  for (let r = baris; r < baris + n; r++) {
    const no = c => 'IF(ISNUMBER(' + c + r + '),' + c + r + ',0)', tj = 'MATCH($B' + r + ',' + T('A', TJ0, TJ1) + ',0)', pr = 'INDEX(' + T('B', PR0, PR1) + ',MATCH($C' + r + ',' + T('A', PR0, PR1) + ',0))';
    const tt = l => 'INDEX(' + T(l, TJ0, TJ1) + ',' + tj + ')';
    f.push([
      '=IF(ISNUMBER(G' + r + '),G' + r + ',IF(AND(ISNUMBER(D' + r + '),IFERROR(ISNUMBER(' + pr + '),FALSE)),ROUND(D' + r + '*' + pr + ',2),""))',
      '=IF(M' + r + '="","",IFERROR(ROUND(' + no('F') + '*' + tt('B') + '+' + no('E') + '*(' + tt('C') + '+' + tt('D') + '),2),0))',
      '=IF(M' + r + '<>"OK","",ROUND(' + no('F') + '-' + no('I') + '-' + no('H') + '-J' + r + ',2))',
      '=IF(ISNUMBER(A' + r + '),YEAR(A' + r + ')*100+MONTH(A' + r + '),"")',
      '=IF(COUNTA(A' + r + ':H' + r + ')=0,"",IF(NOT(ISNUMBER(A' + r + ')),"Tarikh tak sah",IF(COUNTA(D' + r + ':H' + r + ')<>COUNT(D' + r + ':H' + r + '),"Nombor tak sah",IF(ISNA(' + tj + '),"Tempat jual tiada dalam Tetapan",IF(NOT(AND(ISNUMBER(' + tt('B') + '),ISNUMBER(' + tt('C') + '),ISNUMBER(' + tt('D') + '))),"Fi atau pos belum diisi",IF(AND(' + no('D') + '<>0,NOT(ISNUMBER(F' + r + '))),"Jualan tiada",IF(AND(' + no('F') + '<>0,NOT(ISNUMBER(I' + r + '))),"Kos barang tiada","OK")))))))'
    ]);
  }
  d.getRange(baris, 9, n, 5).setFormulas(f);
}
function pastikanFormula_(d, baris, n) {               // baris baru di bawah atau di celah dapat formula sendiri
  const f = d.getRange(baris, 13, n, 1).getFormulas(); let a = -1;
  for (let i = 0; i <= n; i++) { const tiada = i < n && !f[i][0]; if (tiada && a < 0) a = i; if (!tiada && a >= 0) { formula_(d, baris + a, i - a); a = -1; } }
}

// ---------------------------------------------------------------- tab Kira (tersembunyi) dan Dashboard
function binaPaparan_(ss) {
  let k = ss.getSheetByName('Kira'), p = ss.getSheetByName('Dashboard'); const pilih = p ? p.getRange('C4').getValue() : 'Semua bulan';
  if (!p) p = ss.insertSheet('Dashboard'); if (!k) k = ss.insertSheet('Kira');
  p.getCharts().forEach(c => p.removeChart(c)); p.clear(); p.getRange('C4').clearDataValidations(); k.clear();
  binaKira_(k); binaDashboard_(p, k, pilih || 'Semua bulan'); carta_(p, k); p.activate(); k.hideSheet();
}
function binaKira_(k) {
  if (k.getMaxColumns() < 28) k.insertColumnsAfter(k.getMaxColumns(), 28 - k.getMaxColumns());
  const D = l => 'Data!$' + l + ':$' + l, julat = D('L') + ',">="&$F$1,' + D('L') + ',"<="&$F$2', jum = (l, lagi) => 'SUMIFS(' + D(l) + ',' + julat + (lagi || '') + ')';
  // A:C senarai bulan (terbaru dulu)
  k.getRange('A1:C2').setFormulas([['="Pilihan"', '="Bulan"', '="Baris"'], ['="Semua bulan"', '', '']]);
  const bln = []; for (let r = 3; r <= 62; r++) bln.push([
    '=IF(B' + r + '="","",CHOOSE(MOD(B' + r + ',100),' + BULAN.map(b => '"' + b + '"').join(',') + ')&" "&INT(B' + r + '/100))',
    r === 3 ? '=IF(COUNT(' + D('L') + ')=0,"",MAX(' + D('L') + '))' : '=IF(B' + (r - 1) + '="","",IF(B' + (r - 1) + '<=MIN(' + D('L') + '),"",IF(MOD(B' + (r - 1) + ',100)=1,B' + (r - 1) + '-89,B' + (r - 1) + '-1)))',
    '=IF(B' + r + '="",0,COUNTIF(' + D('L') + ',B' + r + '))']);
  k.getRange('A3:C62').setFormulas(bln);
  // E:F pilihan sekarang
  k.getRange('E1:F6').setFormulas([
    ['="Dari"', '=IF(OR(Dashboard!$C$4="",Dashboard!$C$4="Semua bulan"),0,IFERROR(INDEX($B$3:$B$62,MATCH(Dashboard!$C$4,$A$3:$A$62,0)),-1))'], ['="Hingga"', '=IF($F$1=0,999999,$F$1)'],
    ['="Bulan ada data"', '=COUNTIFS($C$3:$C$62,">0",$B$3:$B$62,">="&$F$1,$B$3:$B$62,"<="&$F$2)'],
    ['="Hujung carta"', '=IF($B$3="",YEAR(TODAY())*100+MONTH(TODAY()),IF(OR($F$1<=0,(INT($B$3/100)-INT($F$1/100))*12+MOD($B$3,100)-MOD($F$1,100)<12),$B$3,$F$1))'],
    ['="Perlu semak"', '=COUNTIFS(' + D('M') + ',"?*",' + D('M') + ',"<>OK",' + julat + ')+COUNTIF(' + D('M') + ',"Tarikh tak sah")'], ['="Order"', '=' + jum('E')]]);
  // H:K carta "ke mana duit pergi"
  k.getRange('H1:K7').setFormulas([['="Perkara"', '="RM"', '="Mula"', '="Panjang"'],
    ['="Jualan"', '=' + jum('F'), '=0', '=IF($I$9=0,0,MAX(0,I2)/$I$9)'],
    ['="Kos barang"', '=' + jum('I'), '=IF($I$9=0,0,MAX(0,1-MAX(0,SUM($I$3:I3))/$I$9))', '=IF($I$9=0,0,MAX(0,I3)/$I$9)'],
    ['="Iklan"', '=' + jum('H'), '=IF($I$9=0,0,MAX(0,1-MAX(0,SUM($I$3:I4))/$I$9))', '=IF($I$9=0,0,MAX(0,I4)/$I$9)'],
    ['="Pos dan fi"', '=' + jum('J'), '=IF($I$9=0,0,MAX(0,1-MAX(0,SUM($I$3:I5))/$I$9))', '=IF($I$9=0,0,MAX(0,I5)/$I$9)'],
    ['="Kos tetap"', '=IF(ISNUMBER(Tetapan!$B$5),Tetapan!$B$5,0)*$F$3', '=IF($I$9=0,0,MAX(0,1-MAX(0,SUM($I$3:I6))/$I$9))', '=IF($I$9=0,0,MAX(0,I6)/$I$9)'],
    ['="Untung"', '=ROUND(I2-SUM(I3:I6),2)', '=0', '=IF($I$9=0,0,MAX(0,I7)/$I$9)']]);
  k.getRange('H9:I9').setFormulas([['="Skala"', '=MAX(I2,SUM(I3:I6),0)']]);
  // M:P carta 12 bulan, yang terbaru di kanan
  const th = [['="Bulan"', '="No"', '="Jualan"', '="Untung"']];
  for (let r = 2; r <= 13; r++) {
    const c = l => 'SUMIFS(' + D(l) + ',' + D('L') + ',$N' + r + ')';
    th.push(['=CHOOSE(MOD(N' + r + ',100),"Jan","Feb","Mac","Apr","Mei","Jun","Jul","Ogos","Sep","Okt","Nov","Dis")', r === 13 ? '=$F$4' : '=IF(MOD(N' + (r + 1) + ',100)=1,N' + (r + 1) + '-89,N' + (r + 1) + '-1)', '=' + c('F'),
      '=IF(COUNTIF(' + D('L') + ',$N' + r + ')=0,0,O' + r + '-' + c('I') + '-' + c('H') + '-' + c('J') + '-IF(ISNUMBER(Tetapan!$B$5),Tetapan!$B$5,0))']);
  }
  k.getRange('M1:P13').setFormulas(th);
  // R:V tempat jual, X:AB produk
  const ikut = (nama, lajur, r) => { const c = ',' + D(lajur) + ',' + nama; return [jum('F', c), 'ROUND(' + jum('F', c) + '-' + jum('I', c) + '-' + jum('H', c) + '-' + jum('J', c) + ',2)', 'COUNTIFS(' + D(lajur) + ',' + nama + ',' + D('M') + ',"?*",' + D('M') + ',"<>OK",' + julat + ')']; };
  const tj = [['="Tempat jual"', '="Jualan"', '="Untung"', '="Belum lengkap"']];
  for (let r = 2; r <= TJ1 - TJ0 + 2; r++) { const x = ikut('$R' + r, 'B', r); tj.push(['=IF(Tetapan!A' + (TJ0 + r - 2) + '="","",Tetapan!A' + (TJ0 + r - 2) + ')'].concat(x.map(f => '=IF($R' + r + '="",0,' + f + ')'))); }
  k.getRange(1, 18, tj.length, 4).setFormulas(tj);
  k.getRange('R10:U10').setFormulas([['=IF(OR(ABS(S10)>0.004,ABS(T10)>0.004),"Lain-lain","")', '=ROUND(I2-SUM(S2:S9),2)', '=ROUND(I2-SUM(I3:I5)-SUM(T2:T9),2)', '=IF(R10="",0,1)']]);
  const pr = [['="Produk"', '="Unit"', '="Jualan"', '="Untung"', '="Susun"']];
  for (let r = 2; r <= PR1 - PR0 + 2; r++) {
    const x = ikut('$X' + r, 'C', r), g = f => '=IF($X' + r + '="",0,' + f + ')';
    pr.push(['=IF(Tetapan!A' + (PR0 + r - 2) + '="","",Tetapan!A' + (PR0 + r - 2) + ')', g(jum('D', ',' + D('C') + ',$X' + r)), g(x[0]), g(x[1]), '=IF(OR($X' + r + '="",Z' + r + '=0),"",IF(' + x[2] + '>0,"",AA' + r + '-ROW()/1000000))']);
  }
  k.getRange(1, 24, pr.length, 5).setFormulas(pr);
}
function binaDashboard_(p, k, pilih) {
  p.setHiddenGridlines(true); p.setTabColor(PINK); if (p.getMaxRows() < 40) p.insertRowsAfter(p.getMaxRows(), 40 - p.getMaxRows());
  p.getRange(1, 1, 40, 12).setFontFamily(FON).setFontColor(HIJAU).setFontSize(11).setVerticalAlignment('middle').setBackground(PUTIH);
  [14, 112, 104, 170, 28, 150, 100, 100, 150, 14].forEach((w, i) => p.setColumnWidth(i + 1, w)); for (let r = 1; r <= 40; r++) p.setRowHeight(r, 30);
  // jalur atas
  p.getRange('A1:J2').setBackground(HIJAU).setFontColor(PUTIH); p.setRowHeight(1, 46); p.setRowHeight(2, 28); p.setRowHeight(3, 12);
  p.getRange('B1').setFormula('=Tetapan!B4').setFontSize(20).setFontWeight('bold').setVerticalAlignment('bottom');
  p.getRange('B2').setFormula('=IF(Tetapan!B6="Ya","Dashboard untung, data contoh","Dashboard untung")').setFontColor('#F7C3D7').setVerticalAlignment('top');
  // pilih bulan
  p.getRange('B4').setValue('Bulan').setFontWeight('bold');
  p.getRange('C4:D4').merge().setNumberFormat('@').setValue(pilih).setBackground(PINK_PUCAT).setFontWeight('bold').setHorizontalAlignment('left')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(k.getRange('A2:A62'), true).setAllowInvalid(false).build());
  p.setRowHeight(5, 44); p.getRange('B5:D5').merge().setWrap(true).setFontSize(10)
    .setFormula('=IF(COUNT(Data!$L:$L)+Kira!$F$5=0,"Belum ada data. Buka tab Data dan isi baris pertama.",IF(Kira!$F$5=0,"Data lengkap. Semua kos dah masuk.",Kira!$F$5&" baris belum lengkap, jadi untung ni belum tepat. Lihat lajur Semak dalam tab Data."))');
  // jawapan besar
  p.getRange('B6:D6').merge().setFormula('=IF(Kira!$I$7<0,"Rugi","Untung")&IF(Kira!$F$5>0," (belum tepat)","")').setFontSize(13).setFontWeight('bold').setVerticalAlignment('bottom');
  p.setRowHeight(7, 58); p.getRange('B7:D7').merge().setFormula('=Kira!$I$7').setNumberFormat(RM).setFontSize(36).setFontWeight('bold').setFontColor(PINK).setHorizontalAlignment('left');
  p.setRowHeight(8, 40); p.getRange('B8:D8').merge().setWrap(true).setVerticalAlignment('top').setFormula('=IF(Kira!$I$2<=0,"Belum ada jualan untuk bulan ni.",IF(Kira!$I$7<0,"Kos lebih besar dari jualan. Setiap RM100 jualan, rugi RM"&ROUND(-Kira!$I$7/Kira!$I$2*100,0)&".","Daripada setiap RM100 jualan, tinggal RM"&ROUND(Kira!$I$7/Kira!$I$2*100,0)&"."))');
  // ke mana duit pergi
  for (let i = 0; i < 6; i++) {
    const r = 9 + i, z = 2 + i, akhir = i === 5, warna = i === 0 ? HIJAU : akhir ? PINK : PINK_MUDA; p.setRowHeight(r, akhir ? 42 : 34);
    p.getRange(r, 2).setFormula('=Kira!H' + z).setFontWeight('bold'); p.getRange(r, 3).setFormula('=Kira!I' + z).setNumberFormat(RM).setHorizontalAlignment('right').setFontWeight(i === 0 || akhir ? 'bold' : 'normal');
    p.getRange(r, 4).setFormula('=SPARKLINE({Kira!J' + z + ',Kira!K' + z + '},{"charttype","bar";"max",1;"color1","' + TREK + '";"color2","' + warna + '"})').setBackground(TREK).setBorder(true, true, true, true, false, false, PUTIH, SpreadsheetApp.BorderStyle.SOLID_THICK);
    if (akhir) p.getRange(r, 2, 1, 2).setFontColor(PINK).setFontSize(13);
  }
  // tiga nombor kecil
  
  p.getRange('B16:D18').setFormulas([['="Order"', '=Kira!$F$6', ''], ['="Purata order"', '=IF(Kira!$F$6>0,Kira!$I$2/Kira!$F$6,"")', ''], ['="Jualan setiap RM1 iklan"', '', '=IF(Kira!$I$4>0,Kira!$I$2/Kira!$I$4,"Tiada iklan")']]);
  p.getRange('C16:D18').setHorizontalAlignment('right').setFontWeight('bold'); p.getRange('C16').setNumberFormat('#,##0'); p.getRange('C17').setNumberFormat(RM2); p.getRange('B18:C18').merge(); p.getRange('D18').setNumberFormat(RM2).setHorizontalAlignment('left');
  // kanan: setiap bulan
  p.getRange('F4:I4').merge().setFormula('=IF(Kira!$F$4=Kira!$B$3,"12 bulan terakhir","12 bulan hingga "&IFERROR(INDEX(Kira!$A$3:$A$62,MATCH(Kira!$F$4,Kira!$B$3:$B$62,0)),"sekarang"))').setFontSize(13).setFontWeight('bold');
  // carta dibina paling akhir, lihat carta_()
  // kanan: tempat jual
  p.getRange('F18:I18').setFormulas([['="Tempat jual"', '="Jualan"', '="Untung"', '="Simpan setiap RM100"']]); jadual_(p, 18);
  for (let i = 0; i < 9; i++) { const r = 19 + i, z = 2 + i;
    p.getRange(r, 6, 1, 4).setFormulas([['=Kira!R' + z, '=IF(F' + r + '="","",Kira!S' + z + ')', '=IF(F' + r + '="","",IF(Kira!U' + z + '>0,"belum lengkap",Kira!T' + z + '))', '=IF(F' + r + '="","",IF(OR(Kira!U' + z + '>0,Kira!S' + z + '<=0),"",Kira!T' + z + '/Kira!S' + z + '*100))']]); }
  p.getRange('G19:I27').setNumberFormat(RM).setHorizontalAlignment('right');
  // kanan: produk
  p.getRange('F11:I11').setFormulas([['="5 produk paling untung"', '="Unit"', '="Untung"', '="Simpan setiap RM100"']]); jadual_(p, 11);
  for (let i = 1; i <= 5; i++) { const r = 11 + i, m = 'MATCH(LARGE(Kira!$AB$2:$AB$201,' + i + '),Kira!$AB$2:$AB$201,0)', a = l => 'INDEX(Kira!$' + l + '$2:$' + l + '$201,' + m + ')';
    p.getRange(r, 6, 1, 4).setFormulas([['=IFERROR(' + a('X') + ',"")', '=IFERROR(' + a('Y') + ',"")', '=IFERROR(' + a('AA') + ',"")', '=IFERROR(IF(' + a('Z') + '<=0,"",' + a('AA') + '/' + a('Z') + '*100),"")']]); }
  p.getRange('G12:G16').setNumberFormat('#,##0'); p.getRange('H12:I16').setNumberFormat(RM); p.getRange('G12:I16').setHorizontalAlignment('right');
  p.getRange('F17:I17').merge().setFontSize(9).setFontColor(KELABU).setValue('Untung ikut tempat jual dan produk belum tolak kos tetap.');
  const amaran = p.getRange('B5:D5'), S = SpreadsheetApp;
  p.setConditionalFormatRules([S.newConditionalFormatRule().whenFormulaSatisfied('=LEFT($B$5,4)="Data"').setBackground('#E7F3EC').setRanges([amaran]).build(), S.newConditionalFormatRule().whenFormulaSatisfied('=LEN($B$5)>0').setBackground(KUNING).setFontColor('#6B4700').setRanges([amaran]).build()]);
}
/** Google kadang-kadang buang tetapan carta. Kalau itu berlaku, dashboard tetap siap dengan carta biasa. */
function carta_(p, k) {
  const asas = () => p.newChart().asColumnChart().addRange(k.getRange('M1:M13')).addRange(k.getRange('O1:P13')).setNumHeaders(1).setPosition(5, 6, 0, 0).setOption('width', 500).setOption('height', 236).setOption('colors', [HIJAU, PINK]);
  try { p.insertChart(asas().setOption('legend', { position: 'top' }).setOption('fontName', FON).setOption('vAxis.gridlines.color', '#F1E3E9').build()); }
  catch (e) { console.log('Carta ringkas: ' + e.message); p.insertChart(asas().build()); }
}
function jadual_(p, r) { p.getRange(r, 6, 1, 4).setBackground(HIJAU).setFontColor(PUTIH).setFontWeight('bold').setFontSize(10); p.getRange(r, 7, 1, 3).setHorizontalAlignment('right'); }

// ---------------------------------------------------------------- data contoh (semua nombor rekaan)
function contoh_() {
  const tempat = [['TikTok Shop', .12, 0, .8], ['Shopee', .14, 0, .8], ['WhatsApp', 0, 8, .8]], produk = [['Lilin wangi', 14], ['Tote bag', 11], ['Mug seramik', 13], ['Scrunchie', 2.5]], harga = [39, 32, 35, 9], baris = [];
  let a = 7; const rawak = () => (a = (a * 16807) % 2147483647) / 2147483647;
  for (let m = 7; m <= 12; m++) for (let h = 3; h <= 27; h += 6) tempat.forEach((t, i) => {
    produk.forEach((p, j) => { const u = Math.round((3 + rawak() * 9) * (1 + (m - 7) * .09) * [1.5, 1.1, .6][i] * [1, .7, .6, 1.6][j]), tarikh = '2026-' + (m < 10 ? '0' : '') + m + '-' + (h < 10 ? '0' : '') + h;
      baris.push([tarikh, t[0], p[0], u, Math.max(1, Math.round(u * .8)), u * harga[j], null, i === 2 ? null : Math.round(u * harga[j] * (.1 + rawak() * .06))]); });
  });
  return { kedai: 'Kedai Contoh', kosTetap: 600, contoh: true, tempat: tempat, produk: produk, baris: baris };
}
