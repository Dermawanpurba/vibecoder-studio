/**
 * Adds a new "Hourly Report" tab to the active Google spreadsheet.
 *
 * Run createHourlyReport() from Extensions > Apps Script.
 * The script stops if that tab already exists and never edits source tabs.
 *
 * Data mapping in the current workbook:
 * - OB hourly production: Ritasi OB (Date=B, Time=C, BCM=K, Sub Material=I)
 *   NOTE (prepared 2026-12-07 ~23:20 WITA, AWAITING his approval, NOT yet pushed/run):
 *   filter was Material Allocation=S = "Waste", but S is empty on all 338 rows of
 *   1-Des, so OB per jam stayed 0,00. Sub Material=I is "OB Blast" on every 1-Des
 *   row; verified per-hour sums 07-08=519, 08-09=1028, 09-10=1008, 10-11=887 and
 *   full-day total 19.093 BCM = Dashboard OB actual 1 Des. Change below swaps the
 *   filter to I="OB Blast". (Earlier message quoted 10-11=606 and 73 rows; both
 *   wrong — actual 887 and 338 rows.)
 *   NOTE (2026-12-07 ~23:36 WITA, approved): summary C5 (OB Aktual shift) now
 *   = D21 (total per-hour from Ritasi OB), NOT Prod Report F/G, because Prod
 *   Report OB Actual is 0,00 (not filled) while Ritasi OB shows 8.568 BCM
 *   (31,0%) for Shift 1 on 1-Des. This keeps summary and detail consistent.
 * - COAL tickets: Pit To Port (Date=B, Ton=Q, Time=T, Material=U, Shift=V)
 * - Shift plan/actual: Prod Report
 * - Time labels and shifts: Master (Time=H, Shift=I)
 *
 * Pit To Port currently has no populated hourly Time values. COAL hourly actuals
 * therefore stay blank until that source field is populated; shift actuals remain
 * visible in the summary row.
 */
function createHourlyReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetName = 'Hourly Report';

  if (ss.getSheetByName(targetName)) {
    throw new Error('Tab "Hourly Report" sudah ada. Tidak ada sheet yang diubah.');
  }

  const requiredNames = ['Master', 'Prod Report', 'Ritasi OB', 'Pit To Port'];
  const sources = {};
  requiredNames.forEach(function (name) {
    const source = ss.getSheetByName(name);
    if (!source) throw new Error('Tab sumber tidak ditemukan: ' + name);
    sources[name] = source;
  });

  const prod = sources['Prod Report'];
  const prodLastRow = prod.getLastRow();
  if (prodLastRow < 2) throw new Error('Prod Report belum memiliki baris data.');

  const defaultDate = prod.getRange('B9').getValue();
  if (defaultDate === '' || defaultDate === null) {
    throw new Error('Tanggal contoh di Prod Report!B9 kosong.');
  }

  const locale = ss.getSpreadsheetLocale();
  const newSheet = ss.insertSheet(targetName);

  try {
    const f = function (formula) {
      return hourlyReportFormula_(formula, locale);
    };

    newSheet.setTabColor('#0f766e');
    newSheet.setFrozenRows(8);

    newSheet.getRange('A1:I1').merge();
    newSheet.getRange('A1').setValue('HOURLY REPORT | OB REMOVAL & COAL MINING');

    newSheet.getRange('B2').setValue('Tanggal');
    newSheet.getRange('C2').setValue(defaultDate).setNumberFormat('dd-mmm-yyyy');
    newSheet.getRange('E2').setValue('Shift');
    newSheet.getRange('F2').setValue('Shift 1');
    newSheet.getRange('H2').setValue('Status waktu COAL');
    newSheet.getRange('I2').setFormula(f(
      '=IF(COUNTIFS(\'Pit To Port\'!$B:$B,$C$2,\'Pit To Port\'!$U:$U,"Product",\'Pit To Port\'!$V:$V,$F$2,\'Pit To Port\'!$T:$T,"<>")=0,"Waktu per jam belum tersedia","Waktu per jam tersedia")'
    ));
    newSheet.getRange('C2').setNote('Pilih tanggal yang tersedia di tab Prod Report.');
    newSheet.getRange('F2').setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(['Shift 1', 'Shift 2'], true)
        .setAllowInvalid(false)
        .build()
    );
    newSheet.getRange('C2').setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireDate()
        .setAllowInvalid(true)
        .build()
    );

    newSheet.getRange('A4:E4').setValues([[
      'Metrik', 'Plan shift', 'Aktual shift', 'Aktual per jam', 'Pencapaian shift'
    ]]);
    newSheet.getRange('A5:A6').setValues([
      ['OB Removal (BCM)'],
      ['Coal Mining (Ton)']
    ]);

    const summaryFormulas = [
      [
        '=IF($F$2="Shift 1",SUMIF(\'Prod Report\'!$B:$B,$C$2,\'Prod Report\'!$C:$C),SUMIF(\'Prod Report\'!$B:$B,$C$2,\'Prod Report\'!$D:$D))',
        '=D21',
        '=D21',
        '=IFERROR(C5/B5,"")'
      ],
      [
        '=IF($F$2="Shift 1",SUMIF(\'Prod Report\'!$B:$B,$C$2,\'Prod Report\'!$X:$X),SUMIF(\'Prod Report\'!$B:$B,$C$2,\'Prod Report\'!$Y:$Y))',
        '=IF($F$2="Shift 1",SUMIF(\'Prod Report\'!$B:$B,$C$2,\'Prod Report\'!$AA:$AA),SUMIF(\'Prod Report\'!$B:$B,$C$2,\'Prod Report\'!$AB:$AB))',
        '=G21',
        '=IFERROR(C6/B6,"")'
      ]
    ].map(function (row) { return row.map(f); });
    newSheet.getRange('B5:E6').setFormulas(summaryFormulas);

    newSheet.getRange('A8:I8').setValues([[
      'Interval', 'Alokasi target', 'OB Plan', 'OB Aktual', 'OB Ach. (%)',
      'COAL Plan', 'COAL Aktual', 'COAL Ach. (%)', 'COAL tiket per jam'
    ]]);

    const detailFormulas = [];
    for (let row = 9; row <= 20; row++) {
      const timeTo = 'SUBSTITUTE($A' + row + '," − "," to ")';
      const coalCriteriaDash = "'Pit To Port'!$T:$T,$A" + row;
      const coalCriteriaTo = "'Pit To Port'!$T:$T," + timeTo;
      const coalBaseCriteria = "'Pit To Port'!$B:$B,$C$2,";
      const coalTailCriteria = ",'Pit To Port'!$U:$U," + '"Product"' + ",'Pit To Port'!$V:$V,$F$2";

      const rowFormulas = [
        '=IFERROR(INDEX(FILTER(\'Master\'!$H$2:$H$25,\'Master\'!$I$2:$I$25=$F$2),ROWS($A$9:A' + row + ')),"")',
        '=IF($A' + row + '="","",IF(OR(AND($F$2="Shift 1",' + timeTo + '="12 to 13"),AND($F$2="Shift 2",' + timeTo + '="00 to 01")),0,IF(AND(WEEKDAY($C$2,2)=5,$F$2="Shift 1"),IF(OR(' + timeTo + '="11 to 12",' + timeTo + '="13 to 14"),5%,10%),1/11)))',
        '=IF($A' + row + '="","",$B$5*$B' + row + ')',
        '=IF($A' + row + '="","",SUMIFS(\'Ritasi OB\'!$K:$K,\'Ritasi OB\'!$B:$B,$C$2,\'Ritasi OB\'!$C:$C,' + timeTo + ',\'Ritasi OB\'!$I:$I,"OB Blast"))',
        '=IF(OR($A' + row + '="",$C' + row + '=0),"",$D' + row + '/$C' + row + ')',
        '=IF($A' + row + '="","",$B$6*$B' + row + ')',
        '=IF(OR($A' + row + '="",$I' + row + '=0),"",SUMIFS(\'Pit To Port\'!$Q:$Q,' + coalBaseCriteria + coalCriteriaDash + coalTailCriteria + ')+SUMIFS(\'Pit To Port\'!$Q:$Q,' + coalBaseCriteria + coalCriteriaTo + coalTailCriteria + '))',
        '=IF(OR($F' + row + '=0,$G' + row + '=""),"",$G' + row + '/$F' + row + ')',
        '=IF($A' + row + '="","",COUNTIFS(\'Pit To Port\'!$B:$B,$C$2,\'Pit To Port\'!$T:$T,$A' + row + ',\'Pit To Port\'!$U:$U,"Product",\'Pit To Port\'!$V:$V,$F$2)+COUNTIFS(\'Pit To Port\'!$B:$B,$C$2,\'Pit To Port\'!$T:$T,' + timeTo + ',\'Pit To Port\'!$U:$U,"Product",\'Pit To Port\'!$V:$V,$F$2))'
      ].map(f);
      detailFormulas.push(rowFormulas);
    }
    newSheet.getRange('A9:I20').setFormulas(detailFormulas);

    newSheet.getRange('A21').setValue('TOTAL SHIFT');
    newSheet.getRange('B21:I21').setFormulas([[
      f('=SUM(B9:B20)'),
      f('=SUM(C9:C20)'),
      f('=SUM(D9:D20)'),
      f('=IFERROR(D21/C21,"")'),
      f('=SUM(F9:F20)'),
      f('=IF(COUNT(G9:G20)=0,"",SUM(G9:G20))'),
      f('=IF(OR(F21=0,G21=""),"",G21/F21)'),
      f('=SUM(I9:I20)')
    ]]);

    newSheet.getRange('B5:E6').setNumberFormat('#,##0.00;[Red]-#,##0.00;0.00');
    newSheet.getRange('E5:E6').setNumberFormat('0.0%');
    newSheet.getRange('B9:B21').setNumberFormat('0.0%');
    newSheet.getRange('C9:D21').setNumberFormat('#,##0.00;[Red]-#,##0.00;0.00');
    newSheet.getRange('E9:E21').setNumberFormat('0.0%');
    newSheet.getRange('F9:G21').setNumberFormat('#,##0.00;[Red]-#,##0.00;0.00');
    newSheet.getRange('H9:H21').setNumberFormat('0.0%');
    newSheet.getRange('I9:I21').setNumberFormat('0');

    newSheet.getRange('A1:I21').setFontFamily('Arial').setVerticalAlignment('middle');
    newSheet.getRange('A1:I1')
      .setBackground('#123047').setFontColor('#ffffff').setFontWeight('bold').setFontSize(15);
    newSheet.getRange('A2:I2').setBackground('#e8f0f2');
    newSheet.getRange('A4:E4').setBackground('#d7e8e8').setFontWeight('bold');
    newSheet.getRange('A8:I8').setBackground('#123047').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
    newSheet.getRange('A21:I21').setBackground('#d7e8e8').setFontWeight('bold');
    newSheet.getRange('A4:E6').setBorder(true, true, true, true, true, true, '#c8d2d8', SpreadsheetApp.BorderStyle.SOLID);
    newSheet.getRange('A8:I21').setBorder(true, true, true, true, true, true, '#d5dde1', SpreadsheetApp.BorderStyle.SOLID);
    newSheet.getRange('I2').setWrap(true).setFontColor('#9a3412');
    newSheet.getRange('A1:I21').setHorizontalAlignment('center');
    newSheet.getRange('A5:A6').setHorizontalAlignment('left');
    newSheet.getRange('A8:A21').setHorizontalAlignment('left');
    newSheet.setColumnWidth(1, 135);
    newSheet.setColumnWidth(2, 105);
    newSheet.setColumnWidths(3, 6, 115);
    newSheet.setColumnWidth(9, 150);
    newSheet.setRowHeight(1, 34);
    newSheet.setRowHeight(8, 46);
    newSheet.getRange('A1:I21').applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY);
    newSheet.getRange('A1:I1').setBackground('#123047').setFontColor('#ffffff').setFontWeight('bold');
    newSheet.getRange('A8:I8').setBackground('#123047').setFontColor('#ffffff').setFontWeight('bold');
    newSheet.getRange('A21:I21').setBackground('#d7e8e8').setFontWeight('bold');

    SpreadsheetApp.flush();

    const obChart = newSheet.newChart()
      .setChartType(Charts.ChartType.COMBO)
      .addRange(newSheet.getRange('A8:A20'))
      .addRange(newSheet.getRange('C8:E20'))
      .setOption('title', 'Hourly OB Removal — BCM')
      .setOption('useFirstColumnAsDomain', true)
      .setOption('useFirstRowAsHeaders', true)
      .setOption('legend', { position: 'bottom' })
      .setOption('series', {
        0: { type: 'bars', color: '#0f766e', targetAxisIndex: 0 },
        1: { type: 'bars', color: '#f59e0b', targetAxisIndex: 0 },
        2: { type: 'line', color: '#b91c1c', targetAxisIndex: 1, lineWidth: 2 }
      })
      .setOption('vAxes', {
        0: { title: 'BCM' },
        1: { title: 'Achievement', format: '0%' }
      })
      .setOption('hAxis', { title: 'Interval' })
      .setOption('interpolateNulls', false)
      .setPosition(23, 1, 0, 0)
      .build();

    const coalChart = newSheet.newChart()
      .setChartType(Charts.ChartType.COMBO)
      .addRange(newSheet.getRange('A8:A20'))
      .addRange(newSheet.getRange('F8:H20'))
      .setOption('title', 'Hourly COAL Mining — Ton')
      .setOption('useFirstColumnAsDomain', true)
      .setOption('useFirstRowAsHeaders', true)
      .setOption('legend', { position: 'bottom' })
      .setOption('series', {
        0: { type: 'bars', color: '#2563eb', targetAxisIndex: 0 },
        1: { type: 'bars', color: '#f59e0b', targetAxisIndex: 0 },
        2: { type: 'line', color: '#7c3aed', targetAxisIndex: 1, lineWidth: 2 }
      })
      .setOption('vAxes', {
        0: { title: 'Ton' },
        1: { title: 'Achievement', format: '0%' }
      })
      .setOption('hAxis', { title: 'Interval' })
      .setOption('interpolateNulls', false)
      .setPosition(23, 10, 0, 0)
      .build();

    newSheet.insertChart(obChart);
    newSheet.insertChart(coalChart);
    ss.setActiveSheet(newSheet);
    ss.toast('Hourly Report dibuat. COAL per jam akan tampil setelah kolom Time di Pit To Port terisi.', 'Hourly Report', 8);
  } catch (error) {
    if (ss.getSheetByName(targetName) === newSheet) ss.deleteSheet(newSheet);
    throw error;
  }
}

/** Converts formula argument separators to match the spreadsheet locale. */
function hourlyReportFormula_(formula, locale) {
  const normalized = String(locale || '').toLowerCase();
  const semicolonLocales = /^(in|id|de|fr|es|it|pt|nl|ru|pl|tr|sv|da|fi|no|cs|sk|hu|el|ro|hr|bg|uk|vi|th|hi|bn|fa|ar)(_|$)/;
  return semicolonLocales.test(normalized) ? formula.replace(/,/g, ';') : formula;
}
