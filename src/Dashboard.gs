/**
 * Dashboard.gs
 * Renders the Setup tab and the Yearly Dashboard tab (KPI strip,
 * 12-month rollup matrix, YTD habit performance, and yearly embedded charts).
 */
var HTDashboard = (function () {
  function buildSetupSheet(ss, initialConfig) {
    var t = HTConfig.THEME;
    var lay = HTConfig.getSetupLayout();
    var tz = ss.getSpreadsheetTimeZone() || HTConfig.DEFAULTS.TIMEZONE_FALLBACK;
    var cfg = initialConfig || HTConfig.getDefaultConfig(HTCalc.getCurrentYear(tz));

    var sheet = HTStyles.getOrCreateSheet(ss, HTConfig.SHEETS.SETUP, 1);
    HTStyles.resetSheetSurface(sheet);
    HTStyles.ensureExactGridSize(sheet, lay.habitsStartRow + lay.habitsMaxRows + 2, 15);
    HTStyles.applyCanvasBase(sheet);

    HTStyles.styleBanner(sheet.getRange(lay.titleRow, 1, 1, 15), '  HABIT TRACKER — SETUP & CONFIGURATION', 14);
    sheet.getRange(lay.subtitleRow, 1, 1, 15).merge()
      .setValue('Edit habits, goals, metrics, or year below, then run  Habit Tracker → Sync Habits & Layout (Safe).  Keep IDs (H01, M01…) unchanged to preserve history.')
      .setBackground(t.surfaceMuted)
      .setFontColor(t.textSecondary)
      .setFontSize(8.5);

    // General Settings
    HTStyles.styleSectionHeader(sheet.getRange(lay.settingsHeaderRow, 1, 1, 7), '  GENERAL SETTINGS');
    var settingsRows = [
      ['Target Year', cfg.year, 'Calendar year for Jan–Dec (handles leap years automatically)'],
      ['Week Grouping', cfg.weekStart, 'Monday, Sunday, or Fixed 7-Day blocks'],
      ['Include Daily Note Row', cfg.includeNotes, 'Show a lightweight reflection row under mental-state metrics']
    ];
    sheet.getRange(lay.settings.yearRow, 1, 3, 3).setValues(settingsRows);
    sheet.getRange(lay.settings.yearRow, 1, 3, 1).setBackground(t.surfaceMuted).setFontWeight('bold').setFontColor(t.textPrimary);
    sheet.getRange(lay.settings.yearRow, 2, 3, 1).setBackground(t.surface).setFontWeight('bold').setFontColor(t.blue).setHorizontalAlignment('center');
    for (var sr = 0; sr < 3; sr++) {
      sheet.getRange(lay.settings.yearRow + sr, 3, 1, 5).merge()
        .setBackground(t.surface).setFontColor(t.textSecondary).setFontSize(8);
    }
    HTStyles.applyHairlineGrid(sheet.getRange(lay.settings.yearRow, 1, 3, 7));
    HTStyles.applyOuterBorder(sheet.getRange(lay.settingsHeaderRow, 1, 4, 7), t.borderMedium);

    sheet.getRange(lay.settings.yearRow, lay.settings.valueCol)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(2020, 2100).setAllowInvalid(false).build())
      .setNumberFormat('0');
    sheet.getRange(lay.settings.weekStartRow, lay.settings.valueCol)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(HTConfig.VALID_WEEK_MODES, true).setAllowInvalid(false).build());
    sheet.getRange(lay.settings.includeNotesRow, lay.settings.valueCol)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());

    // Quick Guide Panel
    HTStyles.styleSectionHeader(sheet.getRange(lay.settingsHeaderRow, 9, 1, 7), '  QUICK GUIDE');
    var tips = [
      ['1. Goal Formula', 'Weekly Goal scales to each month\'s days (e.g. 5×/wk → 22 in 31-day months).'],
      ['2. Monthly Override', 'Leave blank to auto-scale, or enter a fixed count (e.g. 20) to override every month.'],
      ['3. Inverted Scale', 'Check Invert Scale for metrics like Stress where lower scores highlight green.']
    ];
    for (var tr = 0; tr < tips.length; tr++) {
      sheet.getRange(lay.settings.yearRow + tr, 9).setValue(tips[tr][0])
        .setBackground(t.surfaceMuted).setFontWeight('bold').setFontColor(t.textPrimary).setFontSize(8);
      sheet.getRange(lay.settings.yearRow + tr, 10, 1, 6).merge().setValue(tips[tr][1])
        .setBackground(t.surface).setFontColor(t.textSecondary).setFontSize(8);
    }
    HTStyles.applyHairlineGrid(sheet.getRange(lay.settings.yearRow, 9, 3, 7));
    HTStyles.applyOuterBorder(sheet.getRange(lay.settingsHeaderRow, 9, 4, 7), t.borderMedium);

    // Habits Registry
    HTStyles.styleSectionHeader(sheet.getRange(lay.habitsHeaderRow, 1, 1, 7), '  HABITS REGISTRY  (Up to ' + lay.habitsMaxRows + ' habits)');
    sheet.getRange(lay.habitsColHeaderRow, 1, 1, 7).setValues([['ID', 'Habit Name', 'Category', 'Weekly\nGoal', 'Monthly\nOverride', 'Active', 'Color']]);
    HTStyles.styleTableHeader(sheet.getRange(lay.habitsColHeaderRow, 1, 1, 7));

    var habitRows = [];
    for (var h = 0; h < lay.habitsMaxRows; h++) {
      if (h < cfg.habits.length) {
        var item = cfg.habits[h];
        habitRows.push([
          item.id || ('H' + ('0' + (h + 1)).slice(-2)),
          item.name || '',
          item.category || 'General',
          item.weeklyGoal || 5,
          item.monthlyOverride !== undefined ? item.monthlyOverride : '',
          item.active !== false,
          item.color || t.emeraldDark
        ]);
      } else {
        habitRows.push(['', '', '', '', '', false, '']);
      }
    }
    var habitDataRange = sheet.getRange(lay.habitsStartRow, 1, lay.habitsMaxRows, 7);
    habitDataRange.setValues(habitRows).setBackground(t.surface).setFontSize(9);
    HTStyles.applyHairlineGrid(habitDataRange);
    HTStyles.applyOuterBorder(sheet.getRange(lay.habitsColHeaderRow, 1, lay.habitsMaxRows + 1, 7), t.borderMedium);

    sheet.getRange(lay.habitsStartRow, lay.habitsCols.id, lay.habitsMaxRows, 1).setHorizontalAlignment('center').setFontColor(t.textMuted);
    sheet.getRange(lay.habitsStartRow, lay.habitsCols.category, lay.habitsMaxRows, 1).setHorizontalAlignment('center');
    sheet.getRange(lay.habitsStartRow, lay.habitsCols.weeklyGoal, lay.habitsMaxRows, 2).setHorizontalAlignment('center').setNumberFormat('0');
    sheet.getRange(lay.habitsStartRow, lay.habitsCols.weeklyGoal, lay.habitsMaxRows, 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(1, 7).setAllowInvalid(true).build());
    sheet.getRange(lay.habitsStartRow, lay.habitsCols.active, lay.habitsMaxRows, 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build()).setHorizontalAlignment('center');
    sheet.getRange(lay.habitsStartRow, lay.habitsCols.color, lay.habitsMaxRows, 1).setHorizontalAlignment('center').setFontColor(t.textSecondary).setFontSize(8);

    // Mental-State Metrics Table
    HTStyles.styleSectionHeader(sheet.getRange(lay.metricsHeaderRow, 9, 1, 7), '  MENTAL-STATE METRICS');
    sheet.getRange(lay.metricsColHeaderRow, 9, 1, 7).setValues([['ID', 'Metric Name', 'Min', 'Max', 'Invert\nScale', 'Active', 'Color']]);
    HTStyles.styleTableHeader(sheet.getRange(lay.metricsColHeaderRow, 9, 1, 7));

    var metricRows = [];
    for (var m = 0; m < lay.metricsMaxRows; m++) {
      if (m < cfg.metrics.length) {
        var met = cfg.metrics[m];
        metricRows.push([
          met.id || ('M' + ('0' + (m + 1)).slice(-2)),
          met.name || '',
          met.min !== undefined ? met.min : 1,
          met.max !== undefined ? met.max : 5,
          !!met.invertScale,
          met.active !== false,
          met.color || t.chartSeries[m % t.chartSeries.length]
        ]);
      } else {
        metricRows.push(['', '', '', '', false, false, '']);
      }
    }
    var metricDataRange = sheet.getRange(lay.metricsStartRow, 9, lay.metricsMaxRows, 7);
    metricDataRange.setValues(metricRows).setBackground(t.surface).setFontSize(9);
    HTStyles.applyHairlineGrid(metricDataRange);
    HTStyles.applyOuterBorder(sheet.getRange(lay.metricsColHeaderRow, 9, lay.metricsMaxRows + 1, 7), t.borderMedium);

    sheet.getRange(lay.metricsStartRow, lay.metricsCols.id, lay.metricsMaxRows, 1).setHorizontalAlignment('center').setFontColor(t.textMuted);
    sheet.getRange(lay.metricsStartRow, lay.metricsCols.min, lay.metricsMaxRows, 2).setHorizontalAlignment('center').setNumberFormat('0');
    sheet.getRange(lay.metricsStartRow, lay.metricsCols.invertScale, lay.metricsMaxRows, 2)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build()).setHorizontalAlignment('center');
    sheet.getRange(lay.metricsStartRow, lay.metricsCols.color, lay.metricsMaxRows, 1).setHorizontalAlignment('center').setFontColor(t.textSecondary).setFontSize(8);

    // Dimensions & Tab styling
    var colWidths = [56, 230, 100, 72, 76, 60, 78, 28, 54, 150, 50, 50, 62, 58, 78];
    for (var cw = 0; cw < colWidths.length; cw++) {
      sheet.setColumnWidth(cw + 1, colWidths[cw]);
    }
    sheet.setRowHeight(lay.titleRow, 40);
    sheet.setRowHeight(lay.subtitleRow, 24);
    sheet.setRowHeight(3, 12);
    sheet.setRowHeight(lay.settingsHeaderRow, 24);
    sheet.setRowHeights(lay.settings.yearRow, 3, 24);
    sheet.setRowHeight(8, 16);
    sheet.setRowHeight(lay.habitsHeaderRow, 24);
    sheet.setRowHeight(lay.habitsColHeaderRow, 32);
    sheet.setRowHeights(lay.habitsStartRow, lay.habitsMaxRows, 22);
    sheet.setTabColor(t.slateAccent);
    sheet.setFrozenRows(lay.titleRow);

    return sheet;
  }

  function buildDashboardCharts(sheet, dashLayout, config) {
    var t = HTConfig.THEME;
    var font = HTConfig.DEFAULTS.FONT_FAMILY;
    var rows = dashLayout.rows;
    var metrics = config.metrics || [];

    HTStyles.removeAllCharts(sheet);

    var monthRange = sheet.getRange(rows.monthlyHeader, 1, 13, 1);
    var pctRange = sheet.getRange(rows.monthlyHeader, 5, 13, 1);

    // 1. January–December Completion % (Soft Sage Green Area Chart)
    sheet.insertChart(
      sheet.newChart()
        .setChartType(Charts.ChartType.AREA)
        .addRange(monthRange)
        .addRange(pctRange)
        .setNumHeaders(1)
        .setPosition(rows.chartTopAnchor, 1, 0, 0)
        .setOption('title', 'Completion % (January – December ' + config.year + ')')
        .setOption('fontName', font)
        .setOption('titleTextStyle', { fontName: font, color: t.textPrimary, fontSize: 11, bold: true })
        .setOption('legend', { position: 'none' })
        .setOption('backgroundColor', t.surface)
        .setOption('colors', [t.chartAreaStroke])
        .setOption('areaOpacity', 0.28)
        .setOption('lineWidth', 2.2)
        .setOption('pointSize', 3)
        .setOption('curveType', 'none')
        .setOption('vAxis', {
          minValue: 0,
          maxValue: 1,
          format: '0%',
          gridlines: { color: t.borderLight },
          textStyle: { fontName: font, color: t.textSecondary, fontSize: 9 }
        })
        .setOption('hAxis', {
          gridlines: { color: t.borderLight },
          textStyle: { fontName: font, color: t.textPrimary, fontSize: 8.5 }
        })
        .setOption('chartArea', { left: 48, top: 44, width: '86%', height: '66%' })
        .setOption('width', 565)
        .setOption('height', 290)
        .build()
    );

    // 2. Monthly Mental-State Averages (placed cleanly beside chart 1)
    if (metrics.length > 0) {
      var mentalColors = [];
      var minAxis = metrics[0].min;
      var maxAxis = metrics[0].max;
      for (var i = 0; i < metrics.length; i++) {
        mentalColors.push(metrics[i].color || t.chartSeries[i % t.chartSeries.length]);
        if (metrics[i].min < minAxis) minAxis = metrics[i].min;
        if (metrics[i].max > maxAxis) maxAxis = metrics[i].max;
      }
      var metricAvgRange = sheet.getRange(rows.monthlyHeader, dashLayout.monthlyBaseCols + 1, 13, metrics.length);

      sheet.insertChart(
        sheet.newChart()
          .setChartType(Charts.ChartType.LINE)
          .addRange(monthRange)
          .addRange(metricAvgRange)
          .setNumHeaders(1)
          .setPosition(rows.chartTopAnchor, 7, 0, 0)
          .setOption('title', 'Monthly Mental-State Averages (' + config.year + ')')
          .setOption('fontName', font)
          .setOption('titleTextStyle', { fontName: font, color: t.textPrimary, fontSize: 11, bold: true })
          .setOption('legend', { position: 'top', alignment: 'end', textStyle: { fontName: font, color: t.textSecondary, fontSize: 9 } })
          .setOption('backgroundColor', t.surface)
          .setOption('colors', mentalColors)
          .setOption('curveType', 'function')
          .setOption('lineWidth', 2.2)
          .setOption('pointSize', 3.5)
          .setOption('interpolateNulls', true)
          .setOption('vAxis', {
            minValue: minAxis,
            maxValue: maxAxis,
            gridlines: { color: t.borderLight },
            textStyle: { fontName: font, color: t.textSecondary, fontSize: 9 }
          })
          .setOption('hAxis', { textStyle: { fontName: font, color: t.textPrimary, fontSize: 8.5 } })
          .setOption('chartArea', { left: 44, top: 48, width: '88%', height: '64%' })
          .setOption('width', 544)
          .setOption('height', 290)
          .build()
      );
    }

    // 3. YTD Habit Goal vs Actual
    if (dashLayout.habitCount > 0) {
      var ytdHabitRange = sheet.getRange(rows.habitHeader, 3, dashLayout.safeHabits + 1, 3);
      sheet.insertChart(
        sheet.newChart()
          .setChartType(Charts.ChartType.BAR)
          .addRange(ytdHabitRange)
          .setNumHeaders(1)
          .setPosition(rows.habitChartAnchor, 1, 0, 0)
          .setOption('title', 'YTD Habit Goal vs Actual (' + config.year + ')')
          .setOption('fontName', font)
          .setOption('titleTextStyle', { fontName: font, color: t.textPrimary, fontSize: 11, bold: true })
          .setOption('legend', { position: 'top', alignment: 'end', textStyle: { fontName: font, color: t.textSecondary, fontSize: 9 } })
          .setOption('backgroundColor', t.surface)
          .setOption('colors', [t.chartGoalBar, t.chartActualBar])
          .setOption('hAxis', {
            minValue: 0,
            gridlines: { color: t.borderLight },
            textStyle: { fontName: font, color: t.textSecondary, fontSize: 9 }
          })
          .setOption('vAxis', { textStyle: { fontName: font, color: t.textPrimary, fontSize: 9 } })
          .setOption('chartArea', { left: 190, top: 48, width: '74%', height: '74%' })
          .setOption('width', 1156)
          .setOption('height', Math.max(280, Math.min(520, 100 + dashLayout.safeHabits * 22)))
          .build()
      );
    }
  }

  function buildYearlyDashboard(ss, config, skipCharts) {
    var t = HTConfig.THEME;
    var habits = config.habits || [];
    var metrics = config.metrics || [];
    var months = HTConfig.SHEETS.MONTHS;
    var dashLayout = HTCalc.buildDashboardLayout(habits.length, metrics.length);
    var rows = dashLayout.rows;
    var totalCols = dashLayout.totalCols;

    var sheet = HTStyles.getOrCreateSheet(ss, HTConfig.SHEETS.DASHBOARD, 0);
    if (sheet.getIndex() !== 1) {
      ss.setActiveSheet(sheet);
      ss.moveActiveSheet(1);
    }

    HTStyles.resetSheetSurface(sheet);
    HTStyles.ensureExactGridSize(sheet, rows.habitChartAnchor + 26, totalCols);
    HTStyles.applyCanvasBase(sheet);

    var monthLayouts = [];
    var monthSheetIds = [];
    for (var m = 0; m < 12; m++) {
      monthLayouts.push(
        HTCalc.buildMonthlyLayout(config.year, m, habits.length, metrics.length, config.includeNotes, config.weekStart)
      );
      var mSheet = ss.getSheetByName(months[m]);
      monthSheetIds.push(mSheet ? mSheet.getSheetId() : null);
    }

    // 1. Yearly Statistics Banner
    HTStyles.styleBanner(sheet.getRange(rows.title, 1, 1, totalCols), '  YEARLY STATISTICS  •  ' + config.year, 16);
    var leapNote = HTCalc.isLeapYear(config.year) ? 'Leap Year (366 days)' : '365 days';
    sheet.getRange(rows.subtitle, 1, 1, totalCols).merge()
      .setValue('Live annual rollup across Jan–Dec  •  ' + leapNote + '  •  Week Grouping: ' + config.weekStart + '  •  Click any month name below to jump to its sheet')
      .setBackground(t.surfaceMuted)
      .setFontColor(t.textSecondary)
      .setFontSize(8.5);

    // 2. Executive KPI Strip
    var mStart = rows.monthlyStart;
    var mEnd = rows.monthlyEnd;
    var monthPctRange = HTCalc.rangeA1(mStart, 5, mEnd, 5);
    var monthNameRange = HTCalc.rangeA1(mStart, 1, mEnd, 1);
    var bestMonthFormula = '=IFERROR(IF(MAX(' + monthPctRange + ')>0,' +
      'INDEX(' + monthNameRange + ',MATCH(MAX(' + monthPctRange + '),' + monthPctRange + ',0))' +
      '&" ("&TEXT(MAX(' + monthPctRange + '),"0%")&")","—"),"—")';
    var avgMoodFormula = metrics.length > 0
      ? '=IFERROR(AVERAGE(' + HTCalc.rangeA1(mStart, dashLayout.monthlyBaseCols + 1, mEnd, dashLayout.monthlyBaseCols + 1) + '),"—")'
      : '="—"';

    HTStyles.styleKpiCard(sheet.getRange(rows.kpiLabel, 1, 1, 2), sheet.getRange(rows.kpiValue, 1, 1, 2), 'YTD COMPLETION', '=' + HTCalc.a1(rows.monthlyTotal, 5), true, '0.0%', t.emeraldDark);
    HTStyles.styleKpiCard(sheet.getRange(rows.kpiLabel, 3, 1, 2), sheet.getRange(rows.kpiValue, 3, 1, 2), 'TOTAL ANNUAL COMPLETIONS', '=' + HTCalc.a1(rows.monthlyTotal, 4), true, '#,##0', t.headerDark);
    HTStyles.styleKpiCard(sheet.getRange(rows.kpiLabel, 5, 1, 2), sheet.getRange(rows.kpiValue, 5, 1, 2), 'ANNUAL GOAL', '=' + HTCalc.a1(rows.monthlyTotal, 3), true, '#,##0', t.textSecondary);
    HTStyles.styleKpiCard(sheet.getRange(rows.kpiLabel, 7, 1, 2), sheet.getRange(rows.kpiValue, 7, 1, 2), 'BEST-PERFORMING MONTH', bestMonthFormula, true, null, t.emeraldDark);
    HTStyles.styleKpiCard(sheet.getRange(rows.kpiLabel, 9, 1, 2), sheet.getRange(rows.kpiValue, 9, 1, 2), metrics.length > 0 ? ('AVG ' + metrics[0].name.toUpperCase()) : 'AVG MOOD', avgMoodFormula, true, '0.0', t.textSecondary);
    if (totalCols - 10 >= 1) {
      HTStyles.styleKpiCard(sheet.getRange(rows.kpiLabel, 11, 1, totalCols - 10), sheet.getRange(rows.kpiValue, 11, 1, totalCols - 10), 'ACTIVE HABITS', habits.length, false, '0', t.headerDark);
    }

    // 3. 12 Monthly Summary Sections (3 × 4 Card Grid with Direct Sheet Links)
    HTStyles.styleSectionHeader(
      sheet.getRange(rows.cardsTitle, 1, 1, 12),
      '  12 MONTHLY SUMMARY SECTIONS  (Click any month title to open its sheet)'
    );

    for (var cm = 0; cm < 12; cm++) {
      var gridRow = Math.floor(cm / 4);
      var gridCol = cm % 4;
      var cardTop = rows.cardsStart + gridRow * (dashLayout.cardHeight + dashLayout.cardGap);
      var cardLeft = 1 + gridCol * 3; // 3 columns per card across A..L
      var shName = months[cm];
      var ml = monthLayouts[cm];
      var fullLabel = HTConfig.MONTH_FULL_NAMES[cm].toUpperCase() + '  ↗';

      var activeRef = HTCalc.sheetRef(shName, ml.kpiCells.activeHabits.row, ml.kpiCells.activeHabits.col, true);
      var goalRef = HTCalc.sheetRef(shName, ml.kpiCells.goalTotal.row, ml.kpiCells.goalTotal.col, true);
      var actualRef = HTCalc.sheetRef(shName, ml.kpiCells.completedTotal.row, ml.kpiCells.completedTotal.col, true);
      var bestDayRef = HTCalc.sheetRef(shName, ml.kpiCells.bestDay.row, ml.kpiCells.bestDay.col, true);

      // Header row (clickable link to monthly tab)
      var hdrRng = sheet.getRange(cardTop, cardLeft, 1, 3).merge();
      var navVal = HTCalc.buildSheetNavFormula(monthSheetIds[cm], fullLabel);
      if (String(navVal).charAt(0) === '=') {
        hdrRng.setFormula(navVal);
      } else {
        hdrRng.setValue(navVal);
      }
      hdrRng.setBackground(t.headerMid)
        .setFontColor(t.headerText)
        .setFontSize(8.5)
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setBorder(true, true, true, true, false, false, t.borderMedium, SpreadsheetApp.BorderStyle.SOLID)
        .setBorder(true, null, null, null, null, null, t.emerald, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

      // Labels row
      sheet.getRange(cardTop + 1, cardLeft, 1, 3)
        .setValues([['Habits', 'Completed', 'Completion %']])
        .setBackground(t.surface)
        .setFontColor(t.textMuted)
        .setFontSize(7)
        .setFontWeight('bold')
        .setHorizontalAlignment('center');

      // Values row (gracefully handles empty months / errors)
      var cPctRef = HTCalc.a1(cardTop + 2, cardLeft + 2);
      var cActualRef = HTCalc.a1(cardTop + 2, cardLeft + 1);
      sheet.getRange(cardTop + 2, cardLeft, 1, 3)
        .setFormulas([[
          '=IFERROR(' + activeRef + ',0)',
          '=IFERROR(' + actualRef + ',0)',
          '=IFERROR(IF(' + goalRef + '>0,' + actualRef + '/' + goalRef + ',0),0)'
        ]])
        .setBackground(t.surface)
        .setFontWeight('bold')
        .setFontSize(10.5)
        .setHorizontalAlignment('center');
      sheet.getRange(cardTop + 2, cardLeft).setNumberFormat('0').setFontColor(t.textSecondary);
      sheet.getRange(cardTop + 2, cardLeft + 1).setNumberFormat('#,##0').setFontColor(t.headerDark);
      sheet.getRange(cardTop + 2, cardLeft + 2).setNumberFormat('0.0%').setFontColor(t.emeraldDark);

      // Full-width monthly progress bar
      sheet.getRange(cardTop + 3, cardLeft, 1, 3).merge()
        .setFormula('=SPARKLINE(MIN(1,MAX(0,' + cPctRef + ')),{"charttype","bar";"max",1;"color1","' + t.emerald + '"})')
        .setBackground(t.surface);

      // Footer (Best Day or calm "No data yet" message)
      sheet.getRange(cardTop + 4, cardLeft, 1, 3).merge()
        .setFormula('=IFERROR(IF(' + cActualRef + '>0,"Best: "&' + bestDayRef + ',"No data yet"),"No data yet")')
        .setBackground(t.surfaceAlt)
        .setFontColor(t.textSecondary)
        .setFontSize(7.5)
        .setHorizontalAlignment('center');

      HTStyles.applyOuterBorder(sheet.getRange(cardTop, cardLeft, dashLayout.cardHeight, 3), t.borderMedium);
    }

    // 4. 12-Month Summary Matrix (with clickable nav links; feeds Area & Line charts)
    var tableCols = dashLayout.monthlyBaseCols + metrics.length;
    HTStyles.styleSectionHeader(sheet.getRange(rows.monthlyTitle, 1, 1, tableCols), '  MONTHLY SUMMARY TABLE (JAN – DEC)');
    var mHeaders = ['Month', 'Active\nHabits', 'Goal', 'Completed', 'Completion %', 'Progress', 'Best Day'];
    for (var mh = 0; mh < metrics.length; mh++) mHeaders.push(metrics[mh].name);
    sheet.getRange(rows.monthlyHeader, 1, 1, tableCols).setValues([mHeaders]);
    HTStyles.styleTableHeader(sheet.getRange(rows.monthlyHeader, 1, 1, tableCols));

    var monthNavMatrix = [];
    var monthFormulaMatrix = [];
    for (var i = 0; i < 12; i++) {
      monthNavMatrix.push([HTCalc.buildSheetNavFormula(monthSheetIds[i], HTConfig.MONTH_FULL_NAMES[i])]);
      monthFormulaMatrix.push(
        HTCalc.buildDashboardMonthRowFormulas(months[i], monthLayouts[i], mStart + i, metrics.length)
      );
    }

    sheet.getRange(mStart, 1, 12, 1).setValues(monthNavMatrix).setFontWeight('bold').setFontColor(t.emeraldDark).setHorizontalAlignment('left').setBackground(t.surface);
    sheet.getRange(mStart, 2, 12, tableCols - 1).setFormulas(monthFormulaMatrix).setHorizontalAlignment('center').setBackground(t.surface);

    sheet.getRange(rows.monthlyTotal, 1).setValue('YEAR TOTAL / AVG').setFontWeight('bold').setHorizontalAlignment('left');
    var totalFormulas = [
      '=IFERROR(ROUND(AVERAGE(B' + mStart + ':B' + mEnd + '),0),0)',
      '=SUM(C' + mStart + ':C' + mEnd + ')',
      '=SUM(D' + mStart + ':D' + mEnd + ')',
      '=IF(C' + rows.monthlyTotal + '>0,D' + rows.monthlyTotal + '/C' + rows.monthlyTotal + ',0)',
      '=SPARKLINE(MIN(1,E' + rows.monthlyTotal + '),{"charttype","bar";"max",1;"color1","' + t.emeraldDark + '"})',
      ''
    ];
    for (var mt = 0; mt < metrics.length; mt++) {
      var mColLet = HTCalc.colToLetter(dashLayout.monthlyBaseCols + 1 + mt);
      totalFormulas.push('=IFERROR(AVERAGE(' + mColLet + mStart + ':' + mColLet + mEnd + '),"")');
    }
    sheet.getRange(rows.monthlyTotal, 2, 1, tableCols - 1).setFormulas([totalFormulas]).setHorizontalAlignment('center');
    sheet.getRange(rows.monthlyTotal, 1, 1, tableCols).setBackground(t.surfaceMuted).setFontWeight('bold');

    sheet.getRange(mStart, 2, 13, 3).setNumberFormat('#,##0');
    sheet.getRange(mStart, 5, 13, 1).setNumberFormat('0.0%').setFontWeight('bold');
    if (metrics.length > 0) {
      sheet.getRange(mStart, dashLayout.monthlyBaseCols + 1, 13, metrics.length).setNumberFormat('0.0');
    }
    HTStyles.applyHairlineGrid(sheet.getRange(mStart, 1, 13, tableCols));
    HTStyles.applyOuterBorder(sheet.getRange(rows.monthlyHeader, 1, 14, tableCols), t.borderMedium);

    // YTD Habit Performance Table
    var habitColsCount = 7;
    HTStyles.styleSectionHeader(sheet.getRange(rows.habitTitle, 1, 1, habitColsCount), '  YTD HABIT PERFORMANCE (ALL 12 MONTHS)');
    sheet.getRange(rows.habitHeader, 1, 1, habitColsCount).setValues([['ID', 'Category', 'Habit', 'Goal', 'Actual', '%', 'Progress']]);
    HTStyles.styleTableHeader(sheet.getRange(rows.habitHeader, 1, 1, habitColsCount));

    var cfRules = [HTStyles.buildPercentHeatRule(sheet.getRange(mStart, 5, 12, 1))];
    if (habits.length > 0) {
      var hStatic = [];
      var hFormulas = [];
      for (var h = 0; h < habits.length; h++) {
        hStatic.push([habits[h].id, habits[h].category, habits[h].name]);
        hFormulas.push(
          HTCalc.buildDashboardHabitRowFormulas(months, monthLayouts, h, rows.habitStart + h, habits[h].color)
        );
      }
      sheet.getRange(rows.habitStart, 1, habits.length, 3).setValues(hStatic).setBackground(t.surface);
      sheet.getRange(rows.habitStart, 4, habits.length, 4).setFormulas(hFormulas).setBackground(t.surface);
      sheet.getRange(rows.habitStart, 1, habits.length, 1).setHorizontalAlignment('center').setFontColor(t.textMuted).setFontSize(8);
      sheet.getRange(rows.habitStart, 2, habits.length, 1).setHorizontalAlignment('center').setFontColor(t.textSecondary).setFontSize(8);
      sheet.getRange(rows.habitStart, 3, habits.length, 1).setFontWeight('bold').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
      sheet.getRange(rows.habitStart, 4, habits.length, 2).setHorizontalAlignment('center').setNumberFormat('#,##0');
      sheet.getRange(rows.habitStart, 6, habits.length, 1).setHorizontalAlignment('center').setNumberFormat('0.0%').setFontWeight('bold');
      HTStyles.applyHairlineGrid(sheet.getRange(rows.habitStart, 1, habits.length, habitColsCount));
      HTStyles.applyOuterBorder(sheet.getRange(rows.habitHeader, 1, habits.length + 1, habitColsCount), t.borderMedium);
      cfRules.push(HTStyles.buildPercentHeatRule(sheet.getRange(rows.habitStart, 6, habits.length, 1)));
    } else {
      sheet.getRange(rows.habitStart, 1, 1, habitColsCount).merge()
        .setValue('Add active habits in the Setup tab and run Sync to populate YTD habit stats.')
        .setBackground(t.surface).setFontColor(t.textMuted).setHorizontalAlignment('center');
    }

    for (var mcf = 0; mcf < metrics.length; mcf++) {
      var metColRange = sheet.getRange(mStart, dashLayout.monthlyBaseCols + 1 + mcf, 12, 1);
      cfRules.push(HTStyles.buildMetricHeatRule(metColRange, metrics[mcf].min, metrics[mcf].max, metrics[mcf].invertScale));
    }
    sheet.setConditionalFormatRules(cfRules);

    // Dimensions (balanced 3×4 card grid + side-by-side top charts)
    var colWidths = [108, 84, 152, 80, 88, 100, 104, 88, 88, 88, 88, 88];
    for (var cw = 0; cw < colWidths.length; cw++) {
      sheet.setColumnWidth(cw + 1, colWidths[cw]);
    }
    for (var ec = 13; ec <= totalCols; ec++) sheet.setColumnWidth(ec, 86);

    sheet.setRowHeight(rows.title, 42);
    sheet.setRowHeight(rows.subtitle, 22);
    sheet.setRowHeight(rows.kpiLabel, 17);
    sheet.setRowHeight(rows.kpiValue, 28);
    sheet.setRowHeight(5, 10);
    sheet.setRowHeight(rows.cardsTitle, 24);
    for (var gr = 0; gr < 3; gr++) {
      var cTop = rows.cardsStart + gr * (dashLayout.cardHeight + dashLayout.cardGap);
      sheet.setRowHeight(cTop, 20);
      sheet.setRowHeight(cTop + 1, 14);
      sheet.setRowHeight(cTop + 2, 22);
      sheet.setRowHeight(cTop + 3, 12);
      sheet.setRowHeight(cTop + 4, 16);
      if (gr < 2) sheet.setRowHeight(cTop + 5, 10);
    }
    sheet.setRowHeight(rows.monthlyTitle, 24);
    sheet.setRowHeight(rows.monthlyHeader, 28);
    sheet.setRowHeights(mStart, 12, 23);
    sheet.setRowHeight(rows.monthlyTotal, 25);
    sheet.setRowHeight(rows.habitTitle, 24);
    sheet.setRowHeight(rows.habitHeader, 28);
    if (habits.length > 0) sheet.setRowHeights(rows.habitStart, habits.length, 24);

    sheet.setFrozenRows(rows.title);
    sheet.setTabColor(t.headerDark);

    if (!skipCharts) {
      SpreadsheetApp.flush();
      buildDashboardCharts(sheet, dashLayout, config);
    }

    return { sheet: sheet, layout: dashLayout };
  }

  return {
    buildSetupSheet: buildSetupSheet,
    buildDashboardCharts: buildDashboardCharts,
    buildYearlyDashboard: buildYearlyDashboard
  };
})();
