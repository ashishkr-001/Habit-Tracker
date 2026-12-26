/**
 * MonthlyTracker.gs
 * Renders monthly sheets (Jan..Dec), builds idempotent monthly charts,
 * and handles non-destructive snapshot & restore of user entries by ID + ISO date.
 */
var HTMonthlyTracker = (function () {
  function emptySnapshot() {
    return {
      habits: {},
      metrics: {},
      notes: {},
      habitNames: {},
      habitCategories: {},
      habitGoals: {}
    };
  }

  /**
   * Snapshots existing check-ins, mental-state entries, daily notes,
   * and inline habit edits (name/category/goal) from a monthly sheet.
   */
  function snapshot(sheet, timeZone) {
    var snap = emptySnapshot();
    if (!sheet) return snap;

    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    var dayStartCol = HTCalc.MONTHLY_COLS.DAY_START;
    if (lastRow < 8 || lastCol < dayStartCol) return snap;

    var values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    var tz = timeZone || HTConfig.DEFAULTS.TIMEZONE_FALLBACK;

    var dateRowIdx = -1;
    for (var r = 0; r < Math.min(12, values.length); r++) {
      if (values[r][dayStartCol - 1] instanceof Date) {
        dateRowIdx = r;
        break;
      }
    }
    if (dateRowIdx === -1) return snap;

    var colDates = {};
    for (var c = dayStartCol - 1; c < lastCol; c++) {
      var cellVal = values[dateRowIdx][c];
      if (cellVal instanceof Date && !isNaN(cellVal.getTime())) {
        colDates[c] = HTCalc.toIsoDate(cellVal, tz);
      }
    }

    for (var rowIdx = dateRowIdx + 1; rowIdx < values.length; rowIdx++) {
      var idVal = String(values[rowIdx][0] || '').trim();
      var catVal = String(values[rowIdx][1] || '').trim();
      var nameVal = String(values[rowIdx][2] || '').trim();
      var goalVal = values[rowIdx][3];
      if (idVal === 'WEEKLY SUMMARY' || idVal === 'CHART DATA (AUTO)' || nameVal === 'CHART DATA (AUTO)') break;

      if (idVal && /^H\d+$/i.test(idVal)) {
        var upperId = idVal.toUpperCase();
        if (nameVal && nameVal !== '(Add habits in Setup tab)') {
          snap.habitNames[upperId] = nameVal;
        }
        if (catVal) {
          snap.habitCategories[upperId] = catVal;
        }
        if (goalVal !== '' && goalVal !== null && !isNaN(Number(goalVal)) && Number(goalVal) > 0) {
          snap.habitGoals[upperId] = Number(goalVal);
        }
        for (var hc in colDates) {
          if (colDates.hasOwnProperty(hc) && values[rowIdx][Number(hc)] === true) {
            snap.habits[HTCalc.makeEntryKey(upperId, colDates[hc])] = true;
          }
        }
      } else if (idVal && /^M\d+$/i.test(idVal)) {
        for (var mc in colDates) {
          if (colDates.hasOwnProperty(mc)) {
            var mv = values[rowIdx][Number(mc)];
            if (mv !== '' && mv !== null && !isNaN(Number(mv))) {
              snap.metrics[HTCalc.makeEntryKey(idVal, colDates[mc])] = Number(mv);
            }
          }
        }
      } else if (nameVal === 'Daily Note') {
        for (var nc in colDates) {
          if (colDates.hasOwnProperty(nc)) {
            var nv = values[rowIdx][Number(nc)];
            if (nv !== '' && nv !== null) {
              snap.notes[colDates[nc]] = String(nv);
            }
          }
        }
      }
    }

    return snap;
  }

  /**
   * Restores previously snapshotted user data into a freshly generated monthly sheet.
   */
  function restore(sheet, layout, config, snap, timeZone) {
    if (!snap) return;
    var tz = timeZone || HTConfig.DEFAULTS.TIMEZONE_FALLBACK;
    var days = layout.daysInMonth;
    var dayDates = [];
    for (var d = 1; d <= days; d++) {
      dayDates.push(HTCalc.toIsoDate(HTCalc.makeSafeDate(layout.year, layout.monthIndex, d), tz));
    }

    if (config.habits.length > 0) {
      var habitMatrix = [];
      var anyHabit = false;
      for (var h = 0; h < config.habits.length; h++) {
        var rowArr = [];
        for (var hd = 0; hd < days; hd++) {
          var checked = !!snap.habits[HTCalc.makeEntryKey(config.habits[h].id, dayDates[hd])];
          if (checked) anyHabit = true;
          rowArr.push(checked);
        }
        habitMatrix.push(rowArr);
      }
      if (anyHabit) {
        sheet.getRange(layout.rows.habitStart, layout.cols.dayStart, config.habits.length, days)
          .setValues(habitMatrix);
      }
    }

    if (config.metrics.length > 0 && layout.rows.mentalStart > 0) {
      var metricMatrix = [];
      var anyMetric = false;
      for (var m = 0; m < config.metrics.length; m++) {
        var mRow = [];
        for (var md = 0; md < days; md++) {
          var mKey = HTCalc.makeEntryKey(config.metrics[m].id, dayDates[md]);
          if (snap.metrics.hasOwnProperty(mKey)) {
            mRow.push(snap.metrics[mKey]);
            anyMetric = true;
          } else {
            mRow.push('');
          }
        }
        metricMatrix.push(mRow);
      }
      if (anyMetric) {
        sheet.getRange(layout.rows.mentalStart, layout.cols.dayStart, config.metrics.length, days)
          .setValues(metricMatrix);
      }
    }

    if (layout.includeNotes && layout.rows.notes > 0) {
      var noteRow = [];
      var anyNote = false;
      for (var nd = 0; nd < days; nd++) {
        var iso = dayDates[nd];
        if (snap.notes.hasOwnProperty(iso)) {
          noteRow.push(snap.notes[iso]);
          anyNote = true;
        } else {
          noteRow.push('');
        }
      }
      if (anyNote) {
        sheet.getRange(layout.rows.notes, layout.cols.dayStart, 1, days).setValues([noteRow]);
      }
    }
  }

  function hasExistingUserData(ss) {
    var tz = ss.getSpreadsheetTimeZone() || HTConfig.DEFAULTS.TIMEZONE_FALLBACK;
    var months = HTConfig.SHEETS.MONTHS;
    for (var i = 0; i < months.length; i++) {
      var sh = ss.getSheetByName(months[i]);
      if (!sh) continue;
      var s = snapshot(sh, tz);
      if (Object.keys(s.habits).length > 0 ||
          Object.keys(s.metrics).length > 0 ||
          Object.keys(s.notes).length > 0) {
        return true;
      }
    }
    return false;
  }

  /**
   * Builds 3 embedded charts on a monthly sheet (idempotent replacement).
   */
  function buildCharts(sheet, layout, config) {
    var t = HTConfig.THEME;
    var font = HTConfig.DEFAULTS.FONT_FAMILY;
    var rows = layout.rows;
    var metrics = config.metrics || [];
    var monthLabel = HTConfig.MONTH_FULL_NAMES[layout.monthIndex] + ' ' + layout.year;

    HTStyles.removeAllCharts(sheet);

    // 1. Daily Completion % (Soft Sage Green Area Chart)
    var dailyRange = sheet.getRange(rows.helperHeader, 2, layout.daysInMonth + 1, 2);
    sheet.insertChart(
      sheet.newChart()
        .setChartType(Charts.ChartType.AREA)
        .addRange(dailyRange)
        .setNumHeaders(1)
        .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH)
        .setPosition(rows.chartAnchor, 1, 0, 0)
        .setOption('title', 'Daily Completion % — ' + monthLabel)
        .setOption('fontName', font)
        .setOption('titleTextStyle', { fontName: font, color: t.textPrimary, fontSize: 11, bold: true })
        .setOption('legend', { position: 'none' })
        .setOption('backgroundColor', t.surface)
        .setOption('colors', [t.chartAreaStroke])
        .setOption('areaOpacity', 0.28)
        .setOption('lineWidth', 2)
        .setOption('pointSize', 2)
        .setOption('curveType', 'none')
        .setOption('vAxis', {
          minValue: 0,
          maxValue: 1,
          format: '0%',
          gridlines: { color: t.borderLight },
          textStyle: { fontName: font, color: t.textSecondary, fontSize: 9 }
        })
        .setOption('hAxis', {
          title: 'Day of Month',
          titleTextStyle: { fontName: font, color: t.textSecondary, fontSize: 9, italic: false },
          gridlines: { color: t.borderLight },
          textStyle: { fontName: font, color: t.textSecondary, fontSize: 8 }
        })
        .setOption('chartArea', { left: 48, top: 42, width: '87%', height: '65%' })
        .setOption('width', 620)
        .setOption('height', 270)
        .build()
    );

    // 2. Habit Goal vs Actual (Light Gray + Soft Sage Horizontal Bar Chart)
    var habitChartRange = sheet.getRange(rows.date, layout.cols.name, layout.safeHabits + 1, 3);
    sheet.insertChart(
      sheet.newChart()
        .setChartType(Charts.ChartType.BAR)
        .addRange(habitChartRange)
        .setNumHeaders(1)
        .setPosition(rows.chartAnchor, 13, 0, 0)
        .setOption('title', 'Habit Analysis: Goal vs Actual — ' + monthLabel)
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
        .setOption('vAxis', { textStyle: { fontName: font, color: t.textPrimary, fontSize: 8 } })
        .setOption('chartArea', { left: 165, top: 48, width: '68%', height: '72%' })
        .setOption('width', 600)
        .setOption('height', layout.habitChartHeightPx)
        .build()
    );

    // 3. Mental-State Trends (Daily Ratings 1–5 — Soft Sage & Gray Line Chart)
    if (metrics.length > 0) {
      var mentalColors = [];
      var minAxis = metrics[0].min;
      var maxAxis = metrics[0].max;
      for (var i = 0; i < metrics.length; i++) {
        mentalColors.push(metrics[i].color || t.chartSeries[i % t.chartSeries.length]);
        if (metrics[i].min < minAxis) minAxis = metrics[i].min;
        if (metrics[i].max > maxAxis) maxAxis = metrics[i].max;
      }

      var dayLabelsRange = sheet.getRange(rows.helperHeader, 2, layout.daysInMonth + 1, 1);
      var metricSeriesRange = sheet.getRange(rows.helperHeader, 4, layout.daysInMonth + 1, metrics.length);

      sheet.insertChart(
        sheet.newChart()
          .setChartType(Charts.ChartType.LINE)
          .addRange(dayLabelsRange)
          .addRange(metricSeriesRange)
          .setNumHeaders(1)
          .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH)
          .setPosition(rows.chartAnchor + layout.topChartsRowSpan, 1, 0, 0)
          .setOption('title', 'Mental-State Daily Ratings (' + minAxis + '–' + maxAxis + ') — ' + monthLabel)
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
          .setOption('hAxis', {
            title: 'Day of Month',
            titleTextStyle: { fontName: font, color: t.textSecondary, fontSize: 9, italic: false },
            gridlines: { color: t.borderLight },
            textStyle: { fontName: font, color: t.textSecondary, fontSize: 8 }
          })
          .setOption('chartArea', { left: 48, top: 48, width: '92%', height: '66%' })
          .setOption('width', 1354)
          .setOption('height', 270)
          .build()
      );
    }
  }

  /**
   * Builds a single monthly sheet from config and optional preserved snapshot.
   * options.preserveInlineEdits (default false): when true (used by setupHabitTracker),
   * retains inline edited habit names/categories/goals saved directly on the monthly sheet.
   */
  function build(ss, monthIndex, config, existingSnapshot, skipCharts, options) {
    var opts = options || {};
    var preserveInlineEdits = !!opts.preserveInlineEdits;
    var t = HTConfig.THEME;
    var tz = ss.getSpreadsheetTimeZone() || HTConfig.DEFAULTS.TIMEZONE_FALLBACK;
    var sheetName = HTConfig.SHEETS.MONTHS[monthIndex];
    var monthFull = HTConfig.MONTH_FULL_NAMES[monthIndex];
    var habits = config.habits || [];
    var metrics = config.metrics || [];
    var layout = HTCalc.buildMonthlyLayout(
      config.year, monthIndex, habits.length, metrics.length, config.includeNotes, config.weekStart
    );

    var sheet = HTStyles.getOrCreateSheet(ss, sheetName, monthIndex + 2);
    HTStyles.resetSheetSurface(sheet);
    HTStyles.ensureExactGridSize(sheet, layout.rows.totalRows + 1, layout.cols.totalCols);
    HTStyles.applyCanvasBase(sheet);

    var days = layout.daysInMonth;
    var dStart = layout.cols.dayStart;
    var dEnd = layout.cols.dayEnd;
    var dStartLet = HTCalc.colToLetter(dStart);
    var dEndLet = HTCalc.colToLetter(dEnd);
    var rows = layout.rows;
    var cols = layout.cols;

    // 1. Month Title Banner (split at col C|D boundary so frozen cols A:C succeed)
    var leapSuffix = (monthIndex === 1 && HTCalc.isLeapYear(config.year)) ? ' (LEAP YEAR)' : '';
    HTStyles.styleBanner(
      sheet.getRange(rows.title, 1, 1, cols.name),
      '  ' + monthFull.toUpperCase() + ' ' + config.year,
      14
    );
    sheet.getRange(rows.title, cols.goal, 1, cols.totalCols - cols.name).merge()
      .setValue('  •   ' + days + ' DAYS' + leapSuffix + '   •   ' + config.weekStart.toUpperCase() + ' WEEKS')
      .setBackground(t.headerDark)
      .setFontColor(t.textOnDark)
      .setFontSize(10.5)
      .setFontWeight('bold')
      .setHorizontalAlignment('left')
      .setVerticalAlignment('middle');

    // 2. KPI Strip
    var kpi = layout.kpiCells;
    var kpiFormulas = HTCalc.buildMonthlyKpiFormulas(layout, metrics.length > 0);
    HTStyles.styleKpiCard(
      sheet.getRange(rows.kpiLabel, kpi.overallPct.col, 1, kpi.overallPct.span),
      sheet.getRange(kpi.overallPct.row, kpi.overallPct.col, 1, kpi.overallPct.span),
      'MONTHLY COMPLETION', kpiFormulas.overallPct, true, '0.0%', t.emeraldDark
    );
    HTStyles.styleKpiCard(
      sheet.getRange(rows.kpiLabel, kpi.completedTotal.col, 1, kpi.completedTotal.span),
      sheet.getRange(kpi.completedTotal.row, kpi.completedTotal.col, 1, kpi.completedTotal.span),
      'CHECK-INS', kpiFormulas.completedTotal, true, '#,##0', t.headerDark
    );
    HTStyles.styleKpiCard(
      sheet.getRange(rows.kpiLabel, kpi.goalTotal.col, 1, kpi.goalTotal.span),
      sheet.getRange(kpi.goalTotal.row, kpi.goalTotal.col, 1, kpi.goalTotal.span),
      'TOTAL GOAL', kpiFormulas.goalTotal, true, '#,##0', t.textSecondary
    );
    HTStyles.styleKpiCard(
      sheet.getRange(rows.kpiLabel, kpi.bestDay.col, 1, kpi.bestDay.span),
      sheet.getRange(kpi.bestDay.row, kpi.bestDay.col, 1, kpi.bestDay.span),
      'BEST DAY', kpiFormulas.bestDay, true, null, t.blue
    );
    HTStyles.styleKpiCard(
      sheet.getRange(rows.kpiLabel, kpi.avgPrimaryMood.col, 1, kpi.avgPrimaryMood.span),
      sheet.getRange(kpi.avgPrimaryMood.row, kpi.avgPrimaryMood.col, 1, kpi.avgPrimaryMood.span),
      metrics.length > 0 ? ('AVG ' + metrics[0].name.toUpperCase()) : 'AVG MOOD',
      kpiFormulas.avgPrimaryMood, true, '0.0', t.indigo
    );
    HTStyles.styleKpiCard(
      sheet.getRange(rows.kpiLabel, kpi.activeHabits.col, 1, kpi.activeHabits.span),
      sheet.getRange(kpi.activeHabits.row, kpi.activeHabits.col, 1, kpi.activeHabits.span),
      'ACTIVE HABITS', kpiFormulas.activeHabits, true, '0', t.headerDark
    );

    var progStartCol = kpi.activeHabits.col + kpi.activeHabits.span;
    if (progStartCol <= cols.totalCols - 2) {
      var progSpan = cols.totalCols - progStartCol + 1;
      HTStyles.styleKpiCard(
        sheet.getRange(rows.kpiLabel, progStartCol, 1, progSpan),
        sheet.getRange(kpi.overallPct.row, progStartCol, 1, progSpan),
        'MONTHLY PROGRESS', kpiFormulas.overallBar, true, null, t.emerald
      );
    }

    // 3. Week Group Bands & Date Headers (split at col C|D so frozen cols A:C succeed)
    sheet.getRange(rows.weekBand, 1, 1, cols.name).merge()
      .setValue('HABITS')
      .setBackground(t.headerMid)
      .setFontColor(t.headerText)
      .setFontSize(8.5)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setBorder(true, true, true, false, false, false, t.borderMedium, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(rows.weekBand, cols.goal, 1, cols.dayStart - cols.goal).merge()
      .setValue('PROGRESS')
      .setBackground(t.headerMid)
      .setFontColor(t.headerText)
      .setFontSize(8.5)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setBorder(true, false, true, true, false, false, t.borderMedium, SpreadsheetApp.BorderStyle.SOLID);

    for (var w = 0; w < layout.weekGroups.length; w++) {
      var wg = layout.weekGroups[w];
      var weekRange = sheet.getRange(rows.weekBand, dStart + wg.startDay - 1, 1, wg.dayCount);
      if (wg.dayCount > 1) weekRange.merge();
      weekRange.setValue(wg.dayCount >= 3 ? ('WEEK ' + wg.weekNumber) : ('W' + wg.weekNumber))
        .setBackground(w % 2 === 0 ? t.weekBandA : t.weekBandB)
        .setFontColor(w % 2 === 0 ? t.weekBandTextA : t.weekBandTextB)
        .setFontSize(7.5)
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setBorder(true, true, true, true, false, false, t.borderMedium, SpreadsheetApp.BorderStyle.SOLID);
    }

    var fixedHeaders = ['ID', 'Category', 'Habit', 'Goal', 'Actual', 'Progress', '%'];
    for (var fh = 0; fh < fixedHeaders.length; fh++) {
      var fhRange = sheet.getRange(rows.dayLetter, fh + 1, 2, 1);
      fhRange.merge().setValue(fixedHeaders[fh]);
      HTStyles.styleTableHeader(fhRange);
    }

    var weekendFlags = HTCalc.getWeekdayColumns(config.year, monthIndex);
    var dateValues = [];
    var dayNameFormulas = [];
    var dayBgRow = [];
    var dayFgRow = [];
    for (var day = 1; day <= days; day++) {
      var colLet = HTCalc.colToLetter(dStart + day - 1);
      dateValues.push(HTCalc.makeSafeDate(config.year, monthIndex, day));
      dayNameFormulas.push('=TEXT(' + colLet + rows.date + ',"ddd")');
      dayBgRow.push(weekendFlags[day - 1] ? t.weekendBg : t.headerSoft);
      dayFgRow.push(weekendFlags[day - 1] ? t.textMuted : t.headerText);
    }

    sheet.getRange(rows.dayLetter, dStart, 1, days)
      .setFormulas([dayNameFormulas])
      .setBackgrounds([dayBgRow])
      .setFontColors([dayFgRow])
      .setFontSize(7.5)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setBorder(true, true, false, true, true, false, t.borderLight, SpreadsheetApp.BorderStyle.SOLID);

    var dateHeaderRange = sheet.getRange(rows.date, dStart, 1, days);
    dateHeaderRange.setValues([dateValues])
      .setNumberFormat('d')
      .setBackground(t.headerSoft)
      .setFontColor(t.textPrimary)
      .setFontSize(8.5)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setBorder(false, true, true, true, true, false, t.borderMedium, SpreadsheetApp.BorderStyle.SOLID);

    // 4. Habit Rows & Native Checkboxes (with full-row subtle alternating colors)
    var effectiveHabitCount = Math.max(1, habits.length);
    var habitStatic = [];
    var habitFormulas = [];
    var habitChecks = [];
    var habitLeftBgs = [];
    var habitDayBgs = [];

    for (var h = 0; h < effectiveHabitCount; h++) {
      var hr = rows.habitStart + h;
      var rowBg = (h % 2 === 0) ? t.surface : t.surfaceAlt;
      if (h < habits.length) {
        var habit = habits[h];
        var upperId = String(habit.id || '').toUpperCase();
        var displayName = (preserveInlineEdits && existingSnapshot && existingSnapshot.habitNames && existingSnapshot.habitNames[upperId])
          ? existingSnapshot.habitNames[upperId]
          : habit.name;
        var displayCat = (preserveInlineEdits && existingSnapshot && existingSnapshot.habitCategories && existingSnapshot.habitCategories[upperId])
          ? existingSnapshot.habitCategories[upperId]
          : habit.category;
        var displayGoal = (preserveInlineEdits && existingSnapshot && existingSnapshot.habitGoals && existingSnapshot.habitGoals[upperId])
          ? existingSnapshot.habitGoals[upperId]
          : HTCalc.computeMonthlyGoal(habit.weeklyGoal, habit.monthlyOverride, days);

        habitStatic.push([habit.id, displayCat, displayName, displayGoal]);
        habitFormulas.push(HTCalc.buildHabitRowFormulas(hr, dStartLet, dEndLet, habit.color));
      } else {
        habitStatic.push(['', '', HTCalc.PLACEHOLDER_HABIT_NAME, 0]);
        habitFormulas.push(['=0', '', '=0']);
      }

      var leftBgLine = [];
      for (var lc = 0; lc < dStart - 1; lc++) {
        leftBgLine.push(rowBg);
      }
      habitLeftBgs.push(leftBgLine);

      var checks = [];
      var bgs = [];
      for (var cd = 0; cd < days; cd++) {
        checks.push(false);
        bgs.push(weekendFlags[cd] ? t.weekendBg : rowBg);
      }
      habitChecks.push(checks);
      habitDayBgs.push(bgs);
    }

    sheet.getRange(rows.habitStart, 1, effectiveHabitCount, 4).setValues(habitStatic);
    sheet.getRange(rows.habitStart, 5, effectiveHabitCount, 3).setFormulas(habitFormulas);
    sheet.getRange(rows.habitStart, 1, effectiveHabitCount, dStart - 1).setBackgrounds(habitLeftBgs);

    var habitGridRange = sheet.getRange(rows.habitStart, dStart, effectiveHabitCount, days);
    habitGridRange.setValues(habitChecks)
      .setBackgrounds(habitDayBgs)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    if (habits.length > 0) {
      habitGridRange.setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    }

    sheet.getRange(rows.habitStart, cols.id, effectiveHabitCount, 1).setHorizontalAlignment('center').setFontColor(t.textMuted).setFontSize(7.5);
    sheet.getRange(rows.habitStart, cols.category, effectiveHabitCount, 1).setHorizontalAlignment('center').setFontColor(t.textSecondary).setFontSize(8);
    sheet.getRange(rows.habitStart, cols.name, effectiveHabitCount, 1).setHorizontalAlignment('left').setFontWeight('bold').setFontColor(t.textPrimary).setFontSize(9.5);
    sheet.getRange(rows.habitStart, cols.goal, effectiveHabitCount, 2).setHorizontalAlignment('center').setNumberFormat('0');
    sheet.getRange(rows.habitStart, cols.goal, effectiveHabitCount, 1).setFontColor(t.textSecondary);
    sheet.getRange(rows.habitStart, cols.actual, effectiveHabitCount, 1).setFontWeight('bold').setFontColor(t.headerDark);
    sheet.getRange(rows.habitStart, cols.percent, effectiveHabitCount, 1).setHorizontalAlignment('center').setNumberFormat('0%').setFontWeight('bold');
    HTStyles.applyHairlineGrid(sheet.getRange(rows.habitStart, 1, effectiveHabitCount, cols.totalCols));

    // 5. Daily Summary Rows (Completed, Remaining, Active Habits, Daily Completion %)
    var dailyFormulas = HTCalc.buildDailySummaryFormulas(layout);
    sheet.getRange(rows.completed, 1, 4, 2).setValues([['', ''], ['', ''], ['', ''], ['', '']]);
    sheet.getRange(rows.completed, cols.name, 4, 1).setValues([
      ['Completed'],
      ['Remaining'],
      ['Possible Slots'],
      ['Daily Completion %']
    ]).setFontWeight('bold').setHorizontalAlignment('left').setFontColor(t.textPrimary);

    var hNameRange = HTCalc.rangeA1(rows.habitStart, cols.name, rows.habitEnd, cols.name);
    var hGoalRange = HTCalc.rangeA1(rows.habitStart, cols.goal, rows.habitEnd, cols.goal);
    sheet.getRange(rows.completed, cols.goal).setFormula(
      '=SUMIFS(' + hGoalRange + ',' + hNameRange + ',"<>",' + hNameRange + ',"<>' + HTCalc.PLACEHOLDER_HABIT_NAME + '")'
    ).setNumberFormat('#,##0');
    sheet.getRange(rows.completed, cols.actual).setFormula('=SUM(' + HTCalc.rangeA1(rows.completed, dStart, rows.completed, dEnd) + ')').setNumberFormat('#,##0');
    sheet.getRange(rows.completed, cols.progress).setFormula(
      '=SPARKLINE(MIN(1,IF(D' + rows.completed + '>0,E' + rows.completed + '/D' + rows.completed + ',0)),{"charttype","bar";"max",1;"color1","' + t.emeraldDark + '"})'
    );
    sheet.getRange(rows.completed, cols.percent).setFormula('=IF(D' + rows.completed + '>0,E' + rows.completed + '/D' + rows.completed + ',0)').setNumberFormat('0%');

    sheet.getRange(rows.remaining, cols.actual).setFormula('=SUM(' + HTCalc.rangeA1(rows.remaining, dStart, rows.remaining, dEnd) + ')').setNumberFormat('#,##0');
    sheet.getRange(rows.remaining, cols.percent).setFormula('=IF(E' + rows.possible + '>0,E' + rows.remaining + '/E' + rows.possible + ',0)').setNumberFormat('0%');

    sheet.getRange(rows.possible, cols.actual).setFormula('=SUM(' + HTCalc.rangeA1(rows.possible, dStart, rows.possible, dEnd) + ')').setNumberFormat('#,##0');
    sheet.getRange(rows.dailyPct, cols.actual).setFormula('=IFERROR(AVERAGE(' + HTCalc.rangeA1(rows.dailyPct, dStart, rows.dailyPct, dEnd) + '),0)').setNumberFormat('0%');
    sheet.getRange(rows.dailyPct, cols.percent).setFormula('=E' + rows.dailyPct).setNumberFormat('0%');

    sheet.getRange(rows.completed, dStart, 1, days).setFormulas([dailyFormulas.completed]).setNumberFormat('0').setHorizontalAlignment('center');
    sheet.getRange(rows.remaining, dStart, 1, days).setFormulas([dailyFormulas.remaining]).setNumberFormat('0').setHorizontalAlignment('center').setFontColor(t.textSecondary);
    sheet.getRange(rows.possible, dStart, 1, days).setFormulas([dailyFormulas.possible]).setNumberFormat('0').setHorizontalAlignment('center').setFontColor(t.textMuted);
    sheet.getRange(rows.dailyPct, dStart, 1, days).setFormulas([dailyFormulas.dailyPct]).setNumberFormat('0%').setHorizontalAlignment('center').setFontWeight('bold').setFontSize(7.5);

    var summaryRange = sheet.getRange(rows.completed, 1, 4, cols.totalCols);
    summaryRange.setBackground(t.surfaceMuted);
    sheet.getRange(rows.dailyPct, 1, 1, cols.totalCols).setFontWeight('bold');
    sheet.getRange(rows.completed, cols.goal, 4, 2).setHorizontalAlignment('center');
    sheet.getRange(rows.completed, cols.percent, 4, 1).setHorizontalAlignment('center');
    HTStyles.applyHairlineGrid(summaryRange);
    HTStyles.applyOuterBorder(sheet.getRange(rows.weekBand, 1, rows.dailyPct - rows.weekBand + 1, cols.totalCols), t.borderMedium);

    // 6. Mental-State Tracking Block (split at col C|D so frozen cols A:C succeed)
    HTStyles.styleSectionHeader(
      sheet.getRange(rows.mentalHeader, 1, 1, cols.name),
      '  MENTAL-STATE TRACKING'
    );
    sheet.getRange(rows.mentalHeader, cols.goal, 1, cols.totalCols - cols.name).merge()
      .setValue('  Daily Ratings: 1 = Low  •  5 = High  •  Stress Scale Inverted')
      .setBackground(t.headerMid)
      .setFontColor(t.textSecondary)
      .setFontSize(8.5)
      .setFontWeight('bold')
      .setHorizontalAlignment('left')
      .setVerticalAlignment('middle')
      .setBorder(true, false, true, true, false, false, t.borderMedium, SpreadsheetApp.BorderStyle.SOLID);

    var cfRules = [];
    if (metrics.length > 0 && rows.mentalStart > 0) {
      var mStatic = [];
      var mFormulas = [];
      for (var m = 0; m < metrics.length; m++) {
        var met = metrics[m];
        var mr = rows.mentalStart + m;
        mStatic.push([met.id, 'State', met.name, met.min + '–' + met.max]);
        mFormulas.push(HTCalc.buildMetricRowFormulas(mr, dStartLet, dEndLet, met));

        var allowed = [];
        for (var v = met.min; v <= met.max; v++) {
          allowed.push(String(v));
        }
        var mDayRange = sheet.getRange(mr, dStart, 1, days);
        mDayRange.setDataValidation(
          SpreadsheetApp.newDataValidation().requireValueInList(allowed, true).setAllowInvalid(false).build()
        ).setHorizontalAlignment('center').setNumberFormat('0');

        cfRules.push(HTStyles.buildMetricHeatRule(mDayRange, met.min, met.max, met.invertScale));
      }

      sheet.getRange(rows.mentalStart, 1, metrics.length, 4).setValues(mStatic);
      sheet.getRange(rows.mentalStart, 5, metrics.length, 3).setFormulas(mFormulas);

      var mBlock = sheet.getRange(rows.mentalStart, 1, metrics.length, cols.totalCols);
      mBlock.setBackground(t.surface);
      sheet.getRange(rows.mentalStart, cols.id, metrics.length, 1).setHorizontalAlignment('center').setFontColor(t.textMuted).setFontSize(7.5);
      sheet.getRange(rows.mentalStart, cols.category, metrics.length, 1).setHorizontalAlignment('center').setFontColor(t.textSecondary).setFontSize(8);
      sheet.getRange(rows.mentalStart, cols.name, metrics.length, 1).setHorizontalAlignment('left').setFontWeight('bold').setFontColor(t.textPrimary);
      sheet.getRange(rows.mentalStart, cols.goal, metrics.length, 1).setHorizontalAlignment('center').setFontColor(t.textSecondary).setFontSize(8);
      sheet.getRange(rows.mentalStart, cols.actual, metrics.length, 1).setHorizontalAlignment('center').setFontWeight('bold').setNumberFormat('0.0');
      sheet.getRange(rows.mentalStart, cols.percent, metrics.length, 1).setHorizontalAlignment('center').setFontColor(t.textSecondary).setFontSize(8);
      HTStyles.applyHairlineGrid(mBlock);
    }

    if (layout.includeNotes && rows.notes > 0) {
      sheet.getRange(rows.notes, 1, 1, 4).setValues([['', 'Note', 'Daily Note', 'Text']]);
      sheet.getRange(rows.notes, cols.actual).setFormula('=COUNTA(' + HTCalc.rangeA1(rows.notes, dStart, rows.notes, dEnd) + ')').setNumberFormat('0').setHorizontalAlignment('center');
      sheet.getRange(rows.notes, cols.percent).setValue('entries').setHorizontalAlignment('center').setFontColor(t.textMuted).setFontSize(8);
      sheet.getRange(rows.notes, 1, 1, cols.totalCols).setBackground(t.surfaceAlt);
      sheet.getRange(rows.notes, cols.name).setFontWeight('bold').setFontColor(t.textSecondary);
      sheet.getRange(rows.notes, cols.category).setHorizontalAlignment('center').setFontColor(t.textMuted).setFontSize(8);
      sheet.getRange(rows.notes, cols.goal).setHorizontalAlignment('center').setFontColor(t.textMuted).setFontSize(8);
      sheet.getRange(rows.notes, dStart, 1, days).setFontSize(8);
      HTStyles.applyHairlineGrid(sheet.getRange(rows.notes, 1, 1, cols.totalCols));
    }

    // 7. Weekly Summary (A..H) + Habit Analysis Section (J..AA) — split at col C|D for frozen cols A:C
    var weeklyColsSpan = 8;
    HTStyles.styleSectionHeader(sheet.getRange(rows.weeklyHeader, 1, 1, cols.name), '  WEEKLY SUMMARY');
    sheet.getRange(rows.weeklyHeader, cols.goal, 1, weeklyColsSpan - cols.name).merge()
      .setValue('')
      .setBackground(t.headerMid)
      .setBorder(true, false, true, true, false, false, t.borderMedium, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(rows.weeklySubHeader, 1, 1, weeklyColsSpan).setValues([[
      'Week', 'Dates', 'Days', 'Completed', 'Possible', 'Weekly %', 'Progress',
      metrics.length > 0 ? ('Avg ' + metrics[0].name) : 'Notes'
    ]]);
    HTStyles.styleTableHeader(sheet.getRange(rows.weeklySubHeader, 1, 1, weeklyColsSpan));

    var wRowsData = [];
    for (var wi = 0; wi < layout.weekGroups.length; wi++) {
      wRowsData.push(
        HTCalc.buildWeeklySummaryRow(layout, layout.weekGroups[wi], sheetName, rows.weeklyStart + wi, metrics.length > 0)
      );
    }
    var wDataRange = sheet.getRange(rows.weeklyStart, 1, layout.weekGroups.length, weeklyColsSpan);
    wDataRange.setValues(wRowsData).setBackground(t.surface).setHorizontalAlignment('center');
    sheet.getRange(rows.weeklyStart, 1, layout.weekGroups.length, 1).setFontWeight('bold');
    sheet.getRange(rows.weeklyStart, 4, layout.weekGroups.length, 2).setNumberFormat('#,##0');
    sheet.getRange(rows.weeklyStart, 6, layout.weekGroups.length, 1).setNumberFormat('0%').setFontWeight('bold');
    if (metrics.length > 0) {
      sheet.getRange(rows.weeklyStart, 8, layout.weekGroups.length, 1).setNumberFormat('0.0');
    }
    HTStyles.applyHairlineGrid(wDataRange);
    HTStyles.applyOuterBorder(sheet.getRange(rows.weeklySubHeader, 1, layout.weekGroups.length + 1, weeklyColsSpan), t.borderMedium);

    // 7b. Habit Analysis Table (Goal, Actual, Remaining, Progress Bar, %) — Cols J..AA
    var aStartCol = 10; // J
    var aTotalCols = 18; // J..AA (fits identically inside Feb 28..Dec 31)
    HTStyles.styleSectionHeader(
      sheet.getRange(rows.analysisHeader, aStartCol, 1, aTotalCols),
      '  HABIT ANALYSIS  (Goal, Actual & Progress Bars)'
    );

    var aColDefs = [
      { col: 10, span: 5, label: 'Habit' },      // J:N
      { col: 15, span: 2, label: 'Goal' },       // O:P
      { col: 17, span: 2, label: 'Actual' },     // Q:R
      { col: 19, span: 2, label: 'Left' },       // S:T
      { col: 21, span: 5, label: 'Progress' },   // U:Y
      { col: 26, span: 2, label: '%' }           // Z:AA
    ];
    for (var ac = 0; ac < aColDefs.length; ac++) {
      var def = aColDefs[ac];
      var hdrRng = sheet.getRange(rows.analysisSubHeader, def.col, 1, def.span);
      hdrRng.merge().setValue(def.label);
      HTStyles.styleTableHeader(hdrRng);
    }

    for (var ah = 0; ah < effectiveHabitCount; ah++) {
      var srcRow = rows.habitStart + ah;
      var dstRow = rows.analysisStart + ah;
      var aRowBg = (ah % 2 === 0) ? t.surface : t.surfaceAlt;
      var barColor = (ah < habits.length && habits[ah].color) ? habits[ah].color : t.emerald;

      var rName = sheet.getRange(dstRow, 10, 1, 5).merge();
      var rGoal = sheet.getRange(dstRow, 15, 1, 2).merge();
      var rActual = sheet.getRange(dstRow, 17, 1, 2).merge();
      var rLeft = sheet.getRange(dstRow, 19, 1, 2).merge();
      var rBar = sheet.getRange(dstRow, 21, 1, 5).merge();
      var rPct = sheet.getRange(dstRow, 26, 1, 2).merge();

      var isInactiveExpr = 'OR(TRIM(C' + srcRow + ')="",C' + srcRow + '="' + HTCalc.PLACEHOLDER_HABIT_NAME + '")';
      rName.setFormula('=C' + srcRow).setHorizontalAlignment('left').setFontWeight('bold').setFontColor(t.textPrimary).setFontSize(8.5);
      rGoal.setFormula('=IF(' + isInactiveExpr + ',0,D' + srcRow + ')').setHorizontalAlignment('center').setNumberFormat('0').setFontColor(t.textSecondary);
      rActual.setFormula('=E' + srcRow).setHorizontalAlignment('center').setNumberFormat('0').setFontWeight('bold').setFontColor(t.headerDark);
      rLeft.setFormula('=IF(' + isInactiveExpr + ',0,MAX(0,D' + srcRow + '-E' + srcRow + '))').setHorizontalAlignment('center').setNumberFormat('0').setFontColor(t.textMuted);
      rBar.setFormula('=SPARKLINE(MIN(1,MAX(0,IF(OR(' + isInactiveExpr + ',D' + srcRow + '<=0),0,E' + srcRow + '/D' + srcRow + '))),{"charttype","bar";"max",1;"color1","' + barColor + '"})');
      rPct.setFormula('=G' + srcRow).setHorizontalAlignment('center').setNumberFormat('0%').setFontWeight('bold');

      sheet.getRange(dstRow, aStartCol, 1, aTotalCols).setBackground(aRowBg);
    }
    HTStyles.applyHairlineGrid(sheet.getRange(rows.analysisStart, aStartCol, effectiveHabitCount, aTotalCols));
    HTStyles.applyOuterBorder(sheet.getRange(rows.analysisSubHeader, aStartCol, effectiveHabitCount + 1, aTotalCols), t.borderMedium);

    // 8. Hidden Vertical Chart Data Helper Block
    var helperHeaders = ['CHART DATA (AUTO)', 'Day', 'Daily %'];
    for (var hm = 0; hm < metrics.length; hm++) {
      helperHeaders.push(metrics[hm].name);
    }
    sheet.getRange(rows.helperHeader, 1, 1, helperHeaders.length).setValues([helperHeaders]);

    var helperFormulas = [];
    for (var hd = 1; hd <= days; hd++) {
      var hCol = HTCalc.colToLetter(dStart + hd - 1);
      var hRow = ['=' + hCol + '$' + rows.date, '=' + hCol + '$' + rows.dailyPct];
      for (var hm2 = 0; hm2 < metrics.length; hm2++) {
        hRow.push('=' + hCol + '$' + (rows.mentalStart + hm2));
      }
      helperFormulas.push(hRow);
    }
    sheet.getRange(rows.helperStart, 2, days, helperHeaders.length - 1).setFormulas(helperFormulas);
    sheet.getRange(rows.helperStart, 2, days, 1).setNumberFormat('d');
    sheet.getRange(rows.helperStart, 3, days, 1).setNumberFormat('0%');
    sheet.hideRows(rows.helperHeader, days + 1);

    // 9. Clear Weekly Boundary Dividers & Conditional Formatting
    var borderBottomRow = (layout.includeNotes && rows.notes > 0)
      ? rows.notes
      : (rows.mentalEnd > 0 ? rows.mentalEnd : rows.dailyPct);
    // Left edge of Day 1 column clearly separates fixed summary columns from weekly grid
    sheet.getRange(rows.weekBand, dStart, borderBottomRow - rows.weekBand + 1, 1)
      .setBorder(null, true, null, null, false, false, t.borderStrong, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    for (var wd = 0; wd < layout.weekGroups.length; wd++) {
      var endDayCol = dStart + layout.weekGroups[wd].endDay - 1;
      sheet.getRange(rows.weekBand, endDayCol, borderBottomRow - rows.weekBand + 1, 1)
        .setBorder(null, null, null, true, false, false, t.borderStrong, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    }
    sheet.getRange(rows.weekBand, dStart, 1, days)
      .setBorder(true, null, true, null, null, null, t.borderStrong, SpreadsheetApp.BorderStyle.SOLID);

    cfRules.push(HTStyles.buildTodayHeaderRule(dateHeaderRange, dStartLet + '$' + rows.date));
    if (habits.length > 0) {
      cfRules.push(HTStyles.buildCheckedHabitRule(habitGridRange, dStartLet + rows.habitStart));
    }
    cfRules.push(HTStyles.buildPercentHeatRule(sheet.getRange(rows.dailyPct, dStart, 1, days)));
    cfRules.push(HTStyles.buildPercentHeatRule(sheet.getRange(rows.habitStart, cols.percent, effectiveHabitCount, 1)));
    cfRules.push(HTStyles.buildPercentHeatRule(sheet.getRange(rows.weeklyStart, 6, layout.weekGroups.length, 1)));
    cfRules.push(HTStyles.buildPercentHeatRule(sheet.getRange(rows.analysisStart, 26, effectiveHabitCount, 1)));
    sheet.setConditionalFormatRules(cfRules);

    // 10. Dimensions, Freeze & Tab Color (clean spacing & readable typography)
    sheet.setColumnWidth(cols.id, 46);
    sheet.setColumnWidth(cols.category, 72);
    sheet.setColumnWidth(cols.name, 220);
    sheet.setColumnWidth(cols.goal, 48);
    sheet.setColumnWidth(cols.actual, 52);
    sheet.setColumnWidth(cols.progress, 92);
    sheet.setColumnWidth(cols.percent, 54);
    sheet.setColumnWidths(dStart, days, 34);

    sheet.setRowHeight(rows.title, 42);
    sheet.setRowHeight(rows.kpiLabel, 17);
    sheet.setRowHeight(rows.kpiValue, 28);
    sheet.setRowHeight(rows.spacerAfterKpi, 10);
    sheet.setRowHeight(rows.weekBand, 22);
    sheet.setRowHeight(rows.dayLetter, 20);
    sheet.setRowHeight(rows.date, 24);
    sheet.setRowHeights(rows.habitStart, effectiveHabitCount, 25);
    sheet.setRowHeights(rows.completed, 4, 23);
    sheet.setRowHeight(rows.spacerBeforeMental, 12);
    sheet.setRowHeight(rows.mentalHeader, 24);
    if (metrics.length > 0) sheet.setRowHeights(rows.mentalStart, metrics.length, 24);
    if (layout.includeNotes && rows.notes > 0) sheet.setRowHeight(rows.notes, 25);
    sheet.setRowHeight(rows.spacerBeforeWeekly, 12);
    sheet.setRowHeight(rows.weeklyHeader, 24);
    sheet.setRowHeight(rows.weeklySubHeader, 28);
    var analysisBandRows = Math.max(layout.weekGroups.length, effectiveHabitCount);
    sheet.setRowHeights(rows.weeklyStart, analysisBandRows, 24);
    sheet.setRowHeight(rows.spacerBeforeCharts, 14);

    sheet.setFrozenRows(rows.date);
    sheet.setFrozenColumns(cols.name);
    sheet.setTabColor(t.emerald);

    // 11. Restore Snapshot & Render Charts
    if (existingSnapshot) {
      restore(sheet, layout, config, existingSnapshot, tz);
    }
    if (!skipCharts) {
      SpreadsheetApp.flush();
      buildCharts(sheet, layout, config);
    }

    return { sheet: sheet, layout: layout };
  }

  return {
    emptySnapshot: emptySnapshot,
    snapshot: snapshot,
    restore: restore,
    hasExistingUserData: hasExistingUserData,
    buildCharts: buildCharts,
    build: build
  };
})();
