/**
 * Calculations.gs
 * Pure calculation layer: calendar math, week grouping, goal scaling,
 * A1 notation helpers, layout coordinate calculation, snapshot key encoding,
 * and spreadsheet formula builders. Zero styling or rendering side effects.
 */
var HTCalc = (function () {
  var MONTHLY_COLS = {
    ID: 1,         // A
    CATEGORY: 2,   // B
    NAME: 3,       // C
    GOAL: 4,       // D (Goal / Scale)
    ACTUAL: 5,     // E (Actual / Avg)
    PROGRESS: 6,   // F (Sparkline bar / trend)
    PERCENT: 7,    // G (%)
    DAY_START: 8   // H (Day 1)
  };

  var PLACEHOLDER_HABIT_NAME = '(Add habits in Setup tab)';

  // ---------------------------------------------------------------------------
  // Calendar & Date Helpers
  // ---------------------------------------------------------------------------
  function isLeapYear(year) {
    return (year % 4 === 0 && year % 100 !== 0) || (year % 400 === 0);
  }

  function getDaysInMonth(year, monthIndex) {
    return new Date(year, monthIndex + 1, 0).getDate();
  }

  function makeSafeDate(year, monthIndex, day) {
    return new Date(year, monthIndex, day, 12, 0, 0, 0);
  }

  function toIsoDate(dateValue, timeZone) {
    if (!(dateValue instanceof Date) || isNaN(dateValue.getTime())) {
      return '';
    }
    if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
      return Utilities.formatDate(dateValue, timeZone || HTConfig.DEFAULTS.TIMEZONE_FALLBACK, 'yyyy-MM-dd');
    }
    var y = dateValue.getFullYear();
    var m = ('0' + (dateValue.getMonth() + 1)).slice(-2);
    var d = ('0' + dateValue.getDate()).slice(-2);
    return y + '-' + m + '-' + d;
  }

  function getCurrentYear(timeZone) {
    if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
      return parseInt(Utilities.formatDate(new Date(), timeZone || HTConfig.DEFAULTS.TIMEZONE_FALLBACK, 'yyyy'), 10);
    }
    return new Date().getFullYear();
  }

  function getCurrentMonthIndex(timeZone) {
    if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
      return parseInt(Utilities.formatDate(new Date(), timeZone || HTConfig.DEFAULTS.TIMEZONE_FALLBACK, 'M'), 10) - 1;
    }
    return new Date().getMonth();
  }

  function isWeekend(year, monthIndex, day) {
    var dow = makeSafeDate(year, monthIndex, day).getDay();
    return dow === 0 || dow === 6;
  }

  function getWeekdayColumns(year, monthIndex) {
    var days = getDaysInMonth(year, monthIndex);
    var flags = [];
    for (var d = 1; d <= days; d++) {
      flags.push(isWeekend(year, monthIndex, d));
    }
    return flags;
  }

  function getWeekGroups(year, monthIndex, weekStartMode) {
    var mode = String(weekStartMode || 'Monday').trim();
    var days = getDaysInMonth(year, monthIndex);
    var groups = [];

    if (mode === 'Fixed 7-Day') {
      var fw = 1;
      for (var d = 1; d <= days; d += 7) {
        var end = Math.min(days, d + 6);
        groups.push({
          weekNumber: fw,
          startDay: d,
          endDay: end,
          dayCount: end - d + 1,
          label: 'Week ' + fw
        });
        fw++;
      }
      return groups;
    }

    var endDow = (mode === 'Sunday') ? 6 : 0; // Mon-Sun ends on Sunday (0); Sun-Sat ends on Saturday (6)
    var weekNum = 1;
    var startDay = 1;
    for (var day = 1; day <= days; day++) {
      var dow = makeSafeDate(year, monthIndex, day).getDay();
      if (dow === endDow || day === days) {
        groups.push({
          weekNumber: weekNum,
          startDay: startDay,
          endDay: day,
          dayCount: day - startDay + 1,
          label: 'W' + weekNum
        });
        weekNum++;
        startDay = day + 1;
      }
    }
    return groups;
  }

  // ---------------------------------------------------------------------------
  // Goal & Key Helpers
  // ---------------------------------------------------------------------------
  function computeMonthlyGoal(weeklyGoal, monthlyOverride, daysInMonth) {
    var overrideNum = Number(monthlyOverride);
    if (monthlyOverride !== '' && monthlyOverride !== null && monthlyOverride !== undefined && !isNaN(overrideNum) && overrideNum > 0) {
      return Math.round(overrideNum);
    }
    var wk = Number(weeklyGoal);
    if (isNaN(wk) || wk <= 0) {
      return 0;
    }
    return Math.min(daysInMonth, Math.max(1, Math.round((wk / 7) * daysInMonth)));
  }

  function makeEntryKey(id, isoDate) {
    return String(id || '').trim().toUpperCase() + '|' + String(isoDate || '').trim();
  }

  function parseEntryKey(key) {
    var parts = String(key || '').split('|');
    return { id: parts[0] || '', isoDate: parts[1] || '' };
  }

  // ---------------------------------------------------------------------------
  // A1 Notation Helpers
  // ---------------------------------------------------------------------------
  function colToLetter(col) {
    var letter = '';
    var c = col;
    while (c > 0) {
      var rem = (c - 1) % 26;
      letter = String.fromCharCode(rem + 65) + letter;
      c = Math.floor((c - rem - 1) / 26);
    }
    return letter;
  }

  function a1(row, col) {
    return colToLetter(col) + row;
  }

  function a1Abs(row, col) {
    return '$' + colToLetter(col) + '$' + row;
  }

  function rangeA1(r1, c1, r2, c2) {
    return a1(r1, c1) + ':' + a1(r2, c2);
  }

  function quoteSheet(sheetName) {
    return "'" + String(sheetName).replace(/'/g, "''") + "'";
  }

  function sheetRef(sheetName, row, col, absolute) {
    return quoteSheet(sheetName) + '!' + (absolute ? a1Abs(row, col) : a1(row, col));
  }

  // ---------------------------------------------------------------------------
  // Layout Coordinate Maps
  // ---------------------------------------------------------------------------
  function buildMonthlyLayout(year, monthIndex, habitCount, metricCount, includeNotes, weekStartMode) {
    var daysInMonth = getDaysInMonth(year, monthIndex);
    var safeHabits = Math.max(1, habitCount);
    var safeMetrics = Math.max(0, metricCount);
    var weekGroups = getWeekGroups(year, monthIndex, weekStartMode);

    var dayStartCol = MONTHLY_COLS.DAY_START;
    var dayEndCol = dayStartCol + daysInMonth - 1;

    var r = 1;
    var titleRow = r++;
    var kpiLabelRow = r++;
    var kpiValueRow = r++;
    var spacerAfterKpiRow = r++;

    var weekBandRow = r++;
    var dayLetterRow = r++;
    var dateRow = r++;

    var habitStartRow = r;
    var habitEndRow = habitStartRow + safeHabits - 1;
    r = habitEndRow + 1;

    var completedRow = r++;
    var remainingRow = r++;
    var possibleRow = r++;
    var dailyPctRow = r++;

    var spacerBeforeMentalRow = r++;
    var mentalHeaderRow = r++;
    var mentalStartRow = safeMetrics > 0 ? r : 0;
    var mentalEndRow = safeMetrics > 0 ? (r + safeMetrics - 1) : 0;
    if (safeMetrics > 0) r = mentalEndRow + 1;

    var notesRow = includeNotes ? r++ : 0;

    var spacerBeforeWeeklyRow = r++;
    var weeklyHeaderRow = r++;
    var weeklySubHeaderRow = r++;
    var weeklyStartRow = r;
    var weeklyEndRow = weeklyStartRow + weekGroups.length - 1;

    // Reserve uniform row band for side-by-side Weekly Summary (max 6 weeks) & Habit Analysis
    var analysisHeaderRow = weeklyHeaderRow;
    var analysisSubHeaderRow = weeklySubHeaderRow;
    var analysisStartRow = weeklyStartRow;
    var analysisEndRow = analysisStartRow + safeHabits - 1;
    var analysisBandRows = Math.max(6, safeHabits);
    r = weeklyStartRow + analysisBandRows;

    var spacerBeforeChartsRow = r++;
    var chartAnchorRow = r;
    var habitChartHeightPx = Math.max(270, Math.min(460, 90 + safeHabits * 18));
    var topChartsRowSpan = Math.ceil(habitChartHeightPx / 21) + 2;
    var chartRowsReserved = topChartsRowSpan + 16;
    r = chartAnchorRow + chartRowsReserved;

    var helperHeaderRow = r++;
    var helperStartRow = r;
    var helperEndRow = helperStartRow + daysInMonth - 1;

    return {
      year: year,
      monthIndex: monthIndex,
      daysInMonth: daysInMonth,
      habitCount: habitCount,
      safeHabits: safeHabits,
      metricCount: metricCount,
      safeMetrics: safeMetrics,
      includeNotes: !!includeNotes,
      weekStartMode: weekStartMode,
      weekGroups: weekGroups,
      habitChartHeightPx: habitChartHeightPx,
      topChartsRowSpan: topChartsRowSpan,
      cols: {
        id: MONTHLY_COLS.ID,
        category: MONTHLY_COLS.CATEGORY,
        name: MONTHLY_COLS.NAME,
        goal: MONTHLY_COLS.GOAL,
        actual: MONTHLY_COLS.ACTUAL,
        progress: MONTHLY_COLS.PROGRESS,
        percent: MONTHLY_COLS.PERCENT,
        dayStart: dayStartCol,
        dayEnd: dayEndCol,
        totalCols: dayEndCol
      },
      rows: {
        title: titleRow,
        kpiLabel: kpiLabelRow,
        kpiValue: kpiValueRow,
        spacerAfterKpi: spacerAfterKpiRow,
        weekBand: weekBandRow,
        dayLetter: dayLetterRow,
        date: dateRow,
        habitStart: habitStartRow,
        habitEnd: habitEndRow,
        completed: completedRow,
        remaining: remainingRow,
        possible: possibleRow,
        dailyPct: dailyPctRow,
        spacerBeforeMental: spacerBeforeMentalRow,
        mentalHeader: mentalHeaderRow,
        mentalStart: mentalStartRow,
        mentalEnd: mentalEndRow,
        notes: notesRow,
        spacerBeforeWeekly: spacerBeforeWeeklyRow,
        weeklyHeader: weeklyHeaderRow,
        weeklySubHeader: weeklySubHeaderRow,
        weeklyStart: weeklyStartRow,
        weeklyEnd: weeklyEndRow,
        analysisHeader: analysisHeaderRow,
        analysisSubHeader: analysisSubHeaderRow,
        analysisStart: analysisStartRow,
        analysisEnd: analysisEndRow,
        spacerBeforeCharts: spacerBeforeChartsRow,
        chartAnchor: chartAnchorRow,
        helperHeader: helperHeaderRow,
        helperStart: helperStartRow,
        helperEnd: helperEndRow,
        totalRows: helperEndRow
      },
      kpiCells: {
        overallPct: { row: kpiValueRow, col: 1, span: 3 },
        completedTotal: { row: kpiValueRow, col: 4, span: 3 },
        goalTotal: { row: kpiValueRow, col: 7, span: 3 },
        bestDay: { row: kpiValueRow, col: 10, span: 5 },
        avgPrimaryMood: { row: kpiValueRow, col: 15, span: 5 },
        activeHabits: { row: kpiValueRow, col: 20, span: 4 }
      }
    };
  }

  function buildDashboardLayout(habitCount, metricCount) {
    var safeHabits = Math.max(1, habitCount);
    var safeMetrics = Math.max(0, metricCount);

    var r = 1;
    var titleRow = r++;
    var subtitleRow = r++;
    var kpiLabelRow = r++;
    var kpiValueRow = r++;
    r++; // spacer

    var chartTopAnchorRow = r;
    r = chartTopAnchorRow + 16;

    r++; // spacer
    var cardsTitleRow = r++;
    var cardsStartRow = r;
    // 3 rows of 4 cards (each card is 5 rows tall + 1 spacer row between card rows)
    var cardHeight = 5;
    var cardGap = 1;
    r = cardsStartRow + (3 * cardHeight) + (2 * cardGap);

    r++; // spacer
    var monthlyTitleRow = r++;
    var monthlyHeaderRow = r++;
    var monthlyStartRow = r;
    var monthlyEndRow = r + 11;
    r = monthlyEndRow + 1;
    var monthlyTotalRow = r++;

    r++; // spacer
    var habitTitleRow = r++;
    var habitHeaderRow = r++;
    var habitStartRow = r;
    var habitEndRow = habitStartRow + safeHabits - 1;
    r = habitEndRow + 1;

    r++; // spacer
    var habitChartAnchorRow = r;
    var monthlyBaseCols = 7;

    return {
      habitCount: habitCount,
      safeHabits: safeHabits,
      metricCount: metricCount,
      safeMetrics: safeMetrics,
      monthlyBaseCols: monthlyBaseCols,
      cardHeight: cardHeight,
      cardGap: cardGap,
      totalCols: Math.max(12, monthlyBaseCols + safeMetrics),
      rows: {
        title: titleRow,
        subtitle: subtitleRow,
        kpiLabel: kpiLabelRow,
        kpiValue: kpiValueRow,
        chartTopAnchor: chartTopAnchorRow,
        cardsTitle: cardsTitleRow,
        cardsStart: cardsStartRow,
        monthlyTitle: monthlyTitleRow,
        monthlyHeader: monthlyHeaderRow,
        monthlyStart: monthlyStartRow,
        monthlyEnd: monthlyEndRow,
        monthlyTotal: monthlyTotalRow,
        habitTitle: habitTitleRow,
        habitHeader: habitHeaderRow,
        habitStart: habitStartRow,
        habitEnd: habitEndRow,
        habitChartAnchor: habitChartAnchorRow
      }
    };
  }

  // ---------------------------------------------------------------------------
  // Pure JS Calculation Helpers (mirror spreadsheet formulas; directly testable)
  // ---------------------------------------------------------------------------
  function isActiveHabitName(name) {
    var trimmed = String(name || '').trim();
    return trimmed !== '' && trimmed !== PLACEHOLDER_HABIT_NAME;
  }

  function computeCompletionRatio(actual, goal) {
    var g = Number(goal);
    var a = Number(actual);
    if (isNaN(g) || g <= 0 || isNaN(a) || a <= 0) {
      return 0;
    }
    return a / g;
  }

  function clampProgress(ratio) {
    var r = Number(ratio);
    if (isNaN(r) || r <= 0) return 0;
    return r > 1 ? 1 : r;
  }

  /**
   * Computes per-habit goal, actual count, completion %, and clamped progress ratio.
   * Handles blank habit names, zero goals, and variable month lengths safely.
   */
  function computeHabitStats(habitName, goal, checks, daysInMonth) {
    if (!isActiveHabitName(habitName)) {
      return { active: false, goal: 0, actual: 0, completionPct: 0, progressRatio: 0 };
    }
    var safeGoal = Math.max(0, Number(goal) || 0);
    var list = Array.isArray(checks) ? checks : [];
    var limit = (typeof daysInMonth === 'number' && daysInMonth >= 0)
      ? Math.min(daysInMonth, list.length)
      : list.length;

    var actual = 0;
    for (var i = 0; i < limit; i++) {
      if (list[i] === true) actual++;
    }
    var pct = computeCompletionRatio(actual, safeGoal);
    return {
      active: true,
      goal: safeGoal,
      actual: actual,
      completionPct: pct,
      progressRatio: clampProgress(pct)
    };
  }

  /**
   * Computes daily completed, remaining, activeHabits, and completion % for each day 1..daysInMonth.
   */
  function computeDailyStats(habitRows, daysInMonth) {
    var rows = Array.isArray(habitRows) ? habitRows : [];
    var activeRows = [];
    for (var i = 0; i < rows.length; i++) {
      if (rows[i] && isActiveHabitName(rows[i].name)) {
        activeRows.push(rows[i]);
      }
    }

    var activeCount = activeRows.length;
    var daily = [];
    for (var d = 0; d < daysInMonth; d++) {
      var completed = 0;
      for (var r = 0; r < activeCount; r++) {
        var checks = Array.isArray(activeRows[r].checks) ? activeRows[r].checks : [];
        if (checks[d] === true) completed++;
      }
      var remaining = Math.max(0, activeCount - completed);
      var pct = computeCompletionRatio(completed, activeCount);
      daily.push({
        day: d + 1,
        activeHabits: activeCount,
        completed: completed,
        remaining: remaining,
        completionPct: pct
      });
    }
    return daily;
  }

  /**
   * Computes all 7 monthly tracker calculations for any year/month (leap-year safe).
   */
  function computeMonthlyStats(year, monthIndex, habitRows) {
    var daysInMonth = getDaysInMonth(year, monthIndex);
    var rows = Array.isArray(habitRows) ? habitRows : [];
    var perHabit = [];
    var activeHabits = 0;
    var totalGoal = 0;
    var totalCompleted = 0;

    for (var i = 0; i < rows.length; i++) {
      var row = rows[i] || {};
      var stats = computeHabitStats(row.name, row.goal, row.checks, daysInMonth);
      perHabit.push(stats);
      if (stats.active) {
        activeHabits++;
        totalGoal += stats.goal;
        totalCompleted += stats.actual;
      }
    }

    var daily = computeDailyStats(rows, daysInMonth);
    var totalPossibleChecks = activeHabits * daysInMonth;
    var totalRemainingChecks = Math.max(0, totalPossibleChecks - totalCompleted);
    var monthlyCompletionPct = computeCompletionRatio(totalCompleted, totalGoal);

    return {
      year: year,
      monthIndex: monthIndex,
      daysInMonth: daysInMonth,
      isLeapYear: isLeapYear(year),
      activeHabits: activeHabits,
      totalGoal: totalGoal,
      totalCompleted: totalCompleted,
      totalPossibleChecks: totalPossibleChecks,
      totalRemainingChecks: totalRemainingChecks,
      monthlyCompletionPct: monthlyCompletionPct,
      monthlyProgressRatio: clampProgress(monthlyCompletionPct),
      perHabit: perHabit,
      daily: daily
    };
  }

  // ---------------------------------------------------------------------------
  // Formula Builders (pure strings — easily unit-tested in Tests.gs)
  // ---------------------------------------------------------------------------
  function buildMonthlyKpiFormulas(layout, hasMetrics) {
    var rows = layout.rows;
    var cols = layout.cols;
    var kpi = layout.kpiCells;
    var nameRange = rangeA1(rows.habitStart, cols.name, rows.habitEnd, cols.name);
    var actualRange = rangeA1(rows.habitStart, cols.actual, rows.habitEnd, cols.actual);
    var goalRange = rangeA1(rows.habitStart, cols.goal, rows.habitEnd, cols.goal);
    var activeCrit = nameRange + ',"<>",' + nameRange + ',"<>' + PLACEHOLDER_HABIT_NAME + '"';

    // Exclude blank and placeholder rows from both Goal and Completed totals
    var completedTotal = '=SUMIFS(' + actualRange + ',' + activeCrit + ')';
    var goalTotal = '=SUMIFS(' + goalRange + ',' + activeCrit + ')';
    var overallPct = '=IF(' + a1(kpi.goalTotal.row, kpi.goalTotal.col) + '>0,' +
      a1(kpi.completedTotal.row, kpi.completedTotal.col) + '/' +
      a1(kpi.goalTotal.row, kpi.goalTotal.col) + ',0)';

    var pctRange = rangeA1(rows.dailyPct, cols.dayStart, rows.dailyPct, cols.dayEnd);
    var dateRange = rangeA1(rows.date, cols.dayStart, rows.date, cols.dayEnd);
    var bestDay = '=IF(MAX(' + pctRange + ')>0,' +
      'TEXT(INDEX(' + dateRange + ',1,MATCH(MAX(' + pctRange + '),' + pctRange + ',0)),"mmm d")' +
      '&" ("&TEXT(MAX(' + pctRange + '),"0%")&")","—")';

    var avgPrimaryMood = hasMetrics
      ? '=IFERROR(AVERAGE(' + rangeA1(rows.mentalStart, cols.dayStart, rows.mentalStart, cols.dayEnd) + '),"—")'
      : '="—"';

    // Counts only non-empty, non-placeholder habit names
    var activeHabits = '=COUNTIFS(' + activeCrit + ')';
    var overallBar = '=SPARKLINE(MIN(1,MAX(0,' + a1(kpi.overallPct.row, kpi.overallPct.col) + ')),{"charttype","bar";"max",1;"color1","' + HTConfig.THEME.emerald + '"})';

    return {
      completedTotal: completedTotal,
      goalTotal: goalTotal,
      overallPct: overallPct,
      bestDay: bestDay,
      avgPrimaryMood: avgPrimaryMood,
      activeHabits: activeHabits,
      overallBar: overallBar
    };
  }

  function buildHabitRowFormulas(rowNum, dStartLet, dEndLet, barColor) {
    var span = dStartLet + rowNum + ':' + dEndLet + rowNum;
    var activeGuard = 'OR(TRIM(C' + rowNum + ')="",C' + rowNum + '="' + PLACEHOLDER_HABIT_NAME + '")';
    var ratioExpr = 'IF(OR(' + activeGuard + ',D' + rowNum + '<=0),0,E' + rowNum + '/D' + rowNum + ')';
    return [
      '=IF(' + activeGuard + ',0,COUNTIF(' + span + ',TRUE))',
      '=SPARKLINE(MIN(1,MAX(0,' + ratioExpr + ')),{"charttype","bar";"max",1;"color1","' + barColor + '"})',
      '=' + ratioExpr
    ];
  }

  function buildDailySummaryFormulas(layout) {
    var rows = layout.rows;
    var cols = layout.cols;
    var completed = [];
    var remaining = [];
    var possible = [];
    var dailyPct = [];
    var nameRangeAbs = a1Abs(rows.habitStart, cols.name) + ':' + a1Abs(rows.habitEnd, cols.name);

    for (var d = 1; d <= layout.daysInMonth; d++) {
      var colLet = colToLetter(cols.dayStart + d - 1);
      var colSpan = colLet + rows.habitStart + ':' + colLet + rows.habitEnd;
      completed.push(
        '=COUNTIFS(' + nameRangeAbs + ',"<>",' + nameRangeAbs + ',"<>' + PLACEHOLDER_HABIT_NAME + '",' + colSpan + ',TRUE)'
      );
      possible.push(
        '=COUNTIFS(' + nameRangeAbs + ',"<>",' + nameRangeAbs + ',"<>' + PLACEHOLDER_HABIT_NAME + '")'
      );
      remaining.push('=MAX(0,' + colLet + rows.possible + '-' + colLet + rows.completed + ')');
      dailyPct.push('=IF(' + colLet + rows.possible + '>0,' + colLet + rows.completed + '/' + colLet + rows.possible + ',0)');
    }
    return {
      completed: completed,
      remaining: remaining,
      possible: possible,
      dailyPct: dailyPct
    };
  }

  function buildMetricRowFormulas(rowNum, dStartLet, dEndLet, metric) {
    var span = dStartLet + rowNum + ':' + dEndLet + rowNum;
    return [
      '=IF(COUNT(' + span + ')>0,AVERAGE(' + span + '),"")',
      '=IF(COUNT(' + span + ')>0,SPARKLINE(' + span + ',{"charttype","line";"ymin",' + metric.min + ';"ymax",' + metric.max + ';"color","' + metric.color + '";"linewidth",2}),"")',
      '=IF(COUNT(' + span + ')>0,MAX(' + span + ')&"/"&' + metric.max + ',"—")'
    ];
  }

  function buildWeeklySummaryRow(layout, group, monthShort, targetRow, hasMetrics) {
    var rows = layout.rows;
    var cStart = colToLetter(layout.cols.dayStart + group.startDay - 1);
    var cEnd = colToLetter(layout.cols.dayStart + group.endDay - 1);
    var lastCol = hasMetrics
      ? ('=IF(COUNT(' + cStart + rows.mentalStart + ':' + cEnd + rows.mentalStart + ')>0,AVERAGE(' + cStart + rows.mentalStart + ':' + cEnd + rows.mentalStart + '),"—")')
      : (layout.includeNotes && rows.notes > 0 ? ('=COUNTA(' + cStart + rows.notes + ':' + cEnd + rows.notes + ')') : '');

    return [
      'Week ' + group.weekNumber,
      monthShort + ' ' + group.startDay + '–' + group.endDay,
      group.dayCount,
      '=SUM(' + cStart + rows.completed + ':' + cEnd + rows.completed + ')',
      '=SUM(' + cStart + rows.possible + ':' + cEnd + rows.possible + ')',
      '=IF(E' + targetRow + '>0,D' + targetRow + '/E' + targetRow + ',0)',
      '=SPARKLINE(MIN(1,F' + targetRow + '),{"charttype","bar";"max",1;"color1","' + HTConfig.THEME.emerald + '"})',
      lastCol
    ];
  }

  function buildDashboardMonthRowFormulas(sheetName, monthLayout, targetRow, metricCount) {
    var activeRef = sheetRef(sheetName, monthLayout.kpiCells.activeHabits.row, monthLayout.kpiCells.activeHabits.col, true);
    var goalRef = sheetRef(sheetName, monthLayout.kpiCells.goalTotal.row, monthLayout.kpiCells.goalTotal.col, true);
    var actualRef = sheetRef(sheetName, monthLayout.kpiCells.completedTotal.row, monthLayout.kpiCells.completedTotal.col, true);
    var bestDayRef = sheetRef(sheetName, monthLayout.kpiCells.bestDay.row, monthLayout.kpiCells.bestDay.col, true);

    var formulas = [
      '=IFERROR(' + activeRef + ',0)',
      '=IFERROR(' + goalRef + ',0)',
      '=IFERROR(' + actualRef + ',0)',
      '=IFERROR(IF(C' + targetRow + '>0,D' + targetRow + '/C' + targetRow + ',0),0)',
      '=SPARKLINE(MIN(1,MAX(0,E' + targetRow + ')),{"charttype","bar";"max",1;"color1","' + HTConfig.THEME.emerald + '"})',
      '=IFERROR(IF(D' + targetRow + '>0,' + bestDayRef + ',"—"),"—")'
    ];

    for (var mc = 0; mc < metricCount; mc++) {
      var ref = sheetRef(sheetName, monthLayout.rows.mentalStart + mc, monthLayout.cols.actual, true);
      formulas.push('=IFERROR(IF(ISNUMBER(' + ref + '),' + ref + ',""),"")');
    }
    return formulas;
  }

  function buildDashboardHabitRowFormulas(months, monthLayouts, habitIndex, targetRow, barColor) {
    var goalTerms = [];
    var actualTerms = [];
    for (var mi = 0; mi < 12; mi++) {
      var ml = monthLayouts[mi];
      var hRow = ml.rows.habitStart + habitIndex;
      var nameRef = sheetRef(months[mi], hRow, ml.cols.name, true);
      var goalRef = sheetRef(months[mi], hRow, ml.cols.goal, true);
      var actualRef = sheetRef(months[mi], hRow, ml.cols.actual, true);
      var activeTest = 'OR(TRIM(' + nameRef + ')="",' + nameRef + '="' + PLACEHOLDER_HABIT_NAME + '")';
      goalTerms.push('IFERROR(IF(' + activeTest + ',0,' + goalRef + '),0)');
      actualTerms.push('IFERROR(IF(' + activeTest + ',0,' + actualRef + '),0)');
    }
    return [
      '=' + goalTerms.join('+'),
      '=' + actualTerms.join('+'),
      '=IFERROR(IF(D' + targetRow + '>0,E' + targetRow + '/D' + targetRow + ',0),0)',
      '=SPARKLINE(MIN(1,MAX(0,F' + targetRow + ')),{"charttype","bar";"max",1;"color1","' + barColor + '"})'
    ];
  }

  function buildSheetNavFormula(sheetId, label) {
    var safeLabel = String(label || '').replace(/"/g, '""');
    if (sheetId === null || sheetId === undefined || sheetId === '') {
      return safeLabel;
    }
    return '=HYPERLINK("#gid=' + sheetId + '","' + safeLabel + '")';
  }

  return {
    MONTHLY_COLS: MONTHLY_COLS,
    PLACEHOLDER_HABIT_NAME: PLACEHOLDER_HABIT_NAME,
    isLeapYear: isLeapYear,
    getDaysInMonth: getDaysInMonth,
    makeSafeDate: makeSafeDate,
    toIsoDate: toIsoDate,
    getCurrentYear: getCurrentYear,
    getCurrentMonthIndex: getCurrentMonthIndex,
    isWeekend: isWeekend,
    getWeekdayColumns: getWeekdayColumns,
    getWeekGroups: getWeekGroups,
    computeMonthlyGoal: computeMonthlyGoal,
    isActiveHabitName: isActiveHabitName,
    computeCompletionRatio: computeCompletionRatio,
    clampProgress: clampProgress,
    computeHabitStats: computeHabitStats,
    computeDailyStats: computeDailyStats,
    computeMonthlyStats: computeMonthlyStats,
    makeEntryKey: makeEntryKey,
    parseEntryKey: parseEntryKey,
    colToLetter: colToLetter,
    a1: a1,
    a1Abs: a1Abs,
    rangeA1: rangeA1,
    quoteSheet: quoteSheet,
    sheetRef: sheetRef,
    buildMonthlyLayout: buildMonthlyLayout,
    buildDashboardLayout: buildDashboardLayout,
    buildMonthlyKpiFormulas: buildMonthlyKpiFormulas,
    buildHabitRowFormulas: buildHabitRowFormulas,
    buildDailySummaryFormulas: buildDailySummaryFormulas,
    buildMetricRowFormulas: buildMetricRowFormulas,
    buildWeeklySummaryRow: buildWeeklySummaryRow,
    buildDashboardMonthRowFormulas: buildDashboardMonthRowFormulas,
    buildDashboardHabitRowFormulas: buildDashboardHabitRowFormulas,
    buildSheetNavFormula: buildSheetNavFormula
  };
})();
