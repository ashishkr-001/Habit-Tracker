/**
 * Tests.gs
 * Self-contained test suite for Config & Calculations logic.
 * Run `runAllTests()` from the Google Apps Script editor (Executions / Logs)
 * or execute it locally via Node.js.
 */

function runAllTests() {
  var results = { passed: 0, failed: 0, failures: [] };

  function test(name, fn) {
    try {
      fn();
      results.passed++;
      Logger.log('PASS: ' + name);
    } catch (e) {
      results.failed++;
      var msg = name + ' -> ' + e.message;
      results.failures.push(msg);
      Logger.log('FAIL: ' + msg);
    }
  }

  function assertEqual(actual, expected, label) {
    if (actual !== expected) {
      throw new Error((label ? label + ': ' : '') + 'expected ' + JSON.stringify(expected) + ', got ' + JSON.stringify(actual));
    }
  }

  function assertTrue(condition, message) {
    if (!condition) {
      throw new Error(message || 'Expected condition to be true');
    }
  }

  // 1. Config separation & defaults
  test('Config provides 12 months, 10 default habits, and default metrics', function () {
    assertEqual(HTConfig.SHEETS.MONTHS.length, 12, 'Months count');
    assertEqual(HTConfig.DEFAULT_HABITS.length, 10, 'Default habits count');
    assertTrue(HTConfig.DEFAULT_METRICS.length >= 1, 'Should have default metrics');
    assertEqual(HTConfig.sanitizeHexColor('#10b981', '#000000'), '#10B981', 'Hex uppercase');
    assertEqual(HTConfig.sanitizeHexColor('bad-color', '#000000'), '#000000', 'Hex fallback');
  });

  // 2. Leap years & days-in-month
  test('Leap year and days-in-month calculations', function () {
    assertEqual(HTCalc.isLeapYear(2024), true, '2024 leap');
    assertEqual(HTCalc.isLeapYear(2026), false, '2026 non-leap');
    assertEqual(HTCalc.isLeapYear(2000), true, '2000 leap');
    assertEqual(HTCalc.isLeapYear(1900), false, '1900 non-leap');
    assertEqual(HTCalc.getDaysInMonth(2024, 1), 29, 'Feb 2024');
    assertEqual(HTCalc.getDaysInMonth(2026, 1), 28, 'Feb 2026');
    assertEqual(HTCalc.getDaysInMonth(2026, 0), 31, 'Jan 2026');
    assertEqual(HTCalc.getDaysInMonth(2026, 3), 30, 'Apr 2026');
  });

  // 3. Week group coverage across modes, years, and all 12 months
  test('Week groups partition all 12 months contiguously across all modes', function () {
    var modes = HTConfig.VALID_WEEK_MODES;
    var years = [2024, 2026, 2027];
    for (var y = 0; y < years.length; y++) {
      for (var m = 0; m < 12; m++) {
        var days = HTCalc.getDaysInMonth(years[y], m);
        for (var md = 0; md < modes.length; md++) {
          var groups = HTCalc.getWeekGroups(years[y], m, modes[md]);
          assertTrue(groups.length >= 4 && groups.length <= 6, 'Expected 4-6 week groups');
          var cursor = 1;
          var sumDays = 0;
          for (var g = 0; g < groups.length; g++) {
            assertEqual(groups[g].startDay, cursor, modes[md] + ' startDay');
            assertEqual(groups[g].endDay - groups[g].startDay + 1, groups[g].dayCount, 'dayCount');
            cursor = groups[g].endDay + 1;
            sumDays += groups[g].dayCount;
          }
          assertEqual(sumDays, days, 'Total days in week groups');
        }
      }
    }
  });

  // 4. Monthly goal scaling & overrides
  test('Monthly goal calculation scales weekly targets and respects overrides', function () {
    assertEqual(HTCalc.computeMonthlyGoal(5, '', 31), 22, '5/wk in 31-day month');
    assertEqual(HTCalc.computeMonthlyGoal(5, '', 30), 21, '5/wk in 30-day month');
    assertEqual(HTCalc.computeMonthlyGoal(5, '', 28), 20, '5/wk in 28-day month');
    assertEqual(HTCalc.computeMonthlyGoal(7, '', 31), 31, '7/wk capped at days');
    assertEqual(HTCalc.computeMonthlyGoal(5, 18, 31), 18, 'Explicit monthly override');
    assertEqual(HTCalc.computeMonthlyGoal(0, '', 31), 0, 'Zero weekly goal');
  });

  // 5. A1 notation & snapshot key round-trip
  test('A1 notation and snapshot key helpers', function () {
    assertEqual(HTCalc.colToLetter(1), 'A', 'Col 1');
    assertEqual(HTCalc.colToLetter(8), 'H', 'Col 8');
    assertEqual(HTCalc.colToLetter(26), 'Z', 'Col 26');
    assertEqual(HTCalc.colToLetter(27), 'AA', 'Col 27');
    assertEqual(HTCalc.colToLetter(38), 'AL', 'Col 38');
    assertEqual(HTCalc.sheetRef('Jan', 3, 1, true), "'Jan'!$A$3", 'Sheet ref');

    var key = HTCalc.makeEntryKey('h01', '2026-01-15');
    assertEqual(key, 'H01|2026-01-15', 'Key format');
    var parsed = HTCalc.parseEntryKey(key);
    assertEqual(parsed.id, 'H01', 'Parsed ID');
    assertEqual(parsed.isoDate, '2026-01-15', 'Parsed date');
  });

  // 6. Layout invariants (no overlapping rows or out-of-bounds KPI cells)
  test('Monthly and Dashboard layouts satisfy non-overlap invariants', function () {
    var habitCounts = [0, 1, 12, 30];
    var metricCounts = [0, 4];
    for (var hc = 0; hc < habitCounts.length; hc++) {
      for (var mc = 0; mc < metricCounts.length; mc++) {
        for (var m = 0; m < 12; m++) {
          var l = HTCalc.buildMonthlyLayout(2026, m, habitCounts[hc], metricCounts[mc], true, 'Monday');
          assertTrue(l.rows.habitEnd >= l.rows.habitStart, 'Habit rows valid');
          assertEqual(l.rows.completed, l.rows.habitEnd + 1, 'Completed immediately follows habits');
          assertEqual(l.rows.remaining, l.rows.completed + 1, 'Remaining follows completed');
          assertEqual(l.rows.possible, l.rows.remaining + 1, 'Possible follows remaining');
          assertEqual(l.rows.dailyPct, l.rows.possible + 1, 'Daily % follows possible');
          assertTrue(l.rows.chartAnchor > l.rows.weeklyEnd, 'Charts below weekly summary');
          assertTrue(l.rows.helperHeader > l.rows.chartAnchor + 20, 'Helper block cleanly below charts');
          assertTrue(
            l.kpiCells.activeHabits.col + l.kpiCells.activeHabits.span - 1 <= l.cols.totalCols,
            'KPI cards fit within monthly grid width'
          );
        }
        var d = HTCalc.buildDashboardLayout(habitCounts[hc], metricCounts[mc]);
        assertTrue(d.rows.cardsTitle > d.rows.chartTopAnchor + 14, 'Dashboard cards below top charts');
        assertTrue(d.rows.monthlyTitle > d.rows.cardsStart + 16, 'Monthly table below 12 summary cards');
        assertTrue(d.rows.habitTitle > d.rows.monthlyTotal, 'Dashboard habits below monthly table');
        assertTrue(d.rows.habitChartAnchor > d.rows.habitEnd, 'Dashboard habit chart below habit table');
      }
    }
  });

  // 7. Formula builders produce valid Sheets formula strings
  test('Formula builders emit valid = formulas without NaN or undefined', function () {
    var layout = HTCalc.buildMonthlyLayout(2026, 0, 12, 4, true, 'Monday');
    var kpis = HTCalc.buildMonthlyKpiFormulas(layout, true);
    assertTrue(kpis.overallPct.charAt(0) === '=', 'KPI overallPct formula');
    assertTrue(kpis.goalTotal.indexOf('SUMIFS(') !== -1, 'KPI goalTotal excludes blanks');
    assertTrue(kpis.completedTotal.indexOf('SUMIFS(') !== -1, 'KPI completedTotal excludes blanks');
    assertTrue(kpis.bestDay.indexOf('INDEX(') !== -1, 'KPI bestDay formula');
    assertTrue(kpis.overallBar.indexOf('SPARKLINE(') !== -1, 'KPI progress bar');
    assertTrue(kpis.activeHabits.indexOf('COUNTIFS(') !== -1, 'KPI activeHabits excludes blanks');

    var hFormulas = HTCalc.buildHabitRowFormulas(8, 'H', 'AL', '#059669');
    assertEqual(hFormulas.length, 3, 'Habit formula cols');
    assertTrue(hFormulas[0].indexOf('COUNTIF(H8:AL8,TRUE)') !== -1, 'Habit actual COUNTIF');
    assertTrue(hFormulas[1].indexOf('MIN(1,') !== -1, 'Progress bar clamped');
    assertTrue(hFormulas[2].indexOf('TRIM(C8)=""') !== -1, 'Habit % excludes blank rows');

    var daily = HTCalc.buildDailySummaryFormulas(layout);
    assertEqual(daily.completed.length, 31, 'Jan daily completed count');
    assertEqual(daily.remaining.length, 31, 'Jan daily remaining count');
    assertEqual(daily.possible.length, 31, 'Jan daily possible count');
    assertEqual(daily.dailyPct.length, 31, 'Jan daily % formulas count');
    assertTrue(daily.completed[0].indexOf('COUNTIFS(') !== -1, 'Daily completed excludes blanks');
    assertTrue(daily.remaining[0].indexOf('MAX(0,') !== -1, 'Daily remaining non-negative');

    var dashMonth = HTCalc.buildDashboardMonthRowFormulas('Jan', layout, 8, 4);
    assertEqual(dashMonth.length, 10, '6 base cols + 4 metric cols');
    assertTrue(dashMonth[0].indexOf("IFERROR('Jan'!") === 1, 'Safe direct sheet reference (no INDIRECT)');
    assertTrue(dashMonth[5].indexOf('"—"') !== -1, 'Graceful fallback when no data');
    assertTrue(dashMonth.join(' ').indexOf('undefined') === -1, 'No undefined in formulas');

    assertEqual(HTCalc.buildSheetNavFormula(12345, 'January'), '=HYPERLINK("#gid=12345","January")', 'Sheet nav hyperlink');
    assertEqual(HTCalc.buildSheetNavFormula(null, 'January'), 'January', 'Nav fallback when missing sheet');
  });

  // 8. February leap-year exact column counts
  test('February layout uses exact 29 columns in leap years and 28 otherwise', function () {
    var feb2024 = HTCalc.buildMonthlyLayout(2024, 1, 10, 4, true, 'Monday');
    var feb2026 = HTCalc.buildMonthlyLayout(2026, 1, 10, 4, true, 'Monday');
    var feb2028 = HTCalc.buildMonthlyLayout(2028, 1, 10, 4, true, 'Monday');
    assertEqual(feb2024.cols.dayEnd - feb2024.cols.dayStart + 1, 29, 'Feb 2024 cols');
    assertEqual(feb2026.cols.dayEnd - feb2026.cols.dayStart + 1, 28, 'Feb 2026 cols');
    assertEqual(feb2028.cols.dayEnd - feb2028.cols.dayStart + 1, 29, 'Feb 2028 cols');
  });

  // 9. Non-destructive snapshot preserves check-ins, metrics, notes, and inline edits
  test('MonthlyTracker.snapshot preserves check-ins, ratings, notes, and inline edits', function () {
    var febDate1 = new Date(2024, 1, 1, 12, 0, 0);
    var febDate29 = new Date(2024, 1, 29, 12, 0, 0);
    var rows = [
      ['FEBRUARY 2024', '', '', '', '', '', '', '', ''],
      ['', '', '', '', '', '', '', '', ''],
      ['', '', '', '', '', '', '', '', ''],
      ['', '', '', '', '', '', '', '', ''],
      ['HABITS & PROGRESS', '', '', '', '', '', '', 'WEEK 1', ''],
      ['ID', 'Category', 'Habit', 'Goal', 'Actual', 'Progress', '%', 'Thu', 'Thu'],
      ['', '', '', '', '', '', '', febDate1, febDate29],
      ['H01', 'Health', 'Custom Hydration', 25, 2, '', 0.08, true, true],
      ['H02', 'Health', 'Evening Stretch', 20, 1, '', 0.05, false, true],
      ['M01', 'State', 'Mood', '1–5', 4.5, '', '5/5', 4, 5],
      ['', 'Note', 'Daily Note', 'Text', 1, '', 'entries', 'Felt great', '']
    ];
    var mockSheet = {
      getLastRow: function () { return rows.length; },
      getLastColumn: function () { return rows[0].length; },
      getRange: function () { return { getValues: function () { return rows; } }; }
    };
    var snap = HTMonthlyTracker.snapshot(mockSheet, 'UTC');
    assertEqual(snap.habits['H01|2024-02-01'], true, 'H01 Feb 1 preserved');
    assertEqual(snap.habits['H01|2024-02-29'], true, 'H01 leap day Feb 29 preserved');
    assertEqual(snap.habits['H02|2024-02-29'], true, 'H02 leap day Feb 29 preserved');
    assertEqual(snap.habits['H02|2024-02-01'], undefined, 'Unchecked box omitted');
    assertEqual(snap.metrics['M01|2024-02-01'], 4, 'Mood Feb 1 preserved');
    assertEqual(snap.metrics['M01|2024-02-29'], 5, 'Mood Feb 29 preserved');
    assertEqual(snap.notes['2024-02-01'], 'Felt great', 'Daily note preserved');
    assertEqual(snap.habitNames['H01'], 'Custom Hydration', 'Inline habit name preserved');
    assertEqual(snap.habitGoals['H01'], 25, 'Inline habit goal preserved');
  });

  // 10. Pure calculation logic: all 7 monthly metrics (normal, over-goal)
  test('computeMonthlyStats calculates all 7 metrics accurately', function () {
    var rows = [
      { name: 'Hydration', goal: 2, checks: [true, true, true] },      // over-goal: 3/2 = 150%, bar clamped to 1
      { name: 'Reading', goal: 4, checks: [true, false, true] }        // 2/4 = 50%
    ];
    var stats = HTCalc.computeMonthlyStats(2026, 0, rows); // Jan: 31 days
    assertEqual(stats.daysInMonth, 31, 'Jan days');
    assertEqual(stats.activeHabits, 2, 'Active habits');
    assertEqual(stats.totalGoal, 6, 'Total goal');
    assertEqual(stats.totalCompleted, 5, 'Total completed');
    assertEqual(stats.totalPossibleChecks, 62, '2 habits x 31 days');
    assertEqual(stats.totalRemainingChecks, 57, '62 - 5 remaining');
    assertTrue(Math.abs(stats.monthlyCompletionPct - (5 / 6)) < 1e-9, 'Monthly %');
    assertEqual(stats.perHabit[0].completionPct, 1.5, 'Habit 1 over-goal %');
    assertEqual(stats.perHabit[0].progressRatio, 1, 'Habit 1 bar clamped to 1');
    assertEqual(stats.perHabit[1].completionPct, 0.5, 'Habit 2 %');
    assertEqual(stats.daily[0].completed, 2, 'Day 1 completed');
    assertEqual(stats.daily[0].remaining, 0, 'Day 1 remaining');
    assertEqual(stats.daily[0].completionPct, 1, 'Day 1 pct');
    assertEqual(stats.daily[1].completed, 1, 'Day 2 completed');
    assertEqual(stats.daily[1].remaining, 1, 'Day 2 remaining');
    assertEqual(stats.daily[1].completionPct, 0.5, 'Day 2 pct');
  });

  // 11. Empty habits, blank names, and placeholder row handling
  test('Calculations safely handle empty habits, blank names, and placeholder rows', function () {
    var empty = HTCalc.computeMonthlyStats(2026, 1, []);
    assertEqual(empty.daysInMonth, 28, 'Feb 2026 days');
    assertEqual(empty.activeHabits, 0, 'Zero active habits');
    assertEqual(empty.totalCompleted, 0, 'Zero completed');
    assertEqual(empty.totalRemainingChecks, 0, 'Zero remaining');
    assertEqual(empty.monthlyCompletionPct, 0, 'No NaN/divide-by-zero');
    assertEqual(empty.daily[0].completionPct, 0, 'Daily pct 0 when no habits');

    var mixed = HTCalc.computeMonthlyStats(2024, 1, [
      { name: '   ', goal: 10, checks: [true, true] },
      { name: HTCalc.PLACEHOLDER_HABIT_NAME, goal: 10, checks: [true] },
      { name: 'Walk', goal: 2, checks: [true] }
    ]);
    assertEqual(mixed.daysInMonth, 29, 'Leap year Feb 2024 days');
    assertEqual(mixed.isLeapYear, true, 'Leap year flag');
    assertEqual(mixed.activeHabits, 1, 'Only real habit counted');
    assertEqual(mixed.totalCompleted, 1, 'Ignored blank/placeholder checks');
    assertEqual(mixed.daily[0].remaining, 0, 'Day 1 remaining for 1 active habit');
    assertEqual(mixed.daily[28].remaining, 1, 'Leap day Feb 29 tracked');
  });

  // 12. Zero goal handling across all month lengths
  test('Calculations safely handle zero goals across 28/29/30/31-day months', function () {
    var cases = [
      { year: 2026, month: 1, days: 28 },
      { year: 2024, month: 1, days: 29 },
      { year: 2026, month: 3, days: 30 },
      { year: 2026, month: 0, days: 31 }
    ];
    for (var i = 0; i < cases.length; i++) {
      var c = cases[i];
      var res = HTCalc.computeMonthlyStats(c.year, c.month, [
        { name: 'Optional Habit', goal: 0, checks: [true, true, false] }
      ]);
      assertEqual(res.daysInMonth, c.days, 'Month length');
      assertEqual(res.totalCompleted, 2, 'Actual still counted with zero goal');
      assertEqual(res.monthlyCompletionPct, 0, 'Zero goal returns 0%');
      assertEqual(res.monthlyProgressRatio, 0, 'Zero goal bar clamped at 0');
      assertEqual(res.perHabit[0].completionPct, 0, 'Per-habit zero goal returns 0%');
      assertEqual(res.daily[0].completionPct, 1, 'Daily % still uses active habits count');
    }
  });

  // 13. Chart anchor & Habit Analysis placement consistency across all 12 months
  test('Chart anchors and Habit Analysis bounds stay identical across all 12 months', function () {
    var jan = HTCalc.buildMonthlyLayout(2026, 0, 10, 4, true, 'Monday');
    for (var m = 1; m < 12; m++) {
      var cur = HTCalc.buildMonthlyLayout(2026, m, 10, 4, true, 'Monday');
      assertEqual(cur.rows.chartAnchor, jan.rows.chartAnchor, 'chartAnchor matches Jan for month ' + m);
      assertEqual(cur.topChartsRowSpan, jan.topChartsRowSpan, 'topChartsRowSpan matches Jan for month ' + m);
      assertEqual(cur.rows.analysisStart, jan.rows.analysisStart, 'analysisStart matches Jan for month ' + m);
      assertTrue(cur.cols.totalCols >= 27, 'Habit Analysis cols J..AA fit inside month ' + m);
    }
  });

  // 14. Central naming, default year, and habit ID generation / CRUD helpers
  test('Central config naming and habit add/rename preserve IDs cleanly', function () {
    assertEqual(HTConfig.SHEET_NAMING.dashboard(), 'Yearly Dashboard', 'Dashboard tab name');
    assertEqual(HTConfig.SHEET_NAMING.setup(), 'Setup', 'Setup tab name');
    assertEqual(HTConfig.SHEET_NAMING.month(0), 'Jan', 'Jan tab name');
    assertEqual(HTConfig.SHEET_NAMING.month(11), 'Dec', 'Dec tab name');
    assertEqual(HTConfig.SHEET_NAMING.backup('My Tracker', 2026), 'My Tracker (2026 Backup)', 'Backup name');
    assertEqual(HTConfig.getNextHabitId(['H01', 'H02', 'H03']), 'H04', 'Next sequential ID');
    assertEqual(HTConfig.getNextHabitId(['H01', 'H03']), 'H02', 'Fills lowest unused ID');

    // Mock Setup sheet for addHabitToSetupSheet & renameHabitInSetupSheet
    var setupRows = [
      ['H01', 'Morning Hydration', 'Health', 7, '', true, '#5F8575'],
      ['', '', '', '', '', false, ''],
      ['', '', '', '', '', false, '']
    ];
    for (var i = 3; i < 50; i++) setupRows.push(['', '', '', '', '', false, '']);
    var mockSetupSheet = {
      getRange: function (r, c, nr, nc) {
        return {
          getValues: function () { return setupRows.slice(0, nr); },
          setValues: function (vals) {
            for (var ri = 0; ri < vals.length; ri++) {
              setupRows[r - 11 + ri] = vals[ri].slice();
            }
          },
          setValue: function (val) {
            setupRows[r - 11][c - 1] = val;
          }
        };
      }
    };
    var mockSs = { getSheetByName: function () { return mockSetupSheet; } };

    var added = HTConfig.addHabitToSetupSheet(mockSs, { name: 'Stretch 10m', category: 'Health', weeklyGoal: 6 });
    assertEqual(added.id, 'H02', 'Auto-assigned H02');
    assertEqual(setupRows[1][1], 'Stretch 10m', 'Habit written to first empty row');

    var renamed = HTConfig.renameHabitInSetupSheet(mockSs, 'H02', 'Daily Mobility');
    assertEqual(renamed.id, 'H02', 'ID preserved on rename');
    assertEqual(renamed.oldName, 'Stretch 10m', 'Old name reported');
    assertEqual(setupRows[1][1], 'Daily Mobility', 'Renamed in place');
  });

  // 15. Monthly totals agree with Yearly totals across all 12 months
  test('Monthly totals agree exactly with Yearly totals and YTD habit sums', function () {
    var yearlyGoal = 0;
    var yearlyCompleted = 0;
    var perHabitYearly = [0, 0];

    for (var m = 0; m < 12; m++) {
      var days = HTCalc.getDaysInMonth(2026, m);
      var checksA = [];
      var checksB = [];
      for (var d = 0; d < days; d++) {
        checksA.push(d % 2 === 0);  // checked on even indices
        checksB.push(d % 3 === 0);  // checked on every 3rd day
      }
      var stats = HTCalc.computeMonthlyStats(2026, m, [
        { name: 'Habit A', goal: 20, checks: checksA },
        { name: 'Habit B', goal: 15, checks: checksB }
      ]);
      yearlyGoal += stats.totalGoal;
      yearlyCompleted += stats.totalCompleted;
      perHabitYearly[0] += stats.perHabit[0].actual;
      perHabitYearly[1] += stats.perHabit[1].actual;
    }

    assertEqual(yearlyGoal, 12 * 35, 'Yearly goal matches sum of 12 months');
    assertEqual(perHabitYearly[0] + perHabitYearly[1], yearlyCompleted, 'YTD habit totals match yearly completions');
    assertTrue(yearlyCompleted > 0 && yearlyCompleted < yearlyGoal, 'Reasonable completion count');
    assertTrue(Math.abs((yearlyCompleted / yearlyGoal) - (yearlyCompleted / 420)) < 1e-9, 'Yearly % agrees');
  });

  Logger.log('Test Summary: ' + results.passed + ' passed, ' + results.failed + ' failed');
  return results;
}
