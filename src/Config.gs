/**
 * Config.gs
 * Pure configuration layer: sheet names, defaults, theme tokens,
 * Setup tab schema, and default habits / mental-state metrics.
 * Kept strictly separate from rendering and calculation logic.
 */
var HTConfig = (function () {
  var SCHEMA_VERSION = '1.0.0';

  var SHEETS = {
    DASHBOARD: 'Yearly Dashboard',
    SETUP: 'Setup',
    MONTHS: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
  };

  /**
   * Central sheet-naming helpers (single source of truth for tab & backup names).
   */
  var SHEET_NAMING = {
    dashboard: function () { return SHEETS.DASHBOARD; },
    setup: function () { return SHEETS.SETUP; },
    month: function (monthIndex) { return SHEETS.MONTHS[monthIndex] || ''; },
    backup: function (baseName, year) { return baseName + ' (' + year + ' Backup)'; }
  };

  var MONTH_FULL_NAMES = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'
  ];

  var PROP_KEYS = {
    SCHEMA_VERSION: 'HT_SCHEMA_VERSION',
    GENERATED_YEAR: 'HT_GENERATED_YEAR',
    WEEK_START: 'HT_WEEK_START',
    LAST_SYNC_AT: 'HT_LAST_SYNC_AT'
  };

  var DEFAULTS = {
    YEAR: new Date().getFullYear(), // Default tracker year (overridden by Setup tab once created)
    WEEK_START: 'Monday',           // 'Monday' | 'Sunday' | 'Fixed 7-Day'
    MENTAL_MIN: 1,
    MENTAL_MAX: 5,
    INCLUDE_NOTES_ROW: true,
    FONT_FAMILY: 'Inter',
    TIMEZONE_FALLBACK: 'UTC'
  };

  var THEME = {
    // Surfaces (crisp white canvas & subtle alternating rows)
    canvas: '#FFFFFF',
    surface: '#FFFFFF',
    surfaceMuted: '#F3F5F4',
    surfaceAlt: '#F7F8F8',
    weekendBg: '#F1F3F2',

    // Ink / Headers (refined dark gray text + light gray section/table headers)
    headerDark: '#3A423E',
    headerMid: '#ECEFEF',
    headerSoft: '#F3F5F4',
    headerText: '#2D3330',
    textPrimary: '#2D3330',
    textSecondary: '#59625D',
    textMuted: '#7F8984',
    textOnDark: '#FFFFFF',

    // Borders (clear weekly dividers + soft inner hairlines)
    borderLight: '#E5E8E7',
    borderMedium: '#CED4D1',
    borderStrong: '#7A857F',

    // Week band alternating light gray tints
    weekBandA: '#E8ECEA',
    weekBandB: '#F1F3F2',
    weekBandTextA: '#2D3330',
    weekBandTextB: '#4A544F',

    // Soft sage green accents & progress bars
    emerald: '#8FB09E',
    emeraldDark: '#4D705D',
    emeraldSoft: '#C5DBD0',
    emeraldPale: '#DCEAE2',
    slateAccent: '#68736D',
    blue: '#4D705D',
    blueSoft: '#E2ECE6',
    indigo: '#596860',
    amberSoft: '#F1F3F2',
    coralSoft: '#EAD9D6',

    // Chart palette (soft sage greens & neutral grays)
    chartDailyBar: '#8FB09E',
    chartAreaStroke: '#5F8470',
    chartGoalBar: '#CFD5D2',
    chartActualBar: '#8FB09E',
    chartSeries: ['#5F8470', '#8FB09E', '#6D7772', '#A3ACA7', '#4D705D', '#93A39A']
  };

  var DEFAULT_HABITS = [
    { id: 'H01', name: 'Hydration (3.5 L/day)', category: 'Health', weeklyGoal: 7, monthlyOverride: '', active: true, color: '#8FB09E' },
    { id: 'H02', name: 'Gym / Movement (30-40m)', category: 'Health', weeklyGoal: 5, monthlyOverride: '', active: true, color: '#8FB09E' },
    { id: 'H03', name: 'Studying (3 hrs)', category: 'Study', weeklyGoal: 6, monthlyOverride: '', active: true, color: '#8FB09E' },
    { id: 'H04', name: 'College / Additional Studies (1 hr)', category: 'Study', weeklyGoal: 6, monthlyOverride: '', active: true, color: '#8FB09E' },
    { id: 'H05', name: 'Coding (1 hr)', category: 'Coding', weeklyGoal: 6, monthlyOverride: '', active: true, color: '#8FB09E' },
    { id: 'H06', name: 'Focused Work (1 hr)', category: 'Focus', weeklyGoal: 6, monthlyOverride: '', active: true, color: '#8FB09E' },
    { id: 'H07', name: 'Limit Unnecessary Phone Usage', category: 'Discipline', weeklyGoal: 6, monthlyOverride: '', active: true, color: '#8FB09E' },
    { id: 'H08', name: 'Plan the Next Day', category: 'Focus', weeklyGoal: 7, monthlyOverride: '', active: true, color: '#8FB09E' },
    { id: 'H09', name: 'Read 10 Pages', category: 'Growth', weeklyGoal: 5, monthlyOverride: '', active: true, color: '#8FB09E' },
    { id: 'H10', name: 'Goal (Sat & Sun)', category: 'Weekend', weeklyGoal: 2, monthlyOverride: '', active: true, color: '#8FB09E' }
  ];

  var DEFAULT_METRICS = [
    { id: 'M01', name: 'Mood', min: 1, max: 5, invertScale: false, active: true, color: '#4E7262' },
    { id: 'M02', name: 'Energy', min: 1, max: 5, invertScale: false, active: true, color: '#7A9A8B' },
    { id: 'M03', name: 'Focus', min: 1, max: 5, invertScale: false, active: true, color: '#6B7280' },
    { id: 'M04', name: 'Stress', min: 1, max: 5, invertScale: true, active: true, color: '#9CA3AF' }
  ];

  var VALID_WEEK_MODES = ['Monday', 'Sunday', 'Fixed 7-Day'];

  function getSetupLayout() {
    return {
      titleRow: 1,
      subtitleRow: 2,
      settingsHeaderRow: 4,
      settings: {
        yearRow: 5,
        weekStartRow: 6,
        includeNotesRow: 7,
        labelCol: 1,
        valueCol: 2,
        hintCol: 3
      },
      habitsHeaderRow: 9,
      habitsColHeaderRow: 10,
      habitsStartRow: 11,
      habitsMaxRows: 50,
      habitsCols: {
        id: 1,
        name: 2,
        category: 3,
        weeklyGoal: 4,
        monthlyOverride: 5,
        active: 6,
        color: 7
      },
      metricsHeaderRow: 9,
      metricsColHeaderRow: 10,
      metricsStartRow: 11,
      metricsMaxRows: 12,
      metricsCols: {
        id: 9,
        name: 10,
        min: 11,
        max: 12,
        invertScale: 13,
        active: 14,
        color: 15
      }
    };
  }

  function sanitizeHexColor(input, fallback) {
    var str = String(input || '').trim();
    return /^#[0-9A-Fa-f]{6}$/.test(str) ? str.toUpperCase() : fallback;
  }

  function getDefaultConfig(year) {
    var safeYear = (typeof year === 'number' && !isNaN(year) && year >= 2020 && year <= 2100)
      ? year
      : DEFAULTS.YEAR;
    return {
      year: safeYear,
      weekStart: DEFAULTS.WEEK_START,
      includeNotes: DEFAULTS.INCLUDE_NOTES_ROW,
      habits: DEFAULT_HABITS.map(function (h) { return Object.assign({}, h); }),
      metrics: DEFAULT_METRICS.map(function (m) { return Object.assign({}, m); })
    };
  }

  /**
   * Computes the next unused habit ID (e.g., H11, H12...) from existing ID list.
   */
  function getNextHabitId(existingIds) {
    var used = {};
    for (var i = 0; i < existingIds.length; i++) {
      var id = String(existingIds[i] || '').trim().toUpperCase();
      if (id) used[id] = true;
    }
    var n = 1;
    while (used['H' + ('0' + n).slice(-2)]) {
      n++;
    }
    return 'H' + ('0' + n).slice(-2);
  }

  /**
   * Adds a new habit into the first blank slot of the Setup tab without touching existing habits.
   * Returns { id, name, category, weeklyGoal, color } or throws if capacity is full.
   */
  function addHabitToSetupSheet(ss, habitInput) {
    var sheet = ss.getSheetByName(SHEET_NAMING.setup());
    if (!sheet) {
      throw new Error('Setup sheet not found. Run "Habit Tracker → Set up tracker" first.');
    }
    var lay = getSetupLayout();
    var rows = sheet.getRange(lay.habitsStartRow, 1, lay.habitsMaxRows, 7).getValues();
    var existingIds = [];
    var emptyRowOffset = -1;

    for (var i = 0; i < rows.length; i++) {
      var rowId = String(rows[i][0] || '').trim().toUpperCase();
      var rowName = String(rows[i][1] || '').trim();
      if (rowId) existingIds.push(rowId);
      if (emptyRowOffset === -1 && !rowName) {
        emptyRowOffset = i;
      }
    }

    if (emptyRowOffset === -1) {
      throw new Error('Maximum habit limit (' + lay.habitsMaxRows + ') reached in Setup.');
    }

    var name = String(habitInput.name || '').trim();
    if (!name) {
      throw new Error('Habit name cannot be empty.');
    }

    var newId = getNextHabitId(existingIds);
    var category = String(habitInput.category || 'General').trim() || 'General';
    var wk = Number(habitInput.weeklyGoal);
    var weeklyGoal = (isNaN(wk) || wk < 1) ? 5 : Math.min(7, Math.round(wk));
    var overrideVal = (habitInput.monthlyOverride !== undefined && habitInput.monthlyOverride !== '')
      ? Number(habitInput.monthlyOverride)
      : '';
    var color = sanitizeHexColor(
      habitInput.color,
      THEME.chartSeries[existingIds.length % THEME.chartSeries.length]
    );

    sheet.getRange(lay.habitsStartRow + emptyRowOffset, 1, 1, 7)
      .setValues([[newId, name, category, weeklyGoal, overrideVal, true, color]]);

    return {
      id: newId,
      name: name,
      category: category,
      weeklyGoal: weeklyGoal,
      monthlyOverride: overrideVal,
      active: true,
      color: color
    };
  }

  /**
   * Finds a habit in the Setup tab by ID (e.g. H01) or current name and renames it in place.
   * Preserves the stable habit ID so all historical checkboxes remain linked.
   */
  function renameHabitInSetupSheet(ss, targetQuery, newName) {
    var sheet = ss.getSheetByName(SHEET_NAMING.setup());
    if (!sheet) {
      throw new Error('Setup sheet not found. Run "Habit Tracker → Set up tracker" first.');
    }
    var trimmedQuery = String(targetQuery || '').trim();
    var trimmedNew = String(newName || '').trim();
    if (!trimmedQuery || !trimmedNew) {
      throw new Error('Both current habit ID/name and new habit name are required.');
    }

    var lay = getSetupLayout();
    var rows = sheet.getRange(lay.habitsStartRow, 1, lay.habitsMaxRows, 7).getValues();
    var qUpper = trimmedQuery.toUpperCase();
    var matchIdx = -1;

    for (var i = 0; i < rows.length; i++) {
      var idVal = String(rows[i][0] || '').trim().toUpperCase();
      var nameVal = String(rows[i][1] || '').trim();
      if (!nameVal) continue;
      if (idVal === qUpper || nameVal.toUpperCase() === qUpper) {
        matchIdx = i;
        break;
      }
    }

    if (matchIdx === -1) {
      throw new Error('Habit "' + trimmedQuery + '" was not found in Setup.');
    }

    var oldName = String(rows[matchIdx][1]).trim();
    var matchedId = String(rows[matchIdx][0]).trim().toUpperCase();
    sheet.getRange(lay.habitsStartRow + matchIdx, lay.habitsCols.name).setValue(trimmedNew);

    return { id: matchedId, oldName: oldName, newName: trimmedNew };
  }

  /**
   * Reads user configuration from the Setup sheet and backfills stable IDs
   * for newly added habits or metrics.
   */
  function readFromSetupSheet(ss) {
    var tz = (ss && ss.getSpreadsheetTimeZone()) || DEFAULTS.TIMEZONE_FALLBACK;
    var sheet = ss.getSheetByName(SHEETS.SETUP);
    if (!sheet) {
      return getDefaultConfig(HTCalc.getCurrentYear(tz));
    }

    var lay = getSetupLayout();
    var settingsVals = sheet.getRange(lay.settings.yearRow, lay.settings.valueCol, 3, 1).getValues();
    var parsedYear = parseInt(settingsVals[0][0], 10);
    var year = (!isNaN(parsedYear) && parsedYear >= 2020 && parsedYear <= 2100)
      ? parsedYear
      : HTCalc.getCurrentYear(tz);

    var weekStart = String(settingsVals[1][0] || DEFAULTS.WEEK_START).trim();
    if (VALID_WEEK_MODES.indexOf(weekStart) === -1) {
      weekStart = DEFAULTS.WEEK_START;
    }

    var includeNotes = settingsVals[2][0] === true;
    var idsToBackfill = [];

    // Habits
    var habitVals = sheet.getRange(lay.habitsStartRow, 1, lay.habitsMaxRows, 7).getValues();
    var usedHabitIds = {};
    var nextHabitIdx = 1;
    var habits = [];

    for (var i = 0; i < habitVals.length; i++) {
      var existingId = String(habitVals[i][0] || '').trim().toUpperCase();
      if (existingId) usedHabitIds[existingId] = true;
    }

    for (var h = 0; h < habitVals.length; h++) {
      var hId = String(habitVals[h][0] || '').trim().toUpperCase();
      var hName = String(habitVals[h][1] || '').trim();
      if (!hName) continue;

      if (!hId) {
        while (usedHabitIds['H' + ('0' + nextHabitIdx).slice(-2)]) {
          nextHabitIdx++;
        }
        hId = 'H' + ('0' + nextHabitIdx).slice(-2);
        usedHabitIds[hId] = true;
        idsToBackfill.push({ row: lay.habitsStartRow + h, col: lay.habitsCols.id, id: hId });
      }

      if (habitVals[h][5] === true) {
        var wkGoal = habitVals[h][3];
        habits.push({
          id: hId,
          name: hName,
          category: String(habitVals[h][2] || 'General').trim(),
          weeklyGoal: (wkGoal === '' || isNaN(Number(wkGoal))) ? 5 : Number(wkGoal),
          monthlyOverride: habitVals[h][4],
          active: true,
          color: sanitizeHexColor(habitVals[h][6], THEME.emeraldDark)
        });
      }
    }

    // Mental-State Metrics
    var metricVals = sheet.getRange(lay.metricsStartRow, 9, lay.metricsMaxRows, 7).getValues();
    var usedMetricIds = {};
    var nextMetricIdx = 1;
    var metrics = [];

    for (var mi = 0; mi < metricVals.length; mi++) {
      var existingMId = String(metricVals[mi][0] || '').trim().toUpperCase();
      if (existingMId) usedMetricIds[existingMId] = true;
    }

    for (var m = 0; m < metricVals.length; m++) {
      var mId = String(metricVals[m][0] || '').trim().toUpperCase();
      var mName = String(metricVals[m][1] || '').trim();
      if (!mName) continue;

      if (!mId) {
        while (usedMetricIds['M' + ('0' + nextMetricIdx).slice(-2)]) {
          nextMetricIdx++;
        }
        mId = 'M' + ('0' + nextMetricIdx).slice(-2);
        usedMetricIds[mId] = true;
        idsToBackfill.push({ row: lay.metricsStartRow + m, col: lay.metricsCols.id, id: mId });
      }

      if (metricVals[m][5] === true) {
        var rawMin = Number(metricVals[m][2]);
        var rawMax = Number(metricVals[m][3]);
        var minSafe = isNaN(rawMin) ? DEFAULTS.MENTAL_MIN : Math.round(rawMin);
        var maxSafe = (isNaN(rawMax) || rawMax <= minSafe) ? Math.max(minSafe + 4, DEFAULTS.MENTAL_MAX) : Math.round(rawMax);
        metrics.push({
          id: mId,
          name: mName,
          min: minSafe,
          max: maxSafe,
          invertScale: metricVals[m][4] === true,
          active: true,
          color: sanitizeHexColor(metricVals[m][6], THEME.chartSeries[m % THEME.chartSeries.length])
        });
      }
    }

    for (var b = 0; b < idsToBackfill.length; b++) {
      sheet.getRange(idsToBackfill[b].row, idsToBackfill[b].col).setValue(idsToBackfill[b].id);
    }

    return {
      year: year,
      weekStart: weekStart,
      includeNotes: includeNotes,
      habits: habits,
      metrics: metrics
    };
  }

  return {
    SCHEMA_VERSION: SCHEMA_VERSION,
    SHEETS: SHEETS,
    SHEET_NAMING: SHEET_NAMING,
    MONTH_FULL_NAMES: MONTH_FULL_NAMES,
    PROP_KEYS: PROP_KEYS,
    DEFAULTS: DEFAULTS,
    THEME: THEME,
    DEFAULT_HABITS: DEFAULT_HABITS,
    DEFAULT_METRICS: DEFAULT_METRICS,
    VALID_WEEK_MODES: VALID_WEEK_MODES,
    getSetupLayout: getSetupLayout,
    sanitizeHexColor: sanitizeHexColor,
    getDefaultConfig: getDefaultConfig,
    getNextHabitId: getNextHabitId,
    addHabitToSetupSheet: addHabitToSetupSheet,
    renameHabitInSetupSheet: renameHabitInSetupSheet,
    readFromSetupSheet: readFromSetupSheet
  };
})();

/**
 * One-click helper: writes HTConfig.DEFAULT_HABITS to the Setup tab
 * (keeping your Target Year, metrics, and all existing check-ins safe),
 * then syncs all 12 months and Yearly Dashboard.
 */
function applyDefaultHabits() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var current = HTConfig.readFromSetupSheet(ss);
  var updated = {
    year: current.year,
    weekStart: current.weekStart,
    includeNotes: current.includeNotes,
    habits: HTConfig.DEFAULT_HABITS.map(function (h) { return Object.assign({}, h); }),
    metrics: current.metrics
  };
  HTDashboard.buildSetupSheet(ss, updated);
  syncAllMonths();
}

