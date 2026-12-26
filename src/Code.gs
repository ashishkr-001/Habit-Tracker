/**
 * Code.gs
 * Public entrypoints, custom Google Sheets menu, setupHabitTracker(),
 * non-destructive syncing, chart refresh, and year rollover.
 */

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  var toolsMenu = ui.createMenu('More Tools')
    .addItem('Sync Habits & Layout (Safe — All Months)', 'syncAllMonths')
    .addItem('Sync Active Month Only (Safe)', 'syncActiveMonth')
    .addSeparator()
    .addItem('Refresh Charts (Active Sheet)', 'refreshActiveCharts')
    .addItem('Refresh Charts (All Sheets)', 'refreshAllCharts')
    .addSeparator()
    .addItem('Reset Workbook (Clear Data)…', 'resetHabitTracker');

  ui.createMenu('Habit Tracker')
    .addItem('Set up tracker', 'setupHabitTracker')
    .addItem('Add habit', 'addHabit')
    .addItem('Rename habit', 'renameHabit')
    .addItem('Refresh dashboard', 'rebuildDashboard')
    .addItem('Create next year', 'startNewYear')
    .addItem('Open current month', 'jumpToCurrentMonth')
    .addSeparator()
    .addSubMenu(toolsMenu)
    .addToUi();
}

/**
 * Prompts the user to add a new habit to Setup and safely syncs all 12 months
 * and the Yearly Dashboard while preserving 100% of existing checkbox data.
 */
function addHabit() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(HTConfig.SHEET_NAMING.setup())) {
    setupHabitTracker();
  }

  var ui = SpreadsheetApp.getUi();
  var nameResp = ui.prompt(
    'Add Habit',
    'Enter the new habit name (e.g., "Stretch 10 min"):',
    ui.ButtonSet.OK_CANCEL
  );
  if (nameResp.getSelectedButton() !== ui.Button.OK) return;
  var name = String(nameResp.getResponseText() || '').trim();
  if (!name) {
    htAlert_('Invalid Name', 'Habit name cannot be empty.');
    return;
  }

  var catResp = ui.prompt(
    'Add Habit — Category',
    'Enter a category for "' + name + '" (optional, default: General):',
    ui.ButtonSet.OK_CANCEL
  );
  if (catResp.getSelectedButton() !== ui.Button.OK) return;
  var category = String(catResp.getResponseText() || '').trim() || 'General';

  var goalResp = ui.prompt(
    'Add Habit — Weekly Goal',
    'How many days per week for "' + name + '"? (1–7, default: 5):',
    ui.ButtonSet.OK_CANCEL
  );
  if (goalResp.getSelectedButton() !== ui.Button.OK) return;
  var rawGoal = String(goalResp.getResponseText() || '').trim();
  var weeklyGoal = rawGoal === '' ? 5 : Number(rawGoal);
  if (isNaN(weeklyGoal) || weeklyGoal < 1 || weeklyGoal > 7) {
    htAlert_('Invalid Goal', 'Please enter a weekly goal between 1 and 7.');
    return;
  }

  var created;
  try {
    created = HTConfig.addHabitToSetupSheet(ss, {
      name: name,
      category: category,
      weeklyGoal: weeklyGoal
    });
  } catch (e) {
    htAlert_('Could Not Add Habit', e.message);
    return;
  }

  syncAllMonths();
  htToast_(ss, 'Added "' + created.name + '" (' + created.id + ') — existing check-ins preserved!', 6);
}

/**
 * Prompts the user to rename an existing habit by ID (e.g. H01) or current name.
 * Keeps the habit ID unchanged so all historical checkbox data stays intact.
 */
function renameHabit() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(HTConfig.SHEET_NAMING.setup())) {
    htAlert_('Setup Required', 'Run "Habit Tracker → Set up tracker" first.');
    return;
  }

  var config = HTConfig.readFromSetupSheet(ss);
  if (config.habits.length === 0) {
    htAlert_('No Active Habits', 'Add a habit first using "Habit Tracker → Add habit".');
    return;
  }

  var previewLines = [];
  for (var i = 0; i < Math.min(config.habits.length, 15); i++) {
    previewLines.push(config.habits[i].id + ': ' + config.habits[i].name);
  }
  if (config.habits.length > 15) {
    previewLines.push('… (' + (config.habits.length - 15) + ' more in Setup tab)');
  }

  var ui = SpreadsheetApp.getUi();
  var targetResp = ui.prompt(
    'Rename Habit',
    'Enter the Habit ID or current name to rename:\n\n' + previewLines.join('\n'),
    ui.ButtonSet.OK_CANCEL
  );
  if (targetResp.getSelectedButton() !== ui.Button.OK) return;
  var targetQuery = String(targetResp.getResponseText() || '').trim();
  if (!targetQuery) return;

  var newResp = ui.prompt(
    'Rename Habit — New Name',
    'Enter the new name for "' + targetQuery + '":',
    ui.ButtonSet.OK_CANCEL
  );
  if (newResp.getSelectedButton() !== ui.Button.OK) return;
  var newName = String(newResp.getResponseText() || '').trim();
  if (!newName) {
    htAlert_('Invalid Name', 'New habit name cannot be empty.');
    return;
  }

  var updated;
  try {
    updated = HTConfig.renameHabitInSetupSheet(ss, targetQuery, newName);
  } catch (e) {
    htAlert_('Could Not Rename Habit', e.message);
    return;
  }

  syncAllMonths();
  htToast_(ss, 'Renamed "' + updated.oldName + '" → "' + updated.newName + '" (' + updated.id + '). Check-ins preserved!', 6);
}

/**
 * Safe, non-destructive setup function.
 * Creates Setup, 12 monthly sheets (Jan–Dec), and Yearly Dashboard.
 * When run again on an existing workbook, snapshots and preserves ALL
 * check-ins, mental-state entries, daily notes, and inline habit edits.
 */
function setupHabitTracker() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone() || HTConfig.DEFAULTS.TIMEZONE_FALLBACK;
  var hasSetup = !!ss.getSheetByName(HTConfig.SHEETS.SETUP);
  var config = hasSetup
    ? HTConfig.readFromSetupSheet(ss)
    : HTConfig.getDefaultConfig(HTCalc.getCurrentYear(tz));

  if (!hasSetup) {
    htToast_(ss, 'Building Setup tab…', 10);
    HTDashboard.buildSetupSheet(ss, config);
  }

  htBuildWorkbook_(ss, config, true, true);
  htToast_(ss, 'Habit Tracker ready for ' + config.year + ' (existing data preserved)!', 6);
}

/**
 * Explicit destructive reset (prompts user confirmation first).
 */
function resetHabitTracker() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!htConfirm_(
    'Reset Entire Workbook?',
    'This will erase ALL check-ins, mental-state ratings, and notes across Jan–Dec.\n\n' +
    'To keep your data, click NO and run "Setup / Repair Workbook (Safe)" instead.\n\nContinue?'
  )) {
    return;
  }

  var tz = ss.getSpreadsheetTimeZone() || HTConfig.DEFAULTS.TIMEZONE_FALLBACK;
  var config = ss.getSheetByName(HTConfig.SHEETS.SETUP)
    ? HTConfig.readFromSetupSheet(ss)
    : HTConfig.getDefaultConfig(HTCalc.getCurrentYear(tz));

  HTDashboard.buildSetupSheet(ss, config);
  htBuildWorkbook_(ss, config, false, false);
  htToast_(ss, 'Workbook reset cleanly for ' + config.year + '.', 6);
}

function htBuildWorkbook_(ss, config, preserveData, preserveInlineEdits) {
  var tz = ss.getSpreadsheetTimeZone() || HTConfig.DEFAULTS.TIMEZONE_FALLBACK;
  var months = HTConfig.SHEETS.MONTHS;
  var modeLabel = preserveData ? 'Updating ' : 'Building ';

  for (var i = 0; i < months.length; i++) {
    htToast_(ss, modeLabel + months[i] + ' ' + config.year + ' (' + (i + 1) + '/12)…', 10);
    var existing = ss.getSheetByName(months[i]);
    var snap = (preserveData && existing) ? HTMonthlyTracker.snapshot(existing, tz) : null;
    HTMonthlyTracker.build(ss, i, config, snap, false, { preserveInlineEdits: preserveInlineEdits });
  }

  htToast_(ss, 'Building Yearly Dashboard…', 10);
  HTDashboard.buildYearlyDashboard(ss, config, false);

  var keepOrder = [HTConfig.SHEETS.DASHBOARD, HTConfig.SHEETS.SETUP].concat(months);
  HTStyles.cleanupDefaultSheets(ss, keepOrder);
  for (var pos = 0; pos < keepOrder.length; pos++) {
    var tab = ss.getSheetByName(keepOrder[pos]);
    if (tab && tab.getIndex() !== pos + 1) {
      ss.setActiveSheet(tab);
      ss.moveActiveSheet(pos + 1);
    }
  }

  htSaveMetadata_(config);
  var dash = ss.getSheetByName(HTConfig.SHEETS.DASHBOARD);
  if (dash) ss.setActiveSheet(dash);
}

/**
 * Non-destructive sync across all 12 monthly sheets and Yearly Dashboard.
 */
function syncAllMonths() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(HTConfig.SHEETS.SETUP)) {
    setupHabitTracker();
    return;
  }

  var tz = ss.getSpreadsheetTimeZone() || HTConfig.DEFAULTS.TIMEZONE_FALLBACK;
  var config = HTConfig.readFromSetupSheet(ss);
  var months = HTConfig.SHEETS.MONTHS;

  for (var i = 0; i < months.length; i++) {
    htToast_(ss, 'Syncing ' + months[i] + ' ' + config.year + ' (' + (i + 1) + '/12)…', 10);
    var existing = ss.getSheetByName(months[i]);
    var snap = existing ? HTMonthlyTracker.snapshot(existing, tz) : null;
    HTMonthlyTracker.build(ss, i, config, snap, false);
  }

  htToast_(ss, 'Updating Yearly Dashboard…', 10);
  HTDashboard.buildYearlyDashboard(ss, config, false);
  htSaveMetadata_(config);
  htToast_(ss, 'Synced all 12 months & dashboard without data loss!', 6);
}

/**
 * Non-destructive sync for only the currently active monthly sheet.
 */
function syncActiveMonth() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var active = ss.getActiveSheet();
  var monthIndex = HTConfig.SHEETS.MONTHS.indexOf(active.getName());
  if (monthIndex === -1) {
    htAlert_('Select a Monthly Tab', 'Please switch to a monthly sheet (Jan–Dec) before running "Sync Active Month Only".');
    return;
  }

  var tz = ss.getSpreadsheetTimeZone() || HTConfig.DEFAULTS.TIMEZONE_FALLBACK;
  var config = HTConfig.readFromSetupSheet(ss);
  var snap = HTMonthlyTracker.snapshot(active, tz);
  HTMonthlyTracker.build(ss, monthIndex, config, snap, false);
  HTDashboard.buildYearlyDashboard(ss, config, false);
  htSaveMetadata_(config);
  htToast_(ss, 'Synced ' + HTConfig.SHEETS.MONTHS[monthIndex] + ' ' + config.year + ' and updated Dashboard.', 5);
}

function rebuildDashboard() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = HTConfig.readFromSetupSheet(ss);
  HTDashboard.buildYearlyDashboard(ss, config, false);
  htToast_(ss, 'Rebuilt Yearly Dashboard.', 4);
}

function refreshActiveCharts() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var active = ss.getActiveSheet();
  var config = HTConfig.readFromSetupSheet(ss);
  var name = active.getName();

  if (name === HTConfig.SHEETS.DASHBOARD) {
    HTDashboard.buildDashboardCharts(active, HTCalc.buildDashboardLayout(config.habits.length, config.metrics.length), config);
    htToast_(ss, 'Refreshed Yearly Dashboard charts.', 4);
    return;
  }

  var monthIndex = HTConfig.SHEETS.MONTHS.indexOf(name);
  if (monthIndex !== -1) {
    var layout = HTCalc.buildMonthlyLayout(config.year, monthIndex, config.habits.length, config.metrics.length, config.includeNotes, config.weekStart);
    HTMonthlyTracker.buildCharts(active, layout, config);
    htToast_(ss, 'Refreshed charts for ' + name + '.', 4);
    return;
  }

  htAlert_('No Charts on This Tab', 'Switch to Yearly Dashboard or a monthly sheet (Jan–Dec) to refresh its charts.');
}

function refreshAllCharts() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = HTConfig.readFromSetupSheet(ss);
  var months = HTConfig.SHEETS.MONTHS;

  for (var i = 0; i < months.length; i++) {
    var sh = ss.getSheetByName(months[i]);
    if (!sh) continue;
    var layout = HTCalc.buildMonthlyLayout(config.year, i, config.habits.length, config.metrics.length, config.includeNotes, config.weekStart);
    HTMonthlyTracker.buildCharts(sh, layout, config);
  }

  var dash = ss.getSheetByName(HTConfig.SHEETS.DASHBOARD);
  if (dash) {
    HTDashboard.buildDashboardCharts(dash, HTCalc.buildDashboardLayout(config.habits.length, config.metrics.length), config);
  }
  htToast_(ss, 'Refreshed charts across all sheets.', 5);
}

function jumpToCurrentMonth() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone() || HTConfig.DEFAULTS.TIMEZONE_FALLBACK;
  var monthName = HTConfig.SHEETS.MONTHS[HTCalc.getCurrentMonthIndex(tz)];
  var sh = ss.getSheetByName(monthName);
  if (sh) {
    ss.setActiveSheet(sh);
  } else {
    htAlert_('Month Not Found', 'Run "Habit Tracker → Setup / Reset Workbook" first.');
  }
}

function startNewYear() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = HTConfig.readFromSetupSheet(ss);
  var nextYear = config.year + 1;

  var backupLabel = HTConfig.SHEET_NAMING.backup(ss.getName(), config.year);
  if (!htConfirm_(
    'Start New Year (' + nextYear + ')?',
    'This will:\n' +
    '1. Save a backup copy "' + backupLabel + '" in Google Drive.\n' +
    '2. Update Target Year to ' + nextYear + ' while keeping your habits & metrics.\n' +
    '3. Reset checkboxes & mental-state logs for ' + nextYear + '.\n\nContinue?'
  )) {
    return;
  }

  try {
    ss.copy(backupLabel);
    htToast_(ss, 'Backup saved: ' + backupLabel, 5);
  } catch (e) {
    htAlert_('Backup Failed', 'Could not create backup (' + e.message + '). Rollover cancelled.');
    return;
  }

  config.year = nextYear;
  HTDashboard.buildSetupSheet(ss, config);
  htBuildWorkbook_(ss, config, false, false);
  htAlert_('Welcome to ' + nextYear + '!', 'Backup saved in Google Drive and all 12 months are ready for ' + nextYear + '.');
}

// -----------------------------------------------------------------------------
// Internal Helpers
// -----------------------------------------------------------------------------
function htSaveMetadata_(config) {
  var props = {};
  props[HTConfig.PROP_KEYS.SCHEMA_VERSION] = HTConfig.SCHEMA_VERSION;
  props[HTConfig.PROP_KEYS.GENERATED_YEAR] = String(config.year);
  props[HTConfig.PROP_KEYS.WEEK_START] = String(config.weekStart);
  props[HTConfig.PROP_KEYS.LAST_SYNC_AT] = new Date().toISOString();
  PropertiesService.getDocumentProperties().setProperties(props, false);
}

function htToast_(ss, message, seconds) {
  try {
    ss.toast(message, 'Habit Tracker', seconds || 4);
  } catch (e) {
    Logger.log('[Habit Tracker] ' + message);
  }
}

function htConfirm_(title, message) {
  try {
    var ui = SpreadsheetApp.getUi();
    return ui.alert(title, message, ui.ButtonSet.YES_NO) === ui.Button.YES;
  } catch (e) {
    return true;
  }
}

function htAlert_(title, message) {
  try {
    var ui = SpreadsheetApp.getUi();
    ui.alert(title, message, ui.ButtonSet.OK);
  } catch (e) {
    Logger.log('[' + title + '] ' + message);
  }
}
