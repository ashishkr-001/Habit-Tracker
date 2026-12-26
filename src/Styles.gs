/**
 * Styles.gs
 * Visual styling primitives, conditional formatting builders, and safe
 * Google Sheets surface helpers.
 */
var HTStyles = (function () {
  function getOrCreateSheet(ss, name, insertIndex) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = (typeof insertIndex === 'number')
        ? ss.insertSheet(name, insertIndex)
        : ss.insertSheet(name);
    }
    return sheet;
  }

  function ensureExactGridSize(sheet, targetRows, targetCols) {
    var rows = Math.max(10, targetRows);
    var cols = Math.max(5, targetCols);

    var curRows = sheet.getMaxRows();
    if (curRows < rows) {
      sheet.insertRowsAfter(curRows, rows - curRows);
    } else if (curRows > rows) {
      sheet.deleteRows(rows + 1, curRows - rows);
    }

    var curCols = sheet.getMaxColumns();
    if (curCols < cols) {
      sheet.insertColumnsAfter(curCols, cols - curCols);
    } else if (curCols > cols) {
      sheet.deleteColumns(cols + 1, curCols - cols);
    }
  }

  function resetSheetSurface(sheet) {
    sheet.clear();
    sheet.clearConditionalFormatRules();
    var full = sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns());
    full.breakApart();
    full.clearDataValidations();
    full.clearNote();
    full.setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  }

  function cleanupDefaultSheets(ss, keepNames) {
    var keepMap = {};
    for (var i = 0; i < keepNames.length; i++) {
      keepMap[keepNames[i]] = true;
    }
    var sheets = ss.getSheets();
    for (var j = sheets.length - 1; j >= 0; j--) {
      var name = sheets[j].getName();
      if (!keepMap[name] && ss.getSheets().length > 1 && /^Sheet\d+$/.test(name)) {
        ss.deleteSheet(sheets[j]);
      }
    }
  }

  function applyCanvasBase(sheet) {
    var t = HTConfig.THEME;
    sheet.setHiddenGridlines(true);
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns())
      .setFontFamily(HTConfig.DEFAULTS.FONT_FAMILY)
      .setFontSize(9)
      .setFontColor(t.textPrimary)
      .setBackground(t.canvas)
      .setVerticalAlignment('middle');
  }

  function styleBanner(range, title, fontSize) {
    var t = HTConfig.THEME;
    range.merge()
      .setValue(title)
      .setBackground(t.headerDark)
      .setFontColor(t.textOnDark)
      .setFontSize(fontSize || 15)
      .setFontWeight('bold')
      .setHorizontalAlignment('left')
      .setVerticalAlignment('middle');
  }

  function styleSectionHeader(range, text) {
    var t = HTConfig.THEME;
    range.merge()
      .setValue(text)
      .setBackground(t.headerMid)
      .setFontColor(t.headerText)
      .setFontSize(9.5)
      .setFontWeight('bold')
      .setHorizontalAlignment('left')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, false, false, t.borderMedium, SpreadsheetApp.BorderStyle.SOLID);
  }

  function styleTableHeader(range) {
    var t = HTConfig.THEME;
    range.setBackground(t.headerSoft)
      .setFontColor(t.headerText)
      .setFontSize(8.5)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, t.borderMedium, SpreadsheetApp.BorderStyle.SOLID);
  }

  function styleKpiCard(labelRange, valueRange, label, valueOrFormula, isFormula, numFormat, accentColor) {
    var t = HTConfig.THEME;
    if (labelRange.getNumColumns() > 1) labelRange.merge();
    if (valueRange.getNumColumns() > 1) valueRange.merge();

    labelRange.setValue(label)
      .setBackground(t.surface)
      .setFontColor(t.textMuted)
      .setFontSize(7.5)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('bottom')
      .setBorder(true, true, false, true, false, false, t.borderMedium, SpreadsheetApp.BorderStyle.SOLID)
      .setBorder(true, null, null, null, null, null, t.emerald, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

    if (isFormula) {
      valueRange.setFormula(valueOrFormula);
    } else {
      valueRange.setValue(valueOrFormula);
    }

    valueRange.setBackground(t.surface)
      .setFontColor(accentColor || t.textPrimary)
      .setFontSize(12.5)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBorder(false, true, true, true, false, false, t.borderMedium, SpreadsheetApp.BorderStyle.SOLID);

    if (numFormat) {
      valueRange.setNumberFormat(numFormat);
    }
  }

  function applyHairlineGrid(range) {
    var t = HTConfig.THEME;
    range.setBorder(true, true, true, true, true, true, t.borderLight, SpreadsheetApp.BorderStyle.SOLID);
  }

  function applyOuterBorder(range, color, style) {
    var t = HTConfig.THEME;
    range.setBorder(
      true, true, true, true, null, null,
      color || t.borderMedium,
      style || SpreadsheetApp.BorderStyle.SOLID
    );
  }

  function buildPercentHeatRule(range) {
    var t = HTConfig.THEME;
    return SpreadsheetApp.newConditionalFormatRule()
      .setGradientMinpointWithValue(t.surfaceMuted, SpreadsheetApp.InterpolationType.NUMBER, '0')
      .setGradientMidpointWithValue(t.emeraldPale, SpreadsheetApp.InterpolationType.NUMBER, '0.5')
      .setGradientMaxpointWithValue(t.emeraldSoft, SpreadsheetApp.InterpolationType.NUMBER, '1')
      .setRanges([range])
      .build();
  }

  function buildMetricHeatRule(range, minVal, maxVal, invertScale) {
    var t = HTConfig.THEME;
    var midVal = (minVal + maxVal) / 2;
    return SpreadsheetApp.newConditionalFormatRule()
      .setGradientMinpointWithValue(invertScale ? t.emeraldSoft : t.coralSoft, SpreadsheetApp.InterpolationType.NUMBER, String(minVal))
      .setGradientMidpointWithValue(t.amberSoft, SpreadsheetApp.InterpolationType.NUMBER, String(midVal))
      .setGradientMaxpointWithValue(invertScale ? t.coralSoft : t.emeraldSoft, SpreadsheetApp.InterpolationType.NUMBER, String(maxVal))
      .setRanges([range])
      .build();
  }

  function buildCheckedHabitRule(range, topLeftA1) {
    var t = HTConfig.THEME;
    return SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=' + topLeftA1 + '=TRUE')
      .setBackground(t.emeraldPale)
      .setFontColor(t.emeraldDark)
      .setBold(true)
      .setRanges([range])
      .build();
  }

  function buildTodayHeaderRule(dateRange, topLeftA1) {
    var t = HTConfig.THEME;
    return SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=' + topLeftA1 + '=TODAY()')
      .setBackground(t.blueSoft)
      .setFontColor(t.blue)
      .setBold(true)
      .setRanges([dateRange])
      .build();
  }

  function removeAllCharts(sheet) {
    var existing = sheet.getCharts();
    for (var i = 0; i < existing.length; i++) {
      sheet.removeChart(existing[i]);
    }
  }

  return {
    getOrCreateSheet: getOrCreateSheet,
    ensureExactGridSize: ensureExactGridSize,
    resetSheetSurface: resetSheetSurface,
    cleanupDefaultSheets: cleanupDefaultSheets,
    applyCanvasBase: applyCanvasBase,
    styleBanner: styleBanner,
    styleSectionHeader: styleSectionHeader,
    styleTableHeader: styleTableHeader,
    styleKpiCard: styleKpiCard,
    applyHairlineGrid: applyHairlineGrid,
    applyOuterBorder: applyOuterBorder,
    buildPercentHeatRule: buildPercentHeatRule,
    buildMetricHeatRule: buildMetricHeatRule,
    buildCheckedHabitRule: buildCheckedHabitRule,
    buildTodayHeaderRule: buildTodayHeaderRule,
    removeAllCharts: removeAllCharts
  };
})();
