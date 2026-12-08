/**
 * RegexFlow - Regular Expression Find and Replace System for Google Sheets
 * A comprehensive tool for performing complex text operations using regular expressions
 * Author: Isreal Oyarinde
 */

const AUDIT_LOG_SHEET_NAME = 'RegexFlow Audit Log';
const PATTERNS_SHEET_NAME = 'Saved Patterns';
// Created by Initialize before version 1.1 and never used; RegexFlow leaves it alone.
const LEGACY_SETTINGS_SHEET_NAME = 'RegexFlow Settings';

// Audit log layout. 'Change ID' (RF-<operation>-<index>) identifies an entry independently of its
// position in the sheet or in the sidebar's list, so undo can never target the wrong change, and its
// operation part groups the cells of one run for "Undo all".
const AUDIT_HEADERS = [
  'Timestamp', 'Operation', 'Sheet Name', 'Range', 'Pattern', 'Replacement',
  'Original Value', 'New Value', 'Row', 'Column', 'User', 'Undone', 'Change ID', 'Flags'
];
// Zero-based positions of the audit log columns.
const AUDIT = {
  timestamp: 0, operation: 1, sheetName: 2, range: 3, pattern: 4, replacement: 5, original: 6,
  newValue: 7, row: 8, column: 9, user: 10, undone: 11, changeId: 12, flags: 13
};
const PATTERN_HEADERS = [
  'Pattern Name', 'Regex Pattern', 'Replacement', 'Flags', 'Description',
  'Category', 'Usage Count', 'Created Date', 'Last Used'
];
const PATTERN_CATEGORIES = ['Custom', 'Validation', 'Formatting', 'Cleaning', 'Extraction'];
const SAMPLE_PATTERNS = [
  ['Valid email address', '^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}$', '', '', 'Checks that a cell holds exactly one email address. Use it with Validate.', 'Validation'],
  ['Format US phone numbers', '^\\(?(\\d{3})\\)?[-.\\s]?(\\d{3})[-.\\s]?(\\d{4})$', '($1) $2-$3', '', 'Rewrites 555.123.4567, 5551234567 or 555-123-4567 as (555) 123-4567.', 'Formatting'],
  ['Collapse repeated spaces', '\\s{2,}', ' ', 'g', 'Replaces runs of spaces, tabs or line breaks with one space.', 'Cleaning'],
  ['Trim leading and trailing spaces', '^\\s+|\\s+$', '', 'g', 'Removes spaces at the start and end of a cell.', 'Cleaning'],
  ['Remove HTML tags', '<[^>]+>', '', 'g', 'Strips tags such as <b> or <p> and keeps the text.', 'Cleaning'],
  ['Extract numbers', '-?\\d+(?:\\.\\d+)?', '', 'g', 'Copies every number in a cell to a new column. Use it with Extract.', 'Extraction'],
  ['Extract email domain', '@([A-Za-z0-9.-]+\\.[A-Za-z]{2,})', '$1', '', 'Copies the domain of an email address (example.com) to a new column. Use it with Extract.', 'Extraction']
];

const OPERATION_MODES = ['replace', 'extract', 'validate'];
const TARGETS = ['selection', 'column', 'sheet', 'allSheets', 'range'];
const ALLOWED_FLAGS = 'gimsu';
const MAX_PATTERN_LENGTH = 2000;
const MAX_TEST_TEXT_LENGTH = 50000;
const MAX_CELL_LENGTH = 50000;
const PREVIEW_TEXT_LENGTH = 200;
// Scanning stops well before Apps Script's 6-minute limit so there is time left to write.
const SCAN_TIME_LIMIT_MS = 240000;
const INVALID_HIGHLIGHT = '#f4c7c3';

const SETTING_KEYS = {
  autoSavePatterns: 'RF_AUTO_SAVE_PATTERNS',
  confirmBulkOperations: 'RF_CONFIRM_BULK_OPERATIONS',
  maxPreviewItems: 'RF_MAX_PREVIEW_ITEMS',
  enableAuditLog: 'RF_ENABLE_AUDIT_LOG',
  defaultFlags: 'RF_DEFAULT_FLAGS',
  syntaxHighlighting: 'RF_SYNTAX_HIGHLIGHTING',
  skipHeaderRow: 'RF_SKIP_HEADER_ROW',
  maxLogEntries: 'RF_MAX_LOG_ENTRIES'
};
const DEFAULT_SETTINGS = {
  autoSavePatterns: true,
  confirmBulkOperations: true,
  maxPreviewItems: 20,
  enableAuditLog: true,
  defaultFlags: 'g',
  syntaxHighlighting: true,
  skipHeaderRow: true,
  maxLogEntries: 10000
};
const NO_FLAGS = 'none';

// ---------------------------------------------------------------------------
// Menu and dialogs
// ---------------------------------------------------------------------------

function onInstall(e) {
  onOpen(e);
}

/** Only builds the menu, so it also works in AuthMode.NONE. */
function onOpen(e) {
  SpreadsheetApp.getUi()
    .createAddonMenu()
    .addItem('Open RegexFlow', 'openSidebar')
    .addSeparator()
    .addItem('Initialize RegexFlow', 'initializeRegexFlow')
    .addItem('View Audit Log', 'viewAuditLog')
    .addItem('Clear Audit Log', 'clearAuditLog')
    .addSeparator()
    .addItem('Settings', 'openSettings')
    .addToUi();
}

/** Sidebars are always 300 px wide in Sheets, so no width is set. */
function openSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('RegexFlow');
  SpreadsheetApp.getUi().showSidebar(html);
}

/** A dialog, so the sidebar (and whatever was typed in it) stays open beside it. */
function openSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings').setWidth(440).setHeight(620);
  SpreadsheetApp.getUi().showModalDialog(html, 'RegexFlow Settings');
}

/**
 * Creates the Saved Patterns and audit log sheets (keeping existing data), adds sample patterns to
 * an empty Saved Patterns sheet and stores the default settings that are not set yet.
 */
function initializeRegexFlow() {
  const ui = SpreadsheetApp.getUi();
  try {
    const added = withDocumentLock_(() => {
      ensureAuditSheet_();
      const sheet = ensurePatternsSheet_();
      initializeSettings();
      if (sheet.getLastRow() >= 2) return 0;
      const now = new Date();
      const rows = SAMPLE_PATTERNS.map(sample => sample.map(asText_).concat([0, now, '']));
      ensureRows_(sheet, 1 + rows.length);
      sheet.getRange(2, 1, rows.length, PATTERN_HEADERS.length).setValues(rows);
      sheet.autoResizeColumns(1, PATTERN_HEADERS.length);
      return rows.length;
    });
    const message = added
      ? 'RegexFlow is ready. ' + added + ' sample patterns were added to the "' + PATTERNS_SHEET_NAME + '" sheet. Open the sidebar with Extensions > RegexFlow > Open RegexFlow.'
      : 'RegexFlow is ready. Your saved patterns and audit log were kept as they are.';
    ui.alert('RegexFlow', message, ui.ButtonSet.OK);
  } catch (error) {
    console.error('Error initializing RegexFlow:', error);
    ui.alert('RegexFlow', 'Setup failed: ' + error.message, ui.ButtonSet.OK);
  }
}

/** Stores the default value of every setting that has not been set yet (existing choices are kept). */
function initializeSettings() {
  const properties = PropertiesService.getDocumentProperties();
  const stored = properties.getProperties();
  const missing = {};
  Object.keys(SETTING_KEYS).forEach(name => {
    if (stored[SETTING_KEYS[name]] !== undefined) return;
    const value = DEFAULT_SETTINGS[name];
    missing[SETTING_KEYS[name]] = name === 'defaultFlags' ? (value || NO_FLAGS) : String(value);
  });
  if (Object.keys(missing).length) properties.setProperties(missing);
}

// ---------------------------------------------------------------------------
// Sidebar data
// ---------------------------------------------------------------------------

function getSidebarData() {
  return { settings: getSettings(), selection: getCurrentSelection(), commonPatterns: getCommonPatterns().patterns };
}

function getCurrentSelection() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const range = spreadsheet.getActiveRange();
    if (!range) return { success: false, message: 'Select some cells first.' };
    const sheetName = range.getSheet().getName();
    const rangeList = spreadsheet.getActiveRangeList();
    const blocks = rangeList ? rangeList.getRanges().length : 1;
    return {
      success: true,
      sheetName: sheetName,
      range: range.getA1Notation(),
      numRows: range.getNumRows(),
      numCols: range.getNumColumns(),
      column: columnLetter_(range.getColumn()),
      multipleBlocks: blocks > 1,
      isAuditLog: sheetName === AUDIT_LOG_SHEET_NAME
    };
  } catch (error) {
    console.error('Error getting current selection:', error);
    return { success: false, message: 'Could not read the selection: ' + error.message };
  }
}

// ---------------------------------------------------------------------------
// Replace, extract and validate
// ---------------------------------------------------------------------------

/** Shows what an operation would do without changing anything. Validate only checks. */
function previewRegexOperation(request) {
  try {
    return buildOperationResult_(prepareJob_(request || {}), getSettings(), false);
  } catch (error) {
    return { success: false, message: error.message };
  }
}

/**
 * Replace changes the cells, Extract writes the matches to new columns, Validate highlights the cells
 * that do not match. When "confirm before bulk operations" is on, a Replace is confirmed first: in
 * the sidebar (request.confirmInSidebar: the changes are listed and a second call with
 * request.confirmed applies them) or, for other callers, with a Yes/No message.
 */
function performRegexOperation(request) {
  try {
    request = request || {};
    const settings = getSettings();
    const mode = OPERATION_MODES.indexOf(request.mode) === -1 ? 'replace' : request.mode;
    if (mode === 'replace' && settings.confirmBulkOperations && request.confirmed !== true) {
      const preview = buildOperationResult_(prepareJob_(request), settings, false);
      if (!preview.changeCount) return preview;
      if (request.confirmInSidebar === true) {
        preview.needsConfirmation = true;
        preview.message += ' Check the changes, then click Replace to apply them.';
        return preview;
      }
      if (!confirmWithAlert_(preview)) {
        return { success: false, cancelled: true, message: 'Cancelled. No data was changed.' };
      }
    }
    return withDocumentLock_(() => buildOperationResult_(prepareJob_(request), settings, true));
  } catch (error) {
    return { success: false, message: error.message };
  }
}

/** Yes/No confirmation for callers that did not confirm in the sidebar; false when no dialog can be shown. */
function confirmWithAlert_(preview) {
  let ui;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (error) {
    return false;
  }
  const answer = ui.alert('RegexFlow', 'Replace the text in ' + plural_(preview.changeCount, 'cell') + ' in ' + preview.rangeLabel + '?', ui.ButtonSet.YES_NO);
  return answer === ui.Button.YES;
}

/**
 * Accepts the sidebar's request and the earlier form, where targetRange held a target name
 * ('selection', 'column', 'sheet', 'allSheets') or an A1 range.
 */
function normalizeRequest_(request) {
  const r = request || {};
  let target = r.target;
  let rangeA1 = r.rangeA1;
  if (target === undefined && r.targetRange !== undefined && r.targetRange !== null) {
    const legacy = String(r.targetRange).trim() || 'selection';
    if (TARGETS.indexOf(legacy) !== -1 && legacy !== 'range') {
      target = legacy;
    } else {
      target = 'range';
      rangeA1 = legacy;
    }
  }
  return {
    mode: OPERATION_MODES.indexOf(r.mode) === -1 ? 'replace' : r.mode,
    pattern: r.pattern === undefined || r.pattern === null ? '' : String(r.pattern),
    replacement: r.replacement === undefined || r.replacement === null ? '' : String(r.replacement),
    flags: r.flags,
    target: TARGETS.indexOf(target) === -1 ? 'selection' : target,
    rangeA1: String(rangeA1 === undefined || rangeA1 === null ? '' : rangeA1).trim(),
    skipHeader: r.skipHeader === true,
    wholeCell: r.wholeCell !== false
  };
}

function prepareJob_(request) {
  const req = normalizeRequest_(request);
  const flags = normalizeFlags_(req.flags);
  const regex = compileRegex_(req.pattern, flags);
  // ${name} is accepted for named groups as well as $<name>, which is what the engine understands.
  const groupNames = regexFlowNamedGroups_(req.pattern);
  const replacement = regexFlowExpandReplacement_(req.replacement, groupNames);
  const targets = resolveTargets_(req);
  if (req.mode === 'extract' && req.target === 'allSheets') {
    throw new Error('Extract works on one sheet at a time, because it inserts new columns. Choose Selection, Column, Whole sheet or Range.');
  }
  targets.forEach(target => {
    if (target.empty) return;
    target.dataRange = target.sheet.getRange(target.firstRow, target.firstColumn, target.numRows, target.numColumns);
    target.values = target.dataRange.getValues();
    target.formulas = target.dataRange.getFormulas();
    // Dates and checkboxes are matched by the text the cell shows, which needs one more read.
    const needsDisplay = target.values.some(row => row.some(value => value !== '' && typeof value !== 'string' && typeof value !== 'number'));
    target.display = needsDisplay ? target.dataRange.getDisplayValues() : null;
  });
  const filled = targets.filter(target => !target.empty);
  return {
    mode: req.mode,
    flags: flags,
    pattern: req.pattern,
    regex: regex,
    matcher: new RegExp(req.pattern, flags.replace('g', '')),
    replacement: replacement,
    rawReplacement: req.replacement,
    groupNames: groupNames,
    wholeCell: req.wholeCell,
    targets: filled,
    multiSheet: req.target === 'allSheets',
    empty: !filled.length,
    label: req.target === 'allSheets'
      ? 'every sheet (' + plural_(targets.length, 'sheet') + ')'
      : targets[0].label,
    request: {
      mode: req.mode,
      pattern: req.pattern,
      replacement: req.replacement,
      flags: flags,
      target: req.target,
      rangeA1: req.target === 'range' ? req.rangeA1 : '',
      skipHeader: req.skipHeader,
      wholeCell: req.wholeCell
    }
  };
}

/** The ranges an operation works on: one, or the used area of every sheet for "Every sheet". */
function resolveTargets_(req) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (req.target === 'allSheets') {
    const targets = spreadsheet.getSheets()
      .filter(sheet => !isInternalSheet_(sheet.getName()) && sheet.getLastRow() > 0 && sheet.getLastColumn() > 0)
      .map(sheet => describeTarget_('allSheets', sheet.getDataRange(), req.skipHeader))
      .filter(target => !target.empty);
    if (!targets.length) throw new Error('No sheet in this spreadsheet holds any data.');
    return targets;
  }
  let range;
  if (req.target === 'range') {
    const a1 = req.rangeA1;
    if (!a1) throw new Error('Enter the range to use, for example A2:C50, B:B or Sheet2!A1:D20.');
    try {
      range = a1.indexOf('!') === -1 ? spreadsheet.getActiveSheet().getRange(a1) : spreadsheet.getRange(a1);
    } catch (error) {
      throw new Error('"' + a1 + '" is not a valid range. Use A1 notation such as A2:C50, B:B or Sheet2!A1:D20.');
    }
  } else {
    const active = spreadsheet.getActiveRange();
    if (!active) throw new Error('Select the cells to work on first.');
    const activeSheet = active.getSheet();
    if (req.target === 'sheet') range = activeSheet.getDataRange();
    else if (req.target === 'column') range = activeSheet.getRange(1, active.getColumn(), activeSheet.getMaxRows(), 1);
    else range = active;
  }
  if (range.getSheet().getName() === AUDIT_LOG_SHEET_NAME) {
    throw new Error('RegexFlow does not change its own audit log. Switch to the sheet you want to work on.');
  }
  return [describeTarget_(req.target, range, req.skipHeader)];
}

function describeTarget_(kind, range, skipHeader) {
  const sheet = range.getSheet();
  const sheetName = sheet.getName();
  // Whole columns and sheets include many empty rows: only look at the cells that have content.
  const lastRow = Math.min(range.getLastRow(), sheet.getLastRow());
  const lastColumn = Math.min(range.getLastColumn(), sheet.getLastColumn());
  let firstRow = range.getRow();
  const firstColumn = range.getColumn();
  if (lastRow < firstRow || lastColumn < firstColumn) {
    return { kind: kind, sheet: sheet, empty: true, label: rangeLabel_(sheetName, range.getA1Notation()) };
  }
  const headerRow = skipHeader === true && firstRow === 1 && lastRow > 1;
  if (headerRow) firstRow = 2;
  const numRows = lastRow - firstRow + 1;
  const numColumns = lastColumn - firstColumn + 1;
  const a1 = sheet.getRange(firstRow, firstColumn, numRows, numColumns).getA1Notation();
  return {
    kind: kind,
    sheet: sheet,
    empty: false,
    headerRow: headerRow,
    firstRow: firstRow,
    firstColumn: firstColumn,
    numRows: numRows,
    numColumns: numColumns,
    a1: a1,
    label: rangeLabel_(sheetName, a1)
  };
}

/** The add-on's own sheets (and hidden helper sheets whose names start with __) are never targets. */
function isInternalSheet_(name) {
  const sheetName = String(name || '');
  return sheetName === AUDIT_LOG_SHEET_NAME || sheetName === PATTERNS_SHEET_NAME ||
    sheetName === LEGACY_SETTINGS_SHEET_NAME || sheetName.indexOf('__') === 0;
}

function buildOperationResult_(job, settings, apply) {
  const result = {
    success: true,
    mode: job.mode,
    applied: false,
    request: job.request,
    rangeLabel: job.label,
    cellsChecked: 0,
    matchingCells: 0,
    changeCount: 0,
    items: [],
    moreItems: 0,
    namedGroups: job.groupNames,
    warnings: patternWarnings_(job)
  };
  if (job.empty) {
    result.message = 'There is no data in ' + job.label + '.';
    return result;
  }
  if (job.mode === 'extract') return extractResult_(job, settings, apply, result);
  if (job.mode === 'validate') return validateResult_(job, settings, apply, result);
  return replaceResult_(job, settings, apply, result);
}

/** "B3", or "Sheet2!B3" when an operation spans several sheets. */
function cellLabel_(job, target, row, column) {
  const a1 = columnLetter_(column) + row;
  return job.multiSheet ? rangeLabel_(target.sheet.getName(), a1) : a1;
}

function replaceResult_(job, settings, apply, result) {
  const scan = scanReplace_(job);
  const changes = scan.changes;
  result.cellsChecked = scan.checked;
  result.matchingCells = scan.matching;
  result.changeCount = changes.length;
  result.skippedCells = scan.skipped;
  result.items = changes.slice(0, settings.maxPreviewItems).map(change => ({
    cell: cellLabel_(job, change.target, change.row, change.column),
    before: clip_(change.beforeText),
    after: clip_(change.after)
  }));
  result.moreItems = changes.length - result.items.length;
  const skippedNote = scan.skipped
    ? ' ' + plural_(scan.skipped, 'matching cell') + (scan.skipped === 1 ? ' holds' : ' hold') + ' a formula, date, time or checkbox and ' + (scan.skipped === 1 ? 'is' : 'are') + ' left unchanged.'
    : '';
  if (!changes.length) {
    result.message = (scan.matching ? 'No cell in ' + job.label + ' would change.' : 'No cells in ' + job.label + ' match the pattern.') + skippedNote;
    return result;
  }
  if (!apply) {
    result.message = plural_(changes.length, 'cell') + ' will change in ' + job.label + '.' + skippedNote;
    return result;
  }

  // Only the changed cells are written, sheet by sheet; what Sheets stored is read back so Undo can
  // tell later whether a cell was edited again.
  const applied = [];
  const writeErrors = [];
  job.targets.forEach(target => {
    const own = changes.filter(change => change.target === target);
    if (!own.length) return;
    const formats = target.dataRange.getNumberFormats();
    let writeError = null;
    try {
      writeCells_(target.sheet, own.map(change => ({
        row: change.row,
        column: change.column,
        value: toCellInput_(change.after, formats[change.i][change.j] === '@')
      })), false);
    } catch (error) {
      writeError = error; // e.g. a protected cell or a data validation rule that rejects the result
      writeErrors.push(error.message);
    }
    const stored = target.dataRange.getValues();
    own.forEach(change => {
      change.stored = stored[change.i][change.j];
      if (!writeError || !sameValue_(change.stored, change.before)) applied.push(change);
    });
  });
  if (!applied.length) {
    return { success: false, message: 'Nothing was replaced: ' + writeErrors[0] };
  }
  if (settings.enableAuditLog) {
    const operation = 'RF-' + Utilities.getUuid().replace(/-/g, '');
    const user = activeUserEmail_();
    const now = new Date();
    appendAuditRows_(applied.map((change, index) => [
      now, job.mode === 'replace' ? 'Replace' : job.mode, change.target.sheet.getName(), change.target.a1,
      asText_(job.pattern), asText_(job.rawReplacement), logValue_(change.before), logValue_(change.stored),
      change.row, change.column, user, false, operation + '-' + index, job.flags
    ]), settings.maxLogEntries);
    result.operationId = operation;
  }
  const savedAs = recordPatternUse_(job, settings);
  result.applied = true;
  result.changeCount = applied.length;
  result.message = 'Replaced text in ' + plural_(applied.length, 'cell') + ' in ' + job.label + '.' +
    (settings.enableAuditLog ? ' You can undo it in the History tab.' : '') + skippedNote +
    (writeErrors.length ? ' ' + plural_(changes.length - applied.length, 'cell') + ' could not be changed: ' + writeErrors[0] : '') +
    savedNote_(savedAs);
  return result;
}

function scanReplace_(job) {
  const changes = [];
  let matching = 0;
  let skipped = 0;
  const checked = forEachCell_(job, cell => {
    if (!job.matcher.test(cell.text)) return;
    matching++;
    if (!cell.editable) {
      skipped++;
      return;
    }
    job.regex.lastIndex = 0;
    const after = cell.text.replace(job.regex, job.replacement);
    if (after !== cell.text) {
      changes.push({ target: cell.target, i: cell.i, j: cell.j, row: cell.row, column: cell.column, before: cell.value, beforeText: cell.text, after: after });
    }
  });
  return { checked: checked, matching: matching, skipped: skipped, changes: changes };
}

function extractResult_(job, settings, apply, result) {
  const target = job.targets[0];
  const scan = scanExtract_(job);
  result.cellsChecked = scan.checked;
  result.matchingCells = scan.items.length;
  result.changeCount = scan.items.length;
  result.items = scan.items.slice(0, settings.maxPreviewItems).map(item => ({
    cell: columnLetter_(item.column) + item.row,
    before: clip_(item.source),
    after: clip_(item.result)
  }));
  result.moreItems = scan.items.length - result.items.length;
  if (!scan.items.length) {
    result.message = 'No cells in ' + target.label + ' match the pattern, so there is nothing to extract.';
    return result;
  }
  const outputColumn = target.firstColumn + target.numColumns;
  const columnsText = target.numColumns === 1
    ? 'a new column ' + columnLetter_(outputColumn)
    : target.numColumns + ' new columns (' + columnLetter_(outputColumn) + ':' + columnLetter_(outputColumn + target.numColumns - 1) + ')';
  if (!apply) {
    result.message = 'Found matches in ' + scan.items.length + ' of ' + plural_(scan.checked, 'cell') + '. Extract inserts ' +
      columnsText + ' to the right of ' + target.label + ' for the results.';
    return result;
  }

  const sheet = target.sheet;
  sheet.insertColumnsAfter(outputColumn - 1, target.numColumns);
  const rows = [];
  if (target.headerRow) {
    const headers = sheet.getRange(1, target.firstColumn, 1, target.numColumns).getDisplayValues()[0];
    rows.push(headers.map(header => asText_((header || 'Column') + ' (extracted)')));
  }
  const topRow = target.headerRow ? 1 : target.firstRow;
  const outputRange = sheet.getRange(topRow, outputColumn, target.numRows + (target.headerRow ? 1 : 0), target.numColumns);
  const formats = outputRange.getNumberFormats();
  const offset = rows.length;
  scan.output.forEach((row, i) => rows.push(row.map((text, j) => (text === '' ? '' : toCellInput_(text, formats[i + offset][j] === '@')))));
  outputRange.setValues(rows);
  const savedAs = recordPatternUse_(job, settings);
  result.applied = true;
  result.outputRange = rangeLabel_(sheet.getName(), outputRange.getA1Notation());
  result.message = 'Extracted matches from ' + plural_(scan.items.length, 'cell') + ' into ' + columnsText + '.' + savedNote_(savedAs);
  return result;
}

function scanExtract_(job) {
  const target = job.targets[0];
  const allMatches = job.flags.indexOf('g') !== -1;
  const output = target.values.map(row => row.map(() => ''));
  const items = [];
  const checked = forEachCell_(job, cell => {
    const results = collectMatches_(job.regex, cell.text, allMatches ? 1000 : 1)
      .map(match => (job.replacement ? expandTemplate_(job.replacement, match) : match[0]))
      .filter(text => text !== '');
    if (!results.length) return;
    const text = results.join(', ').slice(0, MAX_CELL_LENGTH);
    output[cell.i][cell.j] = text;
    items.push({ row: cell.row, column: cell.column, source: cell.text, result: text });
  });
  return { checked: checked, output: output, items: items };
}

function validateResult_(job, settings, apply, result) {
  const scan = scanValidate_(job);
  result.cellsChecked = scan.checked;
  result.matchingCells = scan.valid;
  result.validCount = scan.valid;
  result.invalidCount = scan.invalid.length;
  result.changeCount = scan.invalid.length;
  result.items = scan.invalid.slice(0, settings.maxPreviewItems).map(cell => ({
    cell: cellLabel_(job, cell.target, cell.row, cell.column),
    before: clip_(cell.text)
  }));
  result.moreItems = scan.invalid.length - result.items.length;
  const rule = job.wholeCell ? 'match the pattern as a whole' : 'contain a match';
  if (!scan.checked) result.message = 'There are no filled cells in ' + job.label + ' to check.';
  else if (!scan.invalid.length) result.message = 'All ' + plural_(scan.checked, 'filled cell') + ' in ' + job.label + ' ' + rule + '.';
  else result.message = scan.invalid.length + ' of ' + plural_(scan.checked, 'filled cell') + ' in ' + job.label + ' do not ' + rule + '.';
  if (!apply) return result;

  // Highlight the cells that fail and remove an earlier RegexFlow highlight from cells that pass now.
  let cleared = 0;
  job.targets.forEach(target => {
    const invalid = {};
    scan.invalid.filter(cell => cell.target === target).forEach(cell => {
      invalid[cell.i + ':' + cell.j] = true;
    });
    const backgrounds = target.dataRange.getBackgrounds();
    const writes = [];
    backgrounds.forEach((row, i) => row.forEach((color, j) => {
      const highlighted = String(color).toLowerCase() === INVALID_HIGHLIGHT;
      if (invalid[i + ':' + j] && !highlighted) writes.push({ row: target.firstRow + i, column: target.firstColumn + j, value: INVALID_HIGHLIGHT });
      if (!invalid[i + ':' + j] && highlighted) {
        writes.push({ row: target.firstRow + i, column: target.firstColumn + j, value: null });
        cleared++;
      }
    }));
    writeCells_(target.sheet, writes, true);
  });
  const savedAs = recordPatternUse_(job, settings);
  result.applied = true;
  result.message = (scan.invalid.length
    ? 'Highlighted ' + plural_(scan.invalid.length, 'cell') + ' in ' + job.label + ' that ' + (scan.invalid.length === 1 ? 'does' : 'do') + ' not ' + rule + '.'
    : 'Nothing to highlight: every filled cell ' + (job.wholeCell ? 'matches the pattern as a whole' : 'contains a match') + '.') +
    (cleared ? ' Removed the highlight from ' + plural_(cleared, 'cell') + ' that ' + (cleared === 1 ? 'passes' : 'pass') + ' now.' : '') +
    savedNote_(savedAs);
  return result;
}

function scanValidate_(job) {
  const checker = job.wholeCell ? new RegExp('^(?:' + job.pattern + ')$', job.flags.replace(/[gm]/g, '')) : job.matcher;
  const invalid = [];
  let valid = 0;
  const checked = forEachCell_(job, cell => {
    if (checker.test(cell.text)) valid++;
    else invalid.push(cell);
  });
  return { checked: checked, valid: valid, invalid: invalid };
}

/**
 * Calls visit(cell) for every filled cell of every target. Text and numbers are matched by their
 * value (1250.5), dates, times and checkboxes by the text the cell shows. Formula results can be
 * matched but only text and number cells without a formula can be replaced.
 */
function forEachCell_(job, visit) {
  const started = Date.now();
  let checked = 0;
  job.targets.forEach(target => {
    for (let i = 0; i < target.values.length; i++) {
      for (let j = 0; j < target.values[i].length; j++) {
        const value = target.values[i][j];
        if (value === '' || value === null) continue;
        if (Date.now() - started > SCAN_TIME_LIMIT_MS) {
          throw new Error('Stopped after ' + plural_(checked, 'cell') + ': this pattern is too slow for a range this large to finish within the Apps Script time limit, so nothing was changed. Use a smaller range or a simpler pattern.');
        }
        const isText = typeof value === 'string';
        const isNumber = typeof value === 'number';
        const isFormula = target.formulas[i][j] !== '';
        checked++;
        visit({
          target: target,
          i: i,
          j: j,
          row: target.firstRow + i,
          column: target.firstColumn + j,
          value: value,
          text: isText ? value : isNumber ? String(value) : target.display[i][j],
          editable: (isText || isNumber) && !isFormula
        });
      }
    }
  });
  return checked;
}

function patternWarnings_(job) {
  const warnings = [];
  if (job.matcher.test('')) {
    warnings.push('The pattern also matches empty text, so it matches at every position of a cell.');
  }
  if (job.mode !== 'validate') {
    const groups = new RegExp('(?:' + job.pattern + ')|', job.flags.replace('g', '')).exec('').length - 1;
    const references = job.replacement.match(/\$(\d{1,2})/g) || [];
    const missing = references.filter(reference => Number(reference.slice(1, 2)) > groups || Number(reference.slice(1)) === 0);
    if (missing.length) {
      warnings.push(missing[0] + ' is inserted as written because the pattern has ' + (groups ? 'only ' + plural_(groups, 'group') : 'no groups') + '. Add ( ) around the parts you want to reuse.');
    }
    const unknownNames = [];
    const finder = /\$(?:\{([A-Za-z_$][\w$]*)\}|<([A-Za-z_$][\w$]*)>)/g;
    let found;
    while ((found = finder.exec(job.rawReplacement)) !== null) {
      const name = found[1] || found[2];
      if (job.groupNames.indexOf(name) === -1 && unknownNames.indexOf(found[0]) === -1) unknownNames.push(found[0]);
    }
    if (unknownNames.length) {
      warnings.push(unknownNames.join(', ') + (job.groupNames.length
        ? ' is not a named group of this pattern (it has ' + job.groupNames.join(', ') + ')'
        : ' refers to a named group, but the pattern has none') + '. Name a group with (?<name>...).');
    }
  }
  return warnings;
}

// ---------------------------------------------------------------------------
// Regex tester
// ---------------------------------------------------------------------------

function testRegexPattern(pattern, testText, replacement, flags) {
  try {
    const normalizedFlags = normalizeFlags_(flags);
    const source = pattern === undefined || pattern === null ? '' : String(pattern);
    const regex = compileRegex_(source, normalizedFlags);
    const text = testText === undefined || testText === null ? '' : String(testText);
    if (text.length > MAX_TEST_TEXT_LENGTH) throw new Error('The test text is too long (more than 50,000 characters).');
    const replacementText = regexFlowExpandReplacement_(replacement === undefined || replacement === null ? '' : String(replacement), regexFlowNamedGroups_(source));
    const found = collectMatches_(regex, text, 10000);
    regex.lastIndex = 0;
    return {
      success: true,
      pattern: source,
      flags: normalizedFlags,
      replacement: replacementText,
      originalText: text,
      replacedText: text.replace(regex, replacementText),
      replacesAll: normalizedFlags.indexOf('g') !== -1,
      matchCount: found.length,
      matches: found.slice(0, 500).map(match => ({
        match: match[0],
        index: match.index,
        length: match[0].length,
        groups: match.slice(1).map(group => (group === undefined ? null : group)),
        named: match.groups ? Object.keys(match.groups).map(name => ({ name: name, value: match.groups[name] === undefined ? null : match.groups[name] })) : []
      })),
      truncated: found.length > 500,
      matchesEmpty: new RegExp(source, normalizedFlags.replace('g', '')).test('')
    };
  } catch (error) {
    console.error('Error testing regex pattern:', error);
    return { success: false, message: error.message };
  }
}

// ---------------------------------------------------------------------------
// Saved patterns
// ---------------------------------------------------------------------------

function getSavedPatterns() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PATTERNS_SHEET_NAME);
    if (!sheet) return { success: true, patterns: [], sheetExists: false };
    const timeZone = spreadsheetTimeZone_();
    const patterns = readPatternRows_(sheet).map(pattern => ({
      row: pattern.row,
      name: pattern.name,
      pattern: pattern.pattern,
      replacement: pattern.replacement,
      flags: pattern.flags,
      description: pattern.description,
      category: pattern.category,
      usageCount: pattern.usageCount,
      createdDate: formatDateTime_(pattern.createdDate, timeZone),
      lastUsed: formatDateTime_(pattern.lastUsed, timeZone)
    }));
    return { success: true, patterns: patterns, sheetExists: true };
  } catch (error) {
    console.error('Error getting saved patterns:', error);
    return { success: false, message: 'Could not read the saved patterns: ' + error.message };
  }
}

function savePattern(patternData) {
  try {
    const input = validatePatternInput_(patternData);
    return withDocumentLock_(() => {
      const sheet = ensurePatternsSheet_();
      const existing = readPatternRows_(sheet);
      if (existing.some(pattern => pattern.name.toLowerCase() === input.name.toLowerCase())) {
        throw new Error('A pattern named "' + input.name + '" already exists. Choose another name or edit the existing pattern.');
      }
      const row = Math.max(sheet.getLastRow(), 1) + 1;
      ensureRows_(sheet, row);
      sheet.getRange(row, 1, 1, PATTERN_HEADERS.length).setValues([
        patternCells_(input).concat([0, new Date(), ''])
      ]);
      return { success: true, message: 'Saved the pattern "' + input.name + '".' };
    });
  } catch (error) {
    console.error('Error saving pattern:', error);
    return { success: false, message: error.message };
  }
}

function updatePattern(patternName, row, patternData) {
  try {
    const input = validatePatternInput_(patternData);
    return withDocumentLock_(() => {
      const sheet = existingSheet_(PATTERNS_SHEET_NAME, 'There are no saved patterns yet.');
      const patterns = readPatternRows_(sheet);
      const current = findPattern_(patterns, patternName, row);
      if (patterns.some(pattern => pattern !== current && pattern.name.toLowerCase() === input.name.toLowerCase())) {
        throw new Error('A pattern named "' + input.name + '" already exists. Choose another name.');
      }
      sheet.getRange(current.row, 1, 1, 6).setValues([patternCells_(input)]);
      return { success: true, message: 'Updated the pattern "' + input.name + '".' };
    });
  } catch (error) {
    console.error('Error updating pattern:', error);
    return { success: false, message: error.message };
  }
}

function deletePattern(patternName, row) {
  try {
    return withDocumentLock_(() => {
      const sheet = existingSheet_(PATTERNS_SHEET_NAME, 'There are no saved patterns yet.');
      const pattern = findPattern_(readPatternRows_(sheet), patternName, row);
      // Sheets refuses to delete the last row below the frozen header; clear it instead.
      if (sheet.getMaxRows() - sheet.getFrozenRows() <= 1) sheet.getRange(pattern.row, 1, 1, PATTERN_HEADERS.length).clearContent();
      else sheet.deleteRow(pattern.row);
      return { success: true, message: 'Deleted the pattern "' + pattern.name + '".' };
    });
  } catch (error) {
    console.error('Error deleting pattern:', error);
    return { success: false, message: error.message };
  }
}

function validatePatternInput_(data) {
  data = data || {};
  const name = String(data.name === undefined || data.name === null ? '' : data.name).trim();
  if (!name) throw new Error('Give the pattern a name.');
  if (name.length > 100) throw new Error('The pattern name is too long (100 characters at most).');
  const flags = normalizeFlags_(data.flags);
  const pattern = data.pattern === undefined || data.pattern === null ? '' : String(data.pattern);
  compileRegex_(pattern, flags);
  const replacement = data.replacement === undefined || data.replacement === null ? '' : String(data.replacement);
  if (replacement.length > 1000) throw new Error('The replacement is too long (1,000 characters at most).');
  const description = String(data.description === undefined || data.description === null ? '' : data.description).trim();
  if (description.length > 500) throw new Error('The description is too long (500 characters at most).');
  const category = PATTERN_CATEGORIES.indexOf(data.category) === -1 ? 'Custom' : data.category;
  return { name: name, pattern: pattern, replacement: replacement, flags: flags, description: description, category: category };
}

/** The first six columns of a pattern row, stored as text so nothing turns into a formula or number. */
function patternCells_(input) {
  return [asText_(input.name), asText_(input.pattern), asText_(input.replacement), asText_(input.flags), asText_(input.description), input.category];
}

function readPatternRows_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const data = sheet.getRange(2, 1, lastRow - 1, PATTERN_HEADERS.length).getValues();
  const patterns = [];
  data.forEach((row, index) => {
    const pattern = cellText_(row[1]);
    if (!pattern) return; // blank or incomplete row
    patterns.push({
      row: index + 2,
      name: cellText_(row[0]).trim() || 'Unnamed pattern',
      pattern: pattern,
      replacement: cellText_(row[2]),
      flags: cellText_(row[3]).replace(/\s/g, ''),
      description: cellText_(row[4]),
      category: cellText_(row[5]) || 'Custom',
      usageCount: Number(row[6]) || 0,
      createdDate: row[7],
      lastUsed: row[8]
    });
  });
  return patterns;
}

/** Finds a pattern by row (checking its name, in case rows moved) or else by name. */
function findPattern_(patterns, name, row) {
  const wanted = String(name === undefined || name === null ? '' : name);
  const found = patterns.find(pattern => pattern.row === Number(row) && pattern.name === wanted) ||
    patterns.find(pattern => pattern.name === wanted);
  if (!found) throw new Error('The pattern "' + wanted + '" is no longer in the ' + PATTERNS_SHEET_NAME + ' sheet. Refresh the list.');
  return found;
}

/**
 * After an operation is applied: counts the use of a saved pattern, or, when "Automatically save
 * used patterns" is on, adds a pattern that is not saved yet. Patterns are only added to an existing
 * Saved Patterns sheet (Initialize RegexFlow or saving a pattern creates it), so RegexFlow never adds
 * a sheet on its own. Returns the name of an automatically saved pattern, or ''.
 */
function recordPatternUse_(job, settings) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PATTERNS_SHEET_NAME);
    if (!sheet) return '';
    const patterns = readPatternRows_(sheet);
    const replacement = job.mode === 'validate' ? '' : job.rawReplacement;
    const saved = patterns.find(pattern => pattern.pattern === job.pattern && (job.mode !== 'replace' || pattern.replacement === replacement));
    const now = new Date();
    if (saved) {
      sheet.getRange(saved.row, 7).setValue(saved.usageCount + 1);
      sheet.getRange(saved.row, 9).setValue(now);
      return '';
    }
    if (!settings.autoSavePatterns) return '';
    const base = 'Auto: ' + (job.pattern.length > 60 ? job.pattern.slice(0, 59) + '…' : job.pattern);
    const taken = name => patterns.some(pattern => pattern.name.toLowerCase() === name.toLowerCase());
    let name = base;
    for (let n = 2; taken(name); n++) name = base + ' (' + n + ')';
    const input = {
      name: name,
      pattern: job.pattern,
      replacement: replacement,
      flags: job.flags,
      description: 'Saved automatically after ' + (job.mode === 'replace' ? 'a replace' : job.mode === 'extract' ? 'an extract' : 'a validation') + ' in ' + job.label + '.',
      category: job.mode === 'validate' ? 'Validation' : job.mode === 'extract' ? 'Extraction' : 'Custom'
    };
    const row = Math.max(sheet.getLastRow(), 1) + 1;
    ensureRows_(sheet, row);
    sheet.getRange(row, 1, 1, PATTERN_HEADERS.length).setValues([patternCells_(input).concat([1, now, now])]);
    return name;
  } catch (error) {
    console.error('Error recording pattern use:', error);
    return '';
  }
}

function savedNote_(name) {
  return name ? ' The pattern was saved as "' + name + '" (automatic saving is on in Settings).' : '';
}

// ---------------------------------------------------------------------------
// Audit log and undo
// ---------------------------------------------------------------------------

/** The most recent operations (newest first), each with up to 50 of its changed cells. */
function getAuditLog(limit) {
  try {
    const maxOperations = Math.min(Math.max(parseInt(limit, 10) || 20, 1), 50);
    const enabled = getSettings().enableAuditLog;
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(AUDIT_LOG_SHEET_NAME);
    if (!sheet || sheet.getLastRow() < 2) return { success: true, enabled: enabled, operations: [] };
    const lastRow = sheet.getLastRow();
    const firstRow = Math.max(2, lastRow - 4999);
    const data = sheet.getRange(firstRow, 1, lastRow - firstRow + 1, AUDIT_HEADERS.length).getValues();
    const timeZone = spreadsheetTimeZone_();
    const operations = [];
    let current = null;
    for (let i = data.length - 1; i >= 0; i--) {
      const values = data[i];
      if (values[AUDIT.sheetName] === '' && values[AUDIT.row] === '') continue; // cleared row
      const logRow = firstRow + i;
      const id = operationKey_(values, logRow);
      if (!current || current.id !== id) {
        if (operations.length >= maxOperations) break;
        current = {
          id: id,
          timestamp: formatDateTime_(values[AUDIT.timestamp], timeZone),
          operation: cellText_(values[AUDIT.operation]) || 'Replace',
          sheetName: cellText_(values[AUDIT.sheetName]),
          range: cellText_(values[AUDIT.range]),
          sheetCount: 0,
          sheets: [],
          pattern: cellText_(values[AUDIT.pattern]),
          replacement: cellText_(values[AUDIT.replacement]),
          flags: cellText_(values[AUDIT.flags]),
          user: cellText_(values[AUDIT.user]),
          total: 0,
          undoneCount: 0,
          changes: []
        };
        operations.push(current);
      }
      const sheetName = cellText_(values[AUDIT.sheetName]);
      if (current.sheets.indexOf(sheetName) === -1) current.sheets.push(sheetName);
      current.sheetCount = current.sheets.length;
      const undone = isTrue_(values[AUDIT.undone]);
      current.total++;
      if (undone) current.undoneCount++;
      current.changes.unshift({
        logRow: logRow,
        changeId: cellText_(values[AUDIT.changeId]),
        cell: rangeLabel_(sheetName, columnLetter_(Number(values[AUDIT.column]) || 1) + values[AUDIT.row]),
        before: clip_(formatCellValue_(values[AUDIT.original], timeZone)),
        after: clip_(formatCellValue_(values[AUDIT.newValue], timeZone)),
        undone: undone
      });
      if (current.changes.length > 50) current.changes.pop();
    }
    return { success: true, enabled: enabled, operations: operations };
  } catch (error) {
    console.error('Error getting audit log:', error);
    return { success: false, message: 'Could not read the audit log: ' + error.message };
  }
}

/**
 * Undoes one logged change, given its Change ID (RF-...-n) or its row in the audit log sheet
 * ("row:N" as listed by the August 2026 build, or the row number).
 */
function undoChange(change) {
  try {
    return withDocumentLock_(() => {
      const sheet = existingSheet_(AUDIT_LOG_SHEET_NAME, 'The audit log is empty.');
      const key = String(change === undefined || change === null ? '' : change).trim();
      const lastRow = sheet.getLastRow();
      let rowNumber = -1;
      const rowForm = /^(?:row:)?(\d+)$/.exec(key);
      if (rowForm) {
        rowNumber = Number(rowForm[1]);
      } else if (key && lastRow >= 2) {
        const ids = sheet.getRange(2, AUDIT.changeId + 1, lastRow - 1, 1).getValues().map(row => cellText_(row[0]));
        const index = ids.indexOf(key);
        if (index !== -1) rowNumber = index + 2;
      }
      if (!Number.isInteger(rowNumber) || rowNumber < 2 || rowNumber > lastRow) {
        throw new Error('This change is no longer in the audit log. Refresh the History tab.');
      }
      const values = sheet.getRange(rowNumber, 1, 1, AUDIT_HEADERS.length).getValues()[0];
      return undoEntries_(sheet, [{ logRow: rowNumber, values: values }]);
    });
  } catch (error) {
    console.error('Error undoing change:', error);
    return { success: false, message: error.message };
  }
}

/** Undoes every change of one Replace operation (all its sheets) that has not been undone yet. */
function undoOperation(operationId) {
  try {
    return withDocumentLock_(() => {
      const sheet = existingSheet_(AUDIT_LOG_SHEET_NAME, 'The audit log is empty.');
      const id = String(operationId === undefined || operationId === null ? '' : operationId);
      const entries = operationEntries_(sheet, id);
      if (!entries.length) throw new Error('This operation is no longer in the audit log. Refresh the History tab.');
      return undoEntries_(sheet, entries);
    });
  } catch (error) {
    console.error('Error undoing operation:', error);
    return { success: false, message: error.message };
  }
}

/** Undoes the most recent Replace that still has changes to undo ("Undo last run"). */
function undoLastOperation() {
  try {
    return withDocumentLock_(() => {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(AUDIT_LOG_SHEET_NAME);
      const lastRow = sheet ? sheet.getLastRow() : 0;
      if (lastRow < 2) throw new Error('There is nothing to undo: no replace has been recorded in the audit log.');
      const firstRow = Math.max(2, lastRow - 4999);
      const data = sheet.getRange(firstRow, 1, lastRow - firstRow + 1, AUDIT_HEADERS.length).getValues();
      for (let i = data.length - 1; i >= 0; i--) {
        if (data[i][AUDIT.sheetName] === '' && data[i][AUDIT.row] === '') continue;
        if (!isTrue_(data[i][AUDIT.undone])) {
          return undoEntries_(sheet, operationEntries_(sheet, operationKey_(data[i], firstRow + i)));
        }
      }
      throw new Error('There is nothing left to undo: every recorded replace has been undone.');
    });
  } catch (error) {
    console.error('Error undoing the last operation:', error);
    return { success: false, message: error.message };
  }
}

/** The log rows of one operation. They are written together, so they sit next to each other. */
function operationEntries_(sheet, id) {
  const lastRow = sheet.getLastRow();
  const entries = [];
  const singleRow = /^row-(\d+)$/.exec(id); // a change logged by version 1.0, which had no IDs
  let first = -1;
  let count = 0;
  if (singleRow) {
    first = Number(singleRow[1]);
    count = 1;
  } else if (id && lastRow >= 2) {
    const keys = sheet.getRange(2, AUDIT.changeId + 1, lastRow - 1, 1).getValues().map(row => changeIdOperation_(cellText_(row[0])));
    const index = keys.indexOf(id);
    if (index !== -1) {
      first = index + 2;
      while (index + count < keys.length && keys[index + count] === id) count++;
    }
  }
  if (first >= 2 && first + count - 1 <= lastRow) {
    sheet.getRange(first, 1, count, AUDIT_HEADERS.length).getValues().forEach((values, offset) => {
      if (operationKey_(values, first + offset) === id) entries.push({ logRow: first + offset, values: values });
    });
  }
  return entries;
}

/**
 * Restores the original values of logged changes. A cell is only restored while it still holds the
 * value RegexFlow wrote; cells edited since then are left alone and reported.
 */
function undoEntries_(auditSheet, entries) {
  const pending = entries.filter(entry => !isTrue_(entry.values[AUDIT.undone]));
  if (!pending.length) {
    return { success: false, message: entries.length === 1 ? 'This change was already undone.' : 'These changes were already undone.' };
  }
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const restored = [];
  const edited = [];
  const failed = [];
  const writeErrors = [];
  const missingSheets = {};
  const groups = {};
  pending.forEach(entry => {
    const key = cellText_(entry.values[AUDIT.sheetName]) + '\u0000' + entry.values[AUDIT.column];
    (groups[key] = groups[key] || []).push(entry);
  });
  Object.keys(groups).forEach(key => {
    const group = groups[key];
    const sheetName = cellText_(group[0].values[AUDIT.sheetName]);
    const sheet = spreadsheet.getSheetByName(sheetName);
    if (!sheet) {
      missingSheets[sheetName] = (missingSheets[sheetName] || 0) + group.length;
      return;
    }
    const column = Number(group[0].values[AUDIT.column]);
    const rows = group.map(entry => Number(entry.values[AUDIT.row]));
    const valid = Number.isInteger(column) && column >= 1 && column <= sheet.getMaxColumns() &&
      rows.every(row => Number.isInteger(row) && row >= 1 && row <= sheet.getMaxRows());
    if (!valid) {
      group.forEach(entry => edited.push(entry));
      return;
    }
    const top = rows.reduce((a, b) => Math.min(a, b));
    const bottom = rows.reduce((a, b) => Math.max(a, b));
    const block = sheet.getRange(top, column, bottom - top + 1, 1);
    const current = block.getValues();
    const formulas = block.getFormulas();
    const formats = block.getNumberFormats();
    const writes = [];
    const candidates = [];
    group.forEach(entry => {
      const offset = Number(entry.values[AUDIT.row]) - top;
      if (formulas[offset][0] === '' && sameValue_(current[offset][0], entry.values[AUDIT.newValue])) {
        writes.push({ row: top + offset, column: column, value: restoreInput_(entry.values[AUDIT.original], formats[offset][0] === '@') });
        candidates.push(entry);
      } else {
        edited.push(entry);
      }
    });
    try {
      writeCells_(sheet, writes, false);
      candidates.forEach(entry => restored.push(entry));
    } catch (error) {
      // e.g. a protected cell: keep the cells that were restored before the error.
      writeErrors.push(error.message);
      const now = block.getValues();
      candidates.forEach(entry => {
        const offset = Number(entry.values[AUDIT.row]) - top;
        if (sameValue_(now[offset][0], entry.values[AUDIT.newValue])) failed.push(entry);
        else restored.push(entry);
      });
    }
  });
  writeCells_(auditSheet, restored.map(entry => ({ row: entry.logRow, column: AUDIT.undone + 1, value: true })), false);

  const parts = [];
  if (restored.length === 1) parts.push('Undid the change in ' + entryCell_(restored[0]) + '.');
  else if (restored.length) parts.push('Undid ' + restored.length + ' changes.');
  if (edited.length) {
    const cells = edited.slice(0, 5).map(entryCell_).join(', ') + (edited.length > 5 ? '…' : '');
    parts.push(plural_(edited.length, 'cell') + (edited.length === 1 ? ' was' : ' were') + ' edited after the replace and ' +
      (edited.length === 1 ? 'was' : 'were') + ' left as ' + (edited.length === 1 ? 'it is' : 'they are') + ': ' + cells + '.');
  }
  Object.keys(missingSheets).forEach(name => {
    parts.push('The sheet "' + name + '" no longer exists, so ' + plural_(missingSheets[name], 'change') + ' could not be undone.');
  });
  if (failed.length) parts.push(plural_(failed.length, 'cell') + ' could not be restored: ' + writeErrors[0]);
  return { success: restored.length > 0, restored: restored.length, skipped: pending.length - restored.length, message: parts.join(' ') };
}

function viewAuditLog() {
  const sheet = withDocumentLock_(() => ensureAuditSheet_());
  sheet.showSheet();
  SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sheet);
  return { success: true, message: 'The audit log is open in the "' + AUDIT_LOG_SHEET_NAME + '" sheet.' };
}

/** Deletes all audit log entries after the user confirms. fromSidebar skips the closing alert. */
function clearAuditLog(fromSidebar) {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.alert(
    'Clear Audit Log',
    'Delete all entries of the RegexFlow audit log? The changes it lists can no longer be undone afterwards.',
    ui.ButtonSet.YES_NO
  );
  if (answer !== ui.Button.YES) return { success: false, cancelled: true, message: 'The audit log was not cleared.' };
  try {
    const count = withDocumentLock_(() => {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(AUDIT_LOG_SHEET_NAME);
      if (!sheet || sheet.getLastRow() < 2) return 0;
      const entries = sheet.getLastRow() - 1;
      sheet.getRange(2, 1, entries, Math.max(sheet.getLastColumn(), AUDIT_HEADERS.length)).clearContent();
      return entries;
    });
    const message = count ? 'Cleared ' + count + (count === 1 ? ' audit log entry.' : ' audit log entries.') : 'The audit log is already empty.';
    if (fromSidebar !== true) ui.alert('Clear Audit Log', message, ui.ButtonSet.OK);
    return { success: true, message: message };
  } catch (error) {
    console.error('Error clearing audit log:', error);
    if (fromSidebar !== true) ui.alert('Clear Audit Log', 'Failed to clear the audit log: ' + error.message, ui.ButtonSet.OK);
    return { success: false, message: 'Failed to clear the audit log: ' + error.message };
  }
}

function appendAuditRows_(rows, maxEntries) {
  const sheet = ensureAuditSheet_();
  const firstRow = Math.max(sheet.getLastRow(), 1) + 1;
  ensureRows_(sheet, firstRow + rows.length - 1);
  sheet.getRange(firstRow, 1, rows.length, AUDIT_HEADERS.length).setValues(rows);
  trimAuditLog_(sheet, maxEntries);
}

/** Keeps at most maxEntries changes, deleting whole operations (oldest first). */
function trimAuditLog_(sheet, maxEntries) {
  const entries = sheet.getLastRow() - 1;
  if (entries <= maxEntries) return;
  const keys = sheet.getRange(2, AUDIT.changeId + 1, entries, 1).getValues().map(row => changeIdOperation_(cellText_(row[0])));
  const sameOperation = (a, b) => keys[a] !== '' && keys[a] === keys[b];
  let remove = entries - maxEntries;
  while (remove < entries && sameOperation(remove, remove - 1)) remove++;
  if (remove >= entries) {
    // The newest operation alone is larger than the limit: keep it complete.
    remove = entries - 1;
    while (remove > 0 && sameOperation(remove, remove - 1)) remove--;
  }
  if (remove > 0) sheet.deleteRows(2, remove);
}

/** The operation a Change ID belongs to: RF-<operation>-<index> gives RF-<operation>. */
function changeIdOperation_(id) {
  const match = /^(RF-[^-]+)-\d+$/.exec(id);
  return match ? match[1] : id;
}

function operationKey_(values, logRow) {
  const id = changeIdOperation_(cellText_(values[AUDIT.changeId]));
  return id || 'row-' + logRow;
}

function entryCell_(entry) {
  return rangeLabel_(cellText_(entry.values[AUDIT.sheetName]), columnLetter_(Number(entry.values[AUDIT.column]) || 1) + entry.values[AUDIT.row]);
}

// ---------------------------------------------------------------------------
// Reference data
// ---------------------------------------------------------------------------

function getRegexCheatSheet() {
  return {
    success: true,
    categories: {
      'Character Classes': [
        { pattern: '.', description: 'Any character except a line break (with the s flag: any character)' },
        { pattern: '\\d', description: 'A digit (0-9)' },
        { pattern: '\\w', description: 'A word character (letter, digit or underscore)' },
        { pattern: '\\s', description: 'Whitespace (space, tab, line break)' },
        { pattern: '\\D \\W \\S', description: 'Anything except a digit / word character / whitespace' },
        { pattern: '[abc]', description: 'Any one of a, b or c' },
        { pattern: '[^abc]', description: 'Any character except a, b or c' },
        { pattern: '[a-z]', description: 'Any character in the range a to z' }
      ],
      'Anchors': [
        { pattern: '^', description: 'Start of the cell (of each line with the m flag)' },
        { pattern: '$', description: 'End of the cell (of each line with the m flag)' },
        { pattern: '\\b', description: 'Word boundary' },
        { pattern: '\\B', description: 'Not a word boundary' }
      ],
      'Quantifiers': [
        { pattern: '*', description: 'Zero or more times' },
        { pattern: '+', description: 'One or more times' },
        { pattern: '?', description: 'Zero or one time (optional)' },
        { pattern: '{n}', description: 'Exactly n times' },
        { pattern: '{n,}', description: 'n or more times' },
        { pattern: '{n,m}', description: 'Between n and m times' },
        { pattern: '*? +?', description: 'As few times as possible (lazy)' }
      ],
      'Groups': [
        { pattern: '(abc)', description: 'Capturing group, reused as $1, $2... in the replacement' },
        { pattern: '(?<name>abc)', description: 'Named group, reused as ${name} or $<name>' },
        { pattern: '(?:abc)', description: 'Group without capturing' },
        { pattern: 'a|b', description: 'a or b' },
        { pattern: '\\1', description: 'The text matched by group 1, again' }
      ],
      'Lookaround': [
        { pattern: '(?=abc)', description: 'Followed by abc' },
        { pattern: '(?!abc)', description: 'Not followed by abc' },
        { pattern: '(?<=abc)', description: 'Preceded by abc' },
        { pattern: '(?<!abc)', description: 'Not preceded by abc' }
      ],
      'Replacement': [
        { pattern: '$1 $2', description: 'Text of group 1, group 2...' },
        { pattern: '${name} $<name>', description: 'Text of a named group' },
        { pattern: '$&', description: 'The whole match' },
        { pattern: '$$', description: 'A literal $' }
      ],
      'Special Characters': [
        { pattern: '\\. \\* \\( \\[', description: 'Escape . * + ? ( ) [ ] { } | ^ $ \\ / to match them literally' },
        { pattern: '\\n \\t', description: 'Line break, tab' },
        { pattern: '\\u00e9', description: 'The character with this Unicode code (é)' }
      ],
      'Flags': [
        { pattern: 'g', description: 'Every match in a cell, not only the first' },
        { pattern: 'i', description: 'Ignore upper/lower case' },
        { pattern: 'm', description: '^ and $ match at each line of a cell' },
        { pattern: 's', description: '. also matches line breaks' },
        { pattern: 'u', description: 'Unicode mode (\\u{1F600}, \\p{L})' }
      ]
    }
  };
}

function getCommonPatterns() {
  return {
    success: true,
    patterns: [
      { name: 'Email address', pattern: '[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}', replacement: '', flags: 'g', mode: 'extract', description: 'Finds email addresses inside text', example: 'Write to ann@example.com' },
      { name: 'Valid email (whole cell)', pattern: '[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}', replacement: '', flags: '', mode: 'validate', description: 'Checks that each cell is exactly one email address', example: 'ann@example.com' },
      { name: 'US phone number', pattern: '\\(?(\\d{3})\\)?[-.\\s]?(\\d{3})[-.\\s]?(\\d{4})', replacement: '($1) $2-$3', flags: 'g', mode: 'replace', description: 'Formats phone numbers as (555) 123-4567', example: '555.123.4567' },
      { name: 'Phone parts with named groups', pattern: '(?<area>\\d{3})[-.\\s]?(?<number>\\d{3}[-.\\s]?\\d{4})', replacement: '${area} ${number}', flags: 'g', mode: 'replace', description: 'Rebuilds the match from named groups with ${name}', example: '555.123.4567' },
      { name: 'URL', pattern: 'https?:\\/\\/(www\\.)?[-a-zA-Z0-9@:%._\\+~#=]{1,256}\\.[a-zA-Z0-9()]{1,6}\\b([-a-zA-Z0-9()@:%_\\+.~#?&\\/=]*)', replacement: '', flags: 'g', mode: 'extract', description: 'Finds http and https links', example: 'https://www.example.com/page' },
      { name: 'Date MM/DD/YYYY to YYYY-MM-DD', pattern: '\\b(0?[1-9]|1[0-2])\\/(0?[1-9]|[12]\\d|3[01])\\/((?:19|20)\\d{2})\\b', replacement: '$3-$1-$2', flags: 'g', mode: 'replace', description: 'Rewrites US dates typed as text as ISO dates', example: '12/25/2023' },
      { name: 'Mask card numbers', pattern: '\\b\\d{4}[-\\s]?\\d{4}[-\\s]?\\d{4}[-\\s]?(\\d{4})\\b', replacement: '**** **** **** $1', flags: 'g', mode: 'replace', description: 'Keeps only the last four digits of 16-digit numbers', example: '1234 5678 9012 3456' },
      { name: 'IPv4 address', pattern: '\\b(?:(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)\\.){3}(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)\\b', replacement: '', flags: 'g', mode: 'extract', description: 'Finds IPv4 addresses', example: '192.168.1.1' },
      { name: 'Repeated whitespace', pattern: '\\s{2,}', replacement: ' ', flags: 'g', mode: 'replace', description: 'Replaces runs of spaces with one space', example: 'too    many   spaces' },
      { name: 'Leading and trailing spaces', pattern: '^\\s+|\\s+$', replacement: '', flags: 'g', mode: 'replace', description: 'Trims spaces at the start and end of a cell', example: '  padded text  ' },
      { name: 'Numbers', pattern: '-?\\d+(?:\\.\\d+)?', replacement: '', flags: 'g', mode: 'extract', description: 'Finds whole and decimal numbers', example: 'Order 66 costs 12.50' },
      { name: 'HTML tags', pattern: '<[^>]+>', replacement: '', flags: 'g', mode: 'replace', description: 'Removes HTML tags and keeps the text', example: '<b>bold</b> text' }
    ]
  };
}

// ---------------------------------------------------------------------------
// Settings
// ---------------------------------------------------------------------------

function getSettings() {
  const properties = PropertiesService.getDocumentProperties().getProperties();
  const flag = name => (properties[SETTING_KEYS[name]] === undefined ? DEFAULT_SETTINGS[name] : properties[SETTING_KEYS[name]] === 'true');
  const number = (name, min, max) => {
    const value = parseInt(properties[SETTING_KEYS[name]], 10);
    return isNaN(value) ? DEFAULT_SETTINGS[name] : Math.min(max, Math.max(min, value));
  };
  let defaultFlags = DEFAULT_SETTINGS.defaultFlags;
  const storedFlags = properties[SETTING_KEYS.defaultFlags];
  if (storedFlags !== undefined) {
    try {
      defaultFlags = storedFlags === NO_FLAGS ? '' : normalizeFlags_(storedFlags);
    } catch (error) {
      defaultFlags = DEFAULT_SETTINGS.defaultFlags;
    }
  }
  return {
    autoSavePatterns: flag('autoSavePatterns'),
    confirmBulkOperations: flag('confirmBulkOperations'),
    maxPreviewItems: number('maxPreviewItems', 1, 200),
    enableAuditLog: flag('enableAuditLog'),
    defaultFlags: defaultFlags,
    syntaxHighlighting: flag('syntaxHighlighting'),
    skipHeaderRow: flag('skipHeaderRow'),
    maxLogEntries: number('maxLogEntries', 100, 50000)
  };
}

function saveSettings(settings) {
  try {
    settings = settings || {};
    const defaultFlags = normalizeFlags_(settings.defaultFlags);
    const maxPreviewItems = wholeNumber_(settings.maxPreviewItems, 'Max preview items', 1, 200);
    const maxLogEntries = wholeNumber_(settings.maxLogEntries, 'Changes kept in the audit log', 100, 50000);
    const values = {};
    values[SETTING_KEYS.autoSavePatterns] = String(settings.autoSavePatterns === true);
    values[SETTING_KEYS.confirmBulkOperations] = String(settings.confirmBulkOperations === true);
    values[SETTING_KEYS.maxPreviewItems] = String(maxPreviewItems);
    values[SETTING_KEYS.enableAuditLog] = String(settings.enableAuditLog === true);
    values[SETTING_KEYS.defaultFlags] = defaultFlags || NO_FLAGS;
    values[SETTING_KEYS.syntaxHighlighting] = String(settings.syntaxHighlighting === true);
    values[SETTING_KEYS.skipHeaderRow] = String(settings.skipHeaderRow === true);
    values[SETTING_KEYS.maxLogEntries] = String(maxLogEntries);
    PropertiesService.getDocumentProperties().setProperties(values);
    return { success: true, message: 'Settings saved successfully!', settings: getSettings() };
  } catch (error) {
    console.error('Error saving settings:', error);
    return { success: false, message: error.message };
  }
}

function wholeNumber_(value, label, min, max) {
  const number = Number(value);
  if (value === '' || value === null || !Number.isInteger(number) || number < min || number > max) {
    throw new Error(label + ' must be a whole number from ' + min + ' to ' + max.toLocaleString('en-US') + '.');
  }
  return number;
}

// ---------------------------------------------------------------------------
// Regular expression helpers
// ---------------------------------------------------------------------------

function normalizeFlags_(flags) {
  const text = String(flags === undefined || flags === null ? '' : flags).toLowerCase().replace(/[\s,\/]/g, '');
  let result = '';
  for (const flag of text) {
    if (ALLOWED_FLAGS.indexOf(flag) === -1) {
      throw new Error('Unknown flag "' + flag + '". Use g (every match), i (ignore case), m (multiline), s (dot matches line breaks) or u (Unicode).');
    }
    if (result.indexOf(flag) === -1) result += flag;
  }
  return result;
}

/** Compiles a user pattern with friendly errors, refusing patterns that can backtrack for minutes. */
function compileRegex_(pattern, flags) {
  const source = pattern === undefined || pattern === null ? '' : String(pattern);
  if (source === '') throw new Error('Enter a regular expression to search for.');
  if (source.length > MAX_PATTERN_LENGTH) throw new Error('The pattern is too long (more than ' + MAX_PATTERN_LENGTH + ' characters).');
  let regex;
  try {
    regex = new RegExp(source, flags);
  } catch (error) {
    throw new Error(describePatternError_(error));
  }
  const risky = findSlowRepetition_(source, flags);
  if (risky) {
    throw new Error('This pattern could run for minutes on some cells: the repeated group ' + risky +
      ' can match the same text in many different ways (catastrophic backtracking), and Apps Script stops after 6 minutes. ' +
      'Rewrite it so each repetition is unambiguous, for example (a+)+ as a+, or (\\w+\\s?)* as (\\w+\\s)*\\w*.');
  }
  return regex;
}

function describePatternError_(error) {
  const detail = String(error && error.message ? error.message : error).replace(/^Invalid regular expression: \/[\s\S]*\/[a-z]*: /, '');
  const hints = [
    [/Unterminated group/i, 'a ( has no matching )'],
    [/Unmatched '\)'/i, 'a ) has no matching ('],
    [/Nothing to repeat/i, '*, + or ? has nothing before it to repeat (write \\*, \\+ or \\? to find the character itself)'],
    [/Unterminated character class/i, 'a [ has no matching ]'],
    [/\\ at end of pattern/i, 'the pattern ends with a single \\ (write \\\\ to find a backslash)'],
    [/numbers out of order/i, 'in {n,m} the first number must not be larger than the second'],
    [/Range out of order/i, 'a range in [ ] goes backwards, such as [z-a]'],
    [/Invalid group/i, '(? must be followed by :, =, !, <=, <! or <name>'],
    [/Invalid capture group name|Invalid named/i, 'group names must start with a letter, such as (?<year>\\d{4})'],
    [/Duplicate capture group name/i, 'two groups have the same name'],
    [/Lone quantifier brackets|Invalid escape|Invalid Unicode escape/i, 'the u flag only allows known escapes such as \\d or \\. and needs { } to be escaped']
  ];
  const hint = hints.find(entry => entry[0].test(detail));
  return 'Invalid pattern: ' + (hint ? hint[1] + ' (' + detail + ').' : detail + '.');
}

function collectMatches_(regex, text, limit) {
  const flags = regex.flags.indexOf('g') === -1 ? regex.flags + 'g' : regex.flags;
  const scanner = new RegExp(regex.source, flags);
  const found = [];
  let match;
  while (found.length < limit && (match = scanner.exec(text)) !== null) {
    found.push(match);
    if (match[0] === '') scanner.lastIndex = nextIndex_(text, scanner.lastIndex, regex.unicode);
  }
  return found;
}

function nextIndex_(text, index, unicode) {
  if (unicode && index + 1 < text.length) {
    const code = text.charCodeAt(index);
    const next = text.charCodeAt(index + 1);
    if (code >= 0xd800 && code <= 0xdbff && next >= 0xdc00 && next <= 0xdfff) return index + 2;
  }
  return index + 1;
}

/** Expands $1, $<name>, $& and $$ in an Extract output template like String.replace does. */
function expandTemplate_(template, match) {
  const groupCount = match.length - 1;
  return template.replace(/\$(\$|&|`|'|<([^>]*)>|\d{1,2})/g, (token, key, name) => {
    if (key === '$') return '$';
    if (key === '&') return match[0];
    if (key === '`') return match.input.slice(0, match.index);
    if (key === "'") return match.input.slice(match.index + match[0].length);
    if (name !== undefined) {
      if (!match.groups) return token;
      return match.groups[name] === undefined ? '' : match.groups[name];
    }
    const number = Number(key);
    if (key.length === 2 && number > groupCount) {
      const single = Number(key.charAt(0));
      return single >= 1 && single <= groupCount ? (match[single] === undefined ? '' : match[single]) + key.charAt(1) : token;
    }
    if (number >= 1 && number <= groupCount) return match[number] === undefined ? '' : match[number];
    return token;
  });
}

// ---------------------------------------------------------------------------
// Catastrophic backtracking check
// ---------------------------------------------------------------------------
// A group repeated many times, such as (a+)+, (\w+\s?)* or (a|aa)+, makes the regex engine try
// exponentially many ways to split a cell when a match fails, so one cell can take minutes.
// The check parses the pattern and flags a repeated group whose repetitions can trade characters:
// the body can match empty text, contains ambiguous parts, or can end with characters that the next
// repetition can also start with. (\d+,)* and ([a-z]+\.)+ pass: every repetition is cut off by a
// character the variable parts cannot match.

const CHARSET_ANY = [[0, 0x10ffff]];
const CHARSET_DIGIT = [[48, 57]];
const CHARSET_WORD = [[48, 57], [65, 90], [95, 95], [97, 122]];
const CHARSET_SPACE = [[9, 13], [32, 32], [160, 160], [5760, 5760], [8192, 8202], [8232, 8233], [8239, 8239], [8287, 8287], [12288, 12288], [65279, 65279]];
const CHARSET_NEWLINE = [[10, 10], [13, 13], [8232, 8233]];

/** Returns the text of the first risky repeated group, or '' when none is found. */
function findSlowRepetition_(pattern, flags) {
  let tree;
  try {
    tree = parseRegexTree_(pattern, flags);
  } catch (error) {
    return ''; // syntax the check does not understand is left to the time limit
  }
  let found = '';
  const visit = alternation => alternation.options.forEach(sequence => sequence.forEach(term => {
    if (found || !term.atom.body) return;
    visit(term.atom.body);
    if (!found && term.atom.type === 'group' && term.max >= 3 && isAmbiguousRepeat_(term.atom.body)) found = term.text;
  }));
  visit(tree);
  return found;
}

function parseRegexTree_(source, flags) {
  const ignoreCase = flags.indexOf('i') !== -1;
  const unicode = flags.indexOf('u') !== -1;
  const dotAll = flags.indexOf('s') !== -1;
  let position = 0;
  const single = code => (ignoreCase ? withCaseVariants_([[code, code]]) : [[code, code]]);

  const parseAlternation = () => {
    const options = [parseSequence()];
    while (source[position] === '|') {
      position++;
      options.push(parseSequence());
    }
    return { options: options };
  };
  const parseSequence = () => {
    const terms = [];
    while (position < source.length && source[position] !== '|' && source[position] !== ')') {
      const start = position;
      const atom = parseAtom();
      const quantifier = parseQuantifier();
      terms.push({
        atom: atom,
        min: quantifier ? quantifier.min : 1,
        max: quantifier ? quantifier.max : 1,
        text: source.slice(start, position)
      });
    }
    return terms;
  };
  const parseQuantifier = () => {
    const ch = source[position];
    let quantifier = null;
    if (ch === '*') quantifier = { min: 0, max: Infinity };
    else if (ch === '+') quantifier = { min: 1, max: Infinity };
    else if (ch === '?') quantifier = { min: 0, max: 1 };
    if (quantifier) {
      position++;
    } else if (ch === '{') {
      const match = /^\{(\d+)(,(\d*))?\}/.exec(source.slice(position));
      if (match) {
        const min = Number(match[1]);
        quantifier = { min: min, max: match[2] === undefined ? min : match[3] === '' ? Infinity : Number(match[3]) };
        position += match[0].length;
      }
    }
    if (quantifier && source[position] === '?') position++;
    return quantifier;
  };
  const parseAtom = () => {
    const ch = source[position];
    if (ch === '(') {
      position++;
      let type = 'group';
      if (source[position] === '?') {
        const next = source[position + 1];
        if (next === ':') position += 2;
        else if (next === '=' || next === '!') {
          type = 'look';
          position += 2;
        } else if (next === '<' && (source[position + 2] === '=' || source[position + 2] === '!')) {
          type = 'look';
          position += 3;
        } else if (next === '<') {
          position = source.indexOf('>', position) + 1;
        } else {
          throw new Error('Unknown group');
        }
      }
      const body = parseAlternation();
      if (source[position] !== ')') throw new Error('Unterminated group');
      position++;
      return { type: type, body: body };
    }
    if (ch === '[') return { type: 'set', set: parseClass() };
    if (ch === '.') {
      position++;
      return { type: 'set', set: dotAll ? CHARSET_ANY : complementSet_(CHARSET_NEWLINE) };
    }
    if (ch === '^' || ch === '$') {
      position++;
      return { type: 'empty' };
    }
    if (ch === '\\') {
      const escape = parseEscape(false);
      if (escape.code !== undefined) return { type: 'set', set: single(escape.code) };
      if (escape.set) return { type: 'set', set: escape.set };
      return { type: escape.kind };
    }
    const code = source.codePointAt(position);
    position += code > 0xffff ? 2 : 1;
    return { type: 'set', set: single(code) };
  };
  const parseEscape = inClass => {
    position++;
    const ch = source[position];
    position++;
    const hexAt = length => {
      const hex = new RegExp('^[0-9a-fA-F]{' + length + '}').exec(source.slice(position));
      if (!hex) return null;
      position += length;
      return parseInt(hex[0], 16);
    };
    switch (ch) {
      case 'd': return { set: CHARSET_DIGIT };
      case 'D': return { set: complementSet_(CHARSET_DIGIT) };
      case 'w': return { set: CHARSET_WORD };
      case 'W': return { set: complementSet_(CHARSET_WORD) };
      case 's': return { set: CHARSET_SPACE };
      case 'S': return { set: complementSet_(CHARSET_SPACE) };
      case 'b': return inClass ? { code: 8 } : { kind: 'empty' };
      case 'B': return { kind: 'empty' };
      case 'n': return { code: 10 };
      case 'r': return { code: 13 };
      case 't': return { code: 9 };
      case 'f': return { code: 12 };
      case 'v': return { code: 11 };
      case 'p':
      case 'P':
        if (source[position] === '{') position = source.indexOf('}', position) + 1;
        return { set: CHARSET_ANY };
      case 'k':
        if (source[position] === '<') {
          position = source.indexOf('>', position) + 1;
          return { kind: 'backref' };
        }
        return { code: 107 };
      case 'x': {
        const code = hexAt(2);
        return { code: code === null ? 120 : code };
      }
      case 'u': {
        const braced = /^\{([0-9a-fA-F]+)\}/.exec(source.slice(position));
        if (unicode && braced) {
          position += braced[0].length;
          return { code: parseInt(braced[1], 16) };
        }
        const code = hexAt(4);
        return { code: code === null ? 117 : code };
      }
      case 'c': {
        const letter = source[position];
        if (letter && /[A-Za-z]/.test(letter)) {
          position++;
          return { code: letter.charCodeAt(0) % 32 };
        }
        return { code: 92 };
      }
      default:
        if (/[1-9]/.test(ch) && !inClass) {
          while (/[0-9]/.test(source[position] || '')) position++;
          return { kind: 'backref' };
        }
        if (ch === '0') return { code: 0 };
        return { code: ch.codePointAt(0) };
    }
  };
  const parseClass = () => {
    position++;
    let negate = false;
    if (source[position] === '^') {
      negate = true;
      position++;
    }
    let set = [];
    const classAtom = () => {
      if (source[position] === '\\') return parseEscape(true);
      const code = source.codePointAt(position);
      position += code > 0xffff ? 2 : 1;
      return { code: code };
    };
    while (position < source.length && source[position] !== ']') {
      const low = classAtom();
      if (low.code !== undefined && source[position] === '-' && source[position + 1] !== undefined && source[position + 1] !== ']') {
        position++;
        const high = classAtom();
        if (high.code !== undefined) {
          set = unionSets_(set, [[low.code, high.code]]);
        } else {
          set = unionSets_(set, [[low.code, low.code], [45, 45]].concat(high.set || []));
        }
        continue;
      }
      set = unionSets_(set, low.code !== undefined ? [[low.code, low.code]] : low.set || []);
    }
    if (source[position] !== ']') throw new Error('Unterminated class');
    position++;
    if (ignoreCase) set = withCaseVariants_(set);
    return negate ? complementSet_(set) : set;
  };

  const tree = parseAlternation();
  if (position !== source.length) throw new Error('Unexpected )');
  return tree;
}

function isAmbiguousRepeat_(body) {
  if (canBeEmpty_(body) || hasInnerAmbiguity_(body, true)) return true;
  const start = edgeSets_(body, true);
  const end = edgeSets_(body, false);
  return setsOverlap_(end.variable, start.all) || setsOverlap_(end.all, start.variable);
}

function canBeEmpty_(alternation) {
  return alternation.options.some(sequence => sequence.every(termCanBeEmpty_));
}

function termCanBeEmpty_(term) {
  if (term.min === 0) return true;
  if (term.atom.type === 'set') return false;
  if (term.atom.type === 'group') return canBeEmpty_(term.atom.body);
  return true; // anchors, lookarounds and back-references can match empty text
}

/** Characters a term can start (or end) with, and those of them that come from variable-length parts. */
function termEdge_(term, fromStart) {
  const atom = term.atom;
  const variable = term.max > term.min;
  if (atom.type === 'set') return { all: atom.set, variable: variable ? atom.set : [] };
  if (atom.type === 'backref') return { all: CHARSET_ANY, variable: CHARSET_ANY };
  if (atom.type === 'group') {
    const inner = edgeSets_(atom.body, fromStart);
    return variable ? { all: inner.all, variable: charsOf_(atom.body) } : inner;
  }
  return { all: [], variable: [] };
}

function edgeSets_(alternation, fromStart) {
  let all = [];
  let variable = [];
  alternation.options.forEach(sequence => {
    const terms = fromStart ? sequence : sequence.slice().reverse();
    for (let k = 0; k < terms.length; k++) {
      const edge = termEdge_(terms[k], fromStart);
      all = unionSets_(all, edge.all);
      variable = unionSets_(variable, edge.variable);
      if (!termCanBeEmpty_(terms[k])) break;
    }
  });
  return { all: all, variable: variable };
}

function charsOf_(alternation) {
  let chars = [];
  alternation.options.forEach(sequence => sequence.forEach(term => {
    if (term.atom.type === 'set') chars = unionSets_(chars, term.atom.set);
    else if (term.atom.type === 'backref') chars = CHARSET_ANY;
    else if (term.atom.type === 'group') chars = unionSets_(chars, charsOf_(term.atom.body));
  }));
  return chars;
}

/** Variable parts next to each other that can match the same characters, or overlapping alternatives. */
function hasInnerAmbiguity_(alternation, repeated) {
  if (alternativesOverlap_(alternation.options, repeated)) return true;
  return alternation.options.some(sequence => sequence.some((term, index) => {
    if (term.atom.type === 'group' && term.max < 3 && hasInnerAmbiguity_(term.atom.body, false)) return true;
    const endVariable = termEdge_(term, false).variable;
    if (!endVariable.length) return false;
    for (let next = index + 1; next < sequence.length; next++) {
      if (setsOverlap_(endVariable, termEdge_(sequence[next], true).variable)) return true;
      if (!termCanBeEmpty_(sequence[next])) break;
    }
    return false;
  }));
}

/**
 * Two alternatives made of plain character sets overlap when they can match the same text. In a
 * repeated group, runs of one character matched with different lengths ((a|aa)+) also count.
 */
function alternativesOverlap_(options, repeated) {
  const simple = options.map(sequence => (sequence.length && sequence.every(term => term.atom.type === 'set') ? sequence : null));
  for (let a = 0; a < simple.length; a++) {
    for (let b = a + 1; b < simple.length; b++) {
      if (!simple[a] || !simple[b]) continue;
      if (canMatchSameRun_(simple[a], simple[b], !repeated) || sameFixedText_(simple[a], simple[b])) return true;
    }
  }
  return false;
}

function canMatchSameRun_(a, b, sameLength) {
  const runChars = sequence => sequence.reduce((chars, term) => (term.min > 0 ? intersectSets_(chars, term.atom.set) : chars), CHARSET_ANY);
  const shared = intersectSets_(runChars(a), runChars(b));
  if (!shared.length) return false;
  if (!sameLength) return true;
  // Membership of a character only changes at range boundaries, so one character per piece is enough.
  const candidates = shared.map(range => range[0]);
  a.concat(b).forEach(term => term.atom.set.forEach(range => candidates.push(range[0], range[1] + 1)));
  const lengths = (sequence, code) => sequence.reduce((span, term) => (setHas_(term.atom.set, code) ? [span[0] + term.min, span[1] + term.max] : span), [0, 0]);
  return candidates.filter(code => setHas_(shared, code)).some(code => {
    const x = lengths(a, code);
    const y = lengths(b, code);
    return Math.max(x[0], y[0]) <= Math.min(x[1], y[1]);
  });
}

function sameFixedText_(a, b) {
  const expand = sequence => {
    const sets = [];
    for (const term of sequence) {
      if (term.min !== term.max || sets.length + term.min > 40) return null;
      for (let k = 0; k < term.min; k++) sets.push(term.atom.set);
    }
    return sets;
  };
  const left = expand(a);
  const right = expand(b);
  return !!left && !!right && left.length > 0 && left.length === right.length && left.every((set, k) => setsOverlap_(set, right[k]));
}

function unionOfRanges_(ranges) {
  const sorted = ranges.filter(range => range[0] <= range[1]).map(range => [range[0], range[1]]).sort((x, y) => x[0] - y[0]);
  const merged = [];
  sorted.forEach(range => {
    const last = merged[merged.length - 1];
    if (last && range[0] <= last[1] + 1) last[1] = Math.max(last[1], range[1]);
    else merged.push(range);
  });
  return merged;
}

function unionSets_(a, b) {
  return unionOfRanges_(a.concat(b));
}

function intersectSets_(a, b) {
  const result = [];
  a.forEach(x => b.forEach(y => {
    const low = Math.max(x[0], y[0]);
    const high = Math.min(x[1], y[1]);
    if (low <= high) result.push([low, high]);
  }));
  return unionOfRanges_(result);
}

function complementSet_(set) {
  const result = [];
  let next = 0;
  unionOfRanges_(set).forEach(range => {
    if (range[0] > next) result.push([next, range[0] - 1]);
    next = range[1] + 1;
  });
  if (next <= 0x10ffff) result.push([next, 0x10ffff]);
  return result;
}

function setsOverlap_(a, b) {
  return intersectSets_(a, b).length > 0;
}

function setHas_(set, code) {
  return set.some(range => code >= range[0] && code <= range[1]);
}

function withCaseVariants_(set) {
  const extra = [];
  set.forEach(range => {
    const upperLow = Math.max(range[0], 65);
    const upperHigh = Math.min(range[1], 90);
    if (upperLow <= upperHigh) extra.push([upperLow + 32, upperHigh + 32]);
    const lowerLow = Math.max(range[0], 97);
    const lowerHigh = Math.min(range[1], 122);
    if (lowerLow <= lowerHigh) extra.push([lowerLow - 32, lowerHigh - 32]);
  });
  return unionSets_(set, extra);
}

// ---------------------------------------------------------------------------
// Sheet and value helpers
// ---------------------------------------------------------------------------

function ensurePatternsSheet_() {
  // A pattern row written by version 1.0 without a header row: name, pattern, replacement, flags...
  const looksLikePattern = row => typeof row[1] === 'string' && row[1] !== '' && /^[gimsuy]*$/.test(cellText_(row[3]));
  return ensureSheet_(PATTERNS_SHEET_NAME, PATTERN_HEADERS, '#34a853', false, looksLikePattern);
}

function ensureAuditSheet_() {
  const looksLikeLogEntry = row => Object.prototype.toString.call(row[0]) === '[object Date]' && typeof row[8] === 'number';
  return ensureSheet_(AUDIT_LOG_SHEET_NAME, AUDIT_HEADERS, '#1a73e8', true, looksLikeLogEntry);
}

/**
 * Returns the sheet, creating it with a header row when it is missing. Existing data is kept: a
 * missing header row is inserted above RegexFlow's own rows and headers of newer columns are added.
 */
function ensureSheet_(name, headers, headerColor, hidden, isOwnRow) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) {
    const activeSheet = spreadsheet.getActiveSheet();
    sheet = spreadsheet.insertSheet(name, spreadsheet.getSheets().length);
    spreadsheet.setActiveSheet(activeSheet); // insertSheet makes the new sheet active
    writeHeaderRow_(sheet, headers, headerColor);
    if (hidden) sheet.hideSheet();
    return sheet;
  }
  if (sheet.getMaxColumns() < headers.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
  const firstRow = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  if (firstRow.every(value => value === '')) {
    writeHeaderRow_(sheet, headers, headerColor);
  } else if (!firstRow.some(value => headers.indexOf(cellText_(value)) !== -1)) {
    if (!isOwnRow(firstRow)) {
      throw new Error('The sheet "' + name + '" holds other data. Rename that sheet so RegexFlow can create its own "' + name + '" sheet.');
    }
    sheet.insertRowBefore(1);
    writeHeaderRow_(sheet, headers, headerColor);
  } else {
    headers.forEach((header, index) => {
      if (firstRow[index] === '') sheet.getRange(1, index + 1).setValue(header);
    });
  }
  return sheet;
}

function writeHeaderRow_(sheet, headers, color) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground(color).setFontColor('#ffffff');
  sheet.setFrozenRows(1);
}

function existingSheet_(name, missingMessage) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error(missingMessage);
  return sheet;
}

/** Adds rows at the bottom so that row lastRow exists (writing past the grid fails in Sheets). */
function ensureRows_(sheet, lastRow) {
  const maxRows = sheet.getMaxRows();
  if (lastRow > maxRows) sheet.insertRowsAfter(maxRows, lastRow - maxRows);
}

/**
 * Writes values (or backgrounds) to scattered cells. Neighbouring cells are written together, so
 * unchanged cells in between, which may hold formulas or array results, are never rewritten.
 */
function writeCells_(sheet, writes, backgrounds) {
  if (!writes.length) return;
  const runs = (lineKey, stepKey) => {
    const sorted = writes.slice().sort((x, y) => x[lineKey] - y[lineKey] || x[stepKey] - y[stepKey]);
    const result = [];
    sorted.forEach(write => {
      const run = result[result.length - 1];
      const last = run && run[run.length - 1];
      if (last && last[lineKey] === write[lineKey] && last[stepKey] + 1 === write[stepKey]) run.push(write);
      else result.push([write]);
    });
    return result;
  };
  const byColumn = runs('column', 'row');
  const byRow = runs('row', 'column');
  const vertical = byColumn.length <= byRow.length;
  (vertical ? byColumn : byRow).forEach(run => {
    const grid = vertical ? run.map(write => [write.value]) : [run.map(write => write.value)];
    const range = sheet.getRange(run[0].row, run[0].column, grid.length, grid[0].length);
    if (backgrounds) range.setBackgrounds(grid);
    else range.setValues(grid);
  });
}

/**
 * The value to write for a Replace or Extract result: it is entered as if typed (1200 becomes a
 * number), except text that would turn into a formula (= + - @), numbers with leading zeros and
 * digit strings longer than 15 digits, which stay text.
 */
function toCellInput_(text, plainTextCell) {
  if (plainTextCell || text === '') return text;
  const plainNumber = /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(text);
  if (/^[=+\-@']/.test(text) && !plainNumber) return "'" + text;
  if (/^[+-]?0\d+$/.test(text) || /^[+-]?\d{16,}$/.test(text)) return "'" + text;
  return text;
}

/** The value to write when restoring an original value: text always stays text. */
function restoreInput_(value, plainTextCell) {
  if (typeof value !== 'string' || plainTextCell) return value;
  return asText_(value);
}

/** Text that Sheets would read as a formula, number, date or boolean gets a leading apostrophe. */
function asText_(value) {
  const text = value === undefined || value === null ? '' : String(value);
  return needsTextPrefix_(text) ? "'" + text : text;
}

function needsTextPrefix_(text) {
  if (text === '') return false;
  if (/^[=+\-@']/.test(text)) return true;
  const trimmed = text.trim();
  return /^(true|false)$/i.test(trimmed) ||
    /^[(]?[$€£¥₹]?\s*[\d.,]*\d[\d.,]*\s*%?[)]?$/.test(trimmed) ||
    /^\d+(\.\d+)?e[-+]?\d+$/i.test(trimmed) ||
    /^\d{1,4}[\/.\-]\d{1,2}([\/.\-]\d{1,4})?(\s+\d{1,2}:\d{2}(:\d{2})?(\s*[ap]\.?m\.?)?)?$/i.test(trimmed) ||
    /^\d{1,2}:\d{2}(:\d{2}(\.\d+)?)?(\s*[ap]\.?m\.?)?$/i.test(trimmed) ||
    /^(\d{1,2}[\s\-\/])?(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?([\s\-\/,]+\d{1,4}){0,2}$/i.test(trimmed);
}

/** Values for the audit log: numbers, dates and booleans as they are, text kept as text. */
function logValue_(value) {
  return typeof value === 'string' ? asText_(value) : value;
}

function sameValue_(a, b) {
  const aIsDate = Object.prototype.toString.call(a) === '[object Date]';
  const bIsDate = Object.prototype.toString.call(b) === '[object Date]';
  if (aIsDate || bIsDate) return aIsDate && bIsDate && a.getTime() === b.getTime();
  return String(a) === String(b);
}

function cellText_(value) {
  if (value === undefined || value === null) return '';
  if (Object.prototype.toString.call(value) === '[object Date]') return formatDateTime_(value, spreadsheetTimeZone_());
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

function formatCellValue_(value, timeZone) {
  if (Object.prototype.toString.call(value) === '[object Date]') {
    const hasTime = Utilities.formatDate(value, timeZone, 'HH:mm:ss') !== '00:00:00';
    return Utilities.formatDate(value, timeZone, hasTime ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
  }
  return cellText_(value);
}

function formatDateTime_(value, timeZone) {
  if (Object.prototype.toString.call(value) !== '[object Date]' || isNaN(value.getTime())) {
    return value === undefined || value === null ? '' : String(value);
  }
  return Utilities.formatDate(value, timeZone, 'MMM d, yyyy HH:mm');
}

function spreadsheetTimeZone_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
}

function isTrue_(value) {
  return value === true || String(value).toUpperCase() === 'TRUE';
}

function columnLetter_(column) {
  let letters = '';
  let number = column;
  while (number > 0) {
    const remainder = (number - 1) % 26;
    letters = String.fromCharCode(65 + remainder) + letters;
    number = Math.floor((number - 1) / 26);
  }
  return letters;
}

function rangeLabel_(sheetName, a1) {
  const name = /^[A-Za-z0-9_]+$/.test(sheetName) ? sheetName : "'" + sheetName.replace(/'/g, "''") + "'";
  return name + '!' + a1;
}

function clip_(text) {
  const value = String(text);
  return value.length > PREVIEW_TEXT_LENGTH ? value.slice(0, PREVIEW_TEXT_LENGTH - 1) + '…' : value;
}

function plural_(count, noun) {
  return count + ' ' + noun + (count === 1 ? '' : 's');
}

function activeUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (error) {
    return '';
  }
}

function withDocumentLock_(work) {
  const lock = LockService.getDocumentLock();
  if (!lock) return work(); // not running in a document (cannot happen for an editor add-on)
  if (!lock.tryLock(30000)) {
    throw new Error('Another RegexFlow action is still running in this spreadsheet. Try again in a moment.');
  }
  try {
    return work();
  } finally {
    lock.releaseLock();
  }
}
