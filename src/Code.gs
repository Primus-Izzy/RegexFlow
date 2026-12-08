/**
 * RegexFlow - Regular Expression Find and Replace System for Google Sheets
 * A comprehensive tool for performing complex text operations using regular expressions
 * Author: Isreal Oyarinde
 */

const AUDIT_LOG_SHEET_NAME = 'RegexFlow Audit Log';
const PATTERNS_SHEET_NAME = 'Saved Patterns';
const SETTINGS_SHEET_NAME = 'RegexFlow Settings';

// Audit log layout. 'Change ID' identifies an entry independently of its position in
// the sheet or in the sidebar's sorted view, so undo can never target the wrong change.
const AUDIT_LOG_HEADERS = [
  'Timestamp', 'Operation', 'Sheet Name', 'Range', 'Pattern', 'Replacement',
  'Original Value', 'New Value', 'Row', 'Column', 'User', 'Undone', 'Change ID'
];
const AUDIT_COL_UNDONE = 12;    // 1-based column of 'Undone'
const AUDIT_COL_CHANGE_ID = 13; // 1-based column of 'Change ID'

function onInstall(e) {
  onOpen(e);
}

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
    .addItem('Open RegexFlow', 'openSidebar')
    .addSeparator()
    .addItem('Initialize RegexFlow', 'initializeRegexFlow')
    .addItem('View Audit Log', 'viewAuditLog')
    .addItem('Clear Audit Log', 'clearAuditLog')
    .addSeparator()
    .addItem('Settings', 'openSettings')
    .addToUi();
}

function openSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('RegexFlow - Regex Find & Replace')
    .setWidth(450);
  SpreadsheetApp.getUi().showSidebar(html);
}

function openSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings')
    .setTitle('RegexFlow Settings')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

function initializeRegexFlow() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    
    // Create Audit Log Sheet (hidden)
    let auditSheet = getOrCreateSheet(AUDIT_LOG_SHEET_NAME);
    if (auditSheet.getLastRow() <= 1) {
      auditSheet.getRange(1, 1, 1, AUDIT_LOG_HEADERS.length).setValues([AUDIT_LOG_HEADERS]);
      auditSheet.getRange(1, 1, 1, AUDIT_LOG_HEADERS.length).setFontWeight('bold');
      auditSheet.getRange(1, 1, 1, AUDIT_LOG_HEADERS.length).setBackground('#1a73e8');
      auditSheet.getRange(1, 1, 1, AUDIT_LOG_HEADERS.length).setFontColor('white');
      auditSheet.setFrozenRows(1);

      // Hide the audit sheet
      auditSheet.hideSheet();
    } else {
      ensureAuditHeaders_(auditSheet);
    }

    // Create Saved Patterns Sheet
    const patternsSheet = getOrCreateSheet(PATTERNS_SHEET_NAME);
    if (patternsSheet.getLastRow() <= 1) {
      const patternHeaders = [
        'Pattern Name', 'Regex Pattern', 'Replacement', 'Flags', 'Description', 
        'Category', 'Usage Count', 'Created Date', 'Last Used'
      ];
      
      patternsSheet.getRange(1, 1, 1, patternHeaders.length).setValues([patternHeaders]);
      patternsSheet.getRange(1, 1, 1, patternHeaders.length).setFontWeight('bold');
      patternsSheet.getRange(1, 1, 1, patternHeaders.length).setBackground('#34a853');
      patternsSheet.getRange(1, 1, 1, patternHeaders.length).setFontColor('white');
      patternsSheet.setFrozenRows(1);
      
      // Add sample patterns
      const samplePatterns = [
        ['Email Validation', '\\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Z|a-z]{2,}\\b', '$&', 'g', 'Find email addresses', 'Validation', 0, new Date(), ''],
        ['Phone Numbers (US)', '\\(?\\d{3}\\)?[-.\\ ]?\\d{3}[-.\\ ]?\\d{4}', '($1) $2-$3', 'g', 'Format US phone numbers', 'Formatting', 0, new Date(), ''],
        ['Remove Extra Spaces', '\\s+', ' ', 'g', 'Replace multiple spaces with single space', 'Cleaning', 0, new Date(), ''],
        ['Extract Numbers', '\\d+', '$&', 'g', 'Extract all numbers from text', 'Extraction', 0, new Date(), ''],
        ['Title Case', '\\b\\w', '$&', 'gi', 'Convert to title case (needs custom replacement)', 'Formatting', 0, new Date(), ''],
        ['Remove HTML Tags', '<[^>]*>', '', 'g', 'Strip HTML tags from text', 'Cleaning', 0, new Date(), '']
      ];
      
      patternsSheet.getRange(2, 1, samplePatterns.length, patternHeaders.length).setValues(samplePatterns);
      
      for (let i = 1; i <= patternHeaders.length; i++) {
        patternsSheet.autoResizeColumn(i);
      }
    }
    
    getOrCreateSheet(SETTINGS_SHEET_NAME);
    initializeSettings();
    
    SpreadsheetApp.getUi().alert('Success', 'RegexFlow initialized successfully! Check the sample patterns in the "Saved Patterns" sheet.', SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    console.error('Error initializing RegexFlow:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to initialize RegexFlow: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Converts a 1-based column index to its letter form (handles columns past Z)
 */
function columnToLetter_(col) {
  let letter = '';
  let remaining = col;
  while (remaining > 0) {
    const mod = (remaining - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    remaining = Math.floor((remaining - 1) / 26);
  }
  return letter;
}

/**
 * Builds A1 notation from 1-based row/column indexes
 */
function toA1Notation_(row, col) {
  return columnToLetter_(col) + row;
}

/**
 * Resolves the target of an operation into a list of ranges.
 *
 * 'selection' the highlighted cells, 'sheet' the active sheet's used area,
 * 'column' the column the cursor is in, 'allSheets' every sheet in the file,
 * or an A1 range such as "A1:C10".
 */
function resolveRegexRanges_(targetRange) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  if (targetRange === 'allSheets') {
    const sheets = spreadsheet.getSheets();
    const ranges = [];
    for (let i = 0; i < sheets.length; i++) {
      const candidate = sheets[i];
      const name = candidate.getName();
      // Never rewrite the add-on's own bookkeeping sheets.
      if (name === AUDIT_LOG_SHEET_NAME || name === PATTERNS_SHEET_NAME ||
          name === SETTINGS_SHEET_NAME || dataOpsIsInternalSheet_(name)) {
        continue;
      }
      if (candidate.getLastRow() === 0 || candidate.getLastColumn() === 0) continue;
      ranges.push({ sheet: candidate, range: candidate.getDataRange() });
    }
    if (ranges.length === 0) {
      throw new Error('No sheet in this spreadsheet holds any data.');
    }
    return ranges;
  }

  const sheet = SpreadsheetApp.getActiveSheet();

  if (targetRange === 'sheet') {
    return [{ sheet: sheet, range: sheet.getDataRange() }];
  }
  if (targetRange === 'column') {
    const activeRange = sheet.getActiveRange();
    if (!activeRange) throw new Error('Put the cursor in the column you want to work on.');
    return [{ sheet: sheet, range: sheet.getRange(1, activeRange.getColumn(), Math.max(1, sheet.getLastRow()), 1) }];
  }
  if (typeof targetRange === 'string' && targetRange.indexOf(':') !== -1) {
    return [{ sheet: sheet, range: sheet.getRange(targetRange) }];
  }

  const selected = sheet.getActiveRange();
  if (!selected) throw new Error('Select the cells you want to work on first.');
  return [{ sheet: sheet, range: selected }];
}

/**
 * Builds the regex and the replacement, expanding ${name} into the $<name> form
 * the engine understands so named capture groups work either way round.
 */
function buildRegexOperation_(operationData) {
  const pattern = operationData.pattern;
  const flags = operationData.flags || 'g';
  const caseSensitive = operationData.caseSensitive !== false;
  const wholeWords = operationData.wholeWords || false;

  if (!pattern || pattern.trim() === '') {
    throw new Error('Pattern cannot be empty.');
  }

  let finalFlags = flags;
  if (!caseSensitive && finalFlags.indexOf('i') === -1) finalFlags += 'i';

  let finalPattern = pattern;
  if (wholeWords) finalPattern = `\\b${pattern}\\b`;

  let regex;
  try {
    regex = new RegExp(finalPattern, finalFlags);
  } catch (regexError) {
    throw new Error('Invalid regex pattern: ' + regexError.message);
  }

  const groupNames = regexFlowNamedGroups_(finalPattern);
  const replacement = regexFlowExpandReplacement_(operationData.replacement || '', groupNames);

  return {
    regex: regex,
    finalPattern: finalPattern,
    finalFlags: finalFlags,
    replacement: replacement,
    groupNames: groupNames
  };
}

function performRegexOperation(operationData) {
  try {
    const targetRange = operationData.targetRange || 'selection';

    let built;
    let ranges;
    try {
      built = buildRegexOperation_(operationData);
      ranges = resolveRegexRanges_(targetRange);
    } catch (setupError) {
      return { success: false, message: setupError.message };
    }

    const regex = built.regex;
    const replacement = built.replacement;
    const changes = [];
    const pendingLogs = [];
    const writes = [];
    const snapshotBlocks = [];
    const confirmTargets = [];

    let totalChanges = 0;
    let cellsProcessed = 0;
    let sheetsChanged = 0;
    let formulaCellsSkipped = 0;

    for (let r = 0; r < ranges.length; r++) {
      const sheet = ranges[r].sheet;
      const range = ranges[r].range;
      const values = range.getValues();
      // getValues reports a formula's RESULT. Replacing inside that result and
      // writing it back would delete the formula, so formula cells are skipped
      // and their formula text is put back into `values` too — that array is
      // what the undo snapshot stores.
      const formulas = range.getFormulas();
      const sheetName = sheet.getName();
      const rangeNotation = range.getA1Notation();
      const firstRow = range.getRow();
      const firstColumn = range.getColumn();
      const newValues = [];
      let rangeChanges = 0;

      for (let row = 0; row < values.length; row++) {
        const newRow = [];

        for (let col = 0; col < values[row].length; col++) {
          if (formulas[row][col]) {
            values[row][col] = formulas[row][col];
            newRow.push(formulas[row][col]);
            formulaCellsSkipped++;
            continue;
          }

          const originalValue = values[row][col];
          const originalString = originalValue === null || originalValue === undefined
            ? '' : originalValue.toString();
          cellsProcessed++;

          let newValue = originalString;
          if (dataOpsIsDate_(originalValue)) {
            newRow.push(originalValue); // dates are left alone
            continue;
          }

          regex.lastIndex = 0;
          if (regex.test(originalString)) {
            regex.lastIndex = 0;
            newValue = originalString.replace(regex, replacement);

            if (newValue !== originalString) {
              totalChanges++;
              rangeChanges++;

              pendingLogs.push({
                operation: 'Find & Replace',
                sheetName: sheetName,
                range: rangeNotation,
                pattern: built.finalPattern,
                replacement: replacement,
                originalValue: originalString,
                newValue: newValue,
                row: firstRow + row,
                column: firstColumn + col,
                flags: built.finalFlags
              });

              if (changes.length < 50) {
                changes.push({
                  row: row,
                  col: col,
                  sheetName: sheetName,
                  originalValue: originalString,
                  newValue: newValue,
                  cellAddress: toA1Notation_(firstRow + row, firstColumn + col)
                });
              }
            }
          }

          // Preserve original data type where the result still reads as one.
          if (typeof originalValue === 'number' && newValue !== '' && !isNaN(parseFloat(newValue))) {
            newRow.push(parseFloat(newValue));
          } else {
            newRow.push(newValue);
          }
        }

        newValues.push(newRow);
      }

      if (rangeChanges > 0) {
        sheetsChanged++;
        writes.push({ range: range, values: newValues });
        snapshotBlocks.push({
          kind: 'values',
          sheetName: sheetName,
          row: firstRow,
          column: firstColumn,
          values: values
        });
        confirmTargets.push({ name: sheetName, rows: values.length });
      }
    }

    const formulaNote = formulaCellsSkipped
      ? ` ${formulaCellsSkipped} cell(s) holding formulas were left alone.`
      : '';

    if (totalChanges === 0) {
      return {
        success: true,
        message: `Nothing matched: 0 change(s) in ${cellsProcessed} cell(s).${formulaNote}`,
        totalChanges: 0,
        cellsProcessed: cellsProcessed,
        sheetsChanged: 0,
        formulaCellsSkipped: formulaCellsSkipped,
        changes: []
      };
    }

    const confirmation = dataOpsConfirmDestructive_(
      'Replace across ' + sheetsChanged + ' sheet(s)',
      'This rewrites ' + totalChanges + ' cell value(s) in:',
      confirmTargets
    );
    if (!confirmation.proceed) {
      return { success: false, cancelled: true, message: confirmation.message };
    }

    const snapshot = dataOpsSaveSnapshot_('Regex replace', snapshotBlocks);

    // One setValues per range, never per cell.
    for (let w = 0; w < writes.length; w++) {
      writes[w].range.setValues(writes[w].values);
    }

    const batchId = logChanges_(pendingLogs);
    updatePatternUsage(operationData.pattern, operationData.replacement || '');

    return {
      success: true,
      message: `Replaced ${totalChanges} value(s) across ${sheetsChanged} sheet(s), scanning ${cellsProcessed} cell(s).${formulaNote}`,
      totalChanges: totalChanges,
      cellsProcessed: cellsProcessed,
      sheetsChanged: sheetsChanged,
      formulaCellsSkipped: formulaCellsSkipped,
      namedGroups: built.groupNames,
      batchId: batchId.length ? String(batchId[0]).split('-').slice(0, 2).join('-') : '',
      undoId: snapshot.saved ? snapshot.id : '',
      undoAvailable: snapshot.saved === true,
      undoUnavailableReason: snapshot.saved ? '' : snapshot.reason,
      changes: changes
    };

  } catch (error) {
    console.error('Error performing regex operation:', error);
    return { success: false, message: 'Failed to perform operation: ' + error.message };
  }
}

function previewRegexOperation(operationData) {
  try {
    const targetRange = operationData.targetRange || 'selection';
    const previewLimit = 20;

    let built;
    let ranges;
    try {
      built = buildRegexOperation_(operationData);
      ranges = resolveRegexRanges_(targetRange);
    } catch (setupError) {
      return { success: false, message: setupError.message };
    }

    const regex = built.regex;
    const previews = [];
    const perSheet = [];

    let totalMatches = 0;
    let changedCells = 0;
    let cellsScanned = 0;

    for (let r = 0; r < ranges.length; r++) {
      const sheet = ranges[r].sheet;
      const range = ranges[r].range;
      const values = range.getValues();
      const firstRow = range.getRow();
      const firstColumn = range.getColumn();
      let sheetChanged = 0;

      for (let row = 0; row < values.length; row++) {
        for (let col = 0; col < values[row].length; col++) {
          const cell = values[row][col];
          if (dataOpsIsDate_(cell)) { cellsScanned++; continue; }

          const originalValue = cell === null || cell === undefined ? '' : cell.toString();
          cellsScanned++;

          regex.lastIndex = 0;
          const found = originalValue.match(regex);
          if (!found) continue;
          totalMatches += found.length;

          regex.lastIndex = 0;
          const newValue = originalValue.replace(regex, built.replacement);
          if (newValue === originalValue) continue;

          changedCells++;
          sheetChanged++;

          if (previews.length < previewLimit) {
            previews.push({
              sheetName: sheet.getName(),
              cellAddress: toA1Notation_(firstRow + row, firstColumn + col),
              originalValue: originalValue,
              newValue: newValue,
              row: firstRow + row,
              col: firstColumn + col
            });
          }
        }
      }

      if (sheetChanged > 0) {
        perSheet.push({ sheetName: sheet.getName(), a1: range.getA1Notation(), changes: sheetChanged });
      }
    }

    return {
      success: true,
      previews: previews,
      perSheet: perSheet,
      sheetsScanned: ranges.length,
      cellsScanned: cellsScanned,
      changedCells: changedCells,
      totalMatches: totalMatches,
      namedGroups: built.groupNames,
      expandedReplacement: built.replacement,
      previewLimit: previewLimit,
      hasMoreMatches: changedCells > previews.length
    };

  } catch (error) {
    console.error('Error previewing regex operation:', error);
    return { success: false, message: 'Failed to generate preview: ' + error.message };
  }
}

function testRegexPattern(pattern, testText, replacement, flags) {
  try {
    if (!pattern || pattern.trim() === '') {
      return { success: false, message: 'Pattern cannot be empty.' };
    }
    
    flags = flags || 'g';
    replacement = replacement || '';
    testText = testText || '';
    
    // Validate regex pattern
    let regex;
    try {
      regex = new RegExp(pattern, flags);
    } catch (regexError) {
      return { success: false, message: 'Invalid regex pattern: ' + regexError.message };
    }
    
    const matches = testText.match(regex) || [];
    const replacedText = testText.replace(regex, replacement);
    
    // Get match details
    const matchDetails = [];
    let match;
    const globalRegex = new RegExp(pattern, flags.includes('g') ? flags : flags + 'g');
    
    while ((match = globalRegex.exec(testText)) !== null) {
      matchDetails.push({
        match: match[0],
        index: match.index,
        groups: match.slice(1)
      });
      
      // Prevent infinite loop for zero-length matches
      if (match.index === globalRegex.lastIndex) {
        globalRegex.lastIndex++;
      }
    }
    
    return {
      success: true,
      matches: matches,
      matchCount: matches.length,
      matchDetails: matchDetails,
      originalText: testText,
      replacedText: replacedText,
      pattern: pattern,
      flags: flags,
      replacement: replacement
    };
    
  } catch (error) {
    console.error('Error testing regex pattern:', error);
    return { success: false, message: 'Failed to test pattern: ' + error.message };
  }
}

function savePattern(patternData) {
  try {
    const sheet = getOrCreateSheet(PATTERNS_SHEET_NAME);
    
    const newRow = [
      patternData.name || '',
      patternData.pattern || '',
      patternData.replacement || '',
      patternData.flags || 'g',
      patternData.description || '',
      patternData.category || 'Custom',
      0, // Usage count
      new Date(),
      '' // Last used
    ];
    
    sheet.appendRow(newRow);
    
    return { success: true, message: 'Pattern saved successfully!' };
    
  } catch (error) {
    console.error('Error saving pattern:', error);
    return { success: false, message: 'Failed to save pattern: ' + error.message };
  }
}

function getSavedPatterns() {
  try {
    const sheet = getOrCreateSheet(PATTERNS_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return { success: true, patterns: [] };
    }
    
    const headers = data[0];
    const patterns = data.slice(1).map(row => {
      const pattern = {};
      headers.forEach((header, index) => {
        pattern[header.toLowerCase().replace(/\s+/g, '')] = row[index];
      });
      return pattern;
    });
    
    return { success: true, patterns: patterns };
    
  } catch (error) {
    console.error('Error getting saved patterns:', error);
    return { success: false, message: 'Failed to get saved patterns: ' + error.message };
  }
}

function deletePattern(patternName) {
  try {
    const sheet = getOrCreateSheet(PATTERNS_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === patternName) {
        sheet.deleteRow(i + 1);
        return { success: true, message: 'Pattern deleted successfully!' };
      }
    }
    
    return { success: false, message: 'Pattern not found.' };
    
  } catch (error) {
    console.error('Error deleting pattern:', error);
    return { success: false, message: 'Failed to delete pattern: ' + error.message };
  }
}

function updatePatternUsage(pattern, replacement) {
  try {
    const sheet = getOrCreateSheet(PATTERNS_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === pattern && data[i][2] === replacement) {
        const currentUsage = data[i][6] || 0;
        sheet.getRange(i + 1, 7).setValue(currentUsage + 1); // Usage count
        sheet.getRange(i + 1, 9).setValue(new Date()); // Last used
        break;
      }
    }
    
  } catch (error) {
    console.error('Error updating pattern usage:', error);
  }
}

/**
 * Makes sure the audit sheet carries the current header row, including the
 * 'Change ID' column added for reliable undo. Logs written before it existed keep
 * working; they are addressed by their sheet row instead.
 */
function ensureAuditHeaders_(auditSheet) {
  try {
    if (auditSheet.getLastRow() === 0) {
      auditSheet.getRange(1, 1, 1, AUDIT_LOG_HEADERS.length).setValues([AUDIT_LOG_HEADERS]);
      auditSheet.setFrozenRows(1);
      return;
    }

    const headerWidth = Math.max(auditSheet.getLastColumn(), AUDIT_LOG_HEADERS.length);
    const headers = auditSheet.getRange(1, 1, 1, headerWidth).getValues()[0];

    if (headers[AUDIT_COL_CHANGE_ID - 1] !== 'Change ID') {
      auditSheet.getRange(1, AUDIT_COL_CHANGE_ID).setValue('Change ID');
    }
  } catch (error) {
    console.error('Error ensuring audit headers:', error);
  }
}

/**
 * Writes a batch of audit entries in ONE setValues call.
 * The previous implementation appended a row per changed cell, so a 10,000-cell
 * replace meant 10,000 appendRow calls and a guaranteed timeout.
 */
function logChanges_(changes) {
  try {
    if (!changes || changes.length === 0) {
      return [];
    }

    const auditSheet = getOrCreateSheet(AUDIT_LOG_SHEET_NAME);
    ensureAuditHeaders_(auditSheet);

    const timestamp = new Date();
    const user = Session.getActiveUser().getEmail(); // resolved once for the whole batch
    const batchId = timestamp.getTime();

    const rows = changes.map((changeData, index) => [
      timestamp,
      changeData.operation || 'Find & Replace',
      changeData.sheetName || '',
      changeData.range || '',
      changeData.pattern || '',
      changeData.replacement || '',
      changeData.originalValue || '',
      changeData.newValue || '',
      changeData.row || '',
      changeData.column || '',
      user,
      false, // Not undone
      `RF-${batchId}-${index}`
    ]);

    const startRow = Math.max(auditSheet.getLastRow(), 1) + 1;
    auditSheet.getRange(startRow, 1, rows.length, AUDIT_LOG_HEADERS.length).setValues(rows);

    return rows.map(row => row[AUDIT_COL_CHANGE_ID - 1]);

  } catch (error) {
    console.error('Error logging changes:', error);
    return [];
  }
}

function logChange(changeData) {
  const ids = logChanges_([changeData]);
  return ids.length > 0 ? ids[0] : null;
}

function getAuditLog(limit) {
  try {
    limit = limit || 100;

    const sheet = getOrCreateSheet(AUDIT_LOG_SHEET_NAME);
    const data = sheet.getDataRange().getValues();

    if (data.length <= 1) {
      return { success: true, logs: [] };
    }

    const headers = data[0];
    const rows = data.slice(1);

    // Take the MOST RECENT entries. Taking the first N and then sorting descending
    // made every recent operation invisible once the log exceeded the limit.
    const start = Math.max(0, rows.length - limit);

    const logs = rows.slice(start).map((row, index) => {
      const log = {};
      headers.forEach((header, colIndex) => {
        if (header) {
          log[String(header).toLowerCase().replace(/\s+/g, '')] = row[colIndex];
        }
      });

      // Sheet row of this entry: header row + offset within the data rows
      const sheetRow = start + index + 2;
      // Entries written before Change IDs existed are addressed by their sheet row
      log.changeid = log.changeid ? String(log.changeid) : `row:${sheetRow}`;

      return log;
    });

    // Sort by timestamp descending (most recent first)
    logs.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));

    return { success: true, logs: logs };

  } catch (error) {
    console.error('Error getting audit log:', error);
    return { success: false, message: 'Failed to get audit log: ' + error.message };
  }
}

/**
 * Finds the data-array index of an audit entry by its stable Change ID.
 * Returns -1 when no entry matches.
 */
function resolveAuditRow_(data, changeId) {
  if (changeId === null || changeId === undefined || changeId === '') {
    return -1;
  }

  const id = String(changeId);

  for (let i = 1; i < data.length; i++) {
    if (data[i][AUDIT_COL_CHANGE_ID - 1] && String(data[i][AUDIT_COL_CHANGE_ID - 1]) === id) {
      return i;
    }
  }

  const legacy = id.match(/^row:(\d+)$/);
  if (legacy) {
    const index = parseInt(legacy[1], 10) - 1; // data index = sheet row - 1
    if (index >= 1 && index < data.length) {
      return index;
    }
  }

  return -1;
}

/**
 * Undoes a single logged change. Takes the entry's stable Change ID — the sidebar
 * shows the log sorted by timestamp, so a display index did not identify a row.
 */
function undoChange(changeId) {
  try {
    const auditSheet = getOrCreateSheet(AUDIT_LOG_SHEET_NAME);
    const data = auditSheet.getDataRange().getValues();

    const rowIndex = resolveAuditRow_(data, changeId);
    if (rowIndex === -1) {
      return { success: false, message: 'Change not found in the audit log.' };
    }

    const changeRow = data[rowIndex];
    const sheetName = changeRow[2];
    const row = changeRow[8];
    const column = changeRow[9];
    const originalValue = changeRow[6];
    const isUndone = changeRow[AUDIT_COL_UNDONE - 1];

    if (isUndone === true || isUndone === 'TRUE') {
      return { success: false, message: 'Change has already been undone.' };
    }

    if (!row || !column) {
      return { success: false, message: 'Audit entry is missing the target cell.' };
    }

    // Apply the undo
    const targetSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (!targetSheet) {
      return { success: false, message: 'Target sheet not found.' };
    }

    targetSheet.getRange(row, column).setValue(originalValue);

    // Mark as undone
    auditSheet.getRange(rowIndex + 1, AUDIT_COL_UNDONE).setValue(true);

    return { success: true, message: 'Change undone successfully!' };

  } catch (error) {
    console.error('Error undoing change:', error);
    return { success: false, message: 'Failed to undo change: ' + error.message };
  }
}

/**
 * Undoes every change made by one operation, not one cell at a time.
 *
 * Audit entries carry an ID of the form RF-<batch>-<index>, so a whole run is
 * identified by its batch. Restoring is grouped per sheet and written with one
 * setValues per contiguous block, and the log rows are marked undone in a
 * single write.
 */
function undoBatch(batchId) {
  try {
    if (!batchId) return { success: false, message: 'No operation was selected.' };

    const auditSheet = getOrCreateSheet(AUDIT_LOG_SHEET_NAME);
    const lastRow = auditSheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'The audit log is empty.' };

    const data = auditSheet.getRange(1, 1, lastRow, AUDIT_LOG_HEADERS.length).getValues();
    const wanted = String(batchId);
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const undoneFlags = [];
    const bySheet = {};

    let restored = 0;
    let alreadyUndone = 0;
    let missingSheets = [];

    for (let i = 1; i < data.length; i++) {
      const id = String(data[i][AUDIT_COL_CHANGE_ID - 1] || '');
      const parts = id.split('-');
      const batch = parts.length >= 2 ? parts[0] + '-' + parts[1] : '';
      const isMatch = batch === wanted || id === wanted;
      const flag = data[i][AUDIT_COL_UNDONE - 1];
      const wasUndone = flag === true || flag === 'TRUE' || flag === 'true';

      if (!isMatch) {
        undoneFlags.push([flag]);
        continue;
      }
      if (wasUndone) {
        alreadyUndone++;
        undoneFlags.push([flag]);
        continue;
      }

      const sheetName = String(data[i][2] || '');
      const row = Number(data[i][8]);
      const column = Number(data[i][9]);
      if (!sheetName || !row || !column) {
        undoneFlags.push([flag]);
        continue;
      }

      if (!bySheet[sheetName]) bySheet[sheetName] = [];
      bySheet[sheetName].push({ row: row, column: column, value: data[i][6] });
      undoneFlags.push([true]);
      restored++;
    }

    if (restored === 0) {
      return {
        success: false,
        message: alreadyUndone > 0
          ? 'Every change in that operation has already been undone.'
          : 'No changes were found for that operation.'
      };
    }

    for (const sheetName in bySheet) {
      if (!Object.prototype.hasOwnProperty.call(bySheet, sheetName)) continue;
      const target = spreadsheet.getSheetByName(sheetName);
      if (!target) { missingSheets.push(sheetName); continue; }

      // Rebuild the affected rectangle once and write it in one call rather
      // than issuing a setValue per logged cell.
      const cells = bySheet[sheetName];
      let minRow = cells[0].row, maxRow = cells[0].row;
      let minColumn = cells[0].column, maxColumn = cells[0].column;

      for (let c = 1; c < cells.length; c++) {
        if (cells[c].row < minRow) minRow = cells[c].row;
        if (cells[c].row > maxRow) maxRow = cells[c].row;
        if (cells[c].column < minColumn) minColumn = cells[c].column;
        if (cells[c].column > maxColumn) maxColumn = cells[c].column;
      }

      const block = target.getRange(minRow, minColumn, maxRow - minRow + 1, maxColumn - minColumn + 1).getValues();
      for (let c = 0; c < cells.length; c++) {
        block[cells[c].row - minRow][cells[c].column - minColumn] = cells[c].value;
      }
      target.getRange(minRow, minColumn, block.length, block[0].length).setValues(block);
    }

    auditSheet.getRange(2, AUDIT_COL_UNDONE, undoneFlags.length, 1).setValues(undoneFlags);

    return {
      success: true,
      restored: restored,
      alreadyUndone: alreadyUndone,
      missingSheets: missingSheets,
      message: 'Restored ' + restored + ' cell value(s)' +
        (missingSheets.length ? '. These sheets no longer exist: ' + missingSheets.join(', ') : '.')
    };

  } catch (error) {
    console.error('Error undoing batch:', error);
    return { success: false, message: 'Failed to undo the operation: ' + error.message };
  }
}

function viewAuditLog() {
  const auditSheet = getOrCreateSheet(AUDIT_LOG_SHEET_NAME);
  auditSheet.showSheet();
  SpreadsheetApp.setActiveSheet(auditSheet);
}

function clearAuditLog() {
  const ui = SpreadsheetApp.getUi();
  const result = ui.alert('Clear Audit Log', 
    'Are you sure you want to clear all audit log entries? This action cannot be undone.', 
    ui.ButtonSet.YES_NO);
  
  if (result === ui.Button.YES) {
    try {
      const auditSheet = getOrCreateSheet(AUDIT_LOG_SHEET_NAME);
      
      if (auditSheet.getLastRow() > 1) {
        auditSheet.getRange(2, 1, auditSheet.getLastRow() - 1, auditSheet.getLastColumn()).clear();
      }
      
      ui.alert('Success', 'Audit log cleared successfully.', ui.ButtonSet.OK);
      
    } catch (error) {
      console.error('Error clearing audit log:', error);
      ui.alert('Error', 'Failed to clear audit log: ' + error.message, ui.ButtonSet.OK);
    }
  }
}

function getRegexCheatSheet() {
  return {
    success: true,
    categories: {
      'Character Classes': [
        { pattern: '.', description: 'Any character except newline' },
        { pattern: '\\d', description: 'Any digit (0-9)' },
        { pattern: '\\w', description: 'Any word character (letters, digits, underscore)' },
        { pattern: '\\s', description: 'Any whitespace character' },
        { pattern: '\\D', description: 'Any non-digit' },
        { pattern: '\\W', description: 'Any non-word character' },
        { pattern: '\\S', description: 'Any non-whitespace character' }
      ],
      'Anchors': [
        { pattern: '^', description: 'Start of line/string' },
        { pattern: '$', description: 'End of line/string' },
        { pattern: '\\b', description: 'Word boundary' },
        { pattern: '\\B', description: 'Non-word boundary' }
      ],
      'Quantifiers': [
        { pattern: '*', description: 'Zero or more times' },
        { pattern: '+', description: 'One or more times' },
        { pattern: '?', description: 'Zero or one time' },
        { pattern: '{n}', description: 'Exactly n times' },
        { pattern: '{n,}', description: 'n or more times' },
        { pattern: '{n,m}', description: 'Between n and m times' }
      ],
      'Groups and Ranges': [
        { pattern: '()', description: 'Capturing group' },
        { pattern: '(?:)', description: 'Non-capturing group' },
        { pattern: '[abc]', description: 'Any character in brackets' },
        { pattern: '[^abc]', description: 'Any character not in brackets' },
        { pattern: '[a-z]', description: 'Any character in range' },
        { pattern: '|', description: 'Alternation (OR)' }
      ],
      'Special Characters': [
        { pattern: '\\', description: 'Escape special character' },
        { pattern: '\\n', description: 'Newline' },
        { pattern: '\\t', description: 'Tab' },
        { pattern: '\\r', description: 'Carriage return' }
      ]
    }
  };
}

function getCommonPatterns() {
  return {
    success: true,
    patterns: [
      {
        name: 'Email Address',
        pattern: '\\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Z|a-z]{2,}\\b',
        description: 'Matches most email addresses',
        example: 'user@example.com'
      },
      {
        name: 'Phone Number (US)',
        pattern: '\\(?\\d{3}\\)?[-.\\ ]?\\d{3}[-.\\ ]?\\d{4}',
        description: 'Matches US phone numbers in various formats',
        example: '(555) 123-4567'
      },
      {
        name: 'URL',
        pattern: 'https?:\\/\\/(www\\.)?[-a-zA-Z0-9@:%._\\+~#=]{1,256}\\.[a-zA-Z0-9()]{1,6}\\b([-a-zA-Z0-9()@:%_\\+.~#?&//=]*)',
        description: 'Matches HTTP and HTTPS URLs',
        example: 'https://www.example.com'
      },
      {
        name: 'Date (MM/DD/YYYY)',
        pattern: '\\b(0?[1-9]|1[0-2])\\/(0?[1-9]|[12]\\d|3[01])\\/(19|20)\\d{2}\\b',
        description: 'Matches dates in MM/DD/YYYY format',
        example: '12/25/2023'
      },
      {
        name: 'Credit Card',
        pattern: '\\b\\d{4}[-\\s]?\\d{4}[-\\s]?\\d{4}[-\\s]?\\d{4}\\b',
        description: 'Matches credit card numbers',
        example: '1234 5678 9012 3456'
      },
      {
        name: 'IPv4 Address',
        pattern: '\\b(?:(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)\\.){3}(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)\\b',
        description: 'Matches IPv4 addresses',
        example: '192.168.1.1'
      },
      {
        name: 'Remove Extra Whitespace',
        pattern: '\\s+',
        description: 'Matches multiple whitespace characters',
        example: 'Replace with single space'
      },
      {
        name: 'Extract Numbers',
        pattern: '\\d+',
        description: 'Matches sequences of digits',
        example: '123'
      }
    ]
  };
}

function initializeSettings() {
  const properties = PropertiesService.getDocumentProperties();
  const defaultSettings = {
    'RF_AUTO_SAVE_PATTERNS': 'true',
    'RF_CONFIRM_BULK_OPERATIONS': 'true',
    'RF_MAX_PREVIEW_ITEMS': '20',
    'RF_ENABLE_AUDIT_LOG': 'true',
    'RF_DEFAULT_FLAGS': 'g',
    'RF_SYNTAX_HIGHLIGHTING': 'true'
  };
  
  Object.entries(defaultSettings).forEach(([key, value]) => {
    if (!properties.getProperty(key)) {
      properties.setProperty(key, value);
    }
  });
}

function getSettings() {
  const properties = PropertiesService.getDocumentProperties();
  return {
    autoSavePatterns: properties.getProperty('RF_AUTO_SAVE_PATTERNS') === 'true',
    confirmBulkOperations: properties.getProperty('RF_CONFIRM_BULK_OPERATIONS') === 'true',
    maxPreviewItems: parseInt(properties.getProperty('RF_MAX_PREVIEW_ITEMS')) || 20,
    enableAuditLog: properties.getProperty('RF_ENABLE_AUDIT_LOG') === 'true',
    defaultFlags: properties.getProperty('RF_DEFAULT_FLAGS') || 'g',
    syntaxHighlighting: properties.getProperty('RF_SYNTAX_HIGHLIGHTING') === 'true'
  };
}

function saveSettings(settings) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    
    properties.setProperties({
      'RF_AUTO_SAVE_PATTERNS': settings.autoSavePatterns ? 'true' : 'false',
      'RF_CONFIRM_BULK_OPERATIONS': settings.confirmBulkOperations ? 'true' : 'false',
      'RF_MAX_PREVIEW_ITEMS': (settings.maxPreviewItems || 20).toString(),
      'RF_ENABLE_AUDIT_LOG': settings.enableAuditLog ? 'true' : 'false',
      'RF_DEFAULT_FLAGS': settings.defaultFlags || 'g',
      'RF_SYNTAX_HIGHLIGHTING': settings.syntaxHighlighting ? 'true' : 'false'
    });
    
    return { success: true, message: 'Settings saved successfully!' };
    
  } catch (error) {
    console.error('Error saving settings:', error);
    return { success: false, message: 'Failed to save settings: ' + error.message };
  }
}

function getOrCreateSheet(sheetName) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }
  
  return sheet;
}

function getCurrentSelection() {
  try {
    const sheet = SpreadsheetApp.getActiveSheet();
    const range = sheet.getActiveRange();
    
    return {
      success: true,
      sheetName: sheet.getName(),
      range: range.getA1Notation(),
      numRows: range.getNumRows(),
      numCols: range.getNumColumns(),
      values: range.getValues().slice(0, 10) // Sample first 10 rows
    };
    
  } catch (error) {
    console.error('Error getting current selection:', error);
    return { success: false, message: 'Failed to get current selection: ' + error.message };
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}