/**
 * RegexFlow - Regular Expression Find and Replace System for Google Sheets
 * A comprehensive tool for performing complex text operations using regular expressions
 * Author: Isreal Oyarinde
 */

const AUDIT_LOG_SHEET_NAME = 'RegexFlow Audit Log';
const PATTERNS_SHEET_NAME = 'Saved Patterns';
const SETTINGS_SHEET_NAME = 'RegexFlow Settings';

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
      const auditHeaders = [
        'Timestamp', 'Operation', 'Sheet Name', 'Range', 'Pattern', 'Replacement', 
        'Original Value', 'New Value', 'Row', 'Column', 'User', 'Undone'
      ];
      
      auditSheet.getRange(1, 1, 1, auditHeaders.length).setValues([auditHeaders]);
      auditSheet.getRange(1, 1, 1, auditHeaders.length).setFontWeight('bold');
      auditSheet.getRange(1, 1, 1, auditHeaders.length).setBackground('#1a73e8');
      auditSheet.getRange(1, 1, 1, auditHeaders.length).setFontColor('white');
      auditSheet.setFrozenRows(1);
      
      // Hide the audit sheet
      auditSheet.hideSheet();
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

function performRegexOperation(operationData) {
  try {
    const pattern = operationData.pattern;
    const replacement = operationData.replacement || '';
    const flags = operationData.flags || 'g';
    const caseSensitive = operationData.caseSensitive !== false;
    const wholeWords = operationData.wholeWords || false;
    const targetRange = operationData.targetRange || 'selection';
    
    if (!pattern || pattern.trim() === '') {
      return { success: false, message: 'Pattern cannot be empty.' };
    }
    
    // Validate regex pattern
    try {
      new RegExp(pattern, flags);
    } catch (regexError) {
      return { success: false, message: 'Invalid regex pattern: ' + regexError.message };
    }
    
    const sheet = SpreadsheetApp.getActiveSheet();
    let range;
    
    // Determine target range
    if (targetRange === 'selection') {
      range = sheet.getActiveRange();
    } else if (targetRange === 'sheet') {
      range = sheet.getDataRange();
    } else if (targetRange === 'column') {
      const activeRange = sheet.getActiveRange();
      const column = activeRange.getColumn();
      range = sheet.getRange(1, column, sheet.getLastRow(), 1);
    } else if (typeof targetRange === 'string' && targetRange.includes(':')) {
      // Custom range like "A1:C10"
      range = sheet.getRange(targetRange);
    } else {
      range = sheet.getActiveRange();
    }
    
    if (!range) {
      return { success: false, message: 'No valid range selected.' };
    }
    
    const values = range.getValues();
    const newValues = [];
    const changes = [];
    
    let totalChanges = 0;
    let cellsProcessed = 0;
    
    // Build final regex with proper flags
    let finalFlags = flags;
    if (!caseSensitive && !finalFlags.includes('i')) {
      finalFlags += 'i';
    }
    
    let finalPattern = pattern;
    if (wholeWords) {
      finalPattern = `\\b${pattern}\\b`;
    }
    
    const regex = new RegExp(finalPattern, finalFlags);
    
    for (let row = 0; row < values.length; row++) {
      const newRow = [];
      
      for (let col = 0; col < values[row].length; col++) {
        const originalValue = values[row][col];
        const originalString = originalValue.toString();
        cellsProcessed++;
        
        let newValue = originalString;
        if (originalString.match(regex)) {
          newValue = originalString.replace(regex, replacement);
          
          if (newValue !== originalString) {
            totalChanges++;
            
            // Log the change
            logChange({
              operation: 'Find & Replace',
              sheetName: sheet.getName(),
              range: range.getA1Notation(),
              pattern: finalPattern,
              replacement: replacement,
              originalValue: originalString,
              newValue: newValue,
              row: range.getRow() + row,
              column: range.getColumn() + col,
              flags: finalFlags
            });
            
            changes.push({
              row: row,
              col: col,
              originalValue: originalString,
              newValue: newValue,
              cellAddress: `${String.fromCharCode(65 + range.getColumn() + col - 1)}${range.getRow() + row}`
            });
          }
        }
        
        // Preserve original data type if possible
        if (typeof originalValue === 'number' && !isNaN(parseFloat(newValue))) {
          newRow.push(parseFloat(newValue));
        } else if (originalValue instanceof Date) {
          newRow.push(originalValue); // Don't modify dates unless specifically needed
        } else {
          newRow.push(newValue);
        }
      }
      
      newValues.push(newRow);
    }
    
    // Apply changes if any were made
    if (totalChanges > 0) {
      range.setValues(newValues);
      
      // Update pattern usage if it's a saved pattern
      updatePatternUsage(pattern, replacement);
    }
    
    return {
      success: true,
      message: `Operation completed: ${totalChanges} change(s) made in ${cellsProcessed} cell(s)`,
      totalChanges: totalChanges,
      cellsProcessed: cellsProcessed,
      changes: changes.slice(0, 50) // Limit preview to 50 changes
    };
    
  } catch (error) {
    console.error('Error performing regex operation:', error);
    return { success: false, message: 'Failed to perform operation: ' + error.message };
  }
}

function previewRegexOperation(operationData) {
  try {
    const pattern = operationData.pattern;
    const replacement = operationData.replacement || '';
    const flags = operationData.flags || 'g';
    const caseSensitive = operationData.caseSensitive !== false;
    const wholeWords = operationData.wholeWords || false;
    const targetRange = operationData.targetRange || 'selection';
    const previewLimit = 20; // Limit preview to first 20 matches
    
    if (!pattern || pattern.trim() === '') {
      return { success: false, message: 'Pattern cannot be empty.' };
    }
    
    // Validate regex pattern
    try {
      new RegExp(pattern, flags);
    } catch (regexError) {
      return { success: false, message: 'Invalid regex pattern: ' + regexError.message };
    }
    
    const sheet = SpreadsheetApp.getActiveSheet();
    let range;
    
    // Determine target range (same logic as performRegexOperation)
    if (targetRange === 'selection') {
      range = sheet.getActiveRange();
    } else if (targetRange === 'sheet') {
      range = sheet.getDataRange();
    } else if (targetRange === 'column') {
      const activeRange = sheet.getActiveRange();
      const column = activeRange.getColumn();
      range = sheet.getRange(1, column, sheet.getLastRow(), 1);
    } else if (typeof targetRange === 'string' && targetRange.includes(':')) {
      range = sheet.getRange(targetRange);
    } else {
      range = sheet.getActiveRange();
    }
    
    const values = range.getValues();
    const previews = [];
    
    // Build final regex
    let finalFlags = flags;
    if (!caseSensitive && !finalFlags.includes('i')) {
      finalFlags += 'i';
    }
    
    let finalPattern = pattern;
    if (wholeWords) {
      finalPattern = `\\b${pattern}\\b`;
    }
    
    const regex = new RegExp(finalPattern, finalFlags);
    
    let previewCount = 0;
    
    for (let row = 0; row < values.length && previewCount < previewLimit; row++) {
      for (let col = 0; col < values[row].length && previewCount < previewLimit; col++) {
        const originalValue = values[row][col].toString();
        
        if (originalValue.match(regex)) {
          const newValue = originalValue.replace(regex, replacement);
          
          if (newValue !== originalValue) {
            previews.push({
              cellAddress: `${String.fromCharCode(65 + range.getColumn() + col - 1)}${range.getRow() + row}`,
              originalValue: originalValue,
              newValue: newValue,
              row: range.getRow() + row,
              col: range.getColumn() + col
            });
            
            previewCount++;
          }
        }
      }
    }
    
    // Count total matches without replacement
    let totalMatches = 0;
    for (let row = 0; row < values.length; row++) {
      for (let col = 0; col < values[row].length; col++) {
        const value = values[row][col].toString();
        const matches = value.match(regex);
        if (matches) {
          totalMatches += matches.length;
        }
      }
    }
    
    return {
      success: true,
      previews: previews,
      totalMatches: totalMatches,
      previewLimit: previewLimit,
      hasMoreMatches: totalMatches > previewLimit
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

function logChange(changeData) {
  try {
    const auditSheet = getOrCreateSheet(AUDIT_LOG_SHEET_NAME);
    
    const newRow = [
      new Date(),
      changeData.operation || 'Find & Replace',
      changeData.sheetName || '',
      changeData.range || '',
      changeData.pattern || '',
      changeData.replacement || '',
      changeData.originalValue || '',
      changeData.newValue || '',
      changeData.row || '',
      changeData.column || '',
      Session.getActiveUser().getEmail(),
      false // Not undone
    ];
    
    auditSheet.appendRow(newRow);
    
  } catch (error) {
    console.error('Error logging change:', error);
  }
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
    const logs = data.slice(1, limit + 1).map(row => {
      const log = {};
      headers.forEach((header, index) => {
        log[header.toLowerCase().replace(/\s+/g, '')] = row[index];
      });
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

function undoChange(changeIndex) {
  try {
    const auditSheet = getOrCreateSheet(AUDIT_LOG_SHEET_NAME);
    const data = auditSheet.getDataRange().getValues();
    
    if (changeIndex < 1 || changeIndex >= data.length) {
      return { success: false, message: 'Invalid change index.' };
    }
    
    const changeRow = data[changeIndex];
    const sheetName = changeRow[2];
    const row = changeRow[8];
    const column = changeRow[9];
    const originalValue = changeRow[6];
    const isUndone = changeRow[11];
    
    if (isUndone) {
      return { success: false, message: 'Change has already been undone.' };
    }
    
    // Apply the undo
    const targetSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (!targetSheet) {
      return { success: false, message: 'Target sheet not found.' };
    }
    
    targetSheet.getRange(row, column).setValue(originalValue);
    
    // Mark as undone
    auditSheet.getRange(changeIndex + 1, 12).setValue(true);
    
    return { success: true, message: 'Change undone successfully!' };
    
  } catch (error) {
    console.error('Error undoing change:', error);
    return { success: false, message: 'Failed to undo change: ' + error.message };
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