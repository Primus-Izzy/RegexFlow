// Unit tests for RegexFlow's server code, run in the Apps Script mock (tools/gas-mock).
// Sidebar calls go through rt.callFromClient, which behaves like google.script.run (JSON in,
// null out when the result contains a Date). Covers the January review's fixes and the features of
// the owner's August 2026 version (every-sheet runs, named groups, the pattern library, change IDs,
// Undo last run, automatic pattern saving).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime, isDate } from '../tools/gas-mock/index.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const day = (y, m, d) => new Date(Date.UTC(y, m - 1, d, 12));
const AUDIT = 'RegexFlow Audit Log';
const PATTERNS = 'Saved Patterns';
const PHONE = '^\\(?(\\d{3})\\)?[-.\\s]?(\\d{3})[-.\\s]?(\\d{4})$';
const EMAIL = '[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}';

function contacts(options = {}) {
  const rt = createAddonRuntime(SRC, {
    spreadsheet: {
      name: 'Customer list',
      sheets: {
        Contacts: [
          ['Name', 'Phone', 'Email', 'Joined', 'ZIP', 'Name length'],
          ['  Ann   Lee ', '555.123.4567', 'ann@example.com', day(2024, 6, 15), "'02134", '=LEN(A2)'],
          ['Bob <b>Smith</b>', 5551239876, 'bob(at)example', day(2024, 7, 1), "'10001", '=LEN(A3)'],
          ['', '', '', '', '', ''],
          ["Cara O'Neil", '(555) 222-3333', 'cara@test.org', day(2024, 8, 9), "'00501", '=LEN(A5)'],
        ],
        Notes: [['Note'], ['Call 555-0100 about order 66'], ['Paid $12.50 on 6/15/2024']],
        Empty: [],
      },
    },
    selection: 'Contacts!B1:B5',
    ...options,
  });
  rt.open('FULL');
  return rt;
}

/** Runs an operation like the sidebar does, already confirmed. */
const run = (rt, request) =>
  rt.callFromClient('performRegexOperation', { mode: 'replace', flags: 'g', target: 'selection', skipHeader: true, confirmed: true, ...request });
const preview = (rt, request) => rt.callFromClient('previewRegexOperation', { mode: 'replace', flags: 'g', target: 'selection', skipHeader: true, ...request });
const column = (rt, sheet, index) => rt.values(sheet).map(row => row[index]);
const plain = value => JSON.parse(JSON.stringify(value));
const auditRows = rt => (rt.sheetNames().includes(AUDIT) ? rt.values(AUDIT).slice(1) : []);
const operationOf = changeId => String(changeId).replace(/-\d+$/, '');
const SETTINGS = { autoSavePatterns: false, confirmBulkOperations: true, maxPreviewItems: 20, enableAuditLog: true, defaultFlags: 'g', syntaxHighlighting: true, skipHeaderRow: true, maxLogEntries: 10000 };

test('the menu opens the sidebar and Settings; Initialize adds the sheets and sample patterns without touching data', () => {
  const rt = contacts();
  assert.deepEqual(rt.menuItems().map(item => item.functionName), ['openSidebar', 'initializeRegexFlow', 'viewAuditLog', 'clearAuditLog', 'openSettings']);
  rt.call('openSidebar');
  assert.equal(rt.lastUi().type, 'sidebar');
  assert.equal(rt.lastUi().file, 'Sidebar');
  rt.call('openSettings');
  assert.deepEqual([rt.lastUi().type, rt.lastUi().file, rt.lastUi().title], ['modal', 'Settings', 'RegexFlow Settings']);

  rt.call('initializeRegexFlow');
  assert.ok(rt.sheetNames().includes(PATTERNS) && rt.sheetNames().includes(AUDIT));
  assert.equal(rt.eval(`SpreadsheetApp.getActive().getSheetByName('${AUDIT}').isSheetHidden()`), true);
  assert.deepEqual(rt.values(PATTERNS)[0], ['Pattern Name', 'Regex Pattern', 'Replacement', 'Flags', 'Description', 'Category', 'Usage Count', 'Created Date', 'Last Used']);
  assert.equal(rt.values(AUDIT)[0].length, 14);
  assert.equal(rt.callFromClient('getCurrentSelection').sheetName, 'Contacts', 'the user stays on their sheet');
  assert.match(rt.state.alerts.at(-1).prompt, /7 sample patterns were added/);
  assert.ok(!rt.sheetNames().includes('RegexFlow Settings'), 'no unused settings sheet (versions before 1.1 created one)');
  assert.equal(rt.state.properties.document.get('RF_AUTO_SAVE_PATTERNS'), 'true', 'Initialize stores the default settings');
  assert.equal(rt.state.properties.document.get('RF_DEFAULT_FLAGS'), 'g');

  // Every sample pattern compiles, is accepted by the backtracking check and does something.
  const samples = rt.callFromClient('getSavedPatterns').patterns;
  assert.equal(samples.length, 7);
  for (const sample of samples) assert.equal(rt.callFromClient('testRegexPattern', sample.pattern, 'x', sample.replacement, sample.flags).success, true, sample.name);
  assert.ok(samples.every(sample => sample.replacement !== '$&'), 'no sample replaces a match with itself');

  // Re-running keeps the user's patterns and does not add the samples twice.
  assert.equal(rt.callFromClient('savePattern', { name: 'Order numbers', pattern: 'order (\\d+)', flags: 'gi', category: 'Extraction' }).success, true);
  rt.call('initializeRegexFlow');
  const names = rt.callFromClient('getSavedPatterns').patterns.map(pattern => pattern.name);
  assert.equal(names.length, 8);
  assert.ok(names.includes('Order numbers'));
  assert.match(rt.state.alerts.at(-1).prompt, /kept as they are/);
  assert.deepEqual(column(rt, 'Contacts', 1), ['Phone', '555.123.4567', 5551239876, '', '(555) 222-3333']);
});

test('Replace reuses capture groups and leaves headers, blanks, formulas, dates and leading zeros intact', () => {
  const rt = contacts();
  const result = run(rt, { pattern: PHONE, replacement: '($1) $2-$3', flags: '' });
  assert.equal(result.success, true);
  assert.equal(result.changeCount, 2);
  assert.match(result.message, /Replaced text in 2 cells in Contacts!B2:B5/);
  assert.deepEqual(column(rt, 'Contacts', 1), ['Phone', '(555) 123-4567', '(555) 123-9876', '', '(555) 222-3333']);

  rt.select('Contacts!A1');
  const wide = run(rt, { pattern: '2024|1', replacement: 'X', target: 'sheet' });
  assert.equal(wide.success, true);
  assert.equal(wide.skippedCells, 6, 'three dates and three formula results (12, 16, 11) contain a match');
  assert.match(wide.message, /6 matching cells hold a formula, date, time or checkbox and are left unchanged/);
  assert.deepEqual(rt.formulas('Contacts').map(f => f.formula), ['=LEN(A2)', '=LEN(A3)', '=LEN(A5)']);
  assert.ok(column(rt, 'Contacts', 3).slice(1).filter(v => v !== '').every(isDate), 'dates stay dates');
  assert.deepEqual(column(rt, 'Contacts', 4), ['ZIP', '02X34', 'X000X', '', '0050X'], 'text with leading zeros stays text');
  assert.equal(rt.values('Contacts')[0][0], 'Name', 'the header row is skipped');
});

test('results that look like formulas stay text, numbers stay numbers, and replacement tokens work', () => {
  const rt = createAddonRuntime(SRC, {
    spreadsheet: { name: 'Prices', sheets: { Prices: [['Item', 'Price'], ['Tea', 'USD 4'], ['Cake', 'cost: 12.50'], ['Code', 'ref 007'], ['Total', 1250]] } },
    selection: 'Prices!B1:B5',
  });
  rt.open('FULL');
  run(rt, { pattern: 'USD (\\d+)', replacement: '$$$1' });
  run(rt, { pattern: '^cost: ', replacement: '' });
  run(rt, { pattern: '^ref ', replacement: '' });
  run(rt, { pattern: '0$', replacement: '0 total' });
  assert.deepEqual(column(rt, 'Prices', 1), ['Price', '$4', 12.5, '007', '1250 total']);

  run(rt, { pattern: '^\\$(\\d)$', replacement: '=SUM($1)' });
  assert.deepEqual(rt.formulas('Prices'), [], 'no formula is created from cell text');
  assert.equal(rt.values('Prices')[1][1], '=SUM(4)');
});

test('flags change how matching works and mistakes get friendly messages', () => {
  const rt = createAddonRuntime(SRC, {
    spreadsheet: { name: 'Text', sheets: { Text: [['a-b-c'], ['HELLO hello'], ['line one\nline two'], ['start\nend']] } },
    selection: 'Text!A1',
  });
  rt.open('FULL');
  run(rt, { pattern: '-', replacement: '+', flags: '', skipHeader: false });
  rt.select('Text!A2');
  run(rt, { pattern: 'hello', replacement: 'hi', flags: 'gi', skipHeader: false });
  rt.select('Text!A3');
  run(rt, { pattern: '^', replacement: '> ', flags: 'gm', skipHeader: false });
  rt.select('Text!A4');
  run(rt, { pattern: 'start.end', replacement: 'joined', flags: 's', skipHeader: false });
  assert.deepEqual(column(rt, 'Text', 0), ['a+b-c', 'hi hi', '> line one\n> line two', 'joined']);

  rt.select('Text!A1:A4');
  const before = rt.values('Text');
  const cases = [
    ['(abc', 'g', /Invalid pattern: a \( has no matching \)/],
    ['*abc', 'g', /nothing before it to repeat/],
    ['[a-', 'g', /a \[ has no matching \]/],
    ['abc\\', 'g', /ends with a single \\/],
    ['a{3,1}', 'g', /first number must not be larger/],
    ['abc', 'gx', /Unknown flag "x"/],
    ['', 'g', /Enter a regular expression/],
  ];
  for (const [pattern, flags, message] of cases) {
    const result = run(rt, { pattern, replacement: 'z', flags });
    assert.equal(result.success, false, pattern);
    assert.match(result.message, message);
  }
  assert.deepEqual(rt.values('Text'), before);
  assert.match(preview(rt, { pattern: 'x*', replacement: '' }).warnings[0], /matches empty text/);
  assert.match(preview(rt, { pattern: '(a)-b', replacement: '$2' }).warnings[0], /\$2 is inserted as written because the pattern has only 1 group/);
});

test('Preview shows exactly what Replace will change, and Replace asks first unless turned off', () => {
  const rows = [['Item']].concat(Array.from({ length: 12 }, (_, i) => [`item ${i + 1}`]));
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'List', sheets: { List: rows } }, selection: 'List!A:A', uiResponses: { alert: ['NO', 'YES'] } });
  rt.open('FULL');
  assert.equal(rt.callFromClient('saveSettings', { ...SETTINGS, maxPreviewItems: 5 }).success, true);

  const shown = preview(rt, { pattern: 'item (\\d+)', replacement: 'Item #$1' });
  assert.equal(shown.changeCount, 12);
  assert.equal(shown.items.length, 5);
  assert.equal(shown.moreItems, 7);
  assert.equal(shown.rangeLabel, 'List!A2:A13', 'a whole-column selection only covers the filled rows');
  assert.deepEqual(rt.values('List'), rows, 'preview changes nothing');

  const asked = rt.callFromClient('performRegexOperation', { ...shown.request, confirmInSidebar: true });
  assert.equal(asked.needsConfirmation, true);
  assert.deepEqual(rt.values('List'), rows);
  assert.equal(rt.state.alerts.length, 0, 'the sidebar confirms on its own, no message box');

  const done = rt.callFromClient('performRegexOperation', { ...asked.request, confirmed: true });
  assert.equal(done.applied, true);
  const values = column(rt, 'List', 0);
  for (const item of shown.items) assert.equal(values[Number(item.cell.slice(1)) - 1], item.after);
  assert.equal(values[12], 'Item #12');

  // The earlier request form (targetRange, no sidebar confirmation) is confirmed with a Yes/No message.
  const legacy = { pattern: 'Item #', replacement: 'Item ', flags: 'g', targetRange: 'A2:A13' };
  const declined = rt.callFromClient('performRegexOperation', legacy);
  assert.deepEqual([declined.success, declined.cancelled, declined.message], [false, true, 'Cancelled. No data was changed.']);
  assert.match(rt.state.alerts.at(-1).prompt, /Replace the text in 12 cells in List!A2:A13\?/);
  assert.equal(column(rt, 'List', 0)[1], 'Item #1');
  assert.equal(rt.callFromClient('performRegexOperation', legacy).applied, true);
  assert.equal(column(rt, 'List', 0)[1], 'Item 1');

  rt.callFromClient('saveSettings', { ...SETTINGS, confirmBulkOperations: false });
  const direct = rt.callFromClient('performRegexOperation', { mode: 'replace', pattern: '(\\d+)$', replacement: 'no. $1', flags: 'g', target: 'selection', skipHeader: true, confirmInSidebar: true });
  assert.equal(direct.applied, true);
  assert.equal(column(rt, 'List', 0)[1], 'Item no. 1');
});

test('targets: column, whole sheet and typed ranges, with clear messages for bad or empty ranges', () => {
  const rt = contacts({ selection: 'Contacts!C3' });
  assert.equal(preview(rt, { target: 'column', pattern: '@', replacement: ' at ' }).rangeLabel, 'Contacts!C2:C5');
  assert.equal(preview(rt, { target: 'sheet', pattern: 'x', replacement: 'y' }).rangeLabel, 'Contacts!A2:F5');

  const other = run(rt, { target: 'range', rangeA1: 'Notes!A:A', pattern: '\\border (\\d+)', replacement: 'order #$1' });
  assert.equal(other.changeCount, 1);
  assert.equal(rt.values('Notes')[1][0], 'Call 555-0100 about order #66');

  assert.match(preview(rt, { target: 'range', rangeA1: 'not a range', pattern: 'x' }).message, /"not a range" is not a valid range/);
  assert.match(preview(rt, { target: 'range', rangeA1: '', pattern: 'x' }).message, /Enter the range to use/);
  const empty = preview(rt, { target: 'range', rangeA1: 'Q1:Q9', pattern: 'x' });
  assert.equal(empty.success, true);
  assert.match(empty.message, /There is no data in Contacts!Q1:Q9/);
  rt.select('Empty!A1');
  assert.match(preview(rt, { target: 'column', pattern: 'x' }).message, /There is no data/);

  rt.call('viewAuditLog');
  assert.equal(rt.callFromClient('getCurrentSelection').isAuditLog, true);
  const refused = run(rt, { pattern: 'x', replacement: 'y' });
  assert.equal(refused.success, false);
  assert.match(refused.message, /does not change its own audit log/);
});

test('Extract copies matches to a new column next to the range without overwriting anything', () => {
  const rt = contacts({ selection: 'Contacts!C1:C5' });
  const result = run(rt, { mode: 'extract', pattern: '@([A-Za-z0-9.-]+\\.[A-Za-z]{2,})', replacement: '$1', flags: '' });
  assert.equal(result.applied, true);
  assert.equal(result.outputRange, 'Contacts!D1:D5');
  assert.match(result.message, /Extracted matches from 2 cells into a new column D/);
  assert.deepEqual(rt.values('Contacts').map(row => row.slice(2, 5).map(v => (isDate(v) ? 'date' : v))), [
    ['Email', 'Email (extracted)', 'Joined'],
    ['ann@example.com', 'example.com', 'date'],
    ['bob(at)example', '', 'date'],
    ['', '', ''],
    ['cara@test.org', 'test.org', 'date'],
  ]);
  assert.deepEqual(rt.formulas('Contacts').map(f => f.col), [7, 7, 7], 'the formulas moved right with their column');

  rt.select('Notes!A2:A3');
  run(rt, { mode: 'extract', pattern: '\\d+(?:\\.\\d+)?', flags: 'g', skipHeader: false });
  assert.deepEqual(rt.values('Notes').slice(1).map(row => row[1]), ['555, 0100, 66', '12.50, 6, 15, 2024']);
  rt.select('Notes!A3');
  run(rt, { mode: 'extract', pattern: '\\$(\\d+\\.\\d+)', replacement: '$1', flags: '', skipHeader: false });
  assert.equal(rt.values('Notes')[2][1], 12.5, 'a single extracted number becomes a number');

  const none = run(rt, { mode: 'extract', pattern: 'zzz', target: 'sheet' });
  assert.match(none.message, /nothing to extract/);
  assert.equal(rt.values('Notes')[0].length, 3, 'no column is inserted when nothing matches');
});

test('Validate lists the cells that do not match and highlights them; fixed cells lose the highlight', () => {
  const rt = contacts({ selection: 'Contacts!C1:C5' });
  const checked = preview(rt, { mode: 'validate', pattern: EMAIL, flags: '', wholeCell: true });
  assert.equal(checked.validCount, 2);
  assert.equal(checked.invalidCount, 1);
  assert.deepEqual(checked.items, [{ cell: 'C3', before: 'bob(at)example' }]);
  assert.match(checked.message, /1 of 3 filled cells in Contacts!C2:C5 do not match the pattern as a whole/);

  const highlighted = run(rt, { ...checked.request });
  assert.equal(highlighted.applied, true);
  const backgrounds = () => plain(rt.eval(`SpreadsheetApp.getActive().getSheetByName('Contacts').getRange('C2:C5').getBackgrounds()`)).map(row => row[0]);
  assert.deepEqual(backgrounds(), ['#ffffff', '#f4c7c3', '#ffffff', '#ffffff']);

  rt.setValues('Contacts', [[], [], ['Bob <b>Smith</b>', 5551239876, 'bob@example.com']]);
  const again = run(rt, { ...checked.request });
  assert.match(again.message, /Nothing to highlight.*Removed the highlight from 1 cell/);
  assert.deepEqual(backgrounds(), ['#ffffff', '#ffffff', '#ffffff', '#ffffff']);

  rt.select('Notes!A2:A3');
  const anywhere = preview(rt, { mode: 'validate', pattern: '\\d{3}-\\d{4}', wholeCell: false, skipHeader: false });
  assert.deepEqual([anywhere.validCount, anywhere.invalidCount], [1, 1]);
});

test('patterns that can backtrack for minutes are refused; safe and built-in patterns are accepted', () => {
  const rt = contacts();
  const risky = ['(a+)+$', '(\\w+\\s?)*$', '(a|aa)+', '(.*a){11}', '(x+x+)+y', '^(([a-z])+.)+[A-Z]([a-z])+$', '(\\s*,\\s*)+$', '(\\d|\\w)+', '((ab)+)+'];
  for (const pattern of risky) {
    const result = preview(rt, { pattern, replacement: '' });
    assert.equal(result.success, false, pattern);
    assert.match(result.message, /catastrophic backtracking/);
    assert.equal(rt.callFromClient('testRegexPattern', pattern, 'aaaa', '', 'g').success, false);
  }
  assert.equal(rt.callFromClient('savePattern', { name: 'Slow', pattern: '(a+)+$' }).success, false);

  const safe = ['(\\d+,)*\\d+', '([a-z]+\\.)+[a-z]{2,}', '(\\s+\\w+)*', '(<[^>]*>)*', '(\\d{1,3}(,\\d{3})*)', '([A-Z][a-z]*\\s?)+', '"((?:[^"\\\\]|\\\\.)*)"'];
  for (const pattern of safe) assert.equal(preview(rt, { pattern, replacement: '' }).success, true, pattern);
  for (const common of rt.callFromClient('getCommonPatterns').patterns) {
    assert.equal(preview(rt, { mode: common.mode, pattern: common.pattern, replacement: common.replacement, flags: common.flags }).success, true, common.name);
  }
  // The owner's pattern library: every entry is accepted and matches its own example.
  const library = rt.callFromClient('getInternationalPatterns');
  assert.equal(library.patterns.length, 26);
  for (const entry of library.patterns) {
    const tested = rt.callFromClient('testRegexPattern', entry.pattern, entry.example, '', 'g');
    assert.equal(tested.success, true, entry.name + ': ' + tested.message);
    assert.equal(tested.matches[0].match, entry.example, entry.name);
  }
  assert.ok(library.patterns.some(entry => entry.country === 'Nigeria') && library.patterns.some(entry => entry.scope === 'international'));
});

test('a scan that would run into the Apps Script time limit stops with nothing changed', () => {
  const rows = [['Code']].concat(Array.from({ length: 40 }, (_, i) => [`code-${i}`]));
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'Big', sheets: { Codes: rows } }, selection: 'Codes!A1:A41' });
  rt.open('FULL');
  rt.eval('globalThis.__realNow = Date.now; Date.now = (() => { let t = 0; return () => (t += 30000); })();');
  try {
    const result = run(rt, { pattern: 'code-', replacement: 'C' });
    assert.equal(result.success, false);
    assert.match(result.message, /^Stopped after \d+ cells: .*nothing was changed/);
  } finally {
    rt.eval('Date.now = globalThis.__realNow;');
  }
  assert.deepEqual(rt.values('Codes'), rows);
  assert.deepEqual(auditRows(rt), []);
});

test('the regex tester reports every match with numbered and named groups and the replaced text', () => {
  const rt = contacts();
  const text = 'Mail <b>ann@example.com</b> & bob@test.com';
  const result = rt.callFromClient('testRegexPattern', '(?<user>\\w+)@(\\w+)\\.com', text, '$<user> at $2', 'g');
  assert.equal(result.success, true);
  assert.equal(result.matchCount, 2);
  assert.deepEqual(result.matches.map(m => [m.match, m.index, m.length, m.groups]), [
    ['ann@example.com', 8, 15, ['ann', 'example']],
    ['bob@test.com', 30, 12, ['bob', 'test']],
  ]);
  assert.deepEqual(result.matches[0].named, [{ name: 'user', value: 'ann' }]);
  assert.equal(result.replacedText, 'Mail <b>ann at example</b> & bob at test');

  const first = rt.callFromClient('testRegexPattern', '(\\w+)@(\\w+)\\.com', text, '[$1]', 'i');
  assert.equal(first.matchCount, 2, 'matches are counted, not groups');
  assert.equal(first.replacesAll, false);
  assert.equal(first.replacedText, 'Mail <b>[ann]</b> & bob@test.com', 'without g only the first match is replaced');

  const optional = rt.callFromClient('testRegexPattern', 'colou?r(s)?', 'color colours', '', 'g');
  assert.deepEqual(optional.matches.map(m => m.groups), [[null], ['s']]);
  const boundaries = rt.callFromClient('testRegexPattern', '\\b', 'a b', '|', 'g');
  assert.equal(boundaries.matchCount, 4, 'zero-length matches are counted once each');
  assert.equal(boundaries.replacedText, '|a| |b|');
  assert.equal(rt.callFromClient('testRegexPattern', 'x*', 'abc', '', 'g').matchesEmpty, true);
});

test('saved patterns: no sheet until the first save, text stays text, editing and deleting work', () => {
  const rt = contacts();
  const none = rt.callFromClient('getSavedPatterns');
  assert.deepEqual([none.success, none.patterns, none.sheetExists], [true, [], false]);
  assert.ok(!rt.sheetNames().includes(PATTERNS), 'opening the Patterns tab creates no sheet');

  const saved = rt.callFromClient('savePattern', { name: '=Totals', pattern: '-\\d+', replacement: '=$1', description: '+ negative numbers', flags: 'g', category: 'Cleaning' });
  assert.equal(saved.success, true, saved.message);
  assert.deepEqual(rt.formulas(PATTERNS), []);
  assert.deepEqual(rt.values(PATTERNS)[1].slice(0, 7), ['=Totals', '-\\d+', '=$1', 'g', '+ negative numbers', 'Cleaning', 0]);
  assert.equal(rt.callFromClient('getCurrentSelection').sheetName, 'Contacts', 'saving does not switch sheets');

  const listed = rt.callFromClient('getSavedPatterns');
  assert.notEqual(listed, null, 'the list reaches the sidebar (no Date objects)');
  assert.match(listed.patterns[0].createdDate, /^[A-Z][a-z]{2} \d{1,2}, \d{4} \d{2}:\d{2}$/);

  assert.match(rt.callFromClient('savePattern', { name: '=totals', pattern: 'x' }).message, /already exists/);
  assert.match(rt.callFromClient('savePattern', { name: 'Broken', pattern: '(x' }).message, /Invalid pattern/);
  assert.match(rt.callFromClient('savePattern', { name: '  ', pattern: 'x' }).message, /Give the pattern a name/);
  assert.match(rt.callFromClient('savePattern', { name: 'Flags', pattern: 'x', flags: 'q' }).message, /Unknown flag/);

  rt.callFromClient('savePattern', { name: "Bob's <script>", pattern: 'b', category: 'Nonsense' });
  let patterns = rt.callFromClient('getSavedPatterns').patterns;
  assert.equal(patterns[1].category, 'Custom');
  const updated = rt.callFromClient('updatePattern', '=Totals', patterns[0].row, { name: 'Negative numbers', pattern: '-(\\d+)', replacement: '($1)', flags: 'g', category: 'Formatting' });
  assert.equal(updated.success, true, updated.message);
  patterns = rt.callFromClient('getSavedPatterns').patterns;
  assert.deepEqual([patterns[0].name, patterns[0].pattern, patterns[0].replacement, patterns[0].category], ['Negative numbers', '-(\\d+)', '($1)', 'Formatting']);

  rt.select('Notes!A2:A3');
  run(rt, { pattern: '-(\\d+)', replacement: '($1)', skipHeader: false });
  assert.equal(rt.callFromClient('getSavedPatterns').patterns[0].usageCount, 1, 'applying a saved pattern counts as a use');

  // "Automatically save used patterns" (on by default) adds a used pattern once, to the existing sheet.
  const auto = run(rt, { pattern: 'order (\\d+)', replacement: 'order #$1', skipHeader: false });
  assert.match(auto.message, /saved as "Auto: order \(\\d\+\)"/);
  run(rt, { pattern: 'order (\\d+)', replacement: 'order #$1', skipHeader: false });
  const autoSaved = rt.callFromClient('getSavedPatterns').patterns.filter(p => p.name.startsWith('Auto:'));
  assert.deepEqual(autoSaved.map(p => [p.name, p.replacement, p.category]), [['Auto: order (\\d+)', 'order #$1', 'Custom']]);
  rt.callFromClient('saveSettings', { ...SETTINGS, autoSavePatterns: false, confirmBulkOperations: false });
  run(rt, { pattern: 'Paid', replacement: 'paid', skipHeader: false });
  assert.equal(rt.callFromClient('getSavedPatterns').patterns.length, 3, 'nothing is added when automatic saving is off');
  const fresh = contacts();
  run(fresh, { pattern: PHONE, replacement: '($1) $2-$3', flags: '' });
  assert.ok(!fresh.sheetNames().includes(PATTERNS), 'automatic saving never creates the Saved Patterns sheet');

  // Delete by name even when the row number is stale.
  assert.equal(rt.callFromClient('deletePattern', "Bob's <script>", 99).success, true);
  assert.deepEqual(rt.callFromClient('getSavedPatterns').patterns.map(p => p.name), ['Negative numbers', 'Auto: order (\\d+)']);
  assert.match(rt.callFromClient('deletePattern', 'Missing', 2).message, /no longer in the Saved Patterns sheet/);
});

test('cells that Sheets refuses to change (protected ranges) are reported, and the rest stays undoable', () => {
  const rt = createAddonRuntime(SRC, {
    spreadsheet: { name: 'Shared', sheets: { Phones: [['Phone'], ['555.123.4567'], [5551239876], ['555.222.3333']] } },
    selection: 'Phones!A1:A4',
  });
  rt.open('FULL');
  // The mock does not enforce protections, so make writes to protected cells fail like Sheets does.
  const protectedCells = new Set(['A4']);
  const proto = rt.sheetsService.MockRange.prototype;
  const setValues = proto.setValues;
  proto.setValues = function (values) {
    for (let r = 0; r < this._numRows; r++) {
      if (this._sheet._name === 'Phones' && protectedCells.has('A' + (this._row + r))) {
        throw new Error('You are trying to edit a protected cell or object. Please contact the spreadsheet owner to remove protection if you need to edit.');
      }
    }
    return setValues.call(this, values);
  };
  const result = run(rt, { pattern: '\\.', replacement: '-' });
  assert.equal(result.success, true);
  assert.equal(result.changeCount, 1);
  assert.match(result.message, /Replaced text in 1 cell in Phones!A2:A4\..*1 cell could not be changed: You are trying to edit a protected cell/);
  assert.deepEqual(column(rt, 'Phones', 0), ['Phone', '555-123-4567', 5551239876, '555.222.3333']);
  assert.deepEqual(auditRows(rt).map(row => [row[6], row[7], row[8]]), [['555.123.4567', '555-123-4567', 2]], 'only the changed cell is logged');

  protectedCells.add('A2');
  const operation = rt.callFromClient('getAuditLog', 20).operations[0];
  const undo = rt.callFromClient('undoOperation', operation.id);
  assert.equal(undo.success, false);
  assert.match(undo.message, /1 cell could not be restored: You are trying to edit a protected cell/);
  protectedCells.clear();
  assert.equal(rt.callFromClient('undoOperation', operation.id).success, true, 'the change can still be undone later');
  assert.deepEqual(column(rt, 'Phones', 0), ['Phone', '555.123.4567', 5551239876, '555.222.3333']);

  assert.equal(run(rt, { pattern: '^555', replacement: '1-555', flags: '' }).changeCount, 3);
  protectedCells.add('A2').add('A3').add('A4');
  const none = run(rt, { pattern: '^1-', replacement: '' });
  assert.equal(none.success, false);
  assert.match(none.message, /^Nothing was replaced: You are trying to edit a protected cell/);
  proto.setValues = setValues;
});

test('a Saved Patterns sheet without headers (created by version 1.0) is repaired by Initialize', () => {
  const rt = contacts();
  rt.setValues(PATTERNS, [['Mine', '\\d+', '', 'g', '', 'Custom', 0, '', '']]);
  rt.select('Contacts!A1');
  assert.deepEqual(rt.callFromClient('getSavedPatterns').patterns, [], 'without headers the first row looks like a header');
  rt.call('initializeRegexFlow');
  const names = rt.callFromClient('getSavedPatterns').patterns.map(p => p.name);
  assert.deepEqual(names, ['Mine'], 'the old pattern is kept and no samples are added on top of it');
  assert.equal(rt.values(PATTERNS)[0][0], 'Pattern Name');

  // A sheet of the same name that holds other data is never changed.
  const other = contacts();
  other.setValues(PATTERNS, [['Budget', 1200, 'Q1']]);
  const refused = other.callFromClient('savePattern', { name: 'x', pattern: 'x' });
  assert.match(refused.message, /The sheet "Saved Patterns" holds other data\. Rename that sheet/);
  assert.deepEqual(other.values(PATTERNS), [['Budget', 1200, 'Q1']]);
});

test('History lists operations newest first; Undo restores single cells or whole operations and skips later edits', () => {
  const rt = contacts();
  run(rt, { pattern: PHONE, replacement: '($1) $2-$3', flags: '' });
  rt.select('Contacts!E1:E5');
  run(rt, { pattern: '^0', replacement: 'ZIP-0' });

  const log = rt.callFromClient('getAuditLog', 20);
  assert.notEqual(log, null, 'the history reaches the sidebar (no Date objects)');
  assert.deepEqual(log.operations.map(op => [op.range, op.total, op.pattern]), [['E2:E5', 2, '^0'], ['B2:B5', 2, PHONE]]);
  assert.deepEqual(log.operations[1].changes.map(c => [c.cell, c.before, c.after]), [['Contacts!B2', '555.123.4567', '(555) 123-4567'], ['Contacts!B3', '5551239876', '(555) 123-9876']]);
  assert.match(log.operations[1].changes[0].changeId, /^RF-[0-9a-f]{32}-0$/, 'each change has a stable Change ID');

  // Undo one cell by its Change ID: exactly the clicked change is restored, and it stays text.
  const zipChange = log.operations[0].changes.find(c => c.cell === 'Contacts!E5');
  assert.match(rt.callFromClient('undoChange', zipChange.changeId).message, /Undid the change in Contacts!E5/);
  assert.deepEqual(column(rt, 'Contacts', 4), ['ZIP', 'ZIP-02134', '10001', '', '00501']);
  assert.match(rt.callFromClient('undoChange', zipChange.logRow).message, /already undone/);

  // Edit one phone by hand, then undo the whole phone operation.
  rt.setValues('Contacts', [[], ['  Ann   Lee ', 'edited by hand']]);
  const undo = rt.callFromClient('undoOperation', log.operations[1].id);
  assert.equal(undo.success, true);
  assert.match(undo.message, /Undid the change in Contacts!B3\. 1 cell was edited after the replace and was left as it is: Contacts!B2\./);
  assert.deepEqual(column(rt, 'Contacts', 1), ['Phone', 'edited by hand', 5551239876, '', '(555) 222-3333'], 'the number is restored as a number');

  const after = rt.callFromClient('getAuditLog', 20).operations;
  assert.deepEqual(after.map(op => op.undoneCount), [1, 1]);
  assert.match(rt.callFromClient('undoOperation', 'no-such-id').message, /no longer in the audit log/);

  // Undo last run: the newest operation that still has changes to undo.
  const last = rt.callFromClient('undoLastOperation');
  assert.equal(last.success, true);
  assert.match(last.message, /Undid the change in Contacts!E2/);
  assert.deepEqual(column(rt, 'Contacts', 4), ['ZIP', '02134', '10001', '', '00501']);
  // The newest run with a pending change is the phone run, whose remaining cell was edited by hand:
  // it is reported (again) rather than skipped in favour of an older run.
  assert.match(rt.callFromClient('undoLastOperation').message, /1 cell was edited after the replace and was left as it is: Contacts!B2/);
  assert.match(rt.callFromClient('undoLastOperation').message, /1 cell was edited after the replace/);
});

test('audit log settings: turned off it records nothing; the size limit removes whole old operations', () => {
  const rows = [['Code']].concat(Array.from({ length: 60 }, (_, i) => [`a${i}`]));
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'Codes', sheets: { Codes: rows } }, selection: 'Codes!A1:A61' });
  rt.open('FULL');
  const settings = { ...SETTINGS, maxLogEntries: 100 };
  rt.callFromClient('saveSettings', settings);
  run(rt, { pattern: 'a', replacement: 'b' });
  run(rt, { pattern: 'b', replacement: 'c' });
  run(rt, { pattern: 'c', replacement: 'd' });
  const entries = auditRows(rt);
  assert.equal(entries.length, 60, 'only the newest complete operation fits in 100 entries');
  assert.equal(new Set(entries.map(row => operationOf(row[12]))).size, 1);
  assert.equal(new Set(entries.map(row => row[12])).size, 60, 'every change has its own Change ID');
  assert.equal(entries[0][4], 'c');

  rt.callFromClient('saveSettings', { ...settings, enableAuditLog: false });
  const result = run(rt, { pattern: 'd', replacement: 'e' });
  assert.doesNotMatch(result.message, /undo/);
  assert.equal(auditRows(rt).length, 60);
  assert.equal(rt.callFromClient('getAuditLog', 20).enabled, false);
});

test('log rows written by version 1.0 and by the August 2026 build can still be undone; clearing the log asks first', () => {
  const rt = contacts({ uiResponses: { alert: ['NO', 'YES'] } });
  rt.setValues(AUDIT, [
    ['Timestamp', 'Operation', 'Sheet Name', 'Range', 'Pattern', 'Replacement', 'Original Value', 'New Value', 'Row', 'Column', 'User', 'Undone'],
    [day(2024, 1, 2), 'Find & Replace', 'Contacts', 'C2:C5', 'example', 'sample', 'ann@example.com', 'ann@sample.com', 2, 3, 'old@example.com', false],
  ]);
  rt.setValues('Contacts', [[], ['  Ann   Lee ', '555.123.4567', 'ann@sample.com']]);
  rt.select('Contacts!A1');
  const operations = rt.callFromClient('getAuditLog', 20).operations;
  assert.deepEqual(operations.map(op => [op.operation, op.total]), [['Find & Replace', 1]]);
  assert.equal(rt.callFromClient('undoChange', operations[0].changes[0].logRow).success, true);
  assert.equal(rt.values('Contacts')[1][2], 'ann@example.com');

  // The August build wrote 13 columns with Change IDs RF-<time>-<index>, one batch per run.
  const august = contacts();
  august.setValues(AUDIT, [
    ['Timestamp', 'Operation', 'Sheet Name', 'Range', 'Pattern', 'Replacement', 'Original Value', 'New Value', 'Row', 'Column', 'User', 'Undone', 'Change ID'],
    [day(2026, 8, 20), 'Find & Replace', 'Contacts', 'A1:E5', 'Lee', 'LEE', '  Ann   Lee ', '  Ann   LEE ', 2, 1, 'owner@example.com', false, 'RF-1755700000000-0'],
    [day(2026, 8, 20), 'Find & Replace', 'Notes', 'A1:A3', 'order', 'ORDER', 'Call 555-0100 about order 66', 'Call 555-0100 about ORDER 66', 2, 1, 'owner@example.com', false, 'RF-1755700000000-1'],
  ]);
  august.setValues('Contacts', [[], ['  Ann   LEE ']]);
  august.setValues('Notes', [[], ['Call 555-0100 about ORDER 66']]);
  const augustOps = august.callFromClient('getAuditLog', 20).operations;
  assert.deepEqual(augustOps.map(op => [op.id, op.total, op.sheetCount]), [['RF-1755700000000', 2, 2]]);
  assert.equal(august.callFromClient('undoChange', 'row:3').success, true, 'the August "row:N" keys still work');
  assert.equal(august.values('Notes')[1][0], 'Call 555-0100 about order 66');
  assert.equal(august.callFromClient('undoLastOperation').success, true);
  assert.equal(august.values('Contacts')[1][0], '  Ann   Lee ');
  assert.match(august.callFromClient('undoLastOperation').message, /nothing left to undo/);
  august.call('initializeRegexFlow');
  assert.equal(august.values(AUDIT)[0][13], 'Flags', 'Initialize adds the newer column header and keeps the rows');
  assert.equal(august.values(AUDIT).length, 3);

  const declined = rt.callFromClient('clearAuditLog', true);
  assert.equal(declined.cancelled, true);
  assert.equal(auditRows(rt).length, 1);
  const cleared = rt.callFromClient('clearAuditLog', true);
  assert.equal(cleared.message, 'Cleared 1 audit log entry.');
  assert.deepEqual(rt.callFromClient('getAuditLog', 20).operations, []);
});

test('settings are validated, stored per spreadsheet and sent to the sidebar with the selection', () => {
  const rt = contacts({ selection: 'Contacts!A1:D3' });
  rt.state.properties.document.set('RF_AUTO_SAVE_PATTERNS', 'true');
  rt.state.properties.document.set('RF_DEFAULT_FLAGS', 'gi'); // a choice from the August build's flag list
  const data = rt.callFromClient('getSidebarData');
  assert.notEqual(data, null, 'the start-up data reaches the sidebar although the selection holds dates');
  assert.deepEqual(data.settings, { ...SETTINGS, autoSavePatterns: true, defaultFlags: 'gi' });
  assert.deepEqual([data.selection.sheetName, data.selection.range, data.selection.numRows, data.selection.numCols], ['Contacts', 'A1:D3', 3, 4]);

  const base = { autoSavePatterns: false, confirmBulkOperations: false, maxPreviewItems: 1, enableAuditLog: true, defaultFlags: '', syntaxHighlighting: false, skipHeaderRow: false, maxLogEntries: 2000 };
  assert.match(rt.callFromClient('saveSettings', { ...base, maxPreviewItems: 'lots' }).message, /Max preview items must be a whole number from 1 to 200/);
  assert.match(rt.callFromClient('saveSettings', { ...base, maxLogEntries: 10 }).message, /from 100 to 50,000/);
  assert.match(rt.callFromClient('saveSettings', { ...base, defaultFlags: 'gy' }).message, /Unknown flag "y"/);
  const saved = rt.callFromClient('saveSettings', base);
  assert.equal(saved.success, true);
  assert.deepEqual(saved.settings, base);
  assert.deepEqual(rt.callFromClient('getSettings'), base);
  assert.equal(rt.state.properties.document.get('RF_DEFAULT_FLAGS'), 'none', 'no flags at all is stored as a choice');

  // The preview size really limits the preview (it was write-only in version 1.0 and the August build).
  rt.select('Contacts!B1:B5');
  assert.equal(preview(rt, { pattern: '5', replacement: 'five' }).items.length, 1);
});

test('Every sheet: replaces in each sheet except RegexFlow\'s own, lists cells by sheet and undoes as one run', () => {
  const rt = contacts({ uiResponses: { alert: 'YES' } });
  rt.call('initializeRegexFlow');
  rt.setValues('RegexFlow Settings', [['Left by an earlier version'], ['555']]);
  rt.setValues('__RegexFlow_Undo', [['Snapshot ID'], ['555']]);
  const before = { patterns: rt.values(PATTERNS), legacy: rt.values('RegexFlow Settings'), undo: rt.values('__RegexFlow_Undo') };

  const shown = preview(rt, { target: 'allSheets', pattern: '555', replacement: '777' });
  assert.equal(shown.rangeLabel, 'every sheet (2 sheets)');
  assert.deepEqual(shown.items.map(item => item.cell), ['Contacts!B2', 'Contacts!B3', 'Contacts!B5', 'Notes!A2']);
  const done = run(rt, { target: 'allSheets', pattern: '555', replacement: '777' });
  assert.equal(done.changeCount, 4);
  assert.deepEqual(column(rt, 'Contacts', 1), ['Phone', '777.123.4567', 7771239876, '', '(777) 222-3333']);
  assert.equal(rt.values('Notes')[1][0], 'Call 777-0100 about order 66');
  assert.deepEqual([rt.values(PATTERNS).slice(0, before.patterns.length), rt.values('RegexFlow Settings'), rt.values('__RegexFlow_Undo')],
    [before.patterns, before.legacy, before.undo], 'RegexFlow\'s own sheets and a leftover helper sheet are not targets');
  assert.equal(rt.values(PATTERNS).at(-1)[0], 'Auto: 555', 'the used pattern was saved automatically (on by default)');

  const operation = rt.callFromClient('getAuditLog', 20).operations[0];
  assert.deepEqual([operation.total, operation.sheetCount], [4, 2]);
  assert.equal(rt.callFromClient('undoOperation', operation.id).message, 'Undid 4 changes.');
  assert.deepEqual(column(rt, 'Contacts', 1), ['Phone', '555.123.4567', 5551239876, '', '(555) 222-3333']);
  assert.equal(rt.values('Notes')[1][0], 'Call 555-0100 about order 66');

  // The earlier request form accepts targetRange 'allSheets' too.
  assert.equal(rt.callFromClient('performRegexOperation', { pattern: '0100', replacement: '0199', flags: 'g', targetRange: 'allSheets' }).applied, true);
  assert.equal(rt.values('Notes')[1][0], 'Call 555-0199 about order 66');

  const checked = preview(rt, { target: 'allSheets', mode: 'validate', pattern: '\\d', wholeCell: false });
  assert.deepEqual([checked.validCount, checked.invalidCount], [14, 6], 'Contacts 12 + Notes 2 cells with a digit (dates and formula results by their shown text); 6 names and emails without');
  assert.ok(checked.items.some(item => item.cell === 'Contacts!A2'));
  assert.match(preview(rt, { target: 'allSheets', mode: 'extract', pattern: '\\d+' }).message, /Extract works on one sheet at a time/);
});

test('named groups: ${name} and $<name> in replacements, extract templates, the tester and the group report', () => {
  const rt = contacts({ selection: 'Contacts!B1:B5' });
  const PARTS = '(?<area>\\d{3})[-.\\s]?(?<rest>\\d{3}[-.\\s]?\\d{4})';
  const shown = preview(rt, { pattern: PARTS, replacement: '${area} / $<rest>' });
  assert.deepEqual(shown.items.map(item => item.after), ['555 / 123.4567', '555 / 1239876'], '(555) 222-3333 does not match: ")" follows the area code');
  assert.deepEqual(shown.namedGroups, ['area', 'rest']);
  assert.match(preview(rt, { pattern: PARTS, replacement: '${zone}-${rest}' }).warnings[0], /\$\{zone\} is not a named group of this pattern \(it has area, rest\)/);
  run(rt, { pattern: PARTS, replacement: '${zone}-${rest}' });
  assert.equal(rt.values('Contacts')[1][1], '${zone}-123.4567', 'an unknown ${name} is left exactly as typed');

  rt.select('Contacts!C1:C5');
  run(rt, { mode: 'extract', pattern: '(?<user>[\\w.]+)@(?<domain>[\\w.]+)', replacement: '${domain}', flags: '' });
  assert.deepEqual(rt.values('Contacts').map(row => row[3]), ['Email (extracted)', 'example.com', '', '', 'test.org']);

  const tested = rt.callFromClient('testRegexPattern', '(?<day>\\d{2})/(?<month>\\d{2})', 'Due 25/12', '${month}-${day}', 'g');
  assert.equal(tested.replacedText, 'Due 12-25');
  const groups = rt.callFromClient('getPatternGroups', { pattern: '(?<day>\\d{2})/(?<month>\\d{2})/(?<year>\\d{4})', replacement: '${year}-${month}-${dd}' });
  assert.deepEqual([groups.groups, groups.usedInReplacement, groups.unusedInReplacement, groups.unknownInReplacement, groups.expandedReplacement],
    [['day', 'month', 'year'], ['month', 'year'], ['day'], ['dd'], '$<year>-$<month>-${dd}']);
  assert.match(rt.callFromClient('getPatternGroups', { pattern: '(?<a>x' }).message, /^Invalid pattern/);
  assert.match(preview(rt, { pattern: '(?<1a>x)', replacement: '' }).message, /group names must start with a letter/);
});
