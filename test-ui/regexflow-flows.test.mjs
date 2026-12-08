// Browser test of RegexFlow's main flows, driven step by step (the generic ui.test.mjs clicks
// buttons at random): replace with preview and confirmation, friendly errors, extract, validate
// and highlight, the regex tester, saved patterns, common patterns, undo from History, the pattern
// library, named groups, every-sheet runs with Undo last run, and the Settings dialog.
// google.script.run is wired to the real server code running in tools/gas-mock.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright } from '../tools/ui-harness.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();
const day = (y, m, d) => new Date(Date.UTC(y, m - 1, d, 12));

function bridgeScript(serverFunctions) {
  return `(() => {
    const names = ${JSON.stringify(serverFunctions)};
    window.__pending = 0;
    const runner = (success, failure) => {
      const r = { withSuccessHandler: fn => runner(fn, failure), withFailureHandler: fn => runner(success, fn), withUserObject: () => r };
      for (const name of names) {
        r[name] = (...args) => {
          window.__pending++;
          window.__gasCall(name, JSON.stringify(args)).then(raw => {
            const res = JSON.parse(raw);
            setTimeout(() => {
              window.__pending--;
              if (res.ok) { if (success) success(res.value); }
              else if (failure) failure(new Error(res.error));
              else console.error('google.script.run.' + name + ' failed without a failure handler: ' + res.error);
            }, 0);
          });
        };
      }
      return r;
    };
    window.google = { script: { run: runner(null, null), host: { close: () => {}, setHeight() {}, setWidth() {} } } };
  })();`;
}

async function openUi(browser, rt, ui, width) {
  const page = await browser.newPage({ viewport: { width, height: 1000 } });
  const errors = [];
  page.on('pageerror', error => errors.push(`${error.name}: ${error.message}`));
  page.on('console', message => message.type() === 'error' && !/Failed to load resource|net::ERR_/.test(message.text()) && errors.push(message.text()));
  page.on('dialog', dialog => {
    errors.push(`unexpected browser dialog: ${dialog.message()}`);
    dialog.dismiss();
  });
  await page.route('**/*', route => (/^(data:|about:blank)/.test(route.request().url()) ? route.continue() : route.abort()));
  await page.exposeBinding('__gasCall', async (_source, name, json) => {
    try {
      const value = rt.callFromClient(name, ...JSON.parse(json));
      for (const problem of rt.state.clientProblems.splice(0)) errors.push(`unsendable return value from ${problem.fn}()`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (error) {
      return JSON.stringify({ ok: false, error: String(error.message) });
    }
  });
  const html = ui.html.replace(/<head[^>]*>/i, head => `${head}<script>${bridgeScript(rt.functionNames().filter(n => !n.endsWith('_')))}</script>`);
  await page.setContent(html, { waitUntil: 'load' });
  await settle(page);
  return { page, errors };
}

async function settle(page) {
  await page.waitForTimeout(60);
  for (let i = 0; i < 200 && (await page.evaluate(() => window.__pending).catch(() => 0)); i++) await page.waitForTimeout(25);
  await page.waitForTimeout(60);
}

const column = (rt, sheet, index) => rt.values(sheet).map(row => row[index]);

test('replace, extract, validate, test, save patterns and undo from the sidebar', { skip: !pw && 'playwright is not installed', timeout: 240000 }, async t => {
  const browser = await pw.chromium.launch();
  const rt = createAddonRuntime(SRC, {
    spreadsheet: {
      name: 'Customer list',
      sheets: {
        Contacts: [
          ['Name', 'Phone', 'Email', 'Joined', 'ZIP', 'Name length'],
          ['Ann Lee', '555.123.4567', 'ann@example.com', day(2024, 6, 15), "'02134", '=LEN(A2)'],
          ['Bob <b>Smith</b>', 5551239876, 'bob(at)example', day(2024, 7, 1), "'10001", '=LEN(A3)'],
          ["Cara O'Neil", '(555) 222-3333', 'cara@test.org', day(2024, 8, 9), "'00501", '=LEN(A4)'],
        ],
      },
    },
    selection: 'Contacts!B1:B4',
  });
  rt.open('FULL');
  try {
    rt.call('openSidebar');
    const { page, errors } = await openUi(browser, rt, rt.lastUi(), 300);
    const message = () => page.locator('#message').innerText();
    const results = () => page.locator('#results').innerText();
    const mode = async name => {
      await page.click(`.modes label:has-text("${name}")`);
      await settle(page);
    };

    await t.test('the sidebar starts with the selection although it holds dates', async () => {
      assert.match(await page.locator('#selection-text').innerText(), /Selection: Contacts!B1:B4 \(4 rows × 1 column\)/);
      assert.equal(await page.isChecked('#flag-g'), true);
      assert.equal(await page.isChecked('#skip-header'), true);
    });

    await t.test('one-click examples fill the empty form, and typing a pattern checks it', async () => {
      assert.deepEqual(await page.locator('#quick-start .chip').allInnerTexts(), ['US phone number', 'Leading and trailing spaces', 'Email address', 'Valid email (whole cell)']);
      await page.click('#quick-start .chip:has-text("Leading and trailing spaces")');
      await settle(page);
      assert.equal(await page.inputValue('#find-pattern'), '^\\s+|\\s+$');
      assert.equal(await page.isVisible('#quick-start'), false, 'the examples hide once there is a pattern');
      await page.fill('#find-pattern', '(\\d{3}');
      assert.match(await page.locator('#pattern-status').innerText(), /Invalid pattern: Unterminated group/);
      await page.fill('#find-pattern', '/\\d+/g');
      assert.match(await page.locator('#pattern-status').innerText(), /without the surrounding slashes/);
      await page.fill('#find-pattern', '^\\(?(\\d{3})\\)?[-.\\s]?(\\d{3})[-.\\s]?(\\d{4})$');
      assert.match(await page.locator('#pattern-status').innerText(), /Valid pattern with 3 groups/);
      await page.fill('#replace-text', '($1) $2-$4');
      assert.match(await page.locator('#pattern-status').innerText(), /\$4 is inserted as written/);
    });

    await t.test('Preview lists the changes, Replace asks once more, then changes only those cells', async () => {
      await page.fill('#replace-text', '($1) $2-$3');
      await page.uncheck('#flag-g');
      await page.click('#preview-button');
      await settle(page);
      assert.match(await results(), /2 cells will change in Contacts!B2:B4/);
      assert.match(await results(), /B2\s+555\.123\.4567\s+→ \(555\) 123-4567/);
      assert.match(await results(), /B3\s+5551239876\s+→ \(555\) 123-9876/);
      assert.deepEqual(column(rt, 'Contacts', 1), ['Phone', '555.123.4567', 5551239876, '(555) 222-3333'], 'preview changes nothing');

      await page.click('#run-button');
      await settle(page);
      assert.match(await results(), /Check the changes, then click Replace to apply them/);
      await page.click('#apply-button');
      await settle(page);
      assert.match(await message(), /Replaced text in 2 cells in Contacts!B2:B4\. You can undo it in the History tab\./);
      assert.deepEqual(column(rt, 'Contacts', 1), ['Phone', '(555) 123-4567', '(555) 123-9876', '(555) 222-3333']);
      assert.equal(await page.locator('#results button:has-text("Open History")').count(), 1);
    });

    await t.test('server-side problems are explained in the sidebar', async () => {
      await page.fill('#find-pattern', '(\\w+\\s?)*$');
      await page.click('#preview-button');
      await settle(page);
      assert.match(await message(), /could run for minutes on some cells: the repeated group \(\\w\+\\s\?\)\*/);
      await page.fill('#find-pattern', 'x');
      await page.check('input[name="target"][value="range"]');
      await page.fill('#custom-range', 'Nowhere!A1:B2');
      await page.click('#preview-button');
      await settle(page);
      assert.match(await message(), /"Nowhere!A1:B2" is not a valid range/);
      await page.check('input[name="target"][value="selection"]');
    });

    await t.test('Extract copies email domains into a new column', async () => {
      rt.select('Contacts!C1:C4');
      await mode('Extract');
      assert.equal(await page.locator('#replacement-label').innerText(), 'Output (optional)');
      await page.fill('#find-pattern', '@([A-Za-z0-9.-]+\\.[A-Za-z]{2,})');
      await page.fill('#replace-text', '$1');
      await page.click('#preview-button');
      await settle(page);
      assert.match(await results(), /Found matches in 2 of 3 cells\. Extract inserts a new column D/);
      await page.click('#apply-button');
      await settle(page);
      assert.match(await message(), /Extracted matches from 2 cells into a new column D/);
      assert.deepEqual(column(rt, 'Contacts', 3), ['Email (extracted)', 'example.com', '', 'test.org']);
    });

    await t.test('Validate lists invalid emails and highlights them', async () => {
      await mode('Validate');
      assert.equal(await page.isVisible('#replacement-group'), false);
      assert.equal(await page.isVisible('#preview-button'), false);
      await page.fill('#find-pattern', '[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}');
      await page.click('#run-button');
      await settle(page);
      assert.match(await results(), /1 of 3 filled cells in Contacts!C2:C4 do not match the pattern as a whole/);
      assert.match(await results(), /C3\s+bob\(at\)example/);
      await page.click('#apply-button');
      await settle(page);
      assert.match(await message(), /Highlighted 1 cell/);
      const backgrounds = JSON.parse(JSON.stringify(rt.eval(`SpreadsheetApp.getActive().getSheetByName('Contacts').getRange('C2:C4').getBackgrounds()`)));
      assert.deepEqual(backgrounds.map(row => row[0]), ['#ffffff', '#f4c7c3', '#ffffff']);
      await mode('Replace');
    });

    await t.test('the tester highlights matches safely and shows groups', async () => {
      await page.click('.tab[data-tab="test"]');
      await page.fill('#test-pattern', '(?<user>\\w+)@(\\w+)\\.com');
      await page.fill('#test-replacement', '$<user> at $2');
      await page.fill('#test-text', 'Mail <b>ann@example.com</b> & bob@test.com');
      await page.click('#test-button');
      await settle(page);
      const box = page.locator('#test-results');
      assert.match(await box.innerText(), /2 matches for/);
      assert.deepEqual(await box.locator('.highlighted mark').allInnerTexts(), ['ann@example.com', 'bob@test.com']);
      assert.equal(await box.locator('.highlighted b').count(), 0, 'text from the test box is not turned into HTML');
      assert.match(await box.innerText(), /\$1 = ann[\s\S]*\$2 = example[\s\S]*\$<user> = ann/);
      assert.match(await box.innerText(), /After replace\s+Mail <b>ann at example<\/b> & bob at test/);

      await page.fill('#test-flags', 'gz');
      await page.click('#test-button');
      await settle(page);
      assert.match(await box.innerText(), /Unknown flag "z"/);
    });

    await t.test('patterns are saved, listed safely, edited, used and deleted', async () => {
      await page.click('.tab[data-tab="find"]');
      await settle(page);
      await page.fill('#find-pattern', '\\border (\\d+)');
      await page.fill('#replace-text', 'Order #$1');
      await page.check('#flag-g');
      await page.check('#flag-i');
      await page.click('.tab[data-tab="patterns"]');
      await settle(page);
      assert.match(await page.locator('#saved-patterns-list').innerText(), /No saved patterns yet/);
      assert.ok(!rt.sheetNames().includes('Saved Patterns'), 'looking at the list creates no sheet');
      await page.click('button:has-text("Save current pattern")');
      assert.equal(await page.inputValue('#pattern-regex'), '\\border (\\d+)');
      assert.equal(await page.inputValue('#pattern-flags'), 'gi');
      await page.fill('#pattern-name', `Bob's <i>orders</i>`);
      await page.fill('#pattern-description', '=Order numbers & more');
      await page.click('#save-pattern-button');
      await settle(page);
      assert.match(await message(), /Saved the pattern "Bob's <i>orders<\/i>"/);
      const card = page.locator('#saved-patterns-list .card').first();
      assert.match(await card.innerText(), /Bob's <i>orders<\/i>[\s\S]*\\border \(\\d\+\) \(gi\)[\s\S]*Replace with Order #\$1[\s\S]*=Order numbers & more/);
      assert.equal(await card.locator('i').count(), 0, 'names are shown as text, not HTML');
      assert.deepEqual(rt.formulas('Saved Patterns'), []);

      await card.locator('button:has-text("Edit")').click();
      await page.fill('#pattern-name', 'Order numbers');
      await page.selectOption('#pattern-category', 'Formatting');
      await page.click('#save-pattern-button');
      await settle(page);
      assert.match(await message(), /Updated the pattern "Order numbers"/);

      await page.locator('#saved-patterns-list .card').first().locator('button:has-text("Use")').click();
      await settle(page);
      assert.equal(await page.inputValue('#find-pattern'), '\\border (\\d+)');
      assert.equal(await page.inputValue('#replace-text'), 'Order #$1');
      assert.equal(await page.isChecked('#flag-i'), true);

      await page.click('.tab[data-tab="patterns"]');
      await settle(page);
      await page.locator('#saved-patterns-list .card').first().locator('button:has-text("Delete")').click();
      await page.click('#saved-patterns-list button.btn-danger:has-text("Delete")');
      await settle(page);
      assert.match(await message(), /Deleted the pattern "Order numbers"/);
      assert.match(await page.locator('#saved-patterns-list').innerText(), /No saved patterns yet/);
    });

    await t.test('a common pattern loads with every backslash intact', async () => {
      await page.click('.tab[data-tab="help"]');
      await settle(page);
      await page.click('.common-pattern:has-text("Date MM/DD/YYYY to YYYY-MM-DD")');
      await settle(page);
      assert.equal(await page.inputValue('#find-pattern'), '\\b(0?[1-9]|1[0-2])\\/(0?[1-9]|[12]\\d|3[01])\\/((?:19|20)\\d{2})\\b');
      assert.equal(await page.inputValue('#replace-text'), '$3-$1-$2');
      assert.equal(await page.isChecked('input[name="mode"][value="replace"]'), true);
      await page.click('.tab[data-tab="help"]');
      await page.click('.common-pattern:has-text("Valid email (whole cell)")');
      await settle(page);
      assert.equal(await page.isChecked('input[name="mode"][value="validate"]'), true);
      await mode('Replace');
    });

    await t.test('History undoes a single cell and then the rest of the operation', async () => {
      await page.click('.tab[data-tab="history"]');
      await settle(page);
      const card = page.locator('#audit-log-content .card').first();
      assert.match(await card.innerText(), /Replace · Contacts!B2:B4[\s\S]*2 cells/);
      await card.locator('button:has-text("Show cells")').click();
      await card.locator('.change-row', { hasText: 'B3' }).locator('button:has-text("Undo")').click();
      await settle(page);
      assert.match(await message(), /Undid the change in Contacts!B3/);
      assert.deepEqual(column(rt, 'Contacts', 1), ['Phone', '(555) 123-4567', 5551239876, '(555) 222-3333']);

      await page.locator('#audit-log-content .card').first().locator('button:has-text("Undo all")').click();
      assert.match(await page.locator('#audit-log-content .confirm-box').innerText(), /Restore the original text of 1 cell\?/);
      await page.click('button:has-text("Yes, undo")');
      await settle(page);
      assert.match(await message(), /Undid the change in Contacts!B2/);
      assert.deepEqual(column(rt, 'Contacts', 1), ['Phone', '555.123.4567', 5551239876, '(555) 222-3333']);
      assert.match(await page.locator('#audit-log-content .card').first().innerText(), /Undone/);
    });

    await t.test('the pattern library filters by country and loads a pattern into Find and the tester', async () => {
      await page.click('.tab[data-tab="patterns"]');
      await settle(page);
      const options = await page.locator('#library-filter option').allInnerTexts();
      assert.ok(options.includes('International standards') && options.includes('Nigeria') && options.includes('India'), options.join(', '));
      await page.selectOption('#library-filter', 'Nigeria');
      const names = await page.locator('#library-list .library-title').allInnerTexts();
      assert.equal(names.length, 4);
      assert.ok(names.every(name => /Nigeria/.test(name)));
      await page.locator('#library-list .library-card', { hasText: 'Phone — Nigeria' }).locator('button').click();
      await settle(page);
      assert.equal(await page.inputValue('#find-pattern'), '(?:\\+234|0)(?:70|71|80|81|90|91)\\d{8}\\b');
      assert.equal(await page.inputValue('#test-pattern'), '(?:\\+234|0)(?:70|71|80|81|90|91)\\d{8}\\b');
      assert.match(await message(), /Loaded "Phone — Nigeria" into the Find tab and the tester/);
    });

    await t.test('named groups are listed by the live check and explained by Show named groups', async () => {
      await mode('Replace');
      await page.fill('#find-pattern', '(?<area>\\d{3})[-.](?<rest>\\d{3}[-.]\\d{4})');
      assert.match(await page.locator('#pattern-status').innerText(), /Valid pattern with 2 groups \(\$1 to \$2\); named: area, rest\./);
      await page.fill('#replace-text', '${area}-${zone}');
      assert.match(await page.locator('#pattern-status').innerText(), /\$\{zone\} is inserted as written: the named groups are area, rest/);
      await page.click('#groups-button');
      await settle(page);
      assert.match(await page.locator('#groups-note').innerText(),
        /Named groups: area, rest\. Not used in the replacement: rest\. Not groups of this pattern \(left as typed\): zone\. The replacement runs as: \$<area>-\$\{zone\}/);
    });

    await t.test('Every sheet replaces in all sheets, and Undo last run reverses the whole run', async () => {
      rt.setValues('Orders', [['Order', 'Contact'], ['#1001', '555.987.6543']]);
      await page.fill('#find-pattern', '^555\\.');
      await page.fill('#replace-text', '555-');
      await page.check('input[name="target"][value="allSheets"]');
      await page.click('#run-button');
      await settle(page);
      assert.match(await results(), /2 cells will change in every sheet \(2 sheets\)/);
      assert.match(await results(), /Contacts!B2[\s\S]*Orders!B2/);
      await page.click('#apply-button');
      await settle(page);
      assert.match(await message(), /Replaced text in 2 cells in every sheet \(2 sheets\)/);
      assert.equal(rt.values('Orders')[1][1], '555-987.6543');
      assert.equal(rt.values('Contacts')[1][1], '555-123.4567');

      await page.click('.tab[data-tab="history"]');
      await settle(page);
      assert.match(await page.locator('#audit-log-content .card').first().innerText(), /Replace · 2 sheets/);
      await page.click('#undo-last-button');
      assert.match(await page.locator('#undo-last-actions .confirm-box').innerText(), /Undo the most recent replace/);
      await page.click('#undo-last-confirm');
      await settle(page);
      assert.match(await message(), /Undid 2 changes/);
      assert.equal(rt.values('Orders')[1][1], '555.987.6543');
      assert.equal(rt.values('Contacts')[1][1], '555.123.4567');
      assert.equal(await page.isVisible('#undo-last-button'), true, 'the button is back for the next run');
    });

    await page.close();
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});

test('the Settings dialog validates and saves every setting, and the sidebar follows them', { skip: !pw && 'playwright is not installed', timeout: 120000 }, async () => {
  const browser = await pw.chromium.launch();
  const rt = createAddonRuntime(SRC);
  rt.open('FULL');
  try {
    rt.call('openSettings');
    const { page, errors } = await openUi(browser, rt, rt.lastUi(), 440);
    assert.equal(await page.inputValue('#max-preview-items'), '20');
    for (const id of ['auto-save-patterns', 'confirm-bulk-operations', 'enable-audit-log', 'syntax-highlighting', 'skip-header', 'flag-g']) {
      assert.equal(await page.isChecked('#' + id), true, id);
    }
    await page.fill('#max-preview-items', '500');
    await page.click('#save-btn');
    await settle(page);
    assert.match(await page.locator('#alert-area').innerText(), /Max preview items must be a whole number between 1 and 200/);

    await page.fill('#max-preview-items', '50');
    await page.uncheck('#flag-g');
    await page.check('#flag-i');
    await page.uncheck('#confirm-bulk-operations');
    await page.uncheck('#syntax-highlighting');
    await page.uncheck('#auto-save-patterns');
    await page.fill('#max-log-entries', '2500');
    await page.click('#save-btn');
    await settle(page);
    assert.match(await page.locator('#alert-area').innerText(), /Settings saved successfully!/);
    assert.deepEqual(rt.callFromClient('getSettings'), {
      autoSavePatterns: false, confirmBulkOperations: false, maxPreviewItems: 50, enableAuditLog: true,
      defaultFlags: 'i', syntaxHighlighting: false, skipHeaderRow: true, maxLogEntries: 2500,
    });
    await page.click('button:has-text("Reset to Defaults")');
    assert.equal(await page.isChecked('#syntax-highlighting'), true);
    assert.equal(await page.inputValue('#max-preview-items'), '20');
    await page.close();
    assert.deepEqual(errors, []);

    // The sidebar follows the saved settings: the default flags, and test results without highlighting.
    rt.call('openSidebar');
    const sidebar = await openUi(browser, rt, rt.lastUi(), 300);
    assert.equal(await sidebar.page.isChecked('#flag-i'), true);
    assert.equal(await sidebar.page.isChecked('#flag-g'), false);
    await sidebar.page.click('.tab[data-tab="test"]');
    await sidebar.page.click('#test-button');
    await settle(sidebar.page);
    assert.match(await sidebar.page.locator('#test-results').innerText(), /2 matches/);
    assert.equal(await sidebar.page.locator('#test-results .highlighted mark').count(), 0);
    await sidebar.page.close();
    assert.deepEqual(sidebar.errors, []);
  } finally {
    await browser.close();
  }
});
