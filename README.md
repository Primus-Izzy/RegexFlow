# RegexFlow

**Regular expression find & replace, extract and validate for Google Sheets, with preview and undo.**

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy) ·
Repository: <https://github.com/Primus-Izzy/RegexFlow> ·
Website: <https://primus-izzy.github.io/RegexFlow/>

RegexFlow is a Google Sheets editor add-on for cleaning and checking text with regular expressions.
You write a pattern in a sidebar, preview exactly which cells will change, apply it to a selection,
a column, a whole sheet, every sheet or a typed range, and undo it later from a history of every
change.

## Features

- **Replace** matching text in many cells at once. Capture groups (`$1`), named groups (`${name}` or
  `$<name>`), the whole match (`$&`) and `$$` work in the replacement. Flags: `g` (every match), `i`
  (ignore case), `m` (multiline), `s` (dot matches line breaks).
- **Preview first:** see every cell that will change, before and after, and confirm. The preview and
  the replace always agree because they run the same code. Confirmation can be turned off in
  Settings.
- **Extract** matches (or a template such as `$1`, `${domain}` or `$2/$1`) into a new column inserted
  next to the range. Several matches in a cell are listed with commas. Existing data is never
  overwritten.
- **Validate** cells against a pattern (the whole cell, or a match anywhere), list the cells that fail
  and highlight them in light red. Validating again removes the highlight from cells that now pass.
- **Apply to** the selection, the column of the selected cell, the whole sheet, **every sheet** (the
  used area of each sheet, hidden ones included, except RegexFlow's own sheets) or a range you type
  (`A2:C50`, `B:B`, `Sheet2!A1:D20`). The header row can be skipped (on by default). Extract works on
  one sheet at a time.
- **Safe with your data:** formulas, dates, times and checkboxes are never changed, blank cells are
  skipped, numbers with leading zeros (ZIP codes, IDs) stay text, and text that would turn into a
  formula (starting with `=`, `+`, `-` or `@`) stays text. Only the cells that change are written.
- **History and undo:** every Replace is recorded in a hidden audit log sheet, each change with its own
  Change ID. From the **History** tab, **Undo last run** reverses the most recent replace, **Undo all**
  reverses any listed run (on every sheet it touched), and single cells can be undone too. Cells that
  were edited after the replace are left alone and reported.
- **Named groups:** the line under the pattern lists the named groups, and **Show named groups**
  explains which ones the replacement uses and what it will run as.
- **Pattern library** (Patterns tab): 26 patterns for formats such as E.164 phone numbers, IBAN,
  SWIFT/BIC, ISO 8601 dates, URLs and IPv4, plus country-specific ones (Nigerian phone numbers, BVN,
  NIN and plates, UK postcodes, US ZIP codes, Indian PAN and GSTIN, Brazilian CPF, EU VAT numbers and
  more), filtered by country. They check the shape of a value, not that it is valid.
- **Regex tester** with highlighted matches, numbered and named groups, and the replaced text.
- **Saved patterns** in a `Saved Patterns` sheet: save, edit, use and delete them from the sidebar,
  with usage counts. **Initialize RegexFlow** adds seven sample patterns. With **Automatically save
  used patterns** on, a pattern you run that is not saved yet is added to that sheet.
- **Help tab** with twelve common patterns (click to load), a quick reference of the regex syntax and
  notes on how RegexFlow treats your data; four of the patterns are offered as one-click examples
  under the empty pattern field.
- **Protection against runaway patterns:** patterns that can take exponential time (such as `(a+)+`
  or `(\w+\s?)*`, known as catastrophic backtracking) are refused with an explanation, and very large
  ranges stop with nothing changed before the Apps Script time limit.
- **Clear error messages** for invalid patterns ("a ( has no matching )"), unknown flags, invalid
  ranges and empty sheets, and a live check of the pattern as you type.
- **Settings:** automatic saving of used patterns, confirmation before replacing, the audit log (on/off
  and how many changes to keep), highlighting in the tester, skipping the header row, preview size and
  default flags.

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script** and rename the project to `RegexFlow`.
3. In **Project Settings** (gear icon), tick **Show "appsscript.json" manifest file in editor**.
4. Copy every file from [`src/`](src/) into the project with the same name: `Code.gs`, `Patterns.gs`,
   `Sidebar.html` and `Settings.html` (use **+ > HTML** for the HTML files), and replace the contents
   of `appsscript.json`.
5. Save, go back to the spreadsheet and reload it. The menu appears under **Extensions > RegexFlow**.
6. The first time you use it, Google asks you to authorize the permissions listed below.

**(b) With [clasp](https://github.com/google/clasp)**

1. Turn on the Apps Script API at <https://script.google.com/home/usersettings>.
2. In this folder run:

   ```bash
   npm install
   npm run deploy -- login    # sign in to Google (once per computer)
   npm run deploy -- setup    # create the Apps Script project and .clasp.json (once)
   npm run deploy -- push     # upload src/
   ```

3. Open the project (`npm run deploy -- open` or <https://script.google.com>), choose
   **Deploy > Test deployments**, select **Editor add-on**, pick a test spreadsheet and click
   **Install**. Open that spreadsheet and use **Extensions > RegexFlow**.

## Usage

1. Optional: **Extensions > RegexFlow > Initialize RegexFlow** creates the `Saved Patterns` sheet with
   sample patterns and the hidden `RegexFlow Audit Log` sheet, and stores the default settings.
   Running it again keeps your data and your settings.
2. **Extensions > RegexFlow > Open RegexFlow** opens the sidebar. Select the cells to work on; the
   top of the **Find** tab shows the current selection (click **Refresh** after selecting other
   cells).
3. Choose **Replace**, **Extract** or **Validate** and type a regular expression, without surrounding
   slashes, for example `^\(?(\d{3})\)?[-.\s]?(\d{3})[-.\s]?(\d{4})$`. The line under the pattern
   says whether it is valid and which groups it has.
4. **Replace:** enter the replacement (`($1) $2-$3`, or `${area}` for a named group; leave it empty to
   delete the match), tick the flags, choose what to apply it to, and click **Preview**. Check the
   list, then click **Replace** and confirm with **Replace N cells**.
5. **Extract:** leave the output empty for the whole match, or use groups such as `$1`. **Preview**
   shows the results; **Extract** inserts a new column to the right of the range (with the header
   `<column name> (extracted)` when the header row is skipped).
6. **Validate:** click **Validate** to list the cells that do not match (tick **The whole cell must
   match** for formats such as email addresses), then **Highlight N cells** to mark them.
7. **History** lists each Replace with its cells. **Undo last run** reverses the most recent one,
   **Undo all** restores any listed run, and **Show cells** lets you undo single cells. **Open log
   sheet** shows the full audit log and **Clear log** deletes it after a confirmation (also available
   as **Extensions > RegexFlow > View/Clear Audit Log**).
8. **Patterns** manages saved patterns (**Use** loads one into the Find tab, in Extract or Validate
   mode for the Extraction and Validation categories) and holds the pattern library (choose a country
   or "International standards", then **Use this pattern**). **Test** tries a pattern on sample text,
   and **Help** has common patterns and a quick reference.
9. **Extensions > RegexFlow > Settings** sets automatic saving, confirmation, the audit log, test
   highlighting, the header row, preview size and default flags.

How values are treated: text and numbers are matched by their value (`1250.5`); dates, times and
checkboxes are matched by the text the cell shows and are never replaced. Replacement results are
entered as if typed, so `1200` becomes a number, except results that start with `=`, `+`, `-` or `@`,
numbers with leading zeros and digit strings longer than 15 digits, which stay text. Patterns use
JavaScript regular expression syntax (lookbehind, named groups and `\p{...}` with the `u` flag are
supported), which differs slightly from the RE2 syntax of Sheets' own `REGEXMATCH`.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Read the cells you work on, write replacements, extracted columns and highlights, and keep the `Saved Patterns` and `RegexFlow Audit Log` sheets. Only the spreadsheet where you use RegexFlow. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the sidebar, the Settings dialog and confirmation messages. |
| `https://www.googleapis.com/auth/userinfo.email` | Record who made each change in the audit log (useful in shared spreadsheets). |

## Privacy

- Your data stays in your Google account. RegexFlow only reads and changes the spreadsheet where you
  use it.
- Saved patterns are stored in the `Saved Patterns` sheet and the change history in the hidden
  `RegexFlow Audit Log` sheet of that spreadsheet (original value, new value, cell, pattern, flags,
  time and the email address of the user who made the change). Settings are stored in the
  spreadsheet's add-on properties.
- RegexFlow does not call any external service and loads no external scripts, fonts or stylesheets.
  Nothing is sent outside Google.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # sidebar and Settings dialog in headless Chromium (npx playwright install chromium)
npm run check     # readable static-check report
```

Layout:

- `src/` – the add-on: `Code.gs` (menu, operations, saved patterns, audit log and undo, settings),
  `Patterns.gs` (named groups and the pattern library), `Sidebar.html`, `Settings.html`,
  `appsscript.json`
- `test/` – unit tests (`regexflow.test.mjs`) and the shared static and smoke tests
- `test-ui/` – browser tests: the generic click-through test and `regexflow-flows.test.mjs`, which
  drives replace, extract, validate, the tester, saved patterns, the pattern library, named groups,
  every-sheet runs, undo and Settings step by step
- `tools/` – the Apps Script mock runtime, static checker, browser harness and deploy helper
  (synced from the shared tooling; do not edit here)
- `specs/` – design notes, when present

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on
[GitHub](https://github.com/Primus-Izzy/RegexFlow). Please run `npm test` and `npm run test:ui`
before opening a pull request.

## License

MIT. See [LICENSE](LICENSE).
