# Changelog

## 1.1.0 - 2026-12-01

This version is built on the owner's August 2026 remediation of RegexFlow (named groups, the pattern
library, every-sheet runs, whole-run undo, Change IDs, formula cells left alone, a batched audit log,
a Settings dialog) with the fixes and features of the January 2026 review merged in. Compared with
1.0.0:

### Added

- **Extract** mode: copies matches (or a template such as `$1` or `${domain}`) into new columns
  inserted next to the range, with an `(extracted)` header.
- **Validate** mode: lists the cells that do not match (as a whole, or anywhere) and highlights them;
  validating again removes the highlight from cells that pass.
- **Every sheet** target: the used area of every sheet except RegexFlow's own sheets, with cells listed
  by sheet; a "Range" target that accepts `B2`, `B:B` or `Sheet2!A1:D20`; header-row skipping.
- **Named capture groups**: `${name}` and `$<name>` in replacements and extract templates, named groups
  in the live check and the tester, and **Show named groups**.
- **Pattern library** in the Patterns tab: 26 international and country-specific patterns (E.164,
  IBAN, SWIFT/BIC, ISO 8601, URLs, IPv4, Nigerian phone numbers, BVN, NIN and plates, UK postcodes, US
  ZIP codes, Indian PAN and GSTIN, Brazilian CPF, EU VAT numbers and more) with a country filter.
- **Undo** of a whole run (on every sheet it touched) and **Undo last run** from the History tab, with
  a Change ID for every logged change; cells edited after the replace are skipped and listed.
- A preview-and-confirm step before replacing (can be turned off in Settings).
- Protection against catastrophic backtracking: patterns such as `(a+)+`, `(\w+\s?)*` or `(a|aa)+` are
  refused with an explanation, and scans stop with nothing changed before the Apps Script time limit.
- Settings dialog with eight working settings: automatic saving of used patterns, confirmation,
  audit log on/off and size, highlighting in the tester, header row, preview size and default flags.
- Live pattern check (syntax errors, groups, slashes, empty matches, missing numbered or named groups)
  and one-click examples while the field is empty.
- Saved patterns: validation, editing, a flags field, usage counts, automatic saving of used patterns,
  and repair of a header-less sheet left by version 1.0.
- Help tab with common patterns, a quick reference and notes on how RegexFlow treats your data.
- Writes that Sheets refuses (protected ranges, strict data validation) are reported; the cells that
  were changed are still logged and can be undone. Document locks around changes.
- Unit tests (`test/regexflow.test.mjs`), a browser flow test (`test-ui/regexflow-flows.test.mjs`),
  README, TESTING.md and Marketplace listing data.

### Fixed

- **Settings** opened a missing file; the August build's dialog replaced the sidebar and none of its
  settings had any effect.
- The **Edit** button of a saved pattern called an undefined `editPattern()`.
- The sidebar crashed on load when the selection contained a date, and the saved patterns and audit
  log never appeared: those results contained `Date` objects, which `google.script.run` turns into
  `null`.
- Replace rewrote the whole range: formulas were replaced by their results (fixed in the August build),
  text such as `007` became 7 and untouched cells were rewritten. Only changed cells are written now;
  formulas, dates, times and checkboxes are left alone.
- Date cells were matched against JavaScript's long date text; a number result such as `1250 USD` was
  written back as 1250; unticking **g** had no effect.
- Undo restored the wrong cell (fixed in the August build with Change IDs), overwrote cells edited
  after the replace, and the August build's run undo turned text such as `007` into numbers and
  destroyed formulas between restored cells.
- Saving a pattern stored an empty row; common patterns lost their backslashes; the US phone sample
  wrote a literal `($1) $2-$3`, three samples did nothing, and email patterns matched `|`.
- Opening the Patterns tab or the log switched the user to new, header-less sheets; Initialize left an
  unused `RegexFlow Settings` sheet.
- Every changed cell was logged with its own `appendRow` (fixed in the August build), and log and
  pattern text was parsed by Sheets (`=` became formulas, `007` became 7, a `0` became empty).
- Blank cells and the header row were processed, so a pattern such as `\d*` filled every blank cell.
- "Column" on an empty sheet failed; a range without `:` was ignored; addresses past column Z were
  wrong; the tester and the preview counted groups as matches without `g`.
- Cell data could run as HTML in the sidebar; highlighting broke HTML entities; the Find & Replace
  button relied on the global `event`; confirmations used blocked browser dialogs (twice per replace in
  the August build); requests had no error handlers; messages appeared out of view; log times used the
  browser's time zone.
- The default pattern was written with slashes and never matched, and the default replacement
  `EMAIL_FOUND` would have overwritten email addresses.
- The audit log was read in full on every view and never pruned.

### Changed

- The sidebar is laid out for the 300-pixel Sheets sidebar, with Find (Replace, Extract, Validate),
  Test, Patterns, Help and History tabs, inline confirmations and busy states.
- Whole-run undo now comes from the audit log instead of the August build's snapshot sheet, so it
  restores only the cells that changed; turning the audit log off in Settings turns undo off too.
- The sample patterns were replaced with seven that work in their mode; the IPv4 library pattern was
  rewritten in an equivalent form the backtracking check accepts.
- Audit log rows have 14 columns (Change ID and Flags); rows written by version 1.0 and by the August
  build can still be undone.
- The manifest's time zone is `Etc/UTC`; times are shown in the spreadsheet's time zone.

### Removed

- The snapshot module `DataOps.gs` (replaced by the audit log's undo; its scope functions were never
  used), the unused `testNamedGroups`, `undoBatch` and `logChange` functions, the `RegexFlow Settings`
  sheet, the "Title Case" sample (a regular expression cannot change letter case), the dead
  `caseSensitive`/`wholeWords` options and the unused `include()` helper.

## 1.0.0

- Original release: regex find and replace on a selection, column or sheet, live preview, regex
  tester, cheat sheet, saved patterns and an audit log with per-change undo.
