# RegexFlow test report

Version 1.1.0, last tested 2026-12-02 (every suite re-run after the final sync of the shared tooling).

## How this version was made

Two improvement efforts started from the same January 2026 code: the owner's remediation of August
2026 (the owner's latest version: named capture groups, an international pattern library, an "every
sheet" target, whole-run undo through a snapshot module, stable Change IDs, formula cells left alone,
a batched audit log and a Settings dialog) and our January review (40 bugs, listed below, plus
Extract, Validate, backtracking protection and a 300 px sidebar). This version starts from the owner's
files and keeps every one of the owner's features; the core engine and the sidebar were rebuilt on our
reviewed code because 33 of the 40 January bugs were still present in them, and the owner's features
were carried over into that code:

| Owner's file | What happened |
|---|---|
| `Code.gs` | Our reviewed engine, with the owner's every-sheet target, named-group expansion, Change ID format (`RF-<run>-<index>`), `undoLastOperation`, settings keys and defaults (including "Automatically save used patterns" and "Highlight matches in test results", now working) and `initializeSettings` added. The author header is unchanged. |
| `Patterns.gs` | Kept: named-group helpers, `getPatternGroups` and the 26-entry library. One library pattern rewritten in an equivalent form (see new bug 6); the unused `testNamedGroups` removed. |
| `DataOps.gs` | Removed. Its snapshot undo is replaced by the audit log's run undo (see below); its scope functions were never called. |
| `Settings.html` | The owner's dialog layout, with all eight settings wired; opened as a dialog instead of replacing the sidebar. |
| `Sidebar.html` | Our 300 px sidebar, with the owner's "Every sheet" target, "Show named groups", pattern library and "Undo last run" added. |
| `appsscript.json` | The owner's scopes (unchanged); time zone `Etc/UTC` instead of `Africa/Lagos`. |

Why the snapshot undo was replaced rather than kept beside the audit log: the owner's own sidebar
showed two undo lists for the same runs, and the snapshot restore wrote the whole range back, which
overwrote cells edited after the run and turned text such as `007` into numbers (reproduced, new bug
1); it also stored no undo point at all for runs larger than 1.2 million characters. The audit log
already records every changed cell, so "Undo last run" and "Undo all" (whole run, every sheet) are
served from it, restore only changed cells, keep text as text and skip later edits. The owner's
`undo.js` checker, which drives `performRegexOperation` and `undoLastOperation`, confirms the sheet is
restored exactly (values, types and formulas).

Line numbers below refer to the owner's version (`/home/user/gsheet/RegexFlow/`, August 2026) unless
they say "January".

## How it was tested

| Suite | Command | What it covers | Result |
|---|---|---|---|
| Static checks | `npm run check` (also part of `npm test`) | Syntax, sidebar/dialog wiring, inline handlers, menu handlers, HTML files, Apps Script API usage against `@types/google-apps-script`, add-on structure, manifest scopes, unescaped `innerHTML`, secrets | 0 errors, 0 warnings |
| Runtime smoke tests | `npm test` (`test/smoke.test.mjs`) | The code loads in the Apps Script mock, the menu builds in AuthMode.NONE and FULL, every menu item runs alone and in sequence | pass |
| Unit tests | `npm test` (`test/regexflow.test.mjs`) | 20 tests, listed below | 20/20 pass (`npm test`: 33 tests, 33 pass) |
| Browser test | `npm run test:ui` (`test-ui/ui.test.mjs`) | Renders the sidebar and Settings dialog in headless Chromium with `google.script.run` wired to the server code, fills fields and clicks every button | pass |
| Browser flow test | `npm run test:ui` (`test-ui/regexflow-flows.test.mjs`) | 13 sidebar steps and the Settings dialog, listed below | pass (`npm run test:ui`: 18 tests, 18 pass) |
| Owner's checkers | 24 checkers from the owner's `tools/` on the final `src/` | See "The owner's checkers" | clean |

### Unit tests (`test/regexflow.test.mjs`)

1. Menu, sidebar and modal Settings; Initialize creates the Saved Patterns sheet (seven working sample
   patterns) and the hidden 14-column audit log, stores the default settings, creates no
   `RegexFlow Settings` sheet, keeps the user on their sheet and keeps data on a second run.
2. Replace with capture groups; a whole-sheet replace skips the header, blanks, formulas, dates and
   keeps leading zeros.
3. Results that look like formulas stay text, numbers become numbers, `007` stays text, `$$` works.
4. Flags `g`, `i`, `m`, `s` (an empty flag set stays empty); friendly messages for invalid patterns
   and flags; warnings for empty matches and `$2` without a second group.
5. Preview equals Replace (preview size from Settings); the sidebar's confirmation step; the earlier
   request form (`targetRange`) confirmed with a Yes/No message (No cancels, Yes applies); direct
   apply when confirmation is off.
6. Targets: column, whole sheet, `Notes!A:A`; messages for invalid, missing and empty ranges; the
   audit log is never a target.
7. Extract into new columns, joined matches, numbers as numbers, nothing inserted without matches.
8. Validate lists and highlights failures and clears the highlight of fixed cells.
9. Catastrophic backtracking refused (preview, tester, saving); safe patterns, every common pattern
   and every entry of the owner's pattern library are accepted, and each library entry matches its
   own example.
10. A scan that hits the time budget stops with nothing changed or logged.
11. The tester: positions, numbered and named groups, unmatched groups, empty matches, counts.
12. Saved patterns: no sheet until the first save, text stays text, validation, edit, usage count,
    delete by name; automatic saving adds a used pattern once, only to an existing sheet, and not
    when turned off.
13. Cells Sheets refuses to change (protection simulated) are reported; the rest is logged and undoable.
14. A header-less Saved Patterns sheet from version 1.0 is repaired; a same-named sheet with other data
    is never changed.
15. History newest first with sheet-qualified cells and Change IDs; undo by Change ID and by log row;
    Undo all skips a hand-edited cell; Undo last run reverses the newest pending run and keeps
    reporting a run whose remaining cell was edited.
16. Audit log off records nothing; the size limit removes whole old runs; every change has its own ID.
17. Log rows from version 1.0 (12 columns) and from the August build (13 columns, `RF-<time>-<index>`
    IDs, `row:N` keys) are grouped into runs and undone; Initialize adds the newer header; clearing the
    log asks first.
18. Settings: the eight settings validated, saved and sent to the sidebar (a flag choice from the
    August build such as `gi` is read); the preview size limits the preview.
19. Every sheet: replaces in each sheet but not in Saved Patterns, the legacy `RegexFlow Settings`
    sheet or a leftover `__RegexFlow_Undo` sheet; cells are labelled by sheet; one run spans both
    sheets and is undone at once; `targetRange: 'allSheets'` works; Validate counts across sheets;
    Extract refuses every sheet.
20. Named groups: `${name}` and `$<name>` in replacements, an unknown `${name}` left as typed with a
    warning, extract templates, the tester, `getPatternGroups` (used, unused, unknown, expanded) and
    friendly errors.

### Browser flow test (`test-ui/regexflow-flows.test.mjs`)

1. The sidebar starts with the selection although the sheet holds dates.
2. One-click examples; the live check (unterminated group, slashes, group count, `$4`).
3. Preview, the inline confirmation, and **Replace 2 cells** changes exactly those cells.
4. Backtracking and an unknown sheet in a typed range are explained.
5. Extract copies email domains into a new column.
6. Validate lists the invalid email and **Highlight 1 cell** colours it.
7. The tester highlights matches without turning `<b>` into HTML and lists groups.
8. Saving, listing (HTML and apostrophes shown as text), editing, using and deleting a pattern.
9. A common pattern loads with every backslash.
10. History undoes one cell, then **Undo all** the rest.
11. The pattern library filters by country (four Nigerian entries) and loads a pattern into Find and
    the tester.
12. The live check names the named groups and warns about `${zone}`; **Show named groups** explains
    the replacement.
13. **Every sheet** replaces in two sheets after confirmation; **Undo last run** reverses both.
14. Settings dialog: validation, all eight settings saved, Reset to Defaults; a sidebar opened
    afterwards uses the saved flags and shows test results without highlighting.

## Our January bugs, checked against the owner's version

7 of the 40 were already fixed in the owner's version; 33 were still present, fully or partly, and are
fixed here.

| # | January finding | In the owner's version | Decision |
|---|---|---|---|
| 1 | Settings opened a missing file | Partly: `Settings.html` exists, but it opened as a sidebar that replaced RegexFlow (`Code.gs:44-49`) and every setting was write-only (`Code.gs:1089-1120` read only by the dialog; `Code.gs:404` hard-coded preview size, `361` unconditional confirmation, `377` unconditional logging) | Fixed: modal dialog; all eight settings change behaviour |
| 2 | Edit button called an undefined `editPattern()` | Still present (`Sidebar.html:1169`; the static check's CLIENT_HANDLER_UNDEFINED) | Fixed: edit form and `updatePattern` |
| 3 | `getCurrentSelection()` returned cell values; a date made the result `null` and the sidebar crashed | Still present (`Code.gs:1144`; reproduced) | Fixed |
| 4 | Saved patterns contained dates, so the list arrived as `null` | Still present (`Code.gs:558`, `572-590`; reproduced) | Fixed |
| 5 | Audit log timestamps made the history `null` | Still present (`Code.gs:711-748`; reproduced) | Fixed |
| 6 | Replace wrote the whole range back: formulas lost, `007` became 7, untouched cells rewritten | Partly: formula cells are left alone (`Code.gs:255-272`), but every other cell is still written back (`Code.gs:333`, `374`): `007` became 7 (reproduced) | Fixed: only changed cells are written |
| 7 | Dates matched as "Sat Jun 15 2024 ..." and counted as changed | Fixed: dates are skipped (`Code.gs:280-283`) | Kept unchanged; dates are now also matched by the text they show (for Validate and Extract) and reported as left unchanged |
| 8 | `parseFloat` dropped the text of a number cell's result (`1250 USD` became 1250) | Still present (`Code.gs:321-325`; reproduced) | Fixed |
| 9 | `flags \|\| 'g'`: unticking g had no effect | Still present (`Code.gs:188`, `495`; reproduced) | Fixed |
| 10 | The log showed the oldest changes and Undo used the list position | Fixed: newest entries and Change IDs (`Code.gs:725-746`, `784-830`) | Kept their Change ID design and format; runs are grouped from it |
| 11 | Undo overwrote cells edited after the replace | Still present (`Code.gs:819`, `917-921`; `DataOps.gs:610`; reproduced) | Fixed |
| 12 | The save form read `FormData` by name; the inputs had none | Still present (`Sidebar.html:1196-1204`) | Fixed |
| 13 | Common patterns lost their backslashes in an inline JavaScript string | Still present (`Sidebar.html:1312`) | Fixed: index-based handlers |
| 14 | Sample "Phone Numbers (US)" wrote a literal `($1) $2-$3` | Still present (`Code.gs:87`; reproduced) | Fixed: new samples |
| 15 | Samples replaced matches with `$&` (no change) | Still present (`Code.gs:86`, `89`, `90`) | Fixed |
| 16 | `[A-Z\|a-z]` also matches `\|` | Still present (`Code.gs:86`, `1021`; `Sidebar.html:1480`) | Fixed |
| 17 | `getOrCreateSheet` created header-less sheets and switched the user to them | Partly: the audit sheet gets headers, but listing patterns still switched the active sheet (`Code.gs:1122-1131`, reproduced) and a header-less Saved Patterns sheet was not repaired | Fixed |
| 18 | Initialize created an unused `RegexFlow Settings` sheet | Still present (`Code.gs:101`; reproduced) | Fixed |
| 19 | One `appendRow` per changed cell, before the write | Fixed: one batch after the writes (`Code.gs:666-704`) | Kept (batched) |
| 20 | Log and pattern text parsed by Sheets (`=` became formulas, `007` became 7, `0` became empty) | Still present (`Code.gs:686` turns 0 into '', `696` and `562` write raw text) | Fixed: text stored as text |
| 21 | "Column" on an empty sheet failed | Fixed (`Code.gs:171`) | Kept: "There is no data in ..." |
| 22 | A custom range without `:` was ignored | Still present (`Code.gs:173`) | Fixed: a Range target for any A1 range |
| 23 | Addresses past column Z | Fixed (`Code.gs:115-124`) | Kept |
| 24 | Preview counts compared matches with cells | Partly: the note is fixed, but the match count adds groups when g is off (`Code.gs:442`) | Fixed: one shared scan |
| 25 | The tester counted groups as matches without g | Still present for any flags without g (`Code.gs:507`) | Fixed |
| 26 | No protection against catastrophic backtracking | Still present | Fixed |
| 27 | Sheet data inserted as HTML | Fixed: escaped everywhere | Kept (see new bug 7 for the highlighter) |
| 28 | `deletePattern('${name}')` broke on apostrophes | Fixed (`Sidebar.html:1170`) | Kept; deleting by row and name |
| 29 | The global `event` | Still present (`Sidebar.html:1014`) | Fixed |
| 30 | Browser `confirm()` dialogs | Still present (`Sidebar.html:1010`, `1238`, `1410`) | Fixed: inline confirmations |
| 31 | No failure handlers on reference requests | Still present (`Sidebar.html:1266-1276`) | Fixed |
| 32 | Messages inserted above the header | Still present (`Sidebar.html:1461`) | Fixed |
| 33 | Default pattern `/\w+@\w+\.\w+/g` and replacement `EMAIL_FOUND` | Still present (`Sidebar.html:630`, `635`) | Fixed: empty fields with placeholders |
| 34 | Log times in the browser's time zone | Still present (`Sidebar.html:1361`) | Fixed: spreadsheet time zone |
| 35 | Settings stored but unused | Still present (write-only, see 1) | Fixed |
| 36 | Blank cells and the header row processed (`\d*` filled blanks) | Still present (`Code.gs:263-326`) | Fixed |
| 37 | Saving accepted empty names, invalid patterns, duplicates | Still present (`Code.gs:546-616`) | Fixed |
| 38 | Dead `wholeWords` option | Still present (`Code.gs:190`, `200`) | Removed |
| 39 | Layout for 450 px | Still present (`Code.gs:40`) | Fixed: 300 px |
| 40 | Unused `include()` | Still present (`Code.gs:1153`) | Removed |

## New bugs found in the owner's version

| # | Where | Symptom | Fix |
|---|---|---|---|
| 1 | `DataOps.gs:293-367`, `507-636` | The snapshot undo wrote the whole range back: a cell edited after the run lost the edit, `007` came back as 7 (reproduced), and runs over 1.2 million characters got no undo point | Run undo from the audit log (changed cells only, later edits skipped, text kept as text) |
| 2 | `Code.gs:904-921` | `undoBatch` rebuilt a rectangle around the restored cells and wrote it back, destroying a formula between them (reproduced: `=1+1` lost) | Replaced by `undoOperation`, which writes only the restored cells |
| 3 | `Sidebar.html:1010`, `Code.gs:361-368` | Every replace was confirmed twice: a browser `confirm()` and then a server Yes/No message | One confirmation: the sidebar's preview; other callers get the Yes/No message |
| 4 | `Code.gs:711-716`, `666-704` | The sidebar read the whole audit log on every view, and the log was never pruned | Tail read and a size limit (whole runs) |
| 5 | `Code.gs:44-49` | Settings opened with `showSidebar`, replacing the RegexFlow sidebar and its form | Modal dialog |
| 6 | `Patterns.gs` (IPv4 entry) | `[01]?\d?\d` puts two optional digits side by side, which the backtracking check (ported) refuses, so "Use this pattern" would have failed | Rewritten as `[01]?\d\d?`, which matches exactly the same strings |
| 7 | `Sidebar.html:1099-1106` | Highlighting replaced matches inside the escaped text, so a match such as `amp` broke `&amp;` | Highlights built from match positions |
| 8 | `Code.gs:442` | The preview's "N matches found" added the groups when g was off | Counts are of cells |

## Features ported from our January review

Extract and Validate modes; catastrophic-backtracking protection and the scan time budget; preview
with inline confirmation (switchable); writes of changed cells only, with leading zeros and
formula-like text kept as text; reporting of cells Sheets refuses to change; the live pattern check
and one-click examples; the Range target for any A1 range, including other sheets; header-row
skipping; pattern editing, validation, usage counts and header repair; the Help tab; the History tab
with Undo all, single-cell undo and edited-cell protection; the audit log size limit; document locks;
compatibility with logs from version 1.0.

## The owner's features

All kept and tested: named capture groups (`${name}` expanded to `$<name>`, "Show named groups"), the
26-entry international pattern library with its country filter, the "Every sheet" target (internal
sheets excluded), whole-run undo and Undo last run, stable Change IDs in the owner's format (and the
owner's existing logs), formula cells left alone, the batched audit log, and the Settings dialog with
the owner's six settings and defaults, now all in effect.

Removed, with the reason: `DataOps.gs` (snapshot undo replaced, see above; its scope functions were
never called); `testNamedGroups`, `undoBatch` and `logChange` (never called from the sidebar or the
menu; `testRegexPattern` reports named groups and `undoOperation` / `undoLastOperation` undo runs).

## The owner's checkers

Run from a copy of the owner's `tools/` on the final `src/` (`layout/RegexFlow/`):

| Checker | Result |
|---|---|
| wiring, callgraph, apisig, honesty, scopes, addon, tz, stub, dead, xss, smoke | 0 findings (dead: 108 functions, 0 unreachable) |
| ux | 0 findings (one `TINY-FONT` finding, the 10 px `.badge`, was fixed by using 11 px) |
| run | 11 functions executed, 0 errors (setup run twice keeps data) |
| crud | 0 problems (it first picked the private helper `addCaseVariants_` because of its "add" prefix and called it with a record; renamed `withCaseVariants_`) |
| formula, blast, silent | 2 transforms / 2 menu items, 0 problems (both transform checks first listed the private helper `normalizeSet_`, which merges row intervals, as "not callable" because its name starts with "normalize"; renamed `unionOfRanges_`) |
| undo | "not exercised" with the owner's mock: it has no `Range.getNumberFormats()`, which RegexFlow uses to keep text in plain-text cells (the method exists in Apps Script: Range.getNumberFormats() returns a two-dimensional array of number formats). With that one method added to a scratch copy of the mock, `undo.js` drove `performRegexOperation` (earlier request form, confirmed with Yes) and `undoLastOperation` and reported "1 projects restored the sheet exactly". |
| idtest, preview, locale, finance, logic, injection | nothing applicable (0 cases) |
| fix-labels `--dry` | would fix 0 labels |

## Mock differences worked around

- The mock does not enforce protected ranges or rejecting data validation: one unit test patches
  `MockRange.prototype.setValues` in its own runtime to throw Sheets' protected-cell error.
- The mock ignores the plain-text number format (`@`) when writing; real Sheets keeps `007` literally
  in such cells. RegexFlow writes raw text into `@` cells and adds the apostrophe elsewhere, so that
  path is not covered by the tests.
- The mock's `insertColumnsAfter` does not copy the neighbouring column's formatting.
- The mock's `getActiveRangeList()` returns only the active range, so multi-block selections were not
  tested.
- The owner's mock lacks `Range.getNumberFormats()` (see the table above).

## Known limitations

- JavaScript regular expression syntax, which differs from the RE2 syntax of `REGEXMATCH`.
- The backtracking check is a heuristic; a pattern slow in another way is only stopped by the time
  budget (4 minutes), and one cell that takes longer than the Apps Script limit cannot be interrupted.
- Cells filled by an array formula look like plain values to Apps Script; replacing in them breaks the
  array result, as typing would.
- Rich text and links inside a replaced cell are lost.
- Only the last block of a multi-block selection is used.
- Results are entered as if typed (`2024-06-15` becomes a date, `1,200` a number).
- Undo works by cell position: after inserting or deleting rows, Undo finds other values there and
  leaves them alone.
- Undo needs the audit log; with the log turned off in Settings, replacements cannot be undone. The
  log keeps at most 50,000 changes (10,000 by default).
- "Every sheet" includes hidden sheets (RegexFlow's own sheets and helper sheets whose names start
  with `__` are excluded). Spreadsheets used with the August build may contain a hidden
  `__RegexFlow_Undo` sheet from its snapshot undo; RegexFlow no longer writes to it or changes it, and
  it can be deleted.

## Manual checklist for real Google Sheets

1. Install from source, reload, and check **Extensions > RegexFlow** lists Open RegexFlow, Initialize
   RegexFlow, View Audit Log, Clear Audit Log and Settings; the authorization prompt lists only the
   three scopes in `appsscript.json` and no authorization error appears while using it.
2. Run **Initialize RegexFlow** twice: the `Saved Patterns` sheet has seven samples after the first
   run, nothing is lost or duplicated by the second, you stay on your sheet, and the audit log sheet is
   hidden.
3. A column of phone numbers in different formats (one stored as a number), a header, a formula and a
   date next to it: load "Format US phone numbers", Preview, Replace, confirm. Only the phone cells
   change; the formula (LIVE_TEST_FINDINGS: formulas must survive a find & replace) and the date stay.
4. The WAVES.md check: a replace across a few thousand cells, then undo. In History, undo one cell,
   edit another by hand, then **Undo all**: the edited cell is left alone and named, and the cell you
   picked is the one restored.
5. Put phone numbers on two sheets, choose **Every sheet**, Replace: the preview lists cells as
   `Sheet!A1`, Saved Patterns is untouched, and **Undo last run** restores both sheets.
6. Named groups: `(?<area>\d{3})[-.](?<rest>\d{3}[-.]\d{4})` with `${area} ${rest}`; **Show named
   groups** explains the replacement.
7. Patterns tab: choose Nigeria in the pattern library and **Use this pattern** on "Phone — Nigeria".
8. Extract the email domains with `@(.+)$` and output `$1`: a new column appears; nothing is
   overwritten. Validate the email column and highlight; fix one cell; validate again.
9. Try `(a+)+$` and `(abc` in the Find tab and an unknown flag in the tester: clear messages, nothing
   changes.
10. Protect one cell of a range (as another user) and replace: the message names the cell that could
    not be changed.
11. **Settings**: turn off "Confirm before bulk operations" and "Highlight matches in test results",
    set the preview size to 5, save, reopen the sidebar: Replace applies directly, previews list 5
    cells, the tester shows no highlight. With "Automatically save used patterns" on, a new pattern you
    run appears in Saved Patterns.
12. **Clear log** in History: answer No, then Yes.
