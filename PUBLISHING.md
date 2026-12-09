# Publishing RegexFlow on the Google Workspace Marketplace

This guide takes RegexFlow from this repository to a public listing on the
[Google Workspace Marketplace](https://workspace.google.com/marketplace). Steps 1 to 3 are done once
per Google account; the rest once per add-on. Google's reference:
[Publish an add-on](https://developers.google.com/workspace/add-ons/how-tos/publish-add-on-overview),
[Configure the Marketplace SDK](https://developers.google.com/workspace/marketplace/enable-configure-sdk),
[Create a store listing](https://developers.google.com/workspace/marketplace/create-listing).

**OAuth verification needed:** yes, sensitive-scope verification (free; Google asks for a demo video and it typically takes up to about 10 days).
Check the classification Google shows for each scope on the consent screen's Data Access page; it is authoritative.

## 1. Prepare your computer (once)

1. Install [Node.js](https://nodejs.org) 22 or later and [Git](https://git-scm.com).
2. Turn on the Apps Script API for your Google account: <https://script.google.com/home/usersettings>.
3. In this folder: `npm install`, then `npm run deploy -- login` (opens a browser to sign in).

## 2. Website and domain (once for all add-ons)

The listing needs a homepage, privacy policy, terms of service and support URL. They are already
written for RegexFlow and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/RegexFlow/ |
| Privacy policy | https://primus-izzy.github.io/RegexFlow/privacy.html |
| Terms of service | https://primus-izzy.github.io/RegexFlow/terms.html |
| Support | https://github.com/Primus-Izzy/RegexFlow/issues |

They are published from the `Primus-Izzy.github.io` repository (Settings > Pages > Deploy from
branch `main`, folder `/`). For the OAuth consent screen, Google must see that you own the domain:
in [Google Search Console](https://search.google.com/search-console) add the URL-prefix property
`https://primus-izzy.github.io/`, choose *HTML file* verification, and put the downloaded file in `publish/site-extra/` of
the GSheet-Addons repository (the website is rebuilt from that repository each time it is published,
so a file committed straight to `Primus-Izzy.github.io` would be removed). Once the website has been
published again with the file, press Verify. One verification covers all add-ons.

## 3. Create the Apps Script project

```bash
npm run deploy -- setup
npm run deploy -- push
```

`setup` creates a standalone Apps Script project called "RegexFlow" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > RegexFlow**.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `regexflow`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `RegexFlow` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Reads the cells the user works on, writes replacements, extracted columns and highlights, and keeps the Saved Patterns and audit log sheets, in the current spreadsheet only. |
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the RegexFlow sidebar, the Settings dialog and confirmation messages inside Google Sheets. |
| `https://www.googleapis.com/auth/userinfo.email` | See your primary Google Account email address | Records the email address of the user who made each change in the spreadsheet's audit log, so collaborators can see who changed what. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing RegexFlow, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "RegexFlow 1.1.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/RegexFlow/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | RegexFlow |
| Short description (200 characters max) | Clean and check text with regular expressions: preview every change, replace with capture or named groups on one sheet or all, extract matches, highlight invalid cells and undo. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | Utilities |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/RegexFlow/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/RegexFlow/privacy.html |
| Support URL | https://github.com/Primus-Izzy/RegexFlow/issues |

Detailed description to paste:

```text
RegexFlow brings regular expressions to Google Sheets in a sidebar. Write a pattern, preview exactly which cells will change and how, and apply it to the selection, a column, the whole sheet, every sheet or a range you type. Replacements can reuse capture groups and named groups, so a column of phone numbers in mixed formats becomes (555) 123-4567 in one step.

Besides replacing, RegexFlow can extract matches into a new column next to your data, for example the domain of every email address, and validate cells against a pattern: it lists the cells that do not match and highlights them, and removes the highlight once they are fixed. A pattern library offers ready-made patterns for international formats such as E.164 phone numbers, IBAN and ISO dates, and for country-specific ones such as Nigerian phone numbers, UK postcodes or Indian PAN numbers.

RegexFlow is careful with your data. Only the cells that change are written; formulas, dates, times and checkboxes are never changed, blank cells and the header row are skipped, numbers with leading zeros stay text, and results that would turn into formulas stay text. Patterns that could run for minutes are refused with an explanation, and very large ranges stop with nothing changed before the Apps Script time limit.

Every replace is recorded in a hidden audit log. From the History tab you can undo the last run, any whole run or single cells; cells that were edited afterwards are left alone. A regex tester, saved patterns (saved automatically when you use them, if you like), common patterns and a quick reference help you write patterns, and Settings let you choose default flags, previews, confirmation and the audit log.

RegexFlow runs entirely inside your Google account. It only works with the spreadsheet where you use it and does not send data to any other service.

Features:
- Regular expression find and replace on the selection, a column, the whole sheet, every sheet or a typed range
- Preview of every change before it is applied, with a confirmation step
- Capture groups ($1), named groups (${name} or $<name>), the whole match ($&) and flags g, i, m and s
- Extract matches or a template such as $1 into a new column without overwriting data
- Validate cells against a pattern, list the failures and highlight them
- Formulas, dates, times, checkboxes and leading zeros are left intact; only changed cells are written
- History of every replace with Undo last run, undo of whole runs and of single cells
- Pattern library of 26 international and country-specific formats with a country filter
- Protection against patterns with catastrophic backtracking and a time budget for large ranges
- Regex tester with highlighted matches and numbered and named groups
- Saved patterns with sample patterns, edit, usage counts, automatic saving and one-click use
- Common ready-made patterns and a quick reference of the syntax
- Clear messages for invalid patterns, flags and ranges, and a live pattern check
- Settings for automatic saving, confirmation, the audit log, highlighting, header row, preview size and default flags

How to use:
1. Open your spreadsheet and choose Extensions > RegexFlow > Open RegexFlow (optionally run Initialize RegexFlow first to add sample patterns).
2. Select the cells to work on, choose Replace, Extract or Validate, and type a regular expression such as ^\(?(\d{3})\)?[-.\s]?(\d{3})[-.\s]?(\d{4})$, or pick one from the pattern library in the Patterns tab.
3. For Replace, enter the replacement (for example ($1) $2-$3 or ${area} for a named group), choose the flags and what to apply it to (up to every sheet), and click Preview to see every change.
4. Click Replace and confirm. For Extract, matches go to a new column; for Validate, click Highlight to mark the cells that do not match.
5. Open the History tab to undo the last run, a whole run or single cells, and use Test, Patterns and Help to try, save and look up patterns.
6. Use Extensions > RegexFlow > Settings to choose default flags, confirmation, preview size, automatic saving and the audit log.

RegexFlow is free and open source: https://github.com/Primus-Izzy/RegexFlow
```

5. Press **Publish**. Google reviews the listing (and the OAuth verification if needed) and emails
   you the result.

## 7. Releasing updates

```bash
npm test && npm run test:ui
npm run deploy -- release "What changed"
```

Then change the version number on the Marketplace SDK **App Configuration** page and save. Do not
create a new *deployment* for updates; editor add-ons are published by version number.
