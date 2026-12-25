# Farm book

A private farm record-keeping app: cattle, milk per animal (kg), milk buyers, feed and expenses, rented land and crops, workers and salaries, cash owed to and by people, projects, my salary, and reminders.

It runs as a Google Apps Script web app attached to a Google Sheet. All records are stored in that sheet, one tab per list. This repository holds only the app's code, never farm data.

## Files

- `Index.html`: the whole app (pages, forms, calculations). The live app loads this file from the `main` branch each time it opens (cached for 5 minutes), so a change pushed here reaches everyone without touching Apps Script.
- `Code.gs`: the Google Apps Script side: reads and writes the sheet and loads `Index.html` from this repository. Changes here must be pasted into Apps Script by hand and redeployed.

## How the live app finds this repository

`Code.gs` reads the script property `GITHUB_TOKEN`: a fine-grained GitHub token with read-only **Contents** access to this repository only. If GitHub can't be reached, or the token has expired, the app falls back to the copy of `Index.html` saved inside the Apps Script project.

Add `?fresh=1` to the app's link to skip the 5-minute cache after an update.

## Rules for changes

- Field labels in `Index.html` are the sheet's column headers. Renaming one starts a new column, so add the old name as `old:` on the field (and, for milk tabs, to `RENAMES_` in `Code.gs`) so existing data keeps loading.
- Bump the version in the footer (`id="ver"`) on every change.
