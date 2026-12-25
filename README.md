# Farm book

A farm record-keeping app: cattle, milk per animal (kg), milk buyers, feed and expenses, rented land and crops, workers and salaries, cash owed to and by people, projects, my salary, and reminders.

All records are stored in the owner's Google Sheet, one tab per list. This repository holds only the app's code, never farm data or keys.

## How it fits together

- **`docs/`** is the installable app, served by GitHub Pages at <https://raomuteeb.github.io/farm-book/>.
  - `index.html`: the whole app (pages, forms, calculations).
  - `manifest.webmanifest`, `icons/`: let phones install it with its own icon, full screen.
  - `sw.js`: keeps the app's files so it opens without internet. Bump `V` when the file list changes.
  - `setup-guide.html`: step-by-step setup for the owner and family.
- **`Code.gs`** runs in Google Apps Script, attached to the Google Sheet. It reads and writes the sheet.
  - Installed app: posts `{key, fn, args}` to the Apps Script web app deployment that runs as the owner. `EDIT_KEY` and `VIEW_KEY` (script properties, made by `makeKeys()`) decide who may read or write.
  - Google-login page (the older deployment, which runs as the person opening it): `doGet` serves `docs/index.html` from this repository, falling back to the `Index.html` saved in the Apps Script project. Its `google.script.run` calls require a signed-in Google user.
- **`Index.html`** at the root is the same file as `docs/index.html`, kept as the copy to paste into Apps Script as a backup.

Changes to `docs/index.html` reach everyone automatically. Changes to `Code.gs` must be pasted into Apps Script by the owner and redeployed (Deploy → Manage deployments → edit → New version), for each deployment.

## Rules for changes

- Field labels in `index.html` are the sheet's column headers. Renaming one starts a new column, so add the old name as `old:` on the field (and, for milk tabs, to `RENAMES_` in `Code.gs`) so existing data keeps loading.
- Keep `Index.html` and `docs/index.html` identical.
- Bump the version in the footer (`id="ver"`) and `V` in `sw.js` on every release.
