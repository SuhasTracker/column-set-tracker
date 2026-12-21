# Column Set Tracker

Column casting progress and shuttering set tracking for a PMC team. Works offline. No login, no cloud, no paid service.

## Put it online (free, one time)

An installable app must be opened from an https address, so the files need a host. Opening index.html by double-click will not work. The host holds only the app files. Your project records never leave your device.

GitHub Pages:

1. Create a free account at github.com and make a new public repository, for example `column-set-tracker`.
2. Choose "uploading an existing file". Drag in everything inside this folder, including the `js`, `css`, `icons` and `vendor` folders. Commit.
3. Open Settings > Pages. Under "Branch" choose `main` and `/ (root)`, then Save.
4. After a minute or two the page shows your address: `https://YOUR-NAME.github.io/column-set-tracker/`

Any other free static host with https also works. There is nothing to build.

To try it on a computer that has Python, run `python -m http.server 8000` in this folder and open http://localhost:8000

## Install

**iPhone (Safari):** open the address, tap Share, Add to Home Screen, Add. Open it from the home screen.
Install before entering real data: Safari and the home screen app can keep separate storage.

**Windows (Chrome or Edge):** open the address and click the Install icon in the address bar.

Open the app once while online. After that it works without internet.

## Your data

- Records are saved in this browser on this device only (IndexedDB). Another device does not show them.
- Clearing browser data or removing the app can erase everything. Use Project Setup > Backup and data often, and keep the file elsewhere.
- To move to another device, back up on one and restore on the other. Restore replaces data; it does not merge.
- There is no login. Names on approvals are typed in, not verified.

## Rules built into the app

- One set, one column. This is checked by the app and again by the database.
- Steps follow the order of the eight buttons. A wrong tap is corrected with Undo last step, which stays in the history.
- A set becomes available only when a named person records its release. The de-shuttering allowance (24 hours by default) only drives alerts. Set it from your approved specification.
- Sets fit their own size, plus any size approved in the set's record. 300x600 and 600x300 count as the same size.
- A set belongs to one slab at a time and can serve all its pours. To move it, edit the set when it is free.

## Files

`js/logic.js` rules and recommendation engine, `js/app.js` screens, `js/reports.js` reports and PDF, `js/xlsx.js` Excel, `js/db.js` storage, `js/sample.js` sample project, `sw.js` offline support.
After changing any file, change VERSION at the top of `sw.js` so installed devices update.

Known limit: PDF export supports Latin letters only. Text in Hindi or other scripts shows as "?" in PDFs; Excel export keeps it.
