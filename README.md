# Local Excel Search

A production-ready static Progressive Web App for privately searching local Excel workbooks in read-only mode.

## Privacy model

- Files are never uploaded.
- The app code does not call `fetch()`, `XMLHttpRequest`, `WebSocket`, analytics, telemetry, ads, cookies, LocalStorage, SessionStorage, or IndexedDB.
- A strict Content Security Policy sets `connect-src 'none'`.
- Runtime guards disable common browser network and storage APIs from application code.
- Runtime guards disable workbook-writing helpers from the bundled spreadsheet library.
- Imported workbook data is kept only in JavaScript memory.
- Imported workbooks are parsed for viewing and searching only; the app never writes changes back to them.
- Clicking **Clear**, closing the tab, or reloading the page releases workbook, index, and export references.
- The service worker serves only same-origin cached app assets and returns an error for uncached or cross-origin requests.

## Features

- Import `.xlsx` and `.xls` files using bundled local SheetJS.
- Search across all worksheets and all columns.
- View imported rows without add, edit, delete, or save-back controls.
- Case-insensitive in-memory trigram search index for scalable substring search on large workbooks.
- Worksheet headers are inferred from the first non-empty row of each sheet and preserved in result labels and CSV export.
- Pagination at 100 rows per page.
- Import progress indicator.
- Total rows, filtered rows, and sheet count.
- Export filtered results to CSV.
- Responsive mobile-first UI.
- Offline support after first load/install.

## Project structure

```text
index.html
css/style.css
js/app.js
js/excel.js
js/search.js
js/security.js
js/vendor/xlsx.full.min.js
manifest.json
service-worker.js
icons/icon.svg
README.md
```

## Running locally

Serve the directory from a local static web server so the service worker can register:

```bash
python -m http.server 8080
```

Then open `http://localhost:8080`.

Opening `index.html` directly will still show the UI in many browsers, but installable PWA behavior requires `http://localhost` or HTTPS.

## GitHub Pages deployment

This project can be published directly to GitHub Pages.

1. Create a GitHub repository and push the project.
2. Open the repository settings.
3. Navigate to Pages.
4. Select the GitHub Actions deployment source.
5. The included workflow in [.github/workflows/deploy-pages.yml](.github/workflows/deploy-pages.yml) will build and publish the app automatically.

## Mobile installation

Mobile devices do not need Python or any local server. Python is only useful for quick desktop testing.

For real mobile use, deploy this folder as a static HTTPS website. Good options include:

- GitHub Pages
- Netlify
- Vercel
- Cloudflare Pages
- Any HTTPS web server that can serve plain static files

Upload the full project folder exactly as-is, including:

```text
index.html
css/
js/
icons/
manifest.json
service-worker.js
```

Then open the HTTPS URL on the phone.

On Android Chrome:

1. Open the hosted URL.
2. Tap the browser menu.
3. Tap **Install app** or **Add to Home screen**.
4. Open the installed app from the home screen.

On iPhone Safari:

1. Open the hosted URL.
2. Tap **Share**.
3. Tap **Add to Home Screen**.
4. Open the installed app from the home screen.

After the first successful load, the service worker caches the app files for offline use. Excel files are still selected from the user's device and are not uploaded.

## Notes

- `js/vendor/xlsx.full.min.js` is bundled locally. Do not replace it with a CDN URL.
- The placeholder icon is `icons/icon.svg`; replace it with final branded icons before store-style distribution if needed.
# record-finder
A simple privacy-first PWA that lets users open a local `.xlsx` or `.xls` workbook, search across all sheets and columns offline, and export filtered rows to CSV without ever uploading or persisting workbook data.
