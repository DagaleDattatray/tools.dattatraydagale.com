# tools.dattatraydagale.com

Free Excel tools that run in the visitor's browser. Files are never uploaded.

- See it on your Mac: `npm install` once, then `npm run dev`.
- `src/pages/index.astro` lists the tools. Give one a link when it's ready.
- `src/lib/combine.js` does the combining, and `src/lib/worker.js` runs it away from the page so the page doesn't freeze.
- `npm run build` runs the tests first. If one fails, nothing is built.
- Excel files are read with SheetJS. Install it from cdn.sheetjs.com, because the copy on npm is old and has known security problems. Check for a new version a few times a year.
