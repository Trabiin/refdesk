# Refdesk

A personal reference manager for Word papers. Open `Refdesk.html` in Chrome or Edge; nothing to install.

- The library is stored in that browser on that computer. Use **Back up** regularly. Keep opening the same file from the same folder.
- To change the app, edit `src/` and run `python3 build.py`.
- To test: `node test/run.js` (needs Playwright and python-docx).

Formatting uses citeproc-js (CPAL/AGPL) and the Citation Style Language styles (CC BY-SA). Check those licenses before distributing the app.

## Word add-in

`python3 build.py https://trabiin.github.io/refdesk` writes `docs/`, which GitHub Pages serves at that address. Its `index.html` has the install steps for Windows, Mac and Word on the web. Test with `node test/word.js` (a simulated Word, not the real one).
The library stays in Word's own storage on each computer; each paper also carries a copy of the references it cites. The hosted files contain no personal data.
