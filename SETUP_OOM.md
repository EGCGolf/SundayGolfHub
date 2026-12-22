# Order of Merit admin: setup (about 20 minutes, once)

## 1. Create the Google Sheet
1. Upload `data/Enville_OOM_Master_Seed.xlsx` to Google Drive, open it with Google Sheets, then File > Save as Google Sheets. Name it **Enville OOM**.
2. It already holds every round since Winter 2023 plus Autumn 2026 up to Round 12 (20 Dec), and the standings match your workbook exactly.
3. Tabs: Rounds, Results, Quarter Standings, Players, Settings, Audit. You never need to edit them by hand.

## 2. Add the script
1. In the sheet: Extensions > Apps Script. Replace everything with `apps-script/oom/Code.gs`, then Save.
2. Reload the sheet. A new menu **Enville OOM** appears. Choose **Enville OOM > Set admin code(s)** and type your code (separate several admins' codes with commas).
3. Deploy > New deployment > Web app. Execute as **Me**, who has access **Anyone**. Authorise when asked. Copy the link ending `/exec`.

## 3. Connect the pages
Paste that link into `config.js` between the quotes. That one file feeds `admin.html`, `oom.html` and `quarter.html`.

## 4. Upload to GitHub
Upload these to the root of EGCGolf/SundayGolfHub: `admin.html`, `quarter.html`, `oom.html`, `index.html`, `config.js`. Also add the `apps-script` and `data` folders for safekeeping.
**Do not replace `enter-score.html` or `score-centre.html`**: they hold your score-form link.
`admin.html` is not linked from the hub. Bookmark it.

## Each Sunday
Open `admin.html`, sign in, Add a round: date, course, players who played, top 5 names and Stableford scores, front 9 and back 9 winners. Points are worked out for you. The Order of Merit and quarter pages update straight away.

## Checking a quarter
Admin > Check & export > Make a spreadsheet of this quarter. It builds a separate Google Sheet whose totals are formulas, with a check that every round paid out exactly players x 100 points. Download it as Excel from Google Sheets if you want.

## 1 January
Nothing to do. The live quarter switches to Winter 2027 on its own and the quarter page shows "about to start" until the first result goes in. Past quarters stay available, e.g. `quarter.html?q=Autumn 2026`.

## Notes
- Editing or deleting a round recalculates that quarter. Past quarters are never touched unless you edit one of their rounds.
- The Audit tab logs every change.
- The old OOM admin page and workbook upload are no longer needed.
