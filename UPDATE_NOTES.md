# Update: UK dates, new home order, simpler quarter page, last-quarter page, announcements, WhatsApp share

## A. Update the two Google scripts (keeps the same web app links)
Do this for **both** sheets (Enville OOM and Sunday Scores):
1. Extensions > Apps Script. Replace the code with the new file (`apps-script/oom/Code.gs` for Enville OOM, `apps-script/scores/Code.gs` for Sunday Scores). Save.
2. Deploy > **Manage deployments** > pencil icon > Version: **New version** > Deploy. (Do not make a "New deployment": that would change the link.)
3. Reload the sheet. In the new menu choose **Convert dates to UK format (run once)**. This turns the dates into real dates shown as dd/mm/yyyy and sets the sheet to the UK. New rows from then on are saved the same way.

## B. Upload to GitHub (root of EGCGolf/SundayGolfHub)
`index.html`, `quarter.html`, `last-quarter.html`, `oom.html`, `admin.html`, `enter-score.html`, `score-centre.html`.
`enter-score.html` and `score-centre.html` already contain your score-form link, so they are safe to replace. Do **not** replace `config.js`.
You can delete `stat-packs/autumn-26.html`; `last-quarter.html` replaces it.

## What changed
- Dates are DD/MM/YY on every page. The score form and admin now use a Sunday dropdown ("Sun 20/12/26") with "Another date..." for anything else.
- Home order: Submit score, This quarter, Last quarter, Weekly scores & stats, Order of Merit (all time). The newest announcement shows above the cards.
- Crest on every page returns to the home page.
- `quarter.html` (in play): announcements, leaderboard with the gap to the spot above, each week's results (latest open), race to the title, top 5 finishes, Who's won the 9's, winning scores. WhatsApp buttons share the leaderboard or any single round.
- `last-quarter.html`: rolls over by itself (Autumn 2026 from 1 January, then Winter 2027 from 1 April). Big winner photo at the top (upload it in admin > Photos), then the full stat pack including Biggest Scorers.
- Admin has a News tab to post and remove announcements.
