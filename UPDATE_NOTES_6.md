# Update 6 (complete package: includes everything from update 5, so install this one on its own)

## 1. Scripts (both Google Sheets), same links
- **Enville OOM** sheet: replace the code with `apps-script/oom/Code.gs`.
- **Sunday Scores** sheet: replace the code with `apps-script/scores/Code.gs`.
Extensions > Apps Script > replace code > Save > Deploy > **Manage deployments** > pencil > Version: **New version** > Deploy.
Then reload each sheet and use its menu:
- Both sheets: **Turn on monthly backups** (allow the Drive permission).
- Sunday Scores sheet: **Set admin code(s)**. Use the *same* code as the Enville OOM sheet, so one sign-in in the admin page covers both. (Needed for fixing scores.)
- Enville OOM sheet: if you have not already, **Convert dates to UK format** and **Set admin code(s)** (8+ characters).

## 2. config.js
Make sure it has both lines (the second link is the `API_URL` from `enter-score.html`):
`window.OOM_API_URL = "https://script.google.com/macros/s/.../exec";`
`window.SCORES_API_URL = "https://script.google.com/macros/s/.../exec";`

## 3. Upload to the repo root
Everything in this folder, keeping the `assets` folder (now 36 files, including the Excel tool that only loads when you press Download). Do not replace `config.js`.

## What's new
- **Hub:** new cards for Records, Head to Head and Year in Review.
- **Records** (`records.html`): round wins, top-5 finishes, quarter titles, longest winning run, biggest weeks, best scores, 9's wins, biggest and smallest fields, plus best round / front 9 / back 9 / average from every submitted score.
- **Head to head** (`h2h.html`): pick two players. Order of Merit record side by side, averages and best rounds, last five rounds, and who has beaten whom on the days both played.
- **Year in review** (`year.html`): the year's champion (four quarters added together), the four quarter winners, headline numbers, the annual table, most wins and 9's winners. Choose any year.
- **Form guide:** a new tab in the Score Centre (last five rounds for everyone, with a trend) and a form block on each player's stats card.
- **Movers:** the live leaderboard and both WhatsApp shares show who moved up or down since the last round (or "new").
- **Missing scores + nudge:** on Add a round, once scores exist for the date, the admin lists active players who have not submitted. Tap a name to leave it out, then send a WhatsApp nudge.
- **Fix a score** (admin > Scores): pick a date, edit or delete a submitted score, or add a missing one.
- **Download everything as Excel** (admin > Check & export): standings, rounds, results, every submitted score, payouts and players.
- **Money** (admin > Money): set to £2 per player per round: 50p overall winner, 50p front 9, 50p back 9, 50p team side. Change any amount if the real split differs. Tracking starts on 01/01/27 (change the start date if you want). Shows what each winner is owed with a "Mark all paid" button, and a payout list per quarter. There is a new "Team side winners" box when adding a round; type the winning team or player there. Money is only visible when signed in to the admin.
