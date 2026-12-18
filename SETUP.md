# Sunday Golf Hub: setup (about 15 minutes, once)

## 1. Create the Google Sheet
1. New Google Sheet called **Sunday Scores**.
2. Rename the first tab **Scores**; File > Import `data/scores_seed.csv` into it (Replace current sheet). Columns: Timestamp, Player, Course, Date, Front, Back, Total.
3. Add a second tab called **Players**; import `data/players_seed.csv` into it. To add a new player later, just type the name at the bottom of this tab.
4. Format column D (Date) of Scores as Plain text so dates stay as yyyy-mm-dd.

## 2. Add the script
1. In the sheet: Extensions > Apps Script. Replace everything with `apps-script/Code.gs`.
2. (Optional) Project Settings > Script properties > add `ENTRY_CODE` with a club code. The form then asks for it.
3. Deploy > New deployment > Web app. Execute as **Me**, access **Anyone**. Copy the URL ending `/exec`.

## 3. Connect the pages
Paste the `/exec` URL into `const API_URL=""` in **two** files: `enter-score.html` and `score-centre.html`.

## 4. Upload to GitHub (EGCGolf/SundayGolfHub)
Upload everything in this folder keeping the layout, then Settings > Pages > Deploy from branch `main`, folder `/ (root)`.
The OOM admin page stays on Google Apps Script and is not in the repo. The old Score Centre updater is no longer needed.

## Notes
- The repo and site are public: the `/exec` URL is visible, so use ENTRY_CODE if you want to stop strangers submitting.
- Submitting the same name and date again replaces the earlier score, so corrections are easy. You can also edit the sheet directly.
- If the sheet cannot be reached, the Score Centre shows the scores embedded in the page (to 29 Nov 2026).
- Still to wire up: the OOM page keeps its current data source (the OOM admin workbook upload).
