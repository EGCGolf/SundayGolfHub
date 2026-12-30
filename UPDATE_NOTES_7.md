# Update 7 (complete package: install this on its own)

## 1. Enville OOM script only (same link)
Replace the code with `apps-script/oom/Code.gs` > Save > Deploy > **Manage deployments** > pencil > Version: **New version** > Deploy.
Google will ask you to approve new permissions (Drive for the photo folder, and email so you are told when a photo arrives). The Sunday Scores script is unchanged.

## 2. Upload to the repo root
Everything in this folder, keeping the `assets` folder. Do not replace `config.js`.

## What changed
- **Hub order and names:** Submit a Score, This Quarter, Weekly Score Results, Last Quarter, All Time Order of Merit, then Records, Head to Head, Year in Review.
- **Weekly Score Results** (the Score Centre) now opens straight on Sunday Results. The Home tab is still there.
- **Head to head** is fixed for phones: the two player pickers stack so full names show, the names sit centred above the comparison, nothing runs off the screen, and the last-five lines fit.
- **Photos for the quarter:** see below.

## How photos work
There are three separate things:
1. **Winner photo** (admin only): admin > Photos > Winner photo. Shown on the last-quarter page under the champion.
2. **Hero image** (admin only): admin > Photos > Page hero image. The big picture at the top of a quarter's pages.
3. **Photo gallery (new, everyone):** every quarter page (This Quarter and Last Quarter) has a **Photo gallery** with an **Add a photo** button. A player picks a photo (big phone photos are shrunk automatically), adds an optional name and caption, and sends it. It is **not shown straight away**: it waits for your approval, and you get an email. In admin > Photos > Photo gallery you see what is waiting, with a thumbnail, and press **Approve** or **Delete**. Approved photos appear in that quarter's gallery for everyone, and open full size when tapped. You can also add photos yourself in the same place (they go live at once) and delete any approved photo later.
The photo files are saved in a Drive folder called "Enville Golf Photos" in your Google Drive, so they do not bloat the spreadsheet. At most 10 photos can be sent per hour in total, to stop spam.
