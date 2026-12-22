# Pick 'Em

Our weekly NFL pick 'em, just for fun. A static page on GitHub Pages (`index.html`) talks to a Google Apps Script web app (`apps-script/`) that stores everything in the Pick 'Em Google Sheet.

- **Sign in with Google.** The first time someone signs in they choose their name (Ben, Gaby, Pesh, Will, Vegas, James); their email is saved next to it in the **App Players** tab. To lock things down, type everyone's Gmail address into that tab yourself. To unlink someone, clear their email.
- **Games and scores** come from ESPN's public NFL scoreboard, so nobody types in the schedule or results. Each game locks 10 minutes after its listed kickoff; no pick by then counts as missed.
- **Picks** are saved one row per player per game in the **App Picks** tab. The first time the script runs, it copies the season so far from the original **Pick 'Em** tab (nicknames like "Hawks" and "Commies" and small typos are understood; jokes are skipped).
- **Standings** rank by wins. A missed game isn't a loss, but it's a win you didn't get, and misses are counted separately. Win % only counts games picked, and a tie counts as a loss.
- **The original Pick 'Em tab stays filled in** from Week 15 on (`MIRROR_FROM_WEEK`): empty game rows get the schedule, each pick goes under the player's name, and the Week row gets each player's correct picks as games finish (the tab's Total/Points formulas do the rest). The app is the source of truth for those weeks, so edit picks in the app, not the sheet.
- **Playoffs** are their own contest, like the sheet: 1 point per correct pick in the Wild Card round, 2 Divisional, 3 Conference, 4 Super Bowl.
- **Over/unders** are read from the **Win-Loss O/U** tab and checked against each team's real record.

## Setup

### 1. Google sign-in client ID
1. Go to <https://console.cloud.google.com/>, create a project called "Pick Em".
2. **APIs & Services → OAuth consent screen**: choose External, app name "Pick 'Em", your email, then save. Under **Audience**, click **Publish app** (only the basic email scope is used, so no Google review is needed). If you'd rather keep it in Testing, add all six Gmail addresses as test users.
3. **APIs & Services → Credentials → Create credentials → OAuth client ID** → Web application.
   Authorized JavaScript origins: `https://vegasgelband.github.io`
4. Copy the client ID (ends in `.apps.googleusercontent.com`) into `GOOGLE_CLIENT_ID` in `index.html`, and into cell **D2** of the **App Players** tab (created in step 2).

### 2. Apps Script backend
With clasp:
```sh
cd apps-script
clasp create --type standalone --title "Pick 'Em"   # writes the scriptId into .clasp.json
clasp push
```
Or without clasp: create a project at <https://script.google.com>, paste in `Code.js`, and paste `appsscript.json` into the manifest (Project Settings → Show "appsscript.json").

Then, in the Apps Script editor, pick **authorize** in the function menu and click **Run**. Approve the permissions. This creates the App Players and App Picks tabs and imports the season so far (the log lists anything it skipped).

Deploy: **Deploy → New deployment → Web app**, Execute as **Me**, Who has access **Anyone**. Copy the `/exec` URL into `API` in `index.html`.

After later code changes: `clasp push`, then **Deploy → Manage deployments → Edit → New version** (keeps the same URL).

### 3. GitHub Pages
Repo **Settings → Pages**: deploy from branch `main`, folder `/ (root)`. The site is then at <https://vegasgelband.github.io/pick-em/>. On iPhone, open it in Safari and use Share → Add to Home Screen.

## Handy editor functions
- `importFromSheet` copies any picks from the original tab that aren't in App Picks yet. Safe to run again.
- `syncSheet` fills in the original tab right away (it also runs on its own after each pick and every 10 minutes while people use the app).
- `importHistory` reads the past seasons' sheets (listed in `HISTORY_SHEETS`) into the **App History** tab for the History page. Run it again after adding a sheet.
- `clearCache` forgets saved ESPN results, if a score ever looks wrong.
