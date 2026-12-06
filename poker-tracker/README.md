# Poker Night Tracker

Three takes on the same problem: a weekly home game ($30 buy-in, ~9 regulars) where nobody
wants to do the money maths at midnight, and everyone wants to know who's actually up for the season.

| Version | What it is | Best for |
|---|---|---|
| **v1 – Quick Settle** (`v1-quick-settle/index.html`) | One-screen calculator: buy-ins + final chip counts → each player's result and the fewest payments to settle. No history. | The host, at the end of the night, on a phone. |
| **v2 – Season Tracker** (`v2-season-tracker/index.html`) | Full app: roster, game-night entry, automatic settle-up, leaderboard (net, win %, avg, best/worst, form), "season race" chart, history with editing, backup/restore. | Running the league week after week. **Recommended.** |
| **v3 – Spreadsheet** (`v3-spreadsheet/poker-league.xlsx`) | Formula-driven workbook: Game Night calculator, a Log (one row per game), Leaderboard and cumulative chart. Rebuild with `python3 build_sheet.py`. | Groups that live in Google Sheets / Excel. |

## How the money maths works

- **Pot** = buy-ins (including rebuys) × buy-in amount.
- **Chip value** = buy-in ÷ chips per buy-in (e.g. $30 / 300 chips = $0.10).
- If the final chip count doesn't match what was handed out (miscount, dropped chip), the apps flag it and
  share the pot out in proportion to chips counted, so the money always balances to $0.
- **Settle-up** (v1, v2): biggest loser pays biggest winner first, repeated — this gives at most
  *players − 1* payments, usually fewer. The spreadsheet uses the simpler "everyone settles with the host" method.

## Running it

- v1 / v2: just open `index.html` in any browser (works offline). v2 saves in that browser and has a
  Copy backup / Load backup box under *Players*.
- The hosted v2 artifact can save to a shared online database, so everyone with access sees the same standings.
- v2 opens with sample data so you can see it working; hit **Clear it and start my league** to begin.

## Install on iPhone (works like an app)

v2 is an installable web app. Once GitHub Pages is on (Settings → Pages → deploy from this branch, root folder):

1. On the iPhone, open **https://vinay99711.github.io/Education/poker-tracker/v2-season-tracker/** in **Safari**.
2. Tap **Share** → **Add to Home Screen** → **Add**.
3. Open *Poker League* from the home screen: full screen, own icon, works offline.

Data is stored on that phone (use Players → Copy backup to move it).

## Scaling later

The data model (players, games, entries per game) is already what a multi-group backend would use;
the next step would be accounts + a database (e.g. Supabase/Firebase) and a group invite link.
