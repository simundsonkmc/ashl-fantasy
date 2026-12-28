# ashl-fantasy

A mid-season fantasy pool for one rec hockey team. Each teammate picks one player from each bucket of their own roster.

- `index.html` is the whole website. It has no build step.
- `Code.gs` is the Google Apps Script that stores picks and stats in a Google Sheet.

## Rules

| Stat | Points |
| --- | --- |
| Game played | +0.5 |
| Goal (skater) | +2 |
| Goal (goalie) | +50 |
| Assist | +1 |
| Penalty minute | -0.5 |
| Goalie win (not a shutout) | +2 |
| Goalie loss | 0 |
| Goalie shutout (no win points on top) | +5 |

The live rules come from the Settings tab of the sheet. Change them there and the site follows.

- Players are split into buckets in the Roster tab. Everyone picks one player from each.
- Each person can pick from the start time in the Roster tab's "Can pick from" column until picks lock.
- You can't pick yourself.
- Each player can be picked 3 times, first come, first served.
- Picks stay hidden until they lock.

## Connecting the sheet

1. In the Google Sheet, open **Extensions > Apps Script**, paste in `Code.gs` and save. On a blank sheet, run `setup` once to make the tabs.
2. Choose **Deploy > New deployment > Web app**, run as **Me**, with access for **Anyone**.
3. Put the web app URL in `const API = ""` in `index.html`. While it is empty, the page is a preview with made-up players.

After changing `Code.gs`, deploy it again with **Deploy > Manage deployments > Edit > New version** so the URL stays the same.
