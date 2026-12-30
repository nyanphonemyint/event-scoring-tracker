# Event scoring tracker

A live scoreboard for team events, built with Google Sheets and Apps Script.

During my internship I kept score at live team events. Teams send their challenges quickly, and adding points by hand leads to mistakes. This is a clean version of that idea, with invented teams and challenges.

![Leaderboard](screenshot.png)

## What it does

- Creates one tab for each team, with a ✅ or ❌ choice for every challenge
- Fills in the time when a challenge is marked ✅
- Adds up the points and updates the leaderboard straight away
- Breaks a tie by time: the team that reached the score first is ahead
- Clears all results from a menu, ready for the next event

## How to use it

1. Open a new Google Sheet, then **Extensions > Apps Script**.
2. Delete the sample code, paste in [Code.gs](Code.gs) and save.
3. Choose `setup` at the top, click **Run**, and allow access when Google asks.
4. Go back to the sheet. The team tabs and the leaderboard are ready.

To use it for your own event, change `TEAMS` and `CHALLENGES` at the top of the code and run `setup` again.

## How it works

| Part | Job |
| --- | --- |
| `setup` | Builds the team tabs, scores and leaderboard |
| `onEdit` | Fills in or clears the time when a result changes |
| `resetResults` | Clears the results and keeps the challenges |
| Sheet formulas | Work out scores and positions |

The scores use formulas instead of code, so anyone can click a cell and see how a number was made.

## Limits

`setup` clears earlier results, so run it before an event, not during one.

Built with Google Apps Script and Google Sheets, with help from AI.
