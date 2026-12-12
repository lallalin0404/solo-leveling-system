# Solo Leveling System

Turn everyday activities into points, reward yourself for reaching milestones, and make daily life a little more fun.

Solo Leveling is a personal tool built with Google Apps Script and Google Sheets.
It brings daily plans, rest, goals, and rewards into one system.

## Why I built it

I wanted to make small efforts more rewarding when the results take time to show. Studying is a good example. Points give me a way to see each session add up, and rewards I choose to give me something to look forward to.

My other purpose was for rest. I wanted to schedule breaks so I could enjoy them knowing I had time set aside to pick things back up. With two separate tools, I often scheduled an activity in one and logged it again in the other after finishing. I combined them so each plan could link directly to a goal and a scoring rule.

## How it works

1. **Set a goal for a date range.** For example, give yourself two weeks to prepare for an exam and choose a task category for that goal.
2. **Plan your day and make room for rest.** Set a start time and duration, or leave an item unscheduled until you know when it fits. Use the calendar to switch dates and revisit earlier plans.
3. **Review completed activities and award points.** Mark activities as complete, then confirm the activity, time spent, or number of repetitions during the daily review. You can skip individual entries. Rest periods are excluded from scoring.
4. **Review progress and redeem rewards.** See your lifetime points, available balance, and activity history. Spend your available points on rewards you set yourself.

For example, you could set exam review to earn 10 points per hour. Once you finish and record a 30-minute review session, you earn 5 points. Any break you set aside for the same day stays visible in your plan.

## Design decisions

| Situation | How the system handles it |
| --- | --- |
| Some activities are measured in time, others in repetitions | Scoring rules can award points by the hour or by count. You can confirm what you actually did before the points are recorded. |
| A task is marked complete by mistake, or a review is submitted twice | Unmarking a task reverses the points it actually earned. Each review has an ID so a retry can be recognized and scored only once. |
| An imported plan overlaps with an existing activity | Paste the JSON to preview it, then resolve scheduling conflicts before saving. The import preserves existing completion records. |
| I want to see both how much I've earned and how much I can spend | Lifetime points and the available balance are tracked separately. Redeeming a reward deducts points from the available balance. |

## Technology and data

The interface uses HTML, CSS, and JavaScript. Google Apps Script reads from and writes to Google Sheets. Plans, scoring, and rewards share one spreadsheet so task completion can be tied to the points it earned.

| File | Purpose |
| --- | --- |
| [`index.html`](index.html) | Daily planner, calendar, goals, daily review, and rewards interface |
| [`Code example.gs`](Code%20example.gs) | Apps Script web app entry point and spreadsheet configuration example |
| [`planner.gs`](planner.gs) | Plans, goals, scheduling conflicts, and imports |
| [`upgrade.gs`](upgrade.gs) | Scoring rules, daily review, points history, and reward redemption |
| [`tests/`](tests/) | Tests for planning, imports, scoring, rewards, and interface behavior |

## Deploy to your own Google account

1. Create a Google spreadsheet and an Apps Script project.
2. Add `Code example.gs`, `planner.gs`, and `upgrade.gs` to Apps Script. Paste the contents of `index.html` into an HTML file named `Index`.
3. In Apps Script, set `SPREADSHEET_ID` to your spreadsheet ID.
4. For a blank spreadsheet, create a sheet named `UpgradeCheckpoint`. Enter `checkpoint` in A1 and paste the JSON below into A2 to start at zero points. The public release excludes the import snapshot containing personal history.
5. Deploy as a web app and set access to **Only myself**. Open the app to set up your first goal and scoring rule.

```json
{"lifetimeScore":0,"balance":0,"applied":[]}
```

## Run the tests

From the repository root, run

```sh
node --test score-logic.test.cjs tests/*.cjs tests/*.mjs
```
