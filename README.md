# Presentation Polls

A pre-session audience poll that runs without TrainTeachLead.com. The pages are hosted by GitHub Pages and the votes are stored in Supabase (project: Presentation Polls).

## The three pages

Replace `POLL-NAME` with the poll's short name (for example `demo`).

| Page | Address | Use |
| --- | --- | --- |
| Vote | `index.html?p=POLL-NAME` | The QR code on the title slide points here. |
| Results | `results.html?p=POLL-NAME` | Open in a browser during the talk. Refreshes itself every 3 seconds. |
| Status | `status.html` | Open the day before to confirm the database is awake. |

### Results page options

For a poll with two sections (such as I observe and I am), the results page totals every answer under each heading and shows the two sections side by side. It does not step through individual questions.

Add these to the end of the results address if needed:

- `&s=1` shows the saved results from session 1.
- `&qr=1` shows a small Scan to vote code for latecomers.
- `&every=5` changes the refresh interval to 5 seconds.
- Press `F` for full screen.

If the connection drops, the results page keeps the last numbers on screen and keeps retrying.

## Running the same talk twice (sessions)

The status page has a **Presenter controls** section that needs the presenter passcode. **Start a new session** clears the results screen and lets every phone vote again. Earlier sessions are saved, not deleted, and stay linked on the status page. **Go back to session N** undoes a reset.

The passcode is stored only as a one-way hash in the database. Eight wrong passcodes within 15 minutes lock the controls for 15 minutes.

## Keep-alive

Supabase pauses free projects that show low activity over a 7-day period and says a few database requests each day is typically enough to prevent it. The workflow in `.github/workflows/keepalive.yml` makes three database calls every 4 hours. An earlier version pinged every other day, and the project was paused in late December 2026. More frequent calls lower the risk but Supabase does not guarantee them; only a paid plan rules out a pause.

The workflow also commits `heartbeat.txt` about every 5 days so GitHub keeps the schedule running; GitHub switches off schedules in public repositories after 60 days without activity.

The status page shows when the last ping landed and who sent it. If the last ping is more than 1 day old, it shows a warning.

## Day-before checklist

1. Open `status.html`. It should say **Database is awake**.
2. Confirm the poll is listed as Open with the response count you expect.
3. Scan the QR code on the title slide with a phone on cell data and send a test vote.
4. Open the results page on the presentation laptop and confirm the vote appears.

## How votes are protected

- Each phone gets one answer per question. Sending again changes the answer instead of adding a vote.
- The web pages can only call five database functions. Individual votes cannot be read from outside; only totals are returned.
- This is suited to a conference audience. It is not built to stop a determined person from voting on several devices.

## Adding or changing a poll

Polls live in the Supabase tables `polls`, `questions` and `options`. Each poll has its own short name, so every presentation can have its own poll and its own QR code.

## Polls loaded

| Poll | Short name | Vote page |
| --- | --- | --- |
| How to Kill Micromanagement (Virginia Fire Rescue Conference, Feb 20, 2027) | `micromanagement` | https://auxitrooper-ctrl.github.io/poll/?p=micromanagement |

## Live results inside PowerPoint

The `powerpoint` folder has a results slide built from native PowerPoint shapes (all named `LP_...`) and a macro module, `LivePollResults.bas`, that refreshes those shapes every 3 seconds during the slide show. It reads the plain-text totals from the database function `poll_totals_text`. Windows PowerPoint only; the deck must be saved as `.pptm` with macros enabled.

The browser results page remains the backup if macros are blocked on the presenting computer.
