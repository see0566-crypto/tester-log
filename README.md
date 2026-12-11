# Game Tester Log

A one-page log for game testers: a timer that saves testing time, plus a quick
form to report a **Defect** or an **Enhancement**. Every entry becomes a row in a
Google Sheet that Shawn owns.

- `index.html` — the page (hosted on GitHub Pages).
- `apps-script/Code.gs` — the Google Sheets back end.

## One-time setup (about 5 minutes)

1. Create a new Google Sheet (for example "Game Tester Log").
2. In the Sheet: **Extensions > Apps Script**. Delete what's there, paste in all of
   `apps-script/Code.gs`, and save.
3. In the Apps Script editor pick **setup** from the function menu and press **Run**.
   Approve the permission prompt (it only touches this Sheet). You'll get three tabs:
   **Log**, **Games** and **Summary**.
4. **Deploy > New deployment**, type **Web app**, *Execute as:* **Me**,
   *Who has access:* **Anyone**. Press **Deploy** and copy the web app URL
   (it ends in `/exec`).
5. Put that URL in `SCRIPT_URL` near the top of the script in `index.html`
   (or send it to Claude to do it).
6. Turn on GitHub Pages: repo **Settings > Pages > Source: GitHub Actions**. The workflow in
   `.github/workflows/pages.yml` publishes the page on every push to main (rerun it from the
   **Actions** tab if needed).

Testers then open https://see0566-crypto.github.io/tester-log/, type their first name once,
pick the game, and press **Start**.

## Using the Sheet

- **Log**: every timer session, defect and enhancement, newest at the bottom.
- **Games**: the list testers pick from. Edit it any time.
- **Summary**: hours by tester and month, and defect/enhancement counts. Use it for pay.
- **Files** (column J): links to problem reports the games send by themselves (Wild Rescue Vet & Zoo: pause menu >
  Report a problem, or F8). They're zips in the **Tester Log uploads** folder in your Google Drive: a picture of the
  screen, the game's logs and the save. Only you can open them.

The timer runs on the tester's own device and keeps going if the page is closed.
If you change `Code.gs` later, use **Deploy > Manage deployments > Edit > New version**
so the URL stays the same.
