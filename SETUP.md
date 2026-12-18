# Client Timer — setup (10 minutes, $0)

## 1. Google Sheet
1. Create a new Google Sheet (or use an existing one).
2. Rename one tab to `Clients`. Put a header `Client` in A1, and list your client names starting in A2.
3. Leave a second tab, or let the script create one — it will auto-create `TimeLog` on first use with headers: Client, Start Time, End Time, Duration (hrs), Date.

## 2. Apps Script backend
1. In the sheet: `Extensions > Apps Script`.
2. Delete the placeholder code, paste in the contents of `Code.gs` from this folder.
3. `Deploy > New deployment > Web app`.
   - Execute as: **Me**
   - Who has access: **Anyone** (the access code from step 6 keeps others out)
4. Authorize when prompted (it's your own script/sheet).
5. Copy the **Web app URL** it gives you.
6. In the editor, choose `createAccessCode` in the function list, press **Run**, and copy the code from the execution log. The app asks for it once on each device.

### Updating an existing installation
1. Replace the contents of `Code.gs` in the Apps Script editor and save.
2. Run `createAccessCode` and copy the code.
3. `Deploy > Manage deployments`, edit the current deployment, choose **New version**, then **Deploy**. The URL stays the same.
4. Archive any other active deployments: they still run the old code, which has no access code.

## 3. Front end
1. Open `index.html`, find `const SCRIPT_URL = 'PASTE_YOUR_APPS_SCRIPT_WEB_APP_URL_HERE';` and paste your URL in.
2. Host the folder for free on **GitHub Pages**:
   - Create a new GitHub repo, push this `client-timer` folder to it.
   - Repo Settings > Pages > Deploy from branch > root.
   - You'll get a URL like `https://yourname.github.io/client-timer/`.

## 4. Install on your phone
1. Open the GitHub Pages URL in Safari (iPhone) or Chrome (Android).
2. Share icon > **Add to Home Screen**.
3. Open it from the home screen — it launches full-screen, no browser bar.

## Using it
- Pick a client, tap the big button to start. It turns green and shows elapsed time.
- Tap again to stop — it writes Start, End, Duration, and Date into `TimeLog`.
- If you close the app mid-session, it's fine — the running session is remembered on your phone and picks back up.

## Notes
- Everything is free: Google Sheets, Apps Script, GitHub Pages all have no cost at this scale.
- If you'd rather not use GitHub, any free static host works (Netlify, Vercel, Cloudflare Pages) — same 3 files.
- To add/remove clients later, just edit the `Clients` tab — no redeploy needed.
