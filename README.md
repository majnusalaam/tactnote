# TactNote — Setup Guide
*Created by Ajmeroli*

One app for mobile (Android APK with real alarms) and laptop (web page). All data lives in **your personal Google Sheet**. Meeting recordings go to **your Google Drive**. Everything is free.

```
apps-script/Code.gs              → paste into Google Sheet (backend)
docs/index.html                  → the app (laptop web page + inside the APK)
.github/workflows/build-apk.yml  → builds the APK for you on GitHub (free)
package.json, capacitor.config.json → APK build settings
```

---

## Step 1: Google Sheet backend (10 min)

1. Log in to your **personal** Google account → create a new Google Sheet named `TactNote`.
2. **Extensions → Apps Script**. Delete the sample code and paste all of `apps-script/Code.gs`. Save.
3. In the function dropdown choose **setup** → **Run** → approve the permissions (Advanced → Go to project).
   This creates the default admin login: **user `ajmer` / password `123456`**. Change it after your first sign-in.
4. **Deploy → New deployment** → type **Web app** → Execute as: **Me** → Who has access: **Anyone** → Deploy → copy the **Web app URL** (ends with `/exec`).
5. *(Optional backup)* Run **installDailyEmail** once. Every user who has an email address set gets a 9 AM list of their pending tasks.

The sheet now has tabs: **Tasks, StatusLog, TimeLog, Recordings, People, Categories** and a hidden **Users** tab (passwords are stored as salted hashes, never as plain text).
"Anyone" access is safe here: every request needs a valid login session, and each user only ever gets their own rows back.
**Upgrading from the first version?** Paste the new Code.gs, run **setup** again, then Deploy → Manage deployments → Edit → Version: **New version**. Your existing rows are assigned to `ajmer`.
**Forgot the admin password?** In Apps Script, open `resetPasswordManually`, set the user and new password, then Run.

> If you change `Code.gs` later: Deploy → Manage deployments → Edit → Version: **New version**. The URL stays the same.

## Step 2: Laptop (5 min)

1. Create a free GitHub account → **New repository** → name `taskpulse` → **Public** → Create.
2. **Add file → Upload files** → drag in everything from this folder (keep the folders) → Commit.
   (The `.github` folder is hidden on some PCs. Enable "show hidden files", or create the file
   `.github/workflows/build-apk.yml` via **Add file → Create new file** and paste its contents.)
3. Repo **Settings → Pages** → Source: *Deploy from branch* → Branch `main`, folder **/docs** → Save.
4. After about 1 min your app is at `https://<your-github-name>.github.io/taskpulse/`. Bookmark it, or in Chrome use ⋮ → *Cast, save and share* → *Install page as app*.
5. Open it → login screen → tap **⚙ Server** → paste the Web app URL once → sign in as `ajmer` / `123456`.
   *Shortcut:* open `docs/index.html` in GitHub (✏️ edit), find `const API_URL='';`, paste your URL between the quotes and commit. After that, nobody needs to enter the server URL on any device.

The code is public, but your data and token are not: both stay in your Sheet and browser.

## Step 3: Android APK (10 min, no Android Studio needed)

1. In the GitHub repo open the **Actions** tab → enable workflows if asked → **Build APK** → **Run workflow**.
   (Each upload to `main` also triggers a build.)
2. Wait about 6–8 min for the green ✓ → open the run → **Artifacts → TactNote-APK** → download the zip → unzip → `TactNote.apk`.
3. Send it to your phone (Drive / WhatsApp to self) → open → allow **Install unknown apps** → Install.
4. Open the app → sign in (⚙ Server URL first, unless you set API_URL) → **Settings** → tap **Allow notifications** → tap **Exact alarm setting** and turn it ON → **Test alarm**.

### Must-do on Indian Android phones (Vivo, Oppo, Xiaomi, Realme, Samsung)
Without these, the phone's battery saver will kill your alarms:
- Settings → Apps → TactNote → **Battery → Unrestricted / No restrictions**
- **Autostart: ON** (Xiaomi/Vivo/Oppo)
- Recent apps → long-press TactNote → **Lock** (Xiaomi/Realme)

---

## Users & login
- **Each user has their own dashboard:** their own tasks, time logs, recordings, people master and categories. Nobody can see another user's data.
- **Admin** (Settings → Users): add a user (ID, name, password, role, optional email), reset a user's password, make admin/user, deactivate. Deactivating or resetting a password signs that user out on all devices.
- **Every user:** Settings → My account → change password · Sign out.
- **Web app:** you're signed out 1 hour after signing in (reloading the page doesn't extend it).
- **Android app:** the first sign-in uses user ID + password. After that the app stays signed in, and every time you open it (or return after more than 1 minute away) it asks for your **fingerprint** only. Your phone's PIN/pattern works as a backup if the fingerprint fails. Turn it off under Settings → My account → Fingerprint unlock.
- **Sign out** manually → the next open asks for user ID + password again (on both web and Android).
- **Security:** 5 wrong attempts lock that user ID for 15 minutes. A banner stays on screen while the default password `123456` is in use.
- **Keep screen awake** (Settings): ON by default while recording a meeting, optional while a task timer runs. Android uses a native keep-awake; the web app uses the browser's Screen Wake Lock (Chrome/Edge; works while the tab is visible). During a recording, **🌙 Dim screen** blacks out the display to save battery (double-tap to wake). Pressing the power button still turns the screen off, so don't press it while recording.
- **Welcome screen** after every sign-in/unlock (tap to skip). **Congratulations screen with flowers** for 5 seconds whenever a task moves to Completed (tap to close).

## Meeting transcription (Telugu · Tamil · Hindi · English → English)
After you stop a recording, Google Gemini transcribes it, translates it to English, labels speakers, and writes a summary, decisions and action items. You get it in the app (Meeting → View transcript) and as a Google Doc in the Drive folder **TactNote Transcripts**.

**One-time setup (admin):**
1. Go to **aistudio.google.com** with your personal Google account → **Get API key** → **Create API key** → copy it (starts with `AIza`).
2. Apps Script: paste the new `Code.gs` → Save → choose **setup** → **Run** → approve the new permissions (internet access, triggers, Google Docs).
3. Deploy → Manage deployments → ✏️ Edit → Version: **New version** → Deploy.
4. App → Settings → **Meeting transcription** → paste the key → **Save & test** → you should see "✓ Key works".

**How it runs:**
- The app records in 8-minute parts behind the scenes (one meeting can have several audio files). A single Google request stops after ~60 seconds, so each part is transcribed separately and then joined.
- Transcription runs in the background on Google's side, so you can close the app. A 1-hour meeting usually takes about 5–15 minutes. The Meeting tab updates every 30 seconds while it's working.
- Action items have **＋ Task** buttons. Due dates written as dates (YYYY-MM-DD) become the task deadline; others are kept in the task notes.
- If something fails, tap **↻ Retry**. Only the failed parts run again.

**Privacy and cost:**
- On Google's **free** tier, Google may use the audio to improve its products and people may review it. For confidential company meetings, turn on billing for the key in AI Studio. It then costs roughly a few rupees per hour of meeting and isn't used for training.
- Free-tier limits: many meetings in a day may hit Google's rate limits. Parts then wait and retry automatically.

**Accuracy:** good for clear speech, weaker with people talking over each other, heavy background noise or very fast code-mixed speech. Names, ₹ amounts and figures can come out wrong, so check them before sharing. Speakers are labelled "Speaker 1, 2…" unless someone is addressed by name, and labels can change between 8-minute parts.

## Meeting mode: calls diverted while recording (Android)
While a meeting is being recorded, TactNote declines incoming calls and your network forwards them to the number you choose. VIP numbers still ring. Afterwards you see who called, with Call back buttons.

**One-time setup (Settings → Meeting mode · calls):**
1. Type the forward-to number → **Set up** → the dialer opens with `**67*number#` → tap **Call**. This is your operator's "forward when busy". To remove it later, tap **Remove forwarding** (`##67#`).
2. **Allow call screening** → choose **TactNote** → **Set as default**. Your normal dialer and caller-ID app still work.
3. Add VIP numbers (family, MD) that should always ring.

**Notes:**
- Needs Android 10 or newer.
- Outside recordings, calls you decline yourself are also forwarded (that's how "forward when busy" works).
- If the app is closed or crashes during a meeting, Meeting mode switches off by itself within 20 minutes.
- Your operator may charge for forwarded calls depending on your plan.
- If a call or another app takes the microphone, the recording pauses and continues by itself in a new part. The transcript joins the parts as usual.

## Deleting meeting data
Meeting tab → on any meeting, **🗑 Delete…** → choose:
- **Recording (audio) only:** deletes the audio from Drive. The transcript stays.
- **Transcript only:** deletes the transcript, summary and Google Doc. The audio stays, so you can transcribe again.
- **Entire meeting:** removes it from the list, with its audio, transcript and Doc.

Tasks, action-item tasks and time logged are **never** touched; delete those from the task board. Files go to Google Drive's trash (restorable for 30 days). Deleting is blocked while a transcription is still running.

## Long recordings: upload, status and partial transcripts
- Each 8-min part uploads as soon as it is recorded, not only after Stop.
- A part that fails retries by itself after 30 s, 1, 2, 4… up to 30 min, and at once when the app opens, the network returns, or you sign in. One bad part never blocks the others.
- The copy on the phone is deleted only after the server confirms the file. Sending the same part twice never makes a second row or file.
- Status on the Meeting page and in the task pane:
  - `⬆ Uploading 4 of 11` on the device that holds the parts, with the last error, **Retry upload** and **💾 Save audio to phone** (saved to Documents/TactNote).
  - `⚠ 3 of 11 parts uploaded · 62 min missing` everywhere else, with "Open TactNote on the device you recorded with".
- **Transcribe available parts** joins only the uploaded parts. It marks the gap with clock times ("Audio missing 10:14–11:16") in the transcript, summary and Doc. When the missing parts arrive later, the full transcript is rebuilt by itself (or press **Rebuild full transcript**). Finished parts are not transcribed again.
- Transcribe always tells you what happened: started, already done, parts missing, or the exact error.
- Sign-out and Delete warn you when parts have not uploaded yet.
- **Android limit:** Android pauses the app when it is in the background or the screen is off, so uploads continue only while TactNote is open. While parts are waiting, the app keeps the screen on.

## APK updates without uninstalling (one-time setup)
1. In the repo, click **Code → Codespaces → Create codespace on main**.
2. In its terminal run:
   `keytool -genkeypair -v -keystore tactnote.keystore -storepass android -alias androiddebugkey -keypass android -keyalg RSA -keysize 2048 -validity 10000 -dname "CN=TactNote,O=Ajmeroli,C=IN" && base64 -w0 tactnote.keystore > ks.txt`
3. Open `ks.txt`, copy all of it. Repo **Settings → Secrets and variables → Actions → New repository secret**: name `ANDROID_KEYSTORE_B64`, value = the copied text.
4. Download `tactnote.keystore` and keep it safe. Do NOT commit it. Then delete the codespace.
5. Every build after this is signed with the same key, so new APKs install over the old one. **The first build with the key still needs ONE uninstall** (the old app was signed with a random key). Before you uninstall, make sure the Meeting page shows nothing as "Uploading".

## Themes
Settings → **Theme:** Leather or Glassy, each with Dark/Light mode (also the switch at the top right) and its own colour choices.

## How it works

| Need | How |
|---|---|
| Fields | Task, Category, Priority, Date, Daily reminder time, Deadline, People (multi-select from master), Status, Notes |
| Status → Completed | CompletedOn timestamp saved; the change is written to **StatusLog** (same Tasks sheet, no copying) |
| Alarms (APK) | Daily at each open task's reminder time until it's completed · Deadline alert *N* days before and on the day · daily summary alarm. Tapping an alarm opens that task. Alarms are rescheduled on every change/sync. |
| Alarms (laptop) | Pop-up only while the page is open. Optional 9 AM email digest. |
| Time tracking | ▶ timer on each task card **and** ⏱ manual minutes. Both go to **TimeLog** with source = timer / manual / meeting. |
| Meeting recording | Meeting tab → pick a task or type a title → record → stop. Time logs automatically; audio uploads to Drive folder *TactNote Recordings*, link in **Recordings** sheet. |
| Analysis | Time by category, by people, top tasks, 14-day trend, weekday, on-time %, open-task ageing, capture source. Periods: 7d / 30d / month / FY / all. |
| Done log for management | Date range → day-wise completed + worked-on tasks with time → **Export CSV** or **Print / PDF** |
| Offline | Changes are saved on the device and queued; they sync when you're back online. Recordings wait on the device until uploaded. |
| Background | Settings → 5 animated gradients or **+** to add your own images (stored per device) |

## Known limits
- **Recording:** keep the app open and the screen on. Android may pause recording if you switch apps or lock the phone. Max about 2 hours per recording (upload size limit). Tell people in the meeting you're recording.
- **Alarm text** is fixed when the alarm is scheduled. It refreshes every time you open the app.
- **"Time by people"** counts each task's full time for every person tagged, so the rows add up to more than 100%.
- **The APK is a debug build** (sideload only, not Play Store), which is fine for personal use. To update, re-run the workflow and install over the old app; data is kept.
- **Personal vs company data:** this sheet is in your personal account. Check company policy for business data.
