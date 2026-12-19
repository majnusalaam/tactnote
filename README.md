# TaskPulse — Setup Guide
*Created by Ajmeroli for SSKL*

One app for mobile (Android APK with real alarms) and laptop (web page). All data lives in **your personal Google Sheet**. Meeting recordings go to **your Google Drive**. Everything is free.

```
apps-script/Code.gs              → paste into Google Sheet (backend)
docs/index.html                  → the app (laptop web page + inside the APK)
.github/workflows/build-apk.yml  → builds the APK for you on GitHub (free)
package.json, capacitor.config.json → APK build settings
```

---

## Step 1: Google Sheet backend (10 min)

1. Log in to your **personal** Google account → create a new Google Sheet named `TaskPulse`.
2. **Extensions → Apps Script**. Delete the sample code and paste all of `apps-script/Code.gs`. Save.
3. In the function dropdown choose **setup** → **Run** → approve the permissions (Advanced → Go to project).
4. **View → Logs** (or Execution log) → copy the **TOKEN** shown.
5. **Deploy → New deployment** → type **Web app** → Execute as: **Me** → Who has access: **Anyone** → Deploy → copy the **Web app URL** (ends with `/exec`).
6. *(Optional backup)* Run **installDailyEmail** once to get a 9 AM email listing pending tasks.

The sheet now has tabs: **Tasks, StatusLog, TimeLog, Recordings, People, Categories**.
"Anyone" access is safe here: every request must carry your TOKEN, so nobody can read or write without it.

> If you change `Code.gs` later: Deploy → Manage deployments → Edit → Version: **New version**. The URL stays the same.

## Step 2: Laptop (5 min)

1. Create a free GitHub account → **New repository** → name `taskpulse` → **Public** → Create.
2. **Add file → Upload files** → drag in everything from this folder (keep the folders) → Commit.
   (The `.github` folder is hidden on some PCs. Enable "show hidden files", or create the file
   `.github/workflows/build-apk.yml` via **Add file → Create new file** and paste its contents.)
3. Repo **Settings → Pages** → Source: *Deploy from branch* → Branch `main`, folder **/docs** → Save.
4. After about 1 min your app is at `https://<your-github-name>.github.io/taskpulse/`. Bookmark it, or in Chrome use ⋮ → *Cast, save and share* → *Install page as app*.
5. Open it → **Settings** → paste the Web app URL + TOKEN → **Save & Sync**.

The code is public, but your data and token are not: both stay in your Sheet and browser.

## Step 3: Android APK (10 min, no Android Studio needed)

1. In the GitHub repo open the **Actions** tab → enable workflows if asked → **Build APK** → **Run workflow**.
   (Each upload to `main` also triggers a build.)
2. Wait about 6–8 min for the green ✓ → open the run → **Artifacts → TaskPulse-APK** → download the zip → unzip → `TaskPulse.apk`.
3. Send it to your phone (Drive / WhatsApp to self) → open → allow **Install unknown apps** → Install.
4. Open the app → **Settings** → paste URL + TOKEN → Save & Sync → tap **Allow notifications** → tap **Exact alarm setting** and turn it ON → **Test alarm**.

### Must-do on Indian Android phones (Vivo, Oppo, Xiaomi, Realme, Samsung)
Without these, the phone's battery saver will kill your alarms:
- Settings → Apps → TaskPulse → **Battery → Unrestricted / No restrictions**
- **Autostart: ON** (Xiaomi/Vivo/Oppo)
- Recent apps → long-press TaskPulse → **Lock** (Xiaomi/Realme)

---

## How it works

| Need | How |
|---|---|
| Fields | Task, Category, Priority, Date, Daily reminder time, Deadline, People (multi-select from master), Status, Notes |
| Status → Completed | CompletedOn timestamp saved; the change is written to **StatusLog** (same Tasks sheet, no copying) |
| Alarms (APK) | Daily at each open task's reminder time until it's completed · Deadline alert *N* days before and on the day · daily summary alarm. Tapping an alarm opens that task. Alarms are rescheduled on every change/sync. |
| Alarms (laptop) | Pop-up only while the page is open. Optional 9 AM email digest. |
| Time tracking | ▶ timer on each task card **and** ⏱ manual minutes. Both go to **TimeLog** with source = timer / manual / meeting. |
| Meeting recording | Meeting tab → pick a task or type a title → record → stop. Time logs automatically; audio uploads to Drive folder *TaskPulse Recordings*, link in **Recordings** sheet. |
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
