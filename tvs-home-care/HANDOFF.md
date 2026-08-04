# TVS Home Care — Project Handoff / Context Dump

**Owner:** Prabal — Shri Baba Ji TVS (TVS two-wheeler dealership, Orai, UP, pincode 285001)
**Language:** Hinglish. Direct, practical. No emoji. TVS colors: blue `#0B5FB0`, red `#E4002B`.
**Coding rules:** Think before coding. Surgical/minimal edits. Preserve working logic. Never delete rows (soft-delete/VOID only). Zero hardcoding — all values from `_Config`. Sheet must stay human-readable if the portal ever dies.

---

## 1. What this system is

**TVS Home Care** = doorstep (home) vehicle service portal. It is a SEPARATE Google Apps Script project from the main Daybook.

Job lifecycle: `BOOKED → CONFIRMED → ENROUTE → ARRIVED → COMPLETED → VERIFIED`
(mid-way: `RESCHEDULED / NOT_AVAILABLE / CANCELLED / VOID`)

Job number format: `HC-YYMM-NNN`. Monthly job sheets named `Jobs YYYY-MM`.

### Two separate Apps Script projects (IMPORTANT — different deployments)
1. **Daybook project** (main cash daybook). Sheet ID: `10Qq8eCY1KXgf7qM4ngfopRDgJGuWWK8WFSOaJch9sEE`
   - Has a Home Service tab (telecaller books from here) via file `Daybook_HomeService.gs` + a block inside Daybook's `Index.html`.
   - All its `hs*` functions read/write the Home Care sheet via `openById`.
2. **Home Care project** (this one). Sheet ID: `1SuhZclkLi-HZO3rvjvKhyeC5_v8dU8G5ynuKdt98FVc`
   - Files: `Code.gs`, `Setup.gs`, `Admin.html`, `Mechanic.html`, and `Mechanics_FromDaybook.gs`
   - `doGet`: `?v=admin` → Admin.html, else → Mechanic.html.

### Who uses what
- **Telecaller** → Daybook portal → Home Service tab → books (writes into Home Care's `Jobs YYYY-MM`).
- **Mechanic** → Home Care app (Mechanic.html, no PIN) → picks own name once (saved in localStorage `hc_mech`) → sees today's jobs → confirm/arrive/complete + photos + signature.
- **Admin** → Home Care `?v=admin` (PIN 708970 in `_Config`) → tabs: Nayi booking, Job board, Verify, Report.
- **Entry person** → Daybook Home Service → Verify → creates Workshop ledger entry via existing `saveEntry`/`saveEntriesBatch`.

### Home Care `_Config` (key rows, all present & correct)
DealerName, PortalName, City=Orai, Pincode=285001, AdminPIN=708970, SlotTimes=`10-12,12-2,2-4,4-6`, SlotCapacity=1, MaxJobsPerDay=4, BookingLeadDays=7, MinAfterPhotos=2, PhotoMaxWidth=1280, PhotoQuality=0.7, ServiceTypes=`Free Service,Paid Service,Repair`, PlaceTypes, PayModes=`Cash,UPI,Pending`, NotDoneReasons, CancelReasons, ChangeReasons, **DaybookSheetId=`10Qq8eCY...`** (this one matters — see bug #B).
Sheet tabs present: `_Config, _Photos, _Cash, _Mechanics, _Areas, _Log, Jobs 2026-08`.

---

## 2. The core lesson (why editor works but app fails)

Running a function in the Apps Script **editor** uses the owner's full authorization + an "active" spreadsheet context. The deployed **web app** (`/exec`) has NEITHER. So two whole classes of bug are invisible in the editor and only bite in the app:
- `SpreadsheetApp.getActiveSpreadsheet()` returns **null** in a web app.
- `openById()` on ANOTHER file (e.g. the Daybook file) needs cross-file auth the web app may not have → throws.

Both make a server call return null/throw. The client's `withFailureHandler` was just a toast that never hid the spinner → **infinite loading**, real error hidden.

---

## 3. Bugs found & fixes (chronological)

### FIXED — Home Care app infinite spinner, bug A: `ss_()`
`Code.gs` had `function ss_(){ return SpreadsheetApp.getActiveSpreadsheet(); }` → null in web app.
**Fix (done):**
```javascript
function ss_() {
  return SpreadsheetApp.openById('1SuhZclkLi-HZO3rvjvKhyeC5_v8dU8G5ynuKdt98FVc');
}
```

### FIXED — Home Care app infinite spinner, bug B: `activeMechanics_()` pulled from Daybook
The extra file `Mechanics_FromDaybook.gs` OVERRIDES `activeMechanics_()` to read mechanics from the **Daybook** `_Staff` sheet via `openById(DaybookSheetId)`. Web app lacked cross-file auth → `apiBookingForm`/`apiMechanicJobs` returned null → spinner. ("Action Required" in the address bar = this pending auth.)
**Fix (done) — replace the whole `activeMechanics_()` in `Mechanics_FromDaybook.gs` with the simple local reader:**
```javascript
function activeMechanics_() {
  var sh = ss_().getSheetByName('_Mechanics');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return r[0] && String(r[3]).toUpperCase() !== 'NO'; })
    .map(function (r) { return { id: String(r[0]), name: String(r[1]), phone: String(r[2]) }; });
}
```
Also: `_Mechanics` sheet must have >=1 active row (MechId | Name | Phone | Active=YES). Result: **Home Care app now opens.** [DONE]

### FIXED — safety net (done): `fatal()` in Admin.html + Mechanic.html
Added a `fatal(e)` function that renders the real server error in a red box instead of a dead spinner, and pointed the boot calls' `withFailureHandler` to `fatal` (Admin: `apiBookingForm`, `apiMechanicJobs`, `hcPendingVerify`; Mechanic: `apiBookingForm` in `loadMechPicker`).

### OPEN #1 — bookings not showing in Home Care app / admin
**Cause:** `apiMechanicJobs(mechId,...)` filters by mechanic + shows only the selected DATE:
```javascript
if (mechId && o.Mechanic && String(o.Mechanic) !== String(mechId)) return;
```
Old bookings have wrong/stale Mechanic IDs (e.g. `S26080414362908`) and/or a SlotDate that isn't "today", so the Mechanic app hides them. Admin Job board sends empty mechId (`apiMechanicJobs('', d)`) so it shows all — but only for the chosen date.
**Next steps (not yet done):**
- In Admin → Job board, set the date box to the actual booking's date to confirm.
- One-off cleanup: in `Jobs 2026-08`, set the `Mechanic` column of old rows to a valid ID from `_Mechanics` (e.g. `SAMEER`/`M1`).
- Clear stale saved mechanic: in the app console run `localStorage.removeItem('hc_mech'); location.reload();` then re-pick.
- Optional patch idea: make the mechanic filter lenient (also match by name, or treat blank Mechanic as "show to all").

### OPEN #2 — SlotTime stored as a DATE, not a label
Data shows `"SlotTime":"2026-12-01T18:30:00.000Z"` instead of `"10-12"`. Google auto-converted a `10-12`-type value to a time/date. This breaks slot sorting/labels and comparisons.
**Not yet fixed.** Likely fix: force the `SlotTime` cell format to plain text (`@`) before writing, and/or a one-off repair of existing rows. (Same pattern Prabal hit before with `70:1000` becoming a date in the Daybook — solved there via `_setSettingAsText()` / setting number format to `@`.)

### OPEN #3 — Daybook "Booking list" not showing (SEPARATE from Home Care)
This is in the **Daybook** project, not Home Care. Console `typeof hsListHtml` → `'undefined'`, even on the `/dev` test URL. `hsListHtml` and its group (`hsAskChange, hsChgSlots, hsPickIn, hsValIn, hsDoChange`) are supposed to live in Daybook's `Index.html` just before `/* ---------------- VERIFY (sirf ADMIN) ---------------- */`. `undefined` means the script broke earlier (a mid-file SyntaxError kills everything after it) OR the functions aren't actually in the saved/deployed file.
**Next steps (not yet done):** open Daybook `/dev`, DevTools Console, hard reload, read the first red `Uncaught SyntaxError: ... Index.html:LINE`. That line number pinpoints the break. Alternatively run `loadHome('list')` in console and report the exact red error. Server side is FINE — `hsDebug` returned `OK - 2 booking mili` with valid data.

---

## 4. Deploy discipline (caused a lot of confusion)
- Saving code does NOT update the live web app. Must: Deploy → **Manage deployments** → pencil (Edit) → Version = **New version** → Deploy. NEVER "New deployment" (that makes a new URL and leaves the old `/exec` stale).
- `/dev` (Test deployments) always runs the latest SAVED code — best for verifying a fix before deploying.
- Always use the freshest `/exec` URL; kill old bookmarks. Multiple stale Home Care tabs were open, each a different URL — a source of confusion.
- Mac shortcuts: `Cmd+S` save, `Cmd+Shift+R` hard refresh, `Cmd+Option+J` console.

## 5. Debug tricks that worked (reuse these)
- Paste-and-Run in editor to bypass the UI and see raw server output:
```javascript
function hcDebugJobs(){
  try{ var r = apiMechanicJobs('', null);
    Logger.log('OK jobs=' + (r&&r.jobs?r.jobs.length:'NULL'));
    Logger.log('payModes=' + JSON.stringify(r&&r.cfg?r.cfg.payModes:'no cfg'));
  }catch(e){ Logger.log('ERROR: '+e.message+' | '+e.stack); }
}
```
- Expand a red `Uncaught Xr` in console → its `cause:` reveals the real message; `at <anonymous>:NN` = server-side (protected function). Ignore the "iframe ... allow-scripts and allow-same-origin ... sandbox" warning — it's harmless, not a bug.
- In DevTools, switch the console context dropdown from `top` to `userCodeAppPanel` to talk to `google.script.run` from inside the app frame (otherwise you get `google is not defined`).

## 6. Current status
- Home Care app: **OPENS** (bugs A + B fixed). [DONE]
- Remaining: make old + telecaller/admin-made bookings appear (OPEN #1), fix SlotTime-as-date (OPEN #2), fix Daybook Booking list `hsListHtml` undefined (OPEN #3).
- After all fixed, Phase 2 (not started): add **logo**, show **daily + monthly bookings** wherever the booking tab is, and a **premium/light Google-style UI polish in TVS colors** for the Home Care app.

## 7. How to resume with any Claude
Paste this whole doc and say which OPEN item to tackle. Then share ONLY the relevant file(s):
- For #1/#2 → Home Care `Code.gs` + the `Jobs 2026-08` header row (and one sample row).
- For #3 → Daybook `Index.html` (or just the console SyntaxError line + number).
Fix surgically, preserve everything else, verify on `/dev` first, then redeploy as **New version**.
