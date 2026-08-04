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

### FIXED IN CODE — OPEN #1 — bookings not showing (lenient mechanic filter)
**Cause:** Strict `o.Mechanic !== mechId` hid jobs with blank / stale Mechanic IDs (e.g. `S26080414362908`).
**Fix (in `Code.gs` → `mechMatch_`):** empty mechId → show all; blank job Mechanic → show all; match by MechId or name; unknown/stale ID → show all so bookings are not lost. Used by `apiMechanicJobs`.
**Still do after deploy:** Admin Job board date = booking SlotDate; optional `localStorage.removeItem('hc_mech')` then re-pick.

### FIXED IN CODE — OPEN #2 — SlotTime stored as a DATE
**Cause:** Sheets auto-converted `"10-12"` into a date.
**Fix:** `slotTimeStr_` / `writeSlotTime_` in Home Care `Code.gs`; `ensureJobSheet_` + menu **SlotTime repair** in `Setup.gs`; mirror `hsSlotTimeStr_` / `hsWriteSlotTime_` in Daybook `Daybook_HomeService.gs`.
**After paste:** run `repairSlotTimes()` once in Home Care editor, then deploy **New version**.

### OPEN #3 — Daybook "Booking list" (`hsListHtml` undefined) — DIAGNOSED, needs live line
This is in the **Daybook** project client (`Index.html`), not Home Care server. Server is fine (`hsDebug` OK).
`typeof hsListHtml === 'undefined'` ⇒ SyntaxError earlier in the same script **or** Home Service block missing from the saved file.
**Do not rewrite Daybook core.** Steps: Daybook `/dev` → Console (`userCodeAppPanel`) → first `Uncaught SyntaxError: Index.html:LINE` → paste that LINE here for a surgical Home Service–only fix if applicable.
Full checklist: `daybook-bridge/OPEN3_BookingList.md`.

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
- OPEN #1 + #2: **fixed in paste files** under `tvs-home-care/` + `daybook-bridge/` — paste → `repairSlotTimes()` → deploy New version.
- OPEN #3: **diagnosed** (client SyntaxError / missing `hsListHtml` in Daybook Index.html). Needs console line number or Index.html Home Service block to finish surgically. See `daybook-bridge/OPEN3_BookingList.md`.
- Phase 2 (not started): logo, daily + monthly bookings UI, premium/light TVS polish — do not start unless asked.

## 7. How to resume with any Claude
Paste this whole doc and say which OPEN item to tackle. Then share ONLY the relevant file(s):
- For #1/#2 → Home Care `Code.gs` + the `Jobs 2026-08` header row (and one sample row).
- For #3 → Daybook `Index.html` (or just the console SyntaxError line + number).
Fix surgically, preserve everything else, verify on `/dev` first, then redeploy as **New version**.
