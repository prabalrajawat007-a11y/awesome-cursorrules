# TVS Home Care — OPEN bug fixes

Paste these files into the **Home Care** Apps Script project (replace same-named files).

## Fixes in this folder

| OPEN | What | Files |
|------|------|--------|
| #1 | Bookings hidden by strict Mechanic ID filter | `Code.gs` |
| #2 | SlotTime auto-converted to Date (`10-12` → date) | `Code.gs`, `Setup.gs` |
| B / Active | Portal sirf local `_Mechanics` + Active≠NO (Daybook merge band — Active=NO wapas nahi aate) | `Mechanics_FromDaybook.gs` |

## Deploy steps (Home Care)

1. Paste updated `Code.gs`, `Setup.gs`, `Mechanics_FromDaybook.gs`
2. In editor: run `repairSlotTimes()` once (fixes existing Jobs sheets)
3. Run `setupSheets()` once (ensures SlotTime column is plain text for new sheets)
4. Deploy → Manage deployments → Edit (pencil) → **New version** → Deploy
5. Test on `/dev` first; hard-refresh the app

## Mechanic app — if old bookings still missing

In browser console (context = `userCodeAppPanel`):

```js
localStorage.removeItem('hc_mech'); location.reload();
```

Then re-pick the mechanic. Also confirm Admin Job board date matches the booking’s SlotDate.

## Daybook bridge

See `../daybook-bridge/Daybook_HomeService.gs` — SlotTime text write on telecaller bookings. Paste into **Daybook** project only (replace that one file). Do not touch Daybook `Code.gs` / `Data.gs` / core `Index.html`.

## OPEN #3 (Daybook Booking list)

Client-only: `hsListHtml` undefined. Diagnosis + next step: `../daybook-bridge/OPEN3_BookingList.md`. Needs the console SyntaxError line from Daybook `/dev` — no blind Index.html rewrite.
