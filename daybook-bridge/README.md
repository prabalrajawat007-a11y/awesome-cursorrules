# Daybook ↔ Home Care bridge

## What this file is

`Daybook_HomeService.gs` goes in the **Daybook** Apps Script project only
(sheet `10Qq8eCY1KXgf7qM4ngfopRDgJGuWWK8WFSOaJch9sEE`).

It is the server side for the Daybook portal’s **Home Service** tab (telecaller booking, list, cancel/reschedule, verify).

Home Care sheet ID (written by `RUN_ME_ONCE`):

`1SuhZclkLi-HZO3rvjvKhyeC5_v8dU8G5ynuKdt98FVc`

## Do NOT

- Do **not** paste this file into the Home Care project
- Do **not** change Daybook `Code.gs` / `Data.gs` / core `Index.html` for this SlotTime fix
- Do **not** create a New deployment URL — edit the existing deployment

## After paste

1. Save the Daybook project
2. (First time only) Run `RUN_ME_ONCE` in the editor — sets Home Care sheet id
3. Deploy → **Manage deployments** → Edit (pencil) → Version = **New version** → Deploy
4. Test on Daybook `/dev` first; hard-refresh the portal

## OPEN #2 — SlotTime fix

Google Sheets often auto-converts values like `10-12` into a **date**. Telecaller bookings then store:

`"SlotTime":"2026-12-01T18:30:00.000Z"` instead of `"10-12"`.

This file prevents that on write:

- `hsWriteSlotTime_` — sets number format `@` (plain text) then writes the label
- `hsSlotTimeStr_` — if a cell already became a Date, maps it back to a slot label
- Used in `hsBook`, `hsSlotStatus`, capacity checks, `hsUpcoming`, and `hsSet_` when updating SlotTime

Home Care side also needs `Setup.gs` + `repairSlotTimes()` (see `../tvs-home-care/`).

## OPEN #3 — Booking list (`list.filter is not a function`)

**Fixed in this file.** `hsUpcoming` must return a **raw array** (Index.html calls `.filter` on it).
Do not return `{ ok, jobs }`. Also sets `isLive` / `canChange` for the list UI.

Paste `Daybook_HomeService.gs` → Deploy **New version** → hard-refresh Booking list.
