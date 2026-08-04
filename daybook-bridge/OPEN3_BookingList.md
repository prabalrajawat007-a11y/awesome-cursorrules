# OPEN #3 — Daybook Booking list (`list.filter is not a function`)

## Root cause (confirmed from console)

```
TypeError: list.filter is not a function
at hsListHtml
at renderHome
```

Daybook `Index.html` does:

```js
call('hsUpcoming').then(function(list){ S.hs.upcoming = list || []; renderHome(); });
// ...
var list = S.hs.upcoming || [];
list.filter(...)  // needs Array
```

A broken bridge returned `{ ok: true, jobs: [...] }` → object has no `.filter`.

## Fix (Daybook bridge only — no Index.html change)

In `Daybook_HomeService.gs`, `hsUpcoming` now:

1. **Returns a raw array**
2. Sets `isLive` / `canChange` (list UI pills + late-change warn)
3. Uses live statuses `BOOKED|CONFIRMED|ENROUTE|ARRIVED`
4. Keeps SlotTime as text via `hsSlotTimeStr_`

## Paste

Replace only: `PASTE_THESE/2_Daybook/Daybook_HomeService.gs`  
→ Daybook project file `Daybook_HomeService.gs`

Then: Save → Deploy **New version** → hard-refresh `/dev` → click **Booking list**.
