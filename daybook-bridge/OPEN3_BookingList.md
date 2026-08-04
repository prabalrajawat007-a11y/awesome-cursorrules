# OPEN #3 — Daybook Booking list (`hsListHtml` undefined)

## Verdict

**Server side is OK.** `hsDebug` / `hsUpcoming` already return bookings.
**Client side is broken** in Daybook `Index.html`: `typeof hsListHtml === 'undefined'`.

That means either:

1. A **SyntaxError earlier** in the same `<script>` block (most likely) — the parser stops, so every function *after* the bad line is undefined, including `hsListHtml`, OR
2. The Home Service function block was **never saved** / is missing from the deployed file.

Per project rule: **do not rewrite Daybook core `Index.html`**. Only the Home Service block may be touched, and only after the real SyntaxError line is known.

## How to find the break (2 minutes)

1. Open Daybook **`/dev`** URL (Test deployment = latest saved code).
2. Hard refresh (`Cmd+Shift+R`).
3. DevTools → Console. Context dropdown → **`userCodeAppPanel`** (not `top`).
4. Look for the **first** red error:
   - `Uncaught SyntaxError: ... Index.html:LINE` ← that LINE is the fix target
   - Or run: `loadHome('list')` and read the exact red message
5. Confirm: `typeof hsListHtml` — if still `'undefined'`, the script never finished parsing.

## What should exist in Index.html

Near the Home Service section, **just before** the comment:

```text
/* ---------------- VERIFY (sirf ADMIN) ---------------- */
```

these client functions must be present (same names Daybook HTML already calls):

- `hsListHtml`
- `hsAskChange` / `hsChgSlots` / `hsPickIn` / `hsValIn` / `hsDoChange`
- plus the rest of the Home Service UI helpers that call `google.script.run.hs*`

If those names are present in the Apps Script editor file but still `undefined` at runtime → **SyntaxError earlier** (not missing paste).

## What this repo will NOT do blindly

There is **no** Daybook `Index.html` copy in this workspace with the live SyntaxError line. Blindly replacing core Daybook HTML would violate “keep Daybook the same.”

**To finish OPEN #3:** paste the console `SyntaxError` line + number (or the Home Service block of `Index.html`) into the chat. Then we can do a surgical one-line / one-block fix only in the Home Service section if that is where the break is; if the break is in core Daybook JS, we report the exact line and leave core untouched.

## After any Index.html fix

1. Save Daybook project
2. Test on `/dev` first — `typeof hsListHtml` must be `'function'`
3. Deploy → Manage deployments → Edit → **New version** (not New deployment)
4. Hard-refresh the live portal
