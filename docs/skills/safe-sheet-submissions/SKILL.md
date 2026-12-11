---
name: safe-sheet-submissions
description: Use when building, changing or reviewing ANY web-app form, request or submission flow that saves rows to a Google Sheet (Apps Script google.script.run, appendRow, setValues, "count rows then write next row", generated request/response numbers) or any other store; and when users report duplicate rows, the same request sent twice, two requests sharing one number, rows saved with empty fields, or data they have to fix by hand.
---

# Safe Sheet Submissions

Three guards every submit endpoint gets, built in from the start. Proven in ID 2027 / ID-2026
(1,399 duplicate rows → 0; 121 rows with empty ID/Center → 0) and dneqpwhtsp-search.

| # | Guard | Stops |
|---|---|---|
| 1 | **One locked step** | two saves at the same moment sharing a number / overwriting a row |
| 2 | **Same request refused** | the same request re-sent (slow save, error, dropped connection) or sent by someone else |
| 3 | **No missing fields** | rows saved with an empty ID, center, or any required field |

All three live in ONE server helper (`saveOnce_` in `guard.gs.js`, next to this file). The browser
can't be trusted for any of them: disabled buttons and `required` attributes are UX only.

## Order inside the endpoint
```
1. fill what the server knows (identity from the session, center from profile)  — never from the browser
2. MISSING FIELDS?  → return 'MISSING_FIELDS:<names>'   (no lock needed, nothing read)
3. take the script lock (tryLock/waitLock 30 s; busy → clear error, nothing written)
4.   ONE read of the needed columns
5.   SAME REQUEST still open?  → return 'DUPLICATE[:<earlier number>]'
6.   number it (from the same read), append the row(s), flush
7. release the lock in finally
8. email / WhatsApp / PDF / cache rebuild — OUTSIDE the lock, only when saved
```

## 1. One locked step (duplicate rows / numbers)
- `LockService.getScriptLock()` around check + numbering + every write + `SpreadsheetApp.flush()`; release in `finally`.
- Write with `appendRow` (atomic). Never `getLastRow()+1` then `setValues`: another app appending to the same
  tab (a script lock only covers THIS script) gets overwritten.
- Next number = computed from the read done inside the lock, never before taking it.
- Slow work (mail, PDF, HTTP, cache rebuilds) after the lock is released.

## 2. Same request refused (re-sends, same or another user)
- **Define "same request" with the user** (AskUserQuestion, it's a business rule):
  - logged-in app: same person (ID from the server session) + every user-entered field;
  - no-login / shared asset (e.g. device maintenance): the asset + problem, **whoever** reports it.
  Exclude timestamp, display name, generated numbers, free-text notes.
- **Ask which state frees it again** (cancelled? fixed? closed? a time window?). Rejected ≠ freed unless the user says so.
  If the status lives in another tab, read it there by the row's key/code in ONE block read.
  If the state can't be determined (tab missing), don't block a real request — log it.
- Normalize both sides: trim + lower-case; numeric strings → `Number` (`"02"` == `2`); dates → `yyyy-MM-dd` in the spreadsheet time zone.
- Duplicate → write nothing, send nothing, return `'DUPLICATE'` (include the earlier number when useful). Run it before quotas/limits.
- Page: show a **success-style** "Already submitted ✓ — nothing was sent twice" and clear the form. Never an error (errors cause more re-sends).

## 3. No missing fields
- List required fields WITH the user (some may legitimately be empty, e.g. Supplier). Validate format too (phone = 8 digits, dates parse).
- Fill from the server first (session ID, profile center), then check; still empty → return `'MISSING_FIELDS:<readable names>'`, write nothing.
- Page: "Not saved — please fill: …", **keep** the form filled. For server-known fields (ID, center): "log out and in again; contact the admin".

## Before changing a live app
- Read-only scan first: count duplicate groups (and time gaps: <5 s race, 5 s–60 min re-send, >1 h later) and empty-field rows; report. Never delete or repair old rows without an explicit OK.
- Confirm every column letter you READ for status with the user (never guess on production data).
- Leave a runnable test (`node tests/<name>.test.js`, vm + fake sheets): identical → blocked; other person/asset → saved;
  freed state → saved; normalization variants → blocked; missing field → refused and nothing written; lock always released.
  Keep `tests/**` in `.claspignore`.

## Common mistakes
| Mistake | Fix |
|---|---|
| Only disabling the button | Server check; the re-send comes minutes later |
| Check outside the lock / `getLastRow()+1` writes | Check + number + `appendRow` inside one lock |
| Comparing raw form strings to `getValues()` | `sameValue_` normalization on both sides |
| Two reads (one per column) | One block read covering all compared columns + status |
| Reading the sheet right after the write | Read everything before; the first read after a write waits for recalculation |
| Duplicate shown as an error | Success-style "already submitted" |
| Trusting ID/name sent by the browser | Session on the server |
| Early `return` after a partial write | Resolve every target tab BEFORE the first write |
