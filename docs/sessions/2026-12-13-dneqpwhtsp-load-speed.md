# Session notes — 2026-12-13: dneqpwhtsp-search slow loading

Follow-up to [2026-12-12-submission-guards-and-tab-fix.md](2026-12-12-submission-guards-and-tab-fix.md).

---

## 1. "Check the long loading time — find the cause, make it fastest (1000+ users)"

### Measured
- Page HTML (doGet) ~1 s; Bootstrap / SweetAlert / logo < 1 s together → **not** the problem.
- Read-only `diagnoseLoadSpeed` (pushed to the test link only, run by the owner in the editor):

| Step in `getData()` (on EVERY visit) | Time |
|---|---|
| `openById(SHEET_ID2)` — dropdown file, 34 tabs | 4,633 ms |
| `Dependent Dropdown3` A2:H — 27,649 rows | 4,015 ms |
| column L again — for only **3** malfunctions | 1,980 ms |
| **getData() total** | **7–8 s** (2nd call 7.0 s: no caching) |
| payload sent to every browser | **2.5 MB** |

No formulas in the tab. Also: Apps Script runs ~30 executions at once per account, so 8-s calls
would queue / fail with 1000+ users.

### Fix — commit 9fb2ba0
- **Server:** `buildDeviceCache_` reads A..L once and stores the rows **per region** in CacheService
  (30,000-char chunks, under the 100 KB limit; versioned keys; index written last; 6 h TTL).
  `getInitData()` → region names + malfunctions (a few KB). `getRegionData(region)` → that region only.
  Cache miss/eviction → rebuild (one slow visit). `refreshDeviceCache` by a **15-min trigger**
  (`setupDeviceCacheTrigger`, run once by the owner); run `refreshDeviceCache` by hand to show a
  device-list change immediately (otherwise ≤ 15 min delay).
- **Page:** loads regions + malfunctions first; choosing a region loads its devices once
  ('change' + 'input' both fire), ignores a late answer for a region already left, retry after failure.
- Tests: `tests/load.test.js`, `tests/page-load.test.js` (+ existing `tests/submit.test.js`) — all pass.
- Expected: form ready in ~1–2 s instead of ~9 s+; region load < 1 s.

### Deploy
- Speed fix built **without** the on-hold submission guards: `11fc83f` + cherry-pick `9fb2ba0` (clean merge, tests pass).
- Pushed to GitHub; clasp pushed to the test link (@HEAD) — code only, live manifest kept; verified.
- Owner ran `setupDeviceCacheTrigger`: completed in ~5 s, no errors → trigger + cache in place.
- **NOT LIVE YET:** the production link is still **@4** and no version 5 exists, after two
  "done" checks. Possible causes: published in another copy of the script (check Project Settings →
  Script ID = `1aTWkhDe3rouIL1O72PctURp08TyCtCKQUd_vu2XlPMnrOWPUe0-LCb8g`), or "New version"
  not picked in Manage deployments → edit. If the trigger was set up in another copy, re-run
  `setupDeviceCacheTrigger` in the right one.

> Reminder: do not deploy dneqpwhtsp-search from repo `main` as-is — it also contains the on-hold
> submission guards (61d95bb). Deploy the speed-only build until the owner OKs the guards.

---

## 2. Web app / sheet URL list
Listed all 7 apps (not 5): 6 use the main spreadsheet `1QGFrQHb…UMY8I`; dneqpwhtsp-search also reads
`1e4J3f8T…_m9q0` (Dependent Dropdown3); team-leader is bound to its own spreadsheet (check in its editor).
Production versions at the time: dneqpwhtsp @4, companies @7, hr-admin @7, super-admin @9, team-leader @12,
technician @8, dashboard @18.

---

## 3. dneqpwhtsp-search submission guards — two rule changes (still NOT deployed)

### Missing fields: only what the user fills is required
- **Required:** Region, Reporter Name, Phone (exactly 8 digits), Malfunction.
- **Saved even when empty in the device database:** Clinic, Room, Name, Manufacturer, Model, Serial, Supplier.
- Missing a required one → "Not saved — please fill: …", form kept, nothing written.

### Same request: device identity now includes Name, Manufacturer, Model
- Key = Region + Clinic + Room + **Name + Manufacturer + Model** + Serial + Malfunction (any reporter),
  still blocked until the region tab's col AF says `Fixed`.
- Reason: with Serial now optional, two different devices in the same room with no serial and the same
  malfunction would have looked identical. With a Serial present nothing changes.

Tests updated (`tests/submit.test.js`: empty device fields saved; no-serial devices told apart); all 3 test files pass.

---

## Still open
- **Publish the speed fix** (production @4 → new version), then verify.
- dneqpwhtsp-search submission guards on hold: owner checking region tab col AF = 'Fixed'.
- Missing region `Submited` tab still returns "success" after writing only `Data`.
- Repo `appsscript.json` time zone `Asia/Kuwait` vs live `Asia/Riyadh` (both UTC+3).
- DataCache redesign + archiving policy (deferred).
