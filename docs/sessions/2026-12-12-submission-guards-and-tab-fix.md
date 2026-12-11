# Session notes — 2026-12-12 (part 2)

Follow-up to [2026-12-12-dneqpwhtsp-duplicate-number-fix.md](2026-12-12-dneqpwhtsp-duplicate-number-fix.md).

---

## 1. "Go to Project ID 2027, find the 3 concepts, apply them to dneqpwhtsp-search, save them as my skills"

Found in `/home/amune/ID 2027`: one shared helper `saveOnce_` (commits c9173d9, 2bcfb3e, 6bc0545) that
1. **checks missing fields** first (ID, center, compared fields) → `MISSING_FIELDS`, nothing written;
2. under a **script lock**, refuses an **identical request still open** (not cancelled) → `DUPLICATE`, page says "Already submitted";
3. only then writes (`appendRow`) + flush; email/PDF outside the lock.

### Rules chosen for dneqpwhtsp-search (owner's answers)
| Question | Decision |
|---|---|
| Same request = | Region + Clinic + Room + Serial + Malfunction, **whoever** reports it |
| Accepted again when | the earlier request is **Fixed**: region tab (e.g. `Capital`) col **AF** = `Fixed` for its ticket Code (col N). Not Fixed still blocks. |
| Required fields | all except Supplier; phone exactly 8 digits |
| Skills | one combined skill |

### Built (dneqpwhtsp-search) — ⚠️ COMMITTED BUT NOT DEPLOYED
- `Code.gs`: `missingFields_`, `sameValue_`, `openSameRequest_`; `submitForm` returns
  `MISSING_FIELDS:<names>` / `DUPLICATE:<earlier Response Number>` / `Success`.
  One read of Data A..N serves the duplicate check and the numbering (inside the existing lock).
- `index.html`: "Not saved — please fill: …" (form kept) / "Already submitted ✓ (Request #…)" (form cleared).
- `tests/submit.test.js` (`node dneqpwhtsp-search/tests/submit.test.js`) — passes; `.claspignore` keeps `tests/**` out of Apps Script.
- **On hold:** owner is first checking that col AF of the region tabs really holds `Fixed`
  (if not, a fixed device could never be reported again). Live form still runs version 4 (lock only).
  **Do not `clasp push` dneqpwhtsp-search from the repo until the owner says go.**

### Skill
- New personal skill `~/.claude/skills/safe-sheet-submissions/` (SKILL.md + guard.gs.js): the 3 guards for any
  web-app → sheet submission, with logged-in and no-login variants and a client handler.
- Replaced the older `preventing-duplicate-submissions` (moved to `~/.claude/skills/.trash/`).
- Testing the skill sample caught a bug (status column not read → cancelled requests kept blocking); fixed with `lastCol`.

---

## 2. Mubarak Al Kabeer tab name — LIVE
- Owner confirmed the real tab is `MubarakAlKabeerSubmited` (capital K).
- team-leader and super-admin used `MubarakAlkabeerSubmited` (small k) → couldn't find the tab for that region.
- Fixed in both (commit 2ee3a68), clasp pushed (code only; live `appsscript.json` kept — `Asia/Riyadh`),
  owner redeployed: **team-leader @12, super-admin @9**, both verified to match the repo.

---

## 3. Skill backup in the repo
- Copied `~/.claude/skills/safe-sheet-submissions/` to `docs/skills/safe-sheet-submissions/` (commit 6e886c5).
- Claude Code still loads the skill from `~/.claude/skills/`; the repo copy is a backup and doesn't update by itself.

---

## Still open
- dneqpwhtsp-search guards: deploy after the AF check (then clasp push + owner redeploy).
- Missing region `Submited` tab still makes dneqpwhtsp-search return "success" after writing only `Data`.
- Repo `appsscript.json` files say `Asia/Kuwait`; live ones say `Asia/Riyadh` (both UTC+3).
- DataCache redesign + archiving policy (deferred).
