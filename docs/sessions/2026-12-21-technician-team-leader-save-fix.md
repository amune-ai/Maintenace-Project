# 2026-12-21 — technician + team-leader: no "Success" without a save

Summary of the session, not a transcript.

## Discussed
- Read-only check of how all the owner's apps save data (lock, same request, missing fields).
  The Maintenance apps came out first: work could show "Success" without being saved.
- Owner decisions for technician and team-leader:
  - **Sent again:** the first answer stays; nothing is written twice and no second PDF. The ticket opens
    again only when the team leader sends it back (Not Fixed → 2nd round).
  - **Required:** ticket code and Fixed / Not Fixed; a reason for Not Fixed (technician); the team
    leader's name (team-leader). Fixed notes stay optional.

## Changed (commit a8b0a8f and later)
- Region names match ignoring spaces and capitals, from `TARGET_TO_SOURCE_MAP`. Before:
  - technician: "Mubarak AL Kabeer Program" was never found (lower-case lookup) → `CapitalSubmited` →
    ticket not found → nothing saved, page said Success.
  - team-leader: only "Mubarak ALKabeer Program" was known.
- Unknown region and ticket not found → clear error (used to fall back to Capital / log and say Success).
- One save at a time (script lock); the PDF is made after the lock is released and its link is written
  to the row found again by code.
- Pages: "Already saved ✓" (shown before the tables reload), errors untick the box so it can be ticked again.
- Tests: `node technician/tests/submit.test.js` (14), `node team-leader/tests/submit.test.js` (8);
  `tests/**` in each `.claspignore`.

## Deploy state
- Code pushed to both scripts with /safe-deploy (technician = version 9), but the release failed:
  *"Only users in the same domain as the script owner may deploy this script."* Same as 2026-12-12.
- **Owner must release** in the editor: Deploy → Manage deployments → pencil → Version: New version → Deploy.
  Live before: technician @8, team-leader @13. Not confirmed live yet.

## Open items
- Owner: release both apps, then check that the live pages contain `showNotSaved`, and try one
  Mubarak AL Kabeer Program ticket in each app.
- Mubarak answers may have been lost before this fix: find the tickets (read-only) once released.
- Neither app re-checks the sign-in on the server when saving.
- team-leader still writes column L of the source tab when Response + Time GMT match (untouched; check
  whether L is Supplier before relying on it).
- companies / super-admin / dneqpwhtsp-search: same-request and lock guards still to do.
- Credentials must not live in the code of this public repo (owner informed; details not recorded here).
