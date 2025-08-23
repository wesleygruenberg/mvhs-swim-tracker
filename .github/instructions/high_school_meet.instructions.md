---
applyTo: '**'
---

# Copilot Work Instructions — “HS Swim Meet” (mirror Relay Meet)

## Goal

Add a new **HS Swim Meet** workflow (menu + tabs + logic) that mirrors the existing **Relay Meet** functionality but supports a full high‑school dual/tri meet with **individual and relay events**, hard constraints, locking, regeneration, and per‑school entry sheets.

### Meet constraints

* Each swimmer can do either:

  * **2 individual + 2 relays**, or
  * **1 individual + 3 relays**.
* Per‑event roster limits (per gender):

  * **Varsity (V)**: up to **3** swimmers.
  * **JV**: up to **3** swimmers.
  * **Exception:** **50 Free** allows **6 Varsity + 6 JV**.
* Events (girls = Heat 1, boys = Heat 2, unless you already encode genders per row):

  1. 200 Medley Relay
  2. 200 Free
  3. 200 IM (JV swims 100 IM)
  4. 50 Free
  5. 100 Fly (JV swims 50 Fly)
  6. 100 Free
  7. 500 Free (**No JV**)
  8. 100 Free Relay
  9. 100 Back
  10. 100 Breast
  11. 400 Free Relay (**No JV**)

> Treat “JV distance substitutions” (100 IM for JV, 50 Fly for JV) as their own JV‑event codes mapping to the corresponding Varsity event.

---

## House rules for this PR (match prior prefs)

* **Do not** make whitespace‑only “formatting” edits across the codebase.
* Remove **trailing spaces/tabs only** on changed or adjacent lines.
* Make **logical, small commits** per change set; name them clearly.
* Add code comments where you mirror the Relay Meet logic.
* Keep UI text consistent with the existing Coach Tools vibe.
* Use **`git grep`** for code navigation in this repo.

---

## 1) Recon: find Relay Meet code to mirror

Use these searches to locate the existing Relay Meet flow you’ll mirror:

```
git grep -n "Relay Meet"
git grep -n "Relay" src
git grep -n "Meet" src
git grep -n "CoachToolsCore" src
git grep -n "menu" src
git grep -n "onOpen" src
git grep -n "showSidebar" src
git grep -n "Assignments" src
git grep -n "generate" src
git grep -n "lock" src
git grep -n "validate" src
```

Identify:

* The **menu wiring** (where “Relay Meet” is attached).
* The **sheet builders** (tab creation, headers, data validation).
* The **assignment engine** (ranking, seat selection, constraints).
* The **lock / regenerate** flow.
* Any **conditional formatting** setup used for violations.
* Any **summary report** generator exploited by Relay Meet.

Take notes on function names and file locations; we’ll parallel them with “HS Swim Meet.”

---

## 2) Data model & tabs to add

Create (or reuse if already present) these tabs with **stable sheet names**:

1. **`HS Meet Events`**

   * Purpose: canonical event list & per‑event metadata.
   * Columns:

     * `Event #` (1..11)
     * `Event Name` (string)
     * `Is Relay` (TRUE/FALSE)
     * `Has JV` (TRUE/FALSE)
     * `JV Variant Name` (e.g., “100 IM” for JV of 200 IM; “50 Fly” for JV of 100 Fly; blank otherwise)
     * `Varsity Max (per gender)` (usually 3; 50 Free = 6)
     * `JV Max (per gender)` (usually 3; 50 Free = 6; 500 Free & 400 FR = 0)
     * `Gender` (Girls/Boys/Both—use Both if you auto‑generate per‑gender rows elsewhere)
     * `Order` (1..11 for sorting)
     * `Locked?` (TRUE/FALSE) ← event‑level lock flag
   * Seed the 11 events and flags per spec above.

2. **`HS Meet Assignments`**

   * Purpose: machine‑generated assignments editable by coach.
   * Suggested columns (wide):

     * `Event #`, `Event Name`, `Level` (V/JV), `Gender`, `Heat`, `Lane`
     * **For individual events:** `Swimmer`
     * **For relays:** `Leg 1`, `Leg 2`, `Leg 3`, `Leg 4`
     * `Locked?` (row‑level lock; also respect event‑level lock)
     * `Notes` (manual notes)
     * Hidden helper columns for validation counts (see §4).

3. **`HS Swimmer Event Summary`**

   * Purpose: one row per swimmer summary (auto‑generated).
   * Columns:

     * `Swimmer`, `Gender`, `Grade/Team` (as available from your Roster)
     * `# Individual`, `# Relay`, `Constraint OK?`
     * `Events List` (comma‑separated event names or codes)
     * `Over‑Assignments` (diagnostic)

4. **`HS Meet Entries - <School>`** (multiple)

   * Purpose: human‑readable meet entry sheets per school.
   * One for **My Team** (“HS Meet Entries - Mountain View (My Team)” or similar)
   * A generator to produce **blank** templates for **Other Schools**:

     * Example: `"HS Meet Entries - <Opponent Name>"` with the same structure but empty swimmer slots, keeping event rows & per‑gender layout.

> If your existing “Relay Meet” stores configuration elsewhere (e.g., a “Meets” tab or properties), mirror that placement for consistency.

---

## 3) Menu wiring (“HS Swim Meet”)

Extend the existing menu (where “Relay Meet” lives) with a new top‑level:

**HS Swim Meet**

* `Setup HS Meet Events (create/refresh tabs)`
* `Generate Smart Assignments (All Unlocked)`
* `Generate Smart Assignments (Selected Event)`
* `Toggle Lock (Selected Event)`
* `Regenerate (Selected Event, Unlocked Rows Only)`
* `Open Swimmer Event Summary`
* `Create My Team Entry Sheet`
* `Create Blank Entry Sheets for Other Schools`

Implementation details:

* Add these entries alongside Relay Meet menu creation (same style).
* Use a small **UI prompt** to choose an event for “Selected Event” actions (e.g., pick by `Event #`).
* Persist minor UI prefs (last selected event) in `PropertiesService.getDocumentProperties()` if you already do this for Relay Meet.

---

## 4) Assignment engine (smart generation)

### Inputs

* Swimmers (from your canonical Roster / Swimmers tab your system already uses).
* Per‑swimmer seeds or times if available; otherwise, use past performance or placeholders.
* Per‑event capacity rules (Varsity/JV caps; the 50 Free exception; JV eligibility).
* Per‑swimmer current counts (how many Individual/Relay already assigned).

### Strategy (heuristic, consistent with Relay Meet style)

1. **Per event, per gender, per level (V/JV)**:

   * Build eligible swimmer pool:

     * Match gender.
     * Check load constraint projections:

       * If swimmer currently has 2I+2R, they’re at max. Skip.
       * If swimmer has 1I+3R, they’re at max. Skip.
       * If swimmer has 1I+2R and we’re about to add another relay, that forces them to 1I+3R path (OK).
       * If swimmer has 2I+1R and we’re about to add a relay, that fills to 2I+2R path (OK).
     * For JV variants of IM/Fly, include swimmers designated as JV; for No‑JV events set JV capacity to 0.
   * **Rank** candidates:

     * Prefer swimmers with **fewer total assignments** (load‑balancing).
     * Then by **event suitability/seed** if available.
     * Then by **time since last assigned** in meet order (spread work).
   * **Pick top N** per cap (3/3 or 6/6 for 50 Free), respecting “Locked?” rows.
2. **Relays**:

   * Choose 4 swimmers per relay heat (Varsity, then JV):

     * Rank as above; optionally incorporate 50/100 Free seed for Free relays, stroke aptitude for Medley legs if you track it.
   * Auto‑order relay legs simply:

     * Free relays: fastest anchor (Leg 4), second fastest lead (Leg 1), then Leg 2, Leg 3.
     * Medley: Back, Breast, Fly, Free by per‑stroke capability if tracked; otherwise, by general speed proxy with a fixed mapping.
3. **Over‑subscription prevention**:

   * Before finalizing each placement, simulate the swimmer’s counts; reject if it would exceed allowed combos (2I+2R max OR 1I+3R max).
4. **Lock respect**:

   * If an **event** is locked → skip generating any rows for it.
   * If a row within an event is `Locked?=TRUE` → do not overwrite that row.
5. **Determinism**:

   * Use stable sort keys (Event #, Level, Gender, then lane/heat) so regenerations are predictable.

### Special cases to honor

* **50 Free** caps: 6 V + 6 JV (per gender).
* **No JV**: `500 Free`, `400 Free Relay`.
* **JV variants**: “100 IM (JV of 200 IM)” and “50 Fly (JV of 100 Fly)”.

---

## 5) Constraint checking & highlighting

Implement a validator used in two places:

1. **Per‑swimmer** after assignment update:

   * Recompute `#Individual`, `#Relay`.
   * Flag **invalid** if counts exceed both legal combos:

     * illegal if `#I > 2` or `#R > 3`, or if `#I == 0` (coach can choose, but flag if you want a sanity check), or if `#I == 2 && #R > 2`, or `#I == 1 && #R > 3`.
2. **Per‑event cap**:

   * If more than allowed swimmers appear for a given `(Event #, Level, Gender)` block, flag overflow rows.

**Highlighting**:

* Add conditional formatting rules to **HS Meet Assignments**:

  * If a row’s swimmer violates swimmer‑level limits → **highlight the swimmer name cell** (e.g., red fill).
  * If an event block exceeds caps → **highlight excess rows** (e.g., amber fill).
* Also mark **Swimmer Event Summary → Constraint OK?** with TRUE/FALSE and conditional formatting.

Use Apps Script’s conditional formatting APIs similar to what you did for Relay Meet; otherwise, add helper columns (e.g., `IsViolation`) and simple sheet rules.

---

## 6) Locking & regeneration

* `Toggle Lock (Selected Event)`:

  * Flip the **`Locked?`** flag in `HS Meet Events` for the chosen `Event #`.
  * Also offer row‑level lock toggling in **HS Meet Assignments** for currently selected rows (optional nicety mirroring Relay Meet).
* `Generate Smart Assignments (All Unlocked)`:

  * Iterate events by `Order`.
  * Skip any event with `Locked?=TRUE`.
  * Within an event, skip any **locked rows** and fill only open slots.
* `Regenerate (Selected Event, Unlocked Rows Only)`:

  * Clear/replace **only** rows not locked for that `Event #`.

---

## 7) Swimmer Event Summary

Build/refresh **`HS Swimmer Event Summary`**:

* Enumerate all swimmers from your roster (same order you usually use).
* Compute:

  * `# Individual`, `# Relay` from **HS Meet Assignments**.
  * Validity flag `Constraint OK?` per rules above.
  * `Events List`: list of `(Event # + short name + V/JV + gender)`.
* Add **filters** and a **count at top** for quick auditing.

---

## 8) My Team entry + blank entries for other schools

Add two commands:

* **Create My Team Entry Sheet**:

  * Create/refresh `"HS Meet Entries - Mountain View (My Team)"` (or use school name from your config).
  * Lay out events order 1..11, split by gender, with per‑event slots:

    * Individual events: list assigned swimmers under V and JV (capped).
    * Relays: list relay squads with legs in columns.
* **Create Blank Entry Sheets for Other Schools**:

  * Prompt for school names (comma‑separated) or read from an `Opponents` list tab if you already have one.
  * For each opponent: create `"HS Meet Entries - <School>"` with the **same event structure but empty swimmer slots** (only event names, V/JV structure, and capacity placeholders).
  * Optional: include notes rows for coaches.

> Keep these sheets idempotent (re‑run updates content rather than duplicating tabs).

---

## 9) Implementation details & helper APIs

* **Sheet creation & idempotency**: create (if missing) or clear & re‑seed headers; don’t duplicate tabs.
* **Named ranges**: if Relay Meet uses named ranges for fast lookup (e.g., Roster, Genders), mirror that for HS Meet.
* **State**: cache small UI choices in `PropertiesService`.
* **Performance**: batch read/write (use `getValues()`/`setValues()` in blocks).
* **Safety**: null/empty checks on roster/time data; don’t crash assignment if data is incomplete.

---

## 10) Testing checklist (manual)

* Run `Setup HS Meet Events` → verify tabs created & seeded as specified.
* Run `Generate Smart Assignments (All Unlocked)` on a populated roster:

  * Check per‑event caps, including 50 Free exception.
  * Check JV disabled for 500 Free & 400 FR.
  * Check row/event locks prevent overwrites.
* Toggle event lock and regenerate only unlocked rows.
* Verify **Swimmer Event Summary** shows accurate counts & constraint flags.
* Create My Team Entry Sheet → verify populated from Assignments.
* Create Blank Entry Sheets for Other Schools → verify structure/no swimmers.
* Violation highlighting: intentionally over‑assign a swimmer; confirm highlight and Summary flag.

---

## 11) Commit plan (small, atomic)

1. **Scaffold & Menu**

   * Add menu items and empty handlers.
   * Create empty “HS Meet Events” builder.
   * *Commit*: `feat(hs-meet): scaffold tabs and menu items`

2. **Seed HS Meet Events**

   * Populate the 11 events, JV flags, caps, exceptions, Lock column.
   * *Commit*: `feat(hs-meet): seed HS Meet Events with events, JV flags, caps`

3. **Assignments sheet & validator hooks**

   * Build “HS Meet Assignments” with headers, helper cols, formatting.
   * Add constraint checker & conditional formatting rules (no engine yet).
   * *Commit*: `feat(hs-meet): add Assignments sheet, helper columns, validation formatting`

4. **Smart assignment engine (individuals)**

   * Implement per‑event generation, swimmer load accounting, caps.
   * Respect locks.
   * *Commit*: `feat(hs-meet): smart assignment for individual events with lock respect`

5. **Smart assignment engine (relays)**

   * Implement relay generation & leg ordering.
   * *Commit*: `feat(hs-meet): relay generation with leg ordering and constraints`

6. **Event/row locking + regenerate selected event**

   * Toggle event lock; regenerate only unlocked rows.
   * *Commit*: `feat(hs-meet): toggle event lock and regenerate for selected event`

7. **Swimmer Event Summary**

   * Generate summary tab & conditional formatting.
   * *Commit*: `feat(hs-meet): swimmer event summary (counts, flags, event list)`

8. **Entry sheets**

   * My Team entry sheet population.
   * Blank sheets for opponents.
   * *Commit*: `feat(hs-meet): team entry sheet and blank opponent entry sheets`

9. **Polish & docs**

   * Inline comments, small UX fixes, guard nulls, trailing space cleanup on touched lines only.
   * *Commit*: `chore(hs-meet): polish, comments, guardrails`

---

## 12) Function name suggestions (Apps Script)

Use your existing naming scheme; if new, these are fine:

* Menu:

  * `HSMeet.buildMenuItems_()`
  * `HSMeet.onSetupEvents_()`
  * `HSMeet.onGenerateAll_()`
  * `HSMeet.onGenerateSelectedEvent_()`
  * `HSMeet.onToggleLockSelectedEvent_()`
  * `HSMeet.onRegenerateSelectedEvent_()`
  * `HSMeet.onOpenSummary_()`
  * `HSMeet.onCreateMyTeamEntry_()`
  * `HSMeet.onCreateBlankOpponentEntries_()`

* Builders:

  * `HSMeet.buildOrRefreshEventsSheet_()`
  * `HSMeet.buildOrRefreshAssignmentsSheet_()`
  * `HSMeet.buildOrRefreshSummarySheet_()`
  * `HSMeet.buildOrRefreshEntrySheet_(schoolName, isMyTeam)`

* Engine & helpers:

  * `HSMeet.generateAssignmentsForEvent_(eventNum)`
  * `HSMeet.generateAssignmentsAll_()`
  * `HSMeet.getEventMeta_(eventNum)`  // caps/JV flags/JV variant
  * `HSMeet.rankEligibleSwimmers_(eventMeta, gender, level)`
  * `HSMeet.canAssign_(swimmerId, isIndividual)` // checks 2I+2R vs 1I+3R
  * `HSMeet.applyRowLockRules_(range)`
  * `HSMeet.recalcSwimmerLoads_()`
  * `HSMeet.updateViolationFlags_()`

Keep **Roster/Swimmers** ingestion exactly how Relay Meet does (reuse those utilities).

---

## 13) Conditional formatting rules (quick sketch)

* In **HS Meet Assignments**:

  * If helper col `IsSwimmerViolation` = TRUE → format `Swimmer` (or relay legs) cell background red.
  * If helper col `IsEventOverflow` = TRUE → format the entire row amber.
* In **HS Swimmer Event Summary**:

  * `Constraint OK? = FALSE` → red text or fill.

(Use Apps Script APIs or set once and re‑point ranges on rebuild.)


## 14) Push both clasp projects (root + host-sheet)

There are **two Apps Script projects** in this repo: one in the repo **root** (has a `.clasp.json`) and another inside **`host-sheet/`** (its own bound project). We want to push both whenever HS Swim Meet work lands. (Repo shows a root `.clasp.json`, a `host-sheet/` subfolder, and an existing `sync.sh` to extend.) ([GitHub][1])

### A) Add npm scripts in `package.json`

Add or extend these so we can one‑shot both pushes:

```json
{
  "scripts": {
    "push:coachtools": "clasp push --force",
    "push:hostsheet": "cd host-sheet && clasp push --force",
    "push:all": "npm run push:coachtools && npm run push:hostsheet"
  }
}
```

> Assumes `clasp` is on PATH and you’re logged into the correct Google account. If not: `clasp login` (once, in your shell).

### B) Update `sync.sh` (optional convenience)

Append to the end (idempotent; respect `set -e` if present):

```bash
echo "[sync] Pushing root Apps Script (Coach Tools)…"
clasp push --force

echo "[sync] Pushing host-sheet Apps Script…"
(cd host-sheet && clasp push --force)

echo "[sync] Done."
```

The repo already has a `sync.sh` to hook this into; this just extends it to push both projects. ([GitHub][1])

### C) Wire it into the Copilot flow (final step)

At the **end** of the HS Swim Meet task list (after the “Polish & docs” commit), instruct Copilot to run:

```bash
# from repo root
npm run push:all
# or, if you prefer the shell helper:
./sync.sh
```

### D) Safety notes

* Use `--force` to overwrite remote if structure changed (new files, moved files).
* If Apps Script scopes changed (e.g., new UI/Sheets calls), the first push may prompt on next execution; review & accept.
* Keep pushes **non-interactive** for repeatability; document in `WEB_APP_DEPLOYMENT.md` if you want this as your canonical push step. ([GitHub][2])

---
